#![cfg_attr(not(debug_assertions), windows_subsystem = "windows")]

use serde::{Deserialize, Serialize};
use std::{
    fs,
    io::{Cursor, Read, Write},
    path::{Path, PathBuf},
    sync::atomic::{AtomicU64, Ordering},
    time::{SystemTime, UNIX_EPOCH},
};
use tauri::{AppHandle, Manager};
use tauri_plugin_dialog::DialogExt;
use zip::write::SimpleFileOptions;
use zip::{CompressionMethod, ZipArchive, ZipWriter};

const DOCUMENT_FORMAT: &str = "orb-office-document";
const DOCUMENT_VERSION: u32 = 1;
const MAX_DOCUMENT_BYTES: u64 = 16 * 1024 * 1024;
static NEXT_DOCUMENT_ID: AtomicU64 = AtomicU64::new(0);
static NEXT_TEMP_FILE_ID: AtomicU64 = AtomicU64::new(0);

#[derive(Debug, Clone, Serialize, Deserialize, PartialEq, Eq)]
#[serde(rename_all = "camelCase")]
struct DocumentPageLayout {
    page_size: String,
    orientation: String,
    margin: String,
    #[serde(default)]
    header: String,
    #[serde(default)]
    footer: String,
    #[serde(default = "default_proofing_language")]
    proofing_language: String,
}

fn default_proofing_language() -> String {
    "auto".to_string()
}

impl Default for DocumentPageLayout {
    fn default() -> Self {
        Self {
            page_size: "A4".to_string(),
            orientation: "portrait".to_string(),
            margin: "normal".to_string(),
            header: String::new(),
            footer: String::new(),
            proofing_language: default_proofing_language(),
        }
    }
}

#[derive(Debug, Clone, Deserialize, Serialize)]
#[serde(rename_all = "camelCase")]
struct DocxExportParts {
    document_xml: String,
    document_relationships_xml: String,
    styles_xml: String,
    numbering_xml: String,
    header_xml: String,
    footer_xml: String,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
struct ImportedDocument {
    id: String,
    title: String,
    docx_import: Option<DocxExportParts>,
}

#[derive(Debug, Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase")]
struct DocumentFile {
    format: String,
    version: u32,
    id: String,
    title: String,
    content: String,
    #[serde(default)]
    page_layout: DocumentPageLayout,
    created_at: u64,
    modified_at: u64,
}

#[derive(Debug, Clone, Serialize)]
#[serde(rename_all = "camelCase")]
struct DocumentSummary {
    id: String,
    title: String,
    created_at: u64,
    modified_at: u64,
    characters: usize,
    size_bytes: u64,
}

fn safe_file_stem(title: &str) -> String {
    let cleaned: String = title
        .chars()
        .map(|character| {
            if character.is_control() || ['<', '>', ':', '"', '/', '\\', '|', '?', '*'].contains(&character) {
                '_'
            } else {
                character
            }
        })
        .collect();
    let cleaned = cleaned.trim_matches(|character: char| character == ' ' || character == '.');
    if cleaned.is_empty() {
        "Untitled document".to_string()
    } else {
        cleaned.to_string()
    }
}

fn escape_html_text(value: &str) -> String {
    let mut escaped = String::with_capacity(value.len());
    for character in value.chars() {
        match character {
            '&' => escaped.push_str("&amp;"),
            '<' => escaped.push_str("&lt;"),
            '>' => escaped.push_str("&gt;"),
            '"' => escaped.push_str("&quot;"),
            '\'' => escaped.push_str("&#39;"),
            _ => escaped.push(character),
        }
    }
    escaped
}

fn export_destination(path: PathBuf, extension: &str) -> (PathBuf, bool) {
    let selected_extension = path.extension().and_then(|value| value.to_str());
    if selected_extension.is_some_and(|value| value.eq_ignore_ascii_case(extension)) {
        return (path, false);
    }
    if selected_extension.is_none() {
        let mut path = path;
        path.set_extension(extension);
        return (path, false);
    }

    let file_name = path
        .file_name()
        .map(|value| value.to_string_lossy().into_owned())
        .unwrap_or_else(|| "Untitled".to_string());
    let mut path = path;
    path.set_file_name(format!("{file_name}.{extension}"));
    (path, true)
}

fn now_millis() -> u64 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap_or_default()
        .as_millis()
        .min(u64::MAX as u128) as u64
}

fn new_document_id() -> String {
    let sequence = NEXT_DOCUMENT_ID.fetch_add(1, Ordering::Relaxed);
    format!("doc-{}-{}", now_millis(), sequence)
}

fn documents_dir(app: &AppHandle) -> Result<PathBuf, String> {
    let app_data = app.path().app_data_dir().map_err(|error| error.to_string())?;
    let directory = app_data.join("documents");
    fs::create_dir_all(&directory)
        .map_err(|error| format!("Could not create the OrbOffice workspace: {error}"))?;
    Ok(directory)
}

fn document_path(app: &AppHandle, id: &str) -> Result<PathBuf, String> {
    let valid = id.starts_with("doc-")
        && id.chars().all(|character| character.is_ascii_alphanumeric() || character == '-');
    if !valid {
        return Err("Invalid document identifier.".to_string());
    }
    Ok(documents_dir(app)?.join(format!("{id}.orbdoc")))
}

fn validate_page_layout(layout: &DocumentPageLayout) -> Result<(), String> {
    if !["A4", "Letter"].contains(&layout.page_size.as_str()) {
        return Err("The document contains an unsupported page size.".to_string());
    }
    if !["portrait", "landscape"].contains(&layout.orientation.as_str()) {
        return Err("The document contains an unsupported page orientation.".to_string());
    }
    if !["narrow", "normal", "wide"].contains(&layout.margin.as_str()) {
        return Err("The document contains unsupported page margins.".to_string());
    }
    if !["auto", "en-US", "tr-TR", "de-DE", "fr-FR", "es-ES"].contains(&layout.proofing_language.as_str()) {
        return Err("The document contains an unsupported proofing language.".to_string());
    }
    if layout.header.chars().count() > 120
        || layout.footer.chars().count() > 120
        || layout.header.chars().any(char::is_control)
        || layout.footer.chars().any(char::is_control)
    {
        return Err("Header and footer text must be 120 characters or fewer and contain no control characters.".to_string());
    }
    Ok(())
}

fn validate_document(document: &DocumentFile) -> Result<(), String> {
    if document.format != DOCUMENT_FORMAT || document.version != DOCUMENT_VERSION {
        return Err("This file is not a supported OrbOffice document.".to_string());
    }
    if document.title.trim().is_empty() || document.title.chars().count() > 80 {
        return Err("The document contains an invalid title.".to_string());
    }
    validate_page_layout(&document.page_layout)?;
    Ok(())
}

fn backup_path(path: &Path) -> PathBuf {
    let file_name = path
        .file_name()
        .map(|name| name.to_string_lossy().into_owned())
        .unwrap_or_else(|| "document.orbdoc".to_string());
    path.with_file_name(format!("{file_name}.bak"))
}

fn read_document_file_raw(path: &Path) -> Result<DocumentFile, String> {
    let metadata = fs::metadata(path).map_err(|error| error.to_string())?;
    if metadata.len() > MAX_DOCUMENT_BYTES {
        return Err("This document is larger than the current 16 MB limit.".to_string());
    }
    let contents = fs::read_to_string(path).map_err(|error| error.to_string())?;
    let document: DocumentFile = serde_json::from_str(&contents)
        .map_err(|_| "The document file is damaged or invalid.".to_string())?;
    validate_document(&document)?;
    Ok(document)
}

fn read_document_file(path: &Path) -> Result<DocumentFile, String> {
    match read_document_file_raw(path) {
        Ok(document) => Ok(document),
        Err(primary_error) => {
            let backup = backup_path(path);
            match read_document_file_raw(&backup) {
                Ok(document) => {
                    // A valid last-known-good copy takes precedence over a damaged or missing file.
                    let _ = fs::copy(&backup, path);
                    Ok(document)
                }
                Err(_) => Err(primary_error),
            }
        }
    }
}

fn write_document_file(path: &Path, document: &DocumentFile) -> Result<(), String> {
    validate_document(document)?;
    let contents = serde_json::to_vec_pretty(document).map_err(|error| error.to_string())?;
    if contents.len() as u64 > MAX_DOCUMENT_BYTES {
        return Err("The document is larger than the current 16 MB limit.".to_string());
    }

    let file_name = path
        .file_name()
        .ok_or_else(|| "The document path is invalid.".to_string())?
        .to_string_lossy();
    let temp = path.with_file_name(format!(
        "{file_name}.tmp-{}-{}",
        std::process::id(),
        NEXT_TEMP_FILE_ID.fetch_add(1, Ordering::Relaxed)
    ));
    let backup = backup_path(path);

    let write_result = (|| -> std::io::Result<()> {
        let mut file = fs::OpenOptions::new()
            .create(true)
            .truncate(true)
            .write(true)
            .open(&temp)?;
        file.write_all(&contents)?;
        file.sync_all()
    })();

    if let Err(error) = write_result {
        let _ = fs::remove_file(&temp);
        return Err(format!("Could not prepare the document for saving: {error}"));
    }

    let had_original = path.exists();
    if had_original {
        if backup.exists() {
            if let Err(error) = fs::remove_file(&backup) {
                let _ = fs::remove_file(&temp);
                return Err(format!("Could not rotate the document backup: {error}"));
            }
        }
        if let Err(error) = fs::rename(path, &backup) {
            let _ = fs::remove_file(&temp);
            return Err(format!("Could not protect the previous document version: {error}"));
        }
    }

    if let Err(error) = fs::rename(&temp, path) {
        if had_original {
            let _ = fs::rename(&backup, path);
        }
        let _ = fs::remove_file(&temp);
        return Err(format!("Could not finalize the document save: {error}"));
    }

    Ok(())
}

fn summarize(document: &DocumentFile, path: &Path) -> DocumentSummary {
    let size_bytes = fs::metadata(path).map(|metadata| metadata.len()).unwrap_or(0);
    DocumentSummary {
        id: document.id.clone(),
        title: document.title.clone(),
        created_at: document.created_at,
        modified_at: document.modified_at,
        characters: document.content.chars().count(),
        size_bytes,
    }
}

#[tauri::command]
fn list_documents(app: AppHandle) -> Result<Vec<DocumentSummary>, String> {
    let directory = documents_dir(&app)?;
    let entries = fs::read_dir(&directory).map_err(|error| error.to_string())?;
    let mut documents = Vec::new();

    for entry in entries.flatten() {
        let path = entry.path();
        let file_name = path
            .file_name()
            .map(|name| name.to_string_lossy().into_owned())
            .unwrap_or_default();

        // If a save was interrupted after rotating the original, restore its last-known-good copy.
        if file_name.ends_with(".orbdoc.bak") {
            let primary_name = file_name.trim_end_matches(".bak");
            let primary = path.with_file_name(primary_name);
            if !primary.exists() {
                if let Ok(document) = read_document_file_raw(&path) {
                    // Include the recovered document in this listing even though read_dir
                    // was opened before the primary file was restored.
                    let summary_path = if fs::copy(&path, &primary).is_ok() {
                        primary.as_path()
                    } else {
                        path.as_path()
                    };
                    documents.push(summarize(&document, summary_path));
                }
            }
            continue;
        }

        if path.extension().and_then(|extension| extension.to_str()) != Some("orbdoc") {
            continue;
        }
        let Ok(document) = read_document_file(&path) else {
            // Leave damaged or unsupported files untouched and keep the workspace available.
            continue;
        };
        documents.push(summarize(&document, &path));
    }

    documents.sort_by(|left, right| right.modified_at.cmp(&left.modified_at));
    Ok(documents)
}

#[tauri::command]
fn create_document(app: AppHandle) -> Result<DocumentSummary, String> {
    let id = new_document_id();
    let now = now_millis();
    let document = DocumentFile {
        format: DOCUMENT_FORMAT.to_string(),
        version: DOCUMENT_VERSION,
        id: id.clone(),
        title: "Untitled document".to_string(),
        content: String::new(),
        page_layout: DocumentPageLayout::default(),
        created_at: now,
        modified_at: now,
    };
    let path = document_path(&app, &id)?;
    write_document_file(&path, &document)?;
    Ok(summarize(&document, &path))
}

fn read_docx_part(
    archive: &mut ZipArchive<fs::File>,
    name: &str,
    required: bool,
    total_uncompressed: &mut u64,
) -> Result<String, String> {
    let mut part = match archive.by_name(name) {
        Ok(part) => part,
        Err(_error) if !required => return Ok(String::new()),
        Err(error) => return Err(format!("The Word document is missing {name}: {error}")),
    };
    let part_size = part.size();
    *total_uncompressed = total_uncompressed
        .checked_add(part_size)
        .ok_or_else(|| "The Word document contains too much uncompressed data.".to_string())?;
    if *total_uncompressed > MAX_DOCUMENT_BYTES {
        return Err("The Word document's uncompressed XML parts exceed the 16 MB import limit.".to_string());
    }
    let mut contents = String::new();
    part.read_to_string(&mut contents)
        .map_err(|error| format!("Could not read Word document part {name}: {error}"))?;
    Ok(contents)
}

fn read_docx_parts(path: &Path) -> Result<DocxExportParts, String> {
    let metadata = fs::metadata(path).map_err(|error| error.to_string())?;
    if metadata.len() > MAX_DOCUMENT_BYTES {
        return Err("The Word document is larger than the current 16 MB import limit.".to_string());
    }
    let file = fs::File::open(path).map_err(|error| format!("Could not open the Word document: {error}"))?;
    let mut archive = ZipArchive::new(file)
        .map_err(|error| format!("The selected file is not a readable Word document: {error}"))?;
    let mut total_uncompressed = 0;

    Ok(DocxExportParts {
        document_xml: read_docx_part(&mut archive, "word/document.xml", true, &mut total_uncompressed)?,
        document_relationships_xml: read_docx_part(&mut archive, "word/_rels/document.xml.rels", false, &mut total_uncompressed)?,
        styles_xml: read_docx_part(&mut archive, "word/styles.xml", false, &mut total_uncompressed)?,
        numbering_xml: read_docx_part(&mut archive, "word/numbering.xml", false, &mut total_uncompressed)?,
        header_xml: read_docx_part(&mut archive, "word/header1.xml", false, &mut total_uncompressed)?,
        footer_xml: read_docx_part(&mut archive, "word/footer1.xml", false, &mut total_uncompressed)?,
    })
}

#[tauri::command]
fn import_document(app: AppHandle) -> Result<Option<ImportedDocument>, String> {
    let Some(selected) = app
        .dialog()
        .file()
        .set_title("Import an OrbOffice or Word document")
        .add_filter("Office documents", &["orbdoc", "docx"])
        .blocking_pick_file()
    else {
        return Ok(None);
    };

    let source = selected
        .into_path()
        .map_err(|error| format!("Could not access the selected file: {error}"))?;
    let extension = source.extension().and_then(|value| value.to_str()).unwrap_or("").to_ascii_lowercase();

    if extension == "orbdoc" {
        let mut document = read_document_file(&source)?;
        // Import creates a private workspace copy; the selected source file is not changed.
        let id = new_document_id();
        let now = now_millis();
        document.id = id.clone();
        document.created_at = now;
        document.modified_at = now;

        let destination = document_path(&app, &id)?;
        write_document_file(&destination, &document)?;
        return Ok(Some(ImportedDocument {
            id,
            title: document.title,
            docx_import: None,
        }));
    }

    if extension != "docx" {
        return Err("Choose an .orbdoc or .docx file.".to_string());
    }

    let docx_import = read_docx_parts(&source)?;
    let source_title = source
        .file_stem()
        .map(|value| value.to_string_lossy().into_owned())
        .unwrap_or_else(|| "Imported Word document".to_string());
    let title: String = safe_file_stem(&source_title).chars().take(80).collect();
    let title = if title.is_empty() { "Imported Word document".to_string() } else { title };
    let id = new_document_id();
    let now = now_millis();
    let document = DocumentFile {
        format: DOCUMENT_FORMAT.to_string(),
        version: DOCUMENT_VERSION,
        id: id.clone(),
        title: title.clone(),
        content: String::new(),
        page_layout: DocumentPageLayout::default(),
        created_at: now,
        modified_at: now,
    };
    let destination = document_path(&app, &id)?;
    write_document_file(&destination, &document)?;

    Ok(Some(ImportedDocument {
        id,
        title,
        docx_import: Some(docx_import),
    }))
}

#[tauri::command]
fn read_document(app: AppHandle, id: String) -> Result<DocumentFile, String> {
    let path = document_path(&app, &id)?;
    let document = read_document_file(&path)?;
    if document.id != id {
        return Err("The document identifier does not match its file.".to_string());
    }
    Ok(document)
}

#[tauri::command]
fn rename_document(app: AppHandle, id: String, title: String) -> Result<DocumentSummary, String> {
    let title = title.trim();
    if title.is_empty() || title.chars().count() > 80 || title.chars().any(char::is_control) {
        return Err("Use a name between 1 and 80 characters without control characters.".to_string());
    }

    let path = document_path(&app, &id)?;
    let mut document = read_document_file(&path)?;
    if document.id != id {
        return Err("The document identifier does not match its file.".to_string());
    }
    document.title = title.to_string();
    document.modified_at = now_millis();
    write_document_file(&path, &document)?;
    Ok(summarize(&document, &path))
}

#[tauri::command]
fn delete_document(app: AppHandle, id: String) -> Result<(), String> {
    let path = document_path(&app, &id)?;
    let document = read_document_file(&path)?;
    if document.id != id {
        return Err("The document identifier does not match its file.".to_string());
    }
    let backup = backup_path(&path);
    if backup.exists() {
        fs::remove_file(&backup)
            .map_err(|error| format!("Could not remove the document backup: {error}"))?;
    }
    fs::remove_file(path).map_err(|error| format!("Could not delete the document: {error}"))
}

#[tauri::command]
fn update_document(
    app: AppHandle,
    id: String,
    title: String,
    content: String,
    page_layout: Option<DocumentPageLayout>,
) -> Result<DocumentSummary, String> {
    let title = title.trim();
    if title.is_empty() || title.chars().count() > 80 || title.chars().any(char::is_control) {
        return Err("Use a name between 1 and 80 characters without control characters.".to_string());
    }
    let path = document_path(&app, &id)?;
    let mut document = read_document_file(&path)?;
    if document.id != id {
        return Err("The document identifier does not match its file.".to_string());
    }
    document.title = title.to_string();
    document.content = content;
    if let Some(page_layout) = page_layout {
        validate_page_layout(&page_layout)?;
        document.page_layout = page_layout;
    }
    document.modified_at = now_millis();
    write_document_file(&path, &document)?;
    Ok(summarize(&document, &path))
}
fn build_docx_package(parts: &DocxExportParts) -> Result<Vec<u8>, String> {
    let files = [
        ("word/document.xml", parts.document_xml.as_str()),
        ("word/_rels/document.xml.rels", parts.document_relationships_xml.as_str()),
        ("word/styles.xml", parts.styles_xml.as_str()),
        ("word/numbering.xml", parts.numbering_xml.as_str()),
        ("word/header1.xml", parts.header_xml.as_str()),
        ("word/footer1.xml", parts.footer_xml.as_str()),
    ];

    let uncompressed_size: usize = files.iter().map(|(_, content)| content.len()).sum();
    if uncompressed_size > MAX_DOCUMENT_BYTES as usize {
        return Err("The Word document is larger than the current 16 MB limit.".to_string());
    }

    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default().compression_method(CompressionMethod::Deflated);

    let root_relationships = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"#;
    let content_types = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
  <Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
</Types>"#;

    for (path, content) in [
        ("[Content_Types].xml", content_types),
        ("_rels/.rels", root_relationships),
    ]
    .into_iter()
    .chain(files.into_iter())
    {
        writer
            .start_file(path, options)
            .map_err(|error| format!("Could not create DOCX package: {error}"))?;
        writer
            .write_all(content.as_bytes())
            .map_err(|error| format!("Could not write DOCX package: {error}"))?;
    }

    let bytes = writer
        .finish()
        .map_err(|error| format!("Could not finish DOCX package: {error}"))?
        .into_inner();
    if bytes.len() as u64 > MAX_DOCUMENT_BYTES {
        return Err("The exported Word document is larger than the current 16 MB limit.".to_string());
    }
    Ok(bytes)
}

#[tauri::command]
async fn export_document(
    app: AppHandle,
    id: String,
    format: String,
    content: String,
    plain_text: String,
    markdown: String,
    docx_parts: Option<DocxExportParts>,
) -> Result<Option<String>, String> {
    let path = document_path(&app, &id)?;
    let mut document = read_document_file(&path)?;
    if document.id != id {
        return Err("The document identifier does not match its file.".to_string());
    }

    // The frontend supplies content after applying the same sanitizer used by local saves.
    document.content = content;
    validate_document(&document)?;

    let extension;
    let filter_name;
    let bytes = match format.as_str() {
        "orbdoc" => {
            extension = "orbdoc";
            filter_name = "OrbOffice document";
            serde_json::to_vec_pretty(&document).map_err(|error| error.to_string())?
        }
        "txt" => {
            extension = "txt";
            filter_name = "Plain text";
            plain_text.into_bytes()
        }
        "md" => {
            extension = "md";
            filter_name = "Markdown";
            markdown.into_bytes()
        }
        "docx" => {
            extension = "docx";
            filter_name = "Word document";
            let parts = docx_parts.as_ref()
                .ok_or_else(|| "The Word document content was not prepared.".to_string())?;
            build_docx_package(parts)?
        }
        "html" => {
            extension = "html";
            filter_name = "HTML document";
            let title = escape_html_text(&document.title);
            let header = escape_html_text(&document.page_layout.header);
            let footer = escape_html_text(&document.page_layout.footer);
            let header_markup = if header.is_empty() {
                String::new()
            } else {
                format!("<header class=\"orb-header\">{header}</header>\n")
            };
            let footer_markup = if footer.is_empty() {
                String::new()
            } else {
                format!("<footer class=\"orb-footer\">{footer}</footer>\n")
            };
            format!(
                "<!doctype html>\n<html lang=\"en\">\n<head>\n<meta charset=\"UTF-8\">\n<meta name=\"viewport\" content=\"width=device-width, initial-scale=1.0\">\n<title>{title}</title>\n<style>body{{max-width:820px;margin:48px auto;padding:0 28px;font:16px/1.65 system-ui,Arial,sans-serif;color:#222}}h1,h2,h3{{line-height:1.25}}table{{width:100%;border-collapse:collapse}}th,td{{border:1px solid #bbb;padding:7px;text-align:left}}blockquote{{border-left:3px solid #888;margin-left:0;padding-left:16px;color:#555}}hr[data-orb-page-break=\"true\"]{{break-before:page;page-break-before:always;border:0;height:0}}.orb-header,.orb-footer{{color:#666;font-size:12px;text-align:center;margin:0 0 24px}}.orb-footer{{margin:24px 0 0}}</style>\n</head>\n<body>\n{header_markup}<h1>{title}</h1>\n{}\n{footer_markup}</body>\n</html>\n",
                document.content
            )
            .into_bytes()
        }
        _ => return Err("Unsupported export format.".to_string()),
    };

    if bytes.len() as u64 > MAX_DOCUMENT_BYTES {
        return Err("The exported file is larger than the current 16 MB limit.".to_string());
    }

    let default_name = format!("{}.{}", safe_file_stem(&document.title), extension);
    let Some(selected) = app
        .dialog()
        .file()
        .set_title("Export Orb Write document")
        .set_file_name(&default_name)
        .add_filter(filter_name, &[extension])
        .blocking_save_file()
    else {
        return Ok(None);
    };

    let selected_path = selected
        .into_path()
        .map_err(|error| format!("Could not access the selected export path: {error}"))?;
    let (destination, extension_was_appended) = export_destination(selected_path, extension);
    if extension_was_appended && destination.exists() {
        return Err(format!(
            "The required export filename already exists: {}. Choose a different name or use the matching extension.",
            destination.display()
        ));
    }

    fs::write(&destination, bytes)
        .map_err(|error| format!("Could not export the document: {error}"))?;
    Ok(Some(destination.display().to_string()))
}


fn main() {
    tauri::Builder::default()
        .plugin(tauri_plugin_dialog::init())
        .invoke_handler(tauri::generate_handler![
            list_documents,
            create_document,
            import_document,
            read_document,
            update_document,
            export_document,
            rename_document,
            delete_document
        ])
        .run(tauri::generate_context!())
        .expect("error while running OrbOffice");
}

#[cfg(test)]
mod tests {
    use super::*;

    fn test_document(content: &str) -> DocumentFile {
        DocumentFile {
            format: DOCUMENT_FORMAT.to_string(),
            version: DOCUMENT_VERSION,
            id: "doc-test-1".to_string(),
            title: "Integrity test".to_string(),
            content: content.to_string(),
            page_layout: DocumentPageLayout::default(),
            created_at: 1,
            modified_at: 1,
        }
    }

    fn test_path(label: &str) -> PathBuf {
        let directory = std::env::temp_dir().join(format!(
            "orboffice-{label}-{}-{}",
            std::process::id(),
            NEXT_TEMP_FILE_ID.fetch_add(1, Ordering::Relaxed)
        ));
        fs::create_dir_all(&directory).expect("create test directory");
        directory.join("doc-test-1.orbdoc")
    }

    fn cleanup(path: &Path) {
        let _ = fs::remove_file(path);
        let _ = fs::remove_file(backup_path(path));
        if let Some(parent) = path.parent() {
            let _ = fs::remove_dir_all(parent);
        }
    }

    #[test]
    fn docx_export_builds_a_valid_word_package() {
        let parts = DocxExportParts {
            document_xml: r#"<?xml version="1.0"?><w:document/>"#.to_string(),
            document_relationships_xml: r#"<?xml version="1.0"?><Relationships/>"#.to_string(),
            styles_xml: r#"<?xml version="1.0"?><w:styles/>"#.to_string(),
            numbering_xml: r#"<?xml version="1.0"?><w:numbering/>"#.to_string(),
            header_xml: r#"<?xml version="1.0"?><w:hdr/>"#.to_string(),
            footer_xml: r#"<?xml version="1.0"?><w:ftr/>"#.to_string(),
        };
        let bytes = build_docx_package(&parts).expect("build Word package");
        let mut archive = zip::ZipArchive::new(Cursor::new(bytes)).expect("open Word package");
        let mut document = String::new();
        archive
            .by_name("word/document.xml")
            .expect("document part")
            .read_to_string(&mut document)
            .expect("read document part");
        assert!(document.contains("<w:document"));
        assert!(archive.by_name("[Content_Types].xml").is_ok());
        assert!(archive.by_name("_rels/.rels").is_ok());
        assert!(archive.by_name("word/numbering.xml").is_ok());
        assert!(archive.by_name("word/header1.xml").is_ok());
        assert!(archive.by_name("word/footer1.xml").is_ok());
    }

    #[test]
    fn docx_import_reads_the_parts_from_an_exported_package() {
        let parts = DocxExportParts {
            document_xml: r#"<?xml version="1.0"?><w:document><w:body/></w:document>"#.to_string(),
            document_relationships_xml: r#"<?xml version="1.0"?><Relationships/>"#.to_string(),
            styles_xml: r#"<?xml version="1.0"?><w:styles/>"#.to_string(),
            numbering_xml: r#"<?xml version="1.0"?><w:numbering/>"#.to_string(),
            header_xml: r#"<?xml version="1.0"?><w:hdr/>"#.to_string(),
            footer_xml: r#"<?xml version="1.0"?><w:ftr/>"#.to_string(),
        };
        let bytes = build_docx_package(&parts).expect("build Word package");
        let path = test_path("docx-import").with_extension("docx");
        fs::write(&path, bytes).expect("write test DOCX");

        let imported = read_docx_parts(&path).expect("read DOCX parts");
        assert!(imported.document_xml.contains("<w:body/>"));
        assert!(imported.styles_xml.contains("<w:styles/>"));
        assert!(imported.numbering_xml.contains("<w:numbering/>"));
        assert!(imported.header_xml.contains("<w:hdr/>"));
        assert!(imported.footer_xml.contains("<w:ftr/>"));
        cleanup(&path);
    }

    #[test]
    fn docx_export_rejects_oversized_parts() {
        let parts = DocxExportParts {
            document_xml: "x".repeat(MAX_DOCUMENT_BYTES as usize + 1),
            document_relationships_xml: String::new(),
            styles_xml: String::new(),
            numbering_xml: String::new(),
            header_xml: String::new(),
            footer_xml: String::new(),
        };
        assert!(build_docx_package(&parts).is_err());
    }

    #[test]
    fn filename_stem_removes_path_and_windows_reserved_characters() {
        assert_eq!(safe_file_stem("Project: notes/2026?"), "Project_ notes_2026_");
        assert_eq!(safe_file_stem("...  "), "Untitled document");
    }

    #[test]
    fn export_extension_is_appended_without_replacing_user_suffix() {
        let selected = PathBuf::from("notes.backup");
        let (destination, appended) = export_destination(selected, "txt");
        assert_eq!(destination, PathBuf::from("notes.backup.txt"));
        assert!(appended);

        let selected = PathBuf::from("notes");
        let (destination, appended) = export_destination(selected, "txt");
        assert_eq!(destination, PathBuf::from("notes.txt"));
        assert!(!appended);
    }

    #[test]
    fn html_title_escaping_prevents_markup_injection() {
        assert_eq!(
            escape_html_text("<Orb & \"Write\">"),
            "&lt;Orb &amp; &quot;Write&quot;&gt;"
        );
    }

    #[test]
    fn page_layout_rejects_unsupported_values() {
        let mut layout = DocumentPageLayout::default();
        layout.page_size = "Legal".to_string();
        assert!(validate_page_layout(&layout).is_err());

        layout.page_size = "A4".to_string();
        layout.orientation = "sideways".to_string();
        assert!(validate_page_layout(&layout).is_err());

        layout.orientation = "portrait".to_string();
        layout.margin = "huge".to_string();
        assert!(validate_page_layout(&layout).is_err());
    }

    #[test]
    fn proofing_language_is_validated_and_older_layouts_default_to_auto() {
        let mut layout = DocumentPageLayout::default();
        assert_eq!(layout.proofing_language, "auto");
        layout.proofing_language = "tr-TR".to_string();
        assert!(validate_page_layout(&layout).is_ok());
        layout.proofing_language = "xx-YY".to_string();
        assert!(validate_page_layout(&layout).is_err());

        let legacy_layout = serde_json::json!({
            "pageSize": "A4",
            "orientation": "portrait",
            "margin": "normal",
            "header": "",
            "footer": ""
        });
        let restored: DocumentPageLayout =
            serde_json::from_value(legacy_layout).expect("older page layout should deserialize");
        assert_eq!(restored.proofing_language, "auto");
    }

    #[test]
    fn page_header_and_footer_text_are_bounded() {
        let mut layout = DocumentPageLayout::default();
        layout.header = "H".repeat(121);
        assert!(validate_page_layout(&layout).is_err());

        layout.header = "Valid header".to_string();
        layout.footer = "Line one\nLine two".to_string();
        assert!(validate_page_layout(&layout).is_err());

        layout.footer = "Valid footer".to_string();
        assert!(validate_page_layout(&layout).is_ok());
    }

    #[test]
    fn earlier_page_layouts_receive_empty_header_and_footer() {
        let legacy_layout = serde_json::json!({
            "pageSize": "A4",
            "orientation": "portrait",
            "margin": "normal"
        });
        let layout: DocumentPageLayout =
            serde_json::from_value(legacy_layout).expect("older page layout should deserialize");
        assert!(layout.header.is_empty());
        assert!(layout.footer.is_empty());
    }

    #[test]
    fn old_documents_receive_default_page_layout() {
        let legacy = serde_json::json!({
            "format": DOCUMENT_FORMAT,
            "version": DOCUMENT_VERSION,
            "id": "doc-legacy-1",
            "title": "Legacy document",
            "content": "<p>Old content</p>",
            "createdAt": 1,
            "modifiedAt": 1
        });
        let document: DocumentFile =
            serde_json::from_value(legacy).expect("legacy document should deserialize");
        assert_eq!(document.page_layout, DocumentPageLayout::default());
    }

    #[test]
    fn saving_keeps_the_previous_valid_version() {
        let path = test_path("backup");
        write_document_file(&path, &test_document("first version")).expect("first save");
        write_document_file(&path, &test_document("second version")).expect("second save");

        let backup = read_document_file_raw(&backup_path(&path)).expect("read backup");
        let current = read_document_file(&path).expect("read current");

        assert_eq!(backup.content, "first version");
        assert_eq!(current.content, "second version");
        cleanup(&path);
    }

    #[test]
    fn missing_primary_is_restored_from_backup() {
        let path = test_path("restore-missing");
        write_document_file(&path, &test_document("recover me")).expect("initial save");
        fs::rename(&path, backup_path(&path)).expect("simulate interrupted save");

        let recovered = read_document_file(&path).expect("recover backup");
        assert_eq!(recovered.content, "recover me");
        assert!(path.exists());
        cleanup(&path);
    }

    #[test]
    fn damaged_primary_is_recovered_from_backup() {
        let path = test_path("restore-damaged");
        write_document_file(&path, &test_document("last good copy")).expect("initial save");
        write_document_file(&path, &test_document("newer copy")).expect("second save");
        fs::write(&path, b"not valid document data").expect("damage primary");

        let recovered = read_document_file(&path).expect("recover valid backup");
        assert_eq!(recovered.content, "last good copy");
        assert_eq!(
            read_document_file_raw(&path).expect("repaired primary").content,
            "last good copy"
        );
        cleanup(&path);
    }
}
