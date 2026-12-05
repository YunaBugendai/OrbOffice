const invoke = (...args) => {
  const api = window.__TAURI__?.core?.invoke;
  if (!api) throw new Error("OrbOffice must be run as a desktop application.");
  return api(...args);
};
const DEFAULT_PAGE_LAYOUT = Object.freeze({pageSize:"A4",orientation:"portrait",margin:"normal",header:"",footer:""});
const FONT_FAMILIES = new Map([
  ["arial, sans-serif","Arial, sans-serif"],
  ["georgia, serif","Georgia, serif"],
  ["times new roman, times, serif", "'Times New Roman', Times, serif"],
  ["verdana, sans-serif","Verdana, sans-serif"],
  ["courier new, monospace","'Courier New', monospace"],
  ["trebuchet ms, sans-serif","'Trebuchet MS', sans-serif"]
]);
const FONT_SIZES = new Set(["8pt","9pt","10pt","11pt","12pt","14pt","16pt","18pt","20pt","24pt","28pt","32pt","36pt","48pt","72pt"]);
const PAGE_DIMENSIONS = {
  A4:{width:794,height:1123,printMargin:18},
  Letter:{width:816,height:1056,printMargin:18}
};
const PAGE_MARGINS = {narrow:{pixels:45,millimeters:12},normal:{pixels:68,millimeters:18},wide:{pixels:95,millimeters:25}};
const state = { documents:[], renameTarget:null, deleteTarget:null, activeDocument:null, dirty:false, saveTimer:null, saving:null, saveFailed:false, toastTimer:null, findMatches:[], findIndex:-1, findQuery:"", findTruncated:false, savedRange:null };
const el = {
  count:document.querySelector("#document-count"), sideCount:document.querySelector("#sidebar-count"),
  list:document.querySelector("#documents-container"), search:document.querySelector("#search-input"),
  toast:document.querySelector("#toast"), workspace:document.querySelector("#workspace-page"),
  writer:document.querySelector("#writer-page"), title:document.querySelector("#writer-title"),
  editor:document.querySelector("#writer-editor"), wordCount:document.querySelector("#writer-count"),
  saveState:document.querySelector("#save-state"), saveButton:document.querySelector("#writer-save-button"),
  renameDialog:document.querySelector("#rename-dialog"), renameInput:document.querySelector("#rename-input"),
  deleteDialog:document.querySelector("#delete-dialog"), deleteMessage:document.querySelector("#delete-message"),
  findDialog:document.querySelector("#find-dialog"), findInput:document.querySelector("#find-input"),
  replaceInput:document.querySelector("#replace-input"), findStatus:document.querySelector("#find-status"),
  exportDialog:document.querySelector("#export-dialog"),
  paper:document.querySelector(".writer-paper"),
  fontFamily:document.querySelector("#font-family-select"),
  fontSize:document.querySelector("#font-size-select"),
  fontColor:document.querySelector("#font-color-input"),
  pageSize:document.querySelector("#page-size-select"),
  pageOrientation:document.querySelector("#page-orientation-select"),
  pageMargin:document.querySelector("#page-margin-select"),
  lineSpacing:document.querySelector("#line-spacing-select"),
  headerFooterDialog:document.querySelector("#header-footer-dialog"),
  pageHeader:document.querySelector("#page-header-input"),
  pageFooter:document.querySelector("#page-footer-input"),
  printHeader:document.querySelector("#writer-print-header"),
  printFooter:document.querySelector("#writer-print-footer"),
  outlineDialog:document.querySelector("#outline-dialog"),
  outlineList:document.querySelector("#outline-list")
};
const docIcon = '<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M7 3.75h7l4.25 4.3v12.2H7a2 2 0 0 1-2-2V5.75a2 2 0 0 1 2-2Z"/><path d="M14 3.9v4.4h4.1M8.5 12h7M8.5 15.5h7"/></svg>';
const safeTags = new Set(["P","DIV","BR","HR","STRONG","B","EM","I","U","H1","H2","H3","SPAN","UL","OL","LI","BLOCKQUOTE","A","TABLE","THEAD","TBODY","TFOOT","TR","TH","TD","CAPTION"]);

function toast(message) {
  el.toast.textContent = message;
  el.toast.classList.add("is-visible");
  clearTimeout(state.toastTimer);
  state.toastTimer = setTimeout(() => el.toast.classList.remove("is-visible"), 2600);
}
function formatDate(value) {
  const date = new Date(Number(value));
  if (Number.isNaN(date.getTime())) return "Date unavailable";
  return new Intl.DateTimeFormat(undefined,{day:"numeric",month:"short",year:"numeric",hour:"2-digit",minute:"2-digit"}).format(date);
}
function nav(view) {
  document.querySelectorAll("[data-view]").forEach(button => button.classList.toggle("is-active",button.dataset.view===view));
}
function breadcrumb(value) { document.querySelector("#breadcrumb-current").textContent = value; }
function saveStatus(value,error=false) {
  document.querySelector("#save-state").textContent = value;
  document.querySelector("#save-state").classList.toggle("is-error",error);
}
function safeHexColor(value){
  if(/^#[0-9a-f]{6}$/iu.test(value))return value.toLowerCase();
  const rgb=value.match(/^rgb\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})\s*\)$/iu);
  if(!rgb)return "";
  const channels=rgb.slice(1).map(Number);
  if(channels.some(channel=>channel<0||channel>255))return "";
  return "#"+channels.map(channel=>channel.toString(16).padStart(2,"0")).join("");
}
function cleanHtml(input) {
  const parsed = new DOMParser().parseFromString("<div>"+String(input||"")+"</div>","text/html");
  const source = parsed.body.firstElementChild;
  const output = document.createElement("div");
  function visit(node,parent) {
    if (node.nodeType===Node.TEXT_NODE) { parent.append(document.createTextNode(node.nodeValue||"")); return; }
    if (node.nodeType!==Node.ELEMENT_NODE) return;
    const tag = node.tagName.toUpperCase();
    if (!safeTags.has(tag)) { Array.from(node.childNodes).forEach(child=>visit(child,parent)); return; }
    const safe = document.createElement(tag.toLowerCase());
    if(tag==="HR"&&node.getAttribute("data-orb-page-break")==="true"){
      safe.setAttribute("data-orb-page-break","true");
    }
    if (tag==="A") {
      const rawHref=node.getAttribute("href")||"";
      if (/^(https?:|mailto:)/iu.test(rawHref)) {
        try {
          const url=new URL(rawHref);
          if (["https:","http:","mailto:"].includes(url.protocol)) {
            safe.href=url.href;
            safe.target="_blank";
            safe.rel="noopener noreferrer";
          }
        } catch {}
      }
    }
    if (["P","DIV","H1","H2","H3","LI","TD","TH","BLOCKQUOTE"].includes(tag)) {
      const alignment=(node.style.textAlign||"").toLowerCase();
      if (["left","center","right","justify"].includes(alignment)) safe.style.textAlign=alignment;
      const lineHeight=(node.style.lineHeight||"").trim();
      if(["1","1.15","1.5","2"].includes(lineHeight))safe.style.lineHeight=lineHeight;
    }
    if(tag==="SPAN"){
      const rawFamily=(node.style.fontFamily||"").replace(/["']/gu,"").toLowerCase().replace(/\s+/gu," ").trim();
      const family=FONT_FAMILIES.get(rawFamily);
      if(family)safe.style.fontFamily=family;
      const size=(node.style.fontSize||"").toLowerCase();
      if(FONT_SIZES.has(size))safe.style.fontSize=size;
      const color=safeHexColor(node.style.color||"");
      if(color)safe.style.color=color;
    }
    Array.from(node.childNodes).forEach(child=>visit(child,safe));
    if(tag==="SPAN"&&!safe.getAttribute("style")){
      Array.from(safe.childNodes).forEach(child=>parent.append(child));
    }else{
      parent.append(safe);
    }
  }
  Array.from(source.childNodes).forEach(child=>visit(child,output));
  return output.innerHTML;
}
function updateWordCount() {
  const value = el.editor.innerText||"";
  const trimmed=value.trim();
  const words=trimmed?trimmed.split(/\s+/u).length:0;
  el.wordCount.textContent=words+" words · "+value.replace(/\n$/u,"").length+" characters";
}
function markDirty() {
  if (!state.activeDocument) return;
  state.dirty=true; state.saveFailed=false; saveStatus("Unsaved changes"); updateWordCount();
  clearTimeout(state.saveTimer);
  state.saveTimer=setTimeout(()=>saveDocument(),1000);
}
function showWorkspace(view="overview") {
  clearTimeout(state.saveTimer);
  el.writer.hidden=true; el.workspace.hidden=false;
  el.workspace.classList.toggle("is-documents",view==="documents");
  document.querySelector("#overview-heading").hidden=view==="documents";
  document.querySelector(".hero-panel").hidden=view==="documents";
  document.querySelector(".stats-grid").hidden=view==="documents";
  document.querySelector(".page-footer").hidden=view==="documents";
  document.querySelector("#documents-heading").textContent=view==="documents"?"My documents":"Recent documents";
  document.querySelector(".section-subtitle").textContent=view==="documents"?"All documents stored in your local OrbOffice workspace.":"Your OrbOffice files, stored in your private workspace.";
  breadcrumb(view==="documents"?"My documents":"Overview"); nav(view);
  renderDocuments();
}
function readPageLayout(){
  return {
    pageSize:el.pageSize.value,
    orientation:el.pageOrientation.value,
    margin:el.pageMargin.value,
    header:el.pageHeader.value,
    footer:el.pageFooter.value
  };
}

function applyPageLayout(layout=DEFAULT_PAGE_LAYOUT){
  const pageSize=PAGE_DIMENSIONS[layout.pageSize]?layout.pageSize:DEFAULT_PAGE_LAYOUT.pageSize;
  const orientation=["portrait","landscape"].includes(layout.orientation)?layout.orientation:DEFAULT_PAGE_LAYOUT.orientation;
  const margin=PAGE_MARGINS[layout.margin]?layout.margin:DEFAULT_PAGE_LAYOUT.margin;
  el.pageSize.value=pageSize;
  el.pageOrientation.value=orientation;
  el.pageMargin.value=margin;
  el.pageHeader.value=typeof layout.header==="string"?layout.header.slice(0,120):"";
  el.pageFooter.value=typeof layout.footer==="string"?layout.footer.slice(0,120):"";
  el.printHeader.textContent=el.pageHeader.value;
  el.printFooter.textContent=el.pageFooter.value;
  el.printHeader.hidden=!el.pageHeader.value;
  el.printFooter.hidden=!el.pageFooter.value;

  const dimensions=PAGE_DIMENSIONS[pageSize];
  const width=orientation==="landscape"?dimensions.height:dimensions.width;
  const height=orientation==="landscape"?dimensions.width:dimensions.height;
  const marginSettings=PAGE_MARGINS[margin];
  el.paper.style.setProperty("--page-width",width+"px");
  el.paper.style.setProperty("--page-height",height+"px");
  el.paper.style.setProperty("--page-padding",marginSettings.pixels+"px");

  let printStyle=document.querySelector("#dynamic-page-rule");
  if(!printStyle){
    printStyle=document.createElement("style");
    printStyle.id="dynamic-page-rule";
    document.head.append(printStyle);
  }
  printStyle.textContent="@page{size:"+pageSize+" "+orientation+";margin:"+marginSettings.millimeters+"mm}";
}

function updatePageLayout(){
  if(!state.activeDocument)return;
  const layout=readPageLayout();
  applyPageLayout(layout);
  state.activeDocument.pageLayout=layout;
  markDirty();
}

function rememberEditorSelection(){
  const selection=window.getSelection();
  if(!selection||selection.rangeCount===0)return;
  const range=selection.getRangeAt(0);
  if(el.editor.contains(range.commonAncestorContainer))state.savedRange=range.cloneRange();
}

function restoreEditorSelection(){
  const range=state.savedRange;
  if(!range||!el.editor.contains(range.commonAncestorContainer))return null;
  const selection=window.getSelection();
  selection.removeAllRanges();
  selection.addRange(range);
  el.editor.focus();
  return range.cloneRange();
}

function editorBlockFor(node){
  let element=node?.nodeType===Node.ELEMENT_NODE?node:node?.parentElement;
  while(element&&element!==el.editor){
    if(["P","DIV","H1","H2","H3","LI","BLOCKQUOTE","TD","TH"].includes(element.tagName))return element;
    element=element.parentElement;
  }
  return el.editor;
}

function applyCurrentBlockStyle(property,value){
  const range=restoreEditorSelection();
  if(!range){
    toast("Place the cursor inside a paragraph first.");
    return;
  }
  const blocks=[];
  if(range.collapsed){
    const block=editorBlockFor(range.startContainer);
    if(block!==el.editor)blocks.push(block);
  }else{
    const walker=document.createTreeWalker(el.editor,NodeFilter.SHOW_ELEMENT);
    let node;
    while((node=walker.nextNode())){
      if(["P","DIV","H1","H2","H3","LI","BLOCKQUOTE","TD","TH"].includes(node.tagName)&&range.intersectsNode(node)){
        blocks.push(node);
      }
    }
  }
  if(!blocks.length){
    toast("Place the cursor inside a paragraph first.");
    return;
  }
  blocks.forEach(block=>{block.style[property]=value;});
  state.savedRange=range.cloneRange();
  markDirty();
}

function applySelectedInlineStyle(property,value){
  const range=restoreEditorSelection();
  if(!range||range.collapsed){
    toast("Select text in the document before applying this format.");
    return;
  }
  if(editorBlockFor(range.startContainer)!==editorBlockFor(range.endContainer)){
    toast("Apply font formatting within one paragraph or table cell at a time.");
    return;
  }
  const fragment=range.extractContents();
  const span=document.createElement("span");
  span.style[property]=value;
  span.append(fragment);
  range.insertNode(span);

  const nextRange=document.createRange();
  nextRange.selectNodeContents(span);
  const selection=window.getSelection();
  selection.removeAllRanges();
  selection.addRange(nextRange);
  state.savedRange=nextRange.cloneRange();
  markDirty();
}

async function openWriter(id) {
  if (state.activeDocument?.id === id) return;
  if(el.findDialog.open)el.findDialog.close();
  if (!(await ensureCurrentDocumentSaved())) {
    toast("Your current document could not be saved. It has been left open.");
    return;
  }
  try {
    const item=await invoke("read_document",{id});
    clearTimeout(state.saveTimer);
    state.activeDocument=item; state.dirty=false; state.saveFailed=false;
    el.title.value=item.title; el.editor.innerHTML=cleanHtml(item.content);
    applyPageLayout(item.pageLayout||DEFAULT_PAGE_LAYOUT);
    state.savedRange=null;
    state.findQuery=""; state.findMatches=[]; state.findIndex=-1; state.findTruncated=false;
    updateWordCount(); saveStatus("Saved");
    el.workspace.hidden=true; el.writer.hidden=false;
    breadcrumb("Orb Write"); nav("write"); el.editor.focus();
  } catch(error) { toast("Could not open document: "+error); }
}
async function saveDocument() {
  if (!state.activeDocument) return true;
  clearTimeout(state.saveTimer);
  if (state.saving) {
    await state.saving;
    if (state.dirty && !state.saveFailed) return saveDocument();
    return !state.dirty;
  }

  const title=el.title.value.trim(), content=cleanHtml(el.editor.innerHTML);
  const pageLayout=readPageLayout();
  if (!title) {
    saveStatus("Title required",true);
    el.title.focus();
    return false;
  }

  saveStatus("Saving…");
  const id=state.activeDocument.id;
  state.saving=invoke("update_document",{id,title,content,pageLayout}).then(async updated=>{
    const latestPageLayout=readPageLayout();
    state.activeDocument={...state.activeDocument,...updated,title,content,pageLayout:latestPageLayout};
    if (el.title.value.trim()===title && cleanHtml(el.editor.innerHTML)===content &&
        JSON.stringify(latestPageLayout)===JSON.stringify(pageLayout)) {
      state.dirty=false;
      state.saveFailed=false;
      saveStatus("Saved");
    } else {
      state.dirty=true;
      saveStatus("Unsaved changes");
      state.saveTimer=setTimeout(()=>saveDocument(),300);
    }
    await loadDocuments(false);
  }).catch(error=>{
    state.dirty=true;
    state.saveFailed=true;
    saveStatus("Save failed",true);
    toast("Could not save document: "+error);
  }).finally(()=>{state.saving=null;});

  await state.saving;
  return !state.dirty;
}

async function ensureCurrentDocumentSaved() {
  if (!state.activeDocument) return true;
  if (state.dirty || state.saving) return saveDocument();
  return true;
}

async function closeWriter() {
  if (!(await ensureCurrentDocumentSaved())) {
    toast("Your changes are still unsaved. Resolve the save error before leaving this document.");
    return;
  }
  if(el.findDialog.open)el.findDialog.close();
  state.activeDocument=null;
  showWorkspace("overview");
}
function actionButton(action,label,icon,extra="") {
  const button=document.createElement("button");
  button.type="button"; button.className="row-action "+extra;
  button.setAttribute("aria-label",label); button.title=label; button.innerHTML=icon;
  button.addEventListener("click",()=>{});
  return button;
}
function renderDocuments() {
  if (!el.list) return;
  const query=el.search.value.trim().toLocaleLowerCase();
  const rows=state.documents.filter(item=>item.title.toLocaleLowerCase().includes(query));
  el.count.textContent=String(state.documents.length); el.sideCount.textContent=String(state.documents.length);
  el.list.replaceChildren();
  if (!rows.length) {
    const empty=document.createElement("div"); empty.className="empty-state";
    const icon=document.createElement("div"); icon.className="empty-icon"; icon.innerHTML=docIcon;
    const heading=document.createElement("h3"); heading.textContent=query?"No matching documents":"Your workspace is ready";
    const message=document.createElement("p"); message.textContent=query?"Try another search term.":"Create your first Orb Write document or import an existing .orbdoc file.";
    empty.append(icon,heading,message);
    if (!query) {
      const create=document.createElement("button"); create.type="button"; create.className="button button-primary";
      create.textContent="Create your first document"; create.addEventListener("click",createDocument); empty.append(create);
    }
    el.list.append(empty); return;
  }
  for(const item of rows) {
    const row=document.createElement("article"); row.className="document-row";
    const open=document.createElement("button"); open.type="button"; open.className="document-main"; open.addEventListener("click",()=>openWriter(item.id));
    const icon=document.createElement("span"); icon.className="file-icon"; icon.innerHTML=docIcon;
    const copy=document.createElement("span"); copy.className="file-copy";
    const title=document.createElement("strong"); title.textContent=item.title;
    const meta=document.createElement("span"); meta.textContent="Edited "+formatDate(item.modifiedAt)+" · "+item.characters+" characters";
    copy.append(title,meta); open.append(icon,copy);
    const kind=document.createElement("span"); kind.className="file-kind"; kind.textContent="ORB WRITE";
    const actions=document.createElement("div"); actions.className="row-actions";
    const rename=actionButton("rename","Rename document",'<svg viewBox="0 0 24 24" aria-hidden="true"><path d="m14 5 5 5M4 20l4.5-1 10.8-10.8a2.1 2.1 0 0 0-3-3L5.5 16 4 20Z"/></svg>');
    const remove=actionButton("delete","Delete document",'<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4.5 7h15M9 7V4.5h6V7m-8.5 0 1 13h9l1-13M10 10.5v6M14 10.5v6"/></svg>',"delete");
    rename.addEventListener("click",()=>showRename(item)); remove.addEventListener("click",()=>showDelete(item));
    actions.append(rename,remove); row.append(open,kind,actions); el.list.append(row);
  }
}
async function loadDocuments(loading=false) {
  if(loading) el.list.innerHTML='<div class="loading-state"><span class="spinner"></span> Loading your workspace…</div>';
  try { state.documents=await invoke("list_documents"); renderDocuments(); }
  catch(error) {
    el.list.replaceChildren(); const empty=document.createElement("div"); empty.className="empty-state";
    const heading=document.createElement("h3"); heading.textContent="Workspace could not be loaded";
    const detail=document.createElement("p"); detail.textContent=String(error); empty.append(heading,detail); el.list.append(empty);
    toast("Could not load the local workspace.");
  }
}
async function createDocument() {
  if (!(await ensureCurrentDocumentSaved())) {
    toast("Your current document could not be saved. No new document was opened.");
    return;
  }
  try {
    const created=await invoke("create_document");
    await loadDocuments(false);
    await openWriter(created.id);
  } catch(error) { toast("Could not create document: "+error); }
}
async function importDocument() {
  if (!(await ensureCurrentDocumentSaved())) {
    toast("Your current document could not be saved. Import was cancelled.");
    return;
  }
  try {
    const imported=await invoke("import_document");
    if(!imported)return;
    await loadDocuments(false);
    await openWriter(imported.id);
  } catch(error) { toast("Import failed: "+error); }
}
function showRename(item) {
  state.renameTarget=item; el.renameInput.value=item.title; el.renameDialog.showModal(); el.renameInput.focus(); el.renameInput.select();
}
async function saveRename(event) {
  event.preventDefault(); if(!state.renameTarget)return;
  const title=el.renameInput.value.trim(); if(!title){el.renameInput.focus();return;}
  try {
    await invoke("rename_document",{id:state.renameTarget.id,title});
    el.renameDialog.close(); state.renameTarget=null; await loadDocuments(false); toast("Document renamed.");
  } catch(error) { toast("Rename failed: "+error); }
}
function showDelete(item) {
  state.deleteTarget=item; el.deleteMessage.textContent='"'+item.title+'" will be permanently removed from your OrbOffice workspace.';
  el.deleteDialog.showModal();
}
async function confirmDelete() {
  if(!state.deleteTarget)return;
  const id=state.deleteTarget.id;
  try {
    await invoke("delete_document",{id}); el.deleteDialog.close(); state.deleteTarget=null;
    if(state.activeDocument?.id===id) {state.activeDocument=null;el.writer.hidden=true;el.workspace.hidden=false;}
    await loadDocuments(false); toast("Document deleted from this device.");
  } catch(error) { toast("Delete failed: "+error); }
}

document.querySelector("#new-document-button").addEventListener("click",createDocument);
document.querySelector("#top-new-button").addEventListener("click",createDocument);
document.querySelector("#import-document-button").addEventListener("click",importDocument);
document.querySelector("#refresh-button").addEventListener("click",()=>loadDocuments(true));
document.querySelector("#rename-form").addEventListener("submit",saveRename);
document.querySelector("#delete-confirm-button").addEventListener("click",confirmDelete);
el.search.addEventListener("input",renderDocuments);
el.editor.addEventListener("input",()=>{
  markDirty();
  state.findQuery="";
  state.findMatches=[];
  state.findIndex=-1;
  state.findTruncated=false;
  if(el.findDialog.open)el.findStatus.textContent="Document changed. Search again.";
});
el.title.addEventListener("input",markDirty);
el.saveButton.addEventListener("click",saveDocument);
document.querySelector("#writer-export-button").addEventListener("click",()=>{
  el.exportDialog.showModal();
});
document.querySelectorAll("[data-export-format]").forEach(button=>button.addEventListener("click",async()=>{
  const format=button.dataset.exportFormat;
  el.exportDialog.close();
  if(!(await ensureCurrentDocumentSaved())){
    toast("Your document could not be saved. Export was cancelled.");
    return;
  }
  try{
    const result=await invoke("export_document",{
      id:state.activeDocument.id,
      format,
      content:cleanHtml(el.editor.innerHTML),
      plainText:el.editor.innerText||"",
      markdown:htmlToMarkdown(el.editor)
    });
    if(result)toast("Exported to "+result);
  }catch(error){
    toast("Export failed: "+error);
  }
}));
document.querySelector("#writer-print-button").addEventListener("click",()=>{
  if(el.findDialog.open)el.findDialog.close();
  window.print();
});
document.querySelector("#writer-back-button").addEventListener("click",closeWriter);
const writerToolbar=document.querySelector(".writer-toolbar");
writerToolbar.querySelectorAll("button").forEach(button=>{
  // Keep the editor selection active while clicking formatting controls.
  button.addEventListener("mousedown",event=>event.preventDefault());
});
el.fontFamily.addEventListener("change",()=>{
  const family=FONT_FAMILIES.get(el.fontFamily.value.replace(/["']/gu,"").toLowerCase().replace(/\s+/gu," ").trim());
  if(family)applySelectedInlineStyle("fontFamily",family);
  el.fontFamily.value="";
});
el.fontSize.addEventListener("change",()=>{
  const size=el.fontSize.value;
  if(FONT_SIZES.has(size))applySelectedInlineStyle("fontSize",size);
  el.fontSize.value="";
});
el.fontColor.addEventListener("change",()=>applySelectedInlineStyle("color",el.fontColor.value));
[el.pageSize,el.pageOrientation,el.pageMargin].forEach(control=>control.addEventListener("change",updatePageLayout));
el.lineSpacing.addEventListener("change",()=>{
  const value=el.lineSpacing.value;
  if(["1","1.15","1.5","2"].includes(value))applyCurrentBlockStyle("lineHeight",value);
  el.lineSpacing.value="";
});
writerToolbar.querySelectorAll("[data-command]").forEach(button=>button.addEventListener("click",()=>{
  el.editor.focus();
  document.execCommand(button.dataset.command,false,button.dataset.value||null);
  markDirty();
  updateToolbarState();
}));
writerToolbar.querySelector('[data-action="link"]').addEventListener("click",()=>{
  const entered=window.prompt("Enter a web address (https://) or email link (mailto:):");
  if(entered===null)return;
  const value=entered.trim();
  const href=/^[a-z][a-z0-9+.-]*:/iu.test(value)?value:"https://"+value;
  let parsed;
  try { parsed=new URL(href); } catch { toast("That link is not valid."); return; }
  if(!["http:","https:","mailto:"].includes(parsed.protocol)){
    toast("Only web and email links are supported.");
    return;
  }
  el.editor.focus();
  document.execCommand("createLink",false,parsed.href);
  markDirty();
  updateToolbarState();
});

writerToolbar.querySelector('[data-action="table"]').addEventListener("click",()=>{
  const rowInput=window.prompt("Number of rows (1–20):","3");
  if(rowInput===null)return;
  const columnInput=window.prompt("Number of columns (1–10):","3");
  if(columnInput===null)return;
  const rows=Number(rowInput), columns=Number(columnInput);
  if(!Number.isInteger(rows)||rows<1||rows>20||!Number.isInteger(columns)||columns<1||columns>10){
    toast("Choose 1–20 rows and 1–10 columns.");
    return;
  }

  const header=window.confirm("Use the first row as a header?");
  const makeRow=cellTag=>{
    const cells=Array.from({length:columns},()=>"<"+cellTag+"><br></"+cellTag+">").join("");
    return "<tr>"+cells+"</tr>";
  };
  const headMarkup=header?"<thead>"+makeRow("th")+"</thead>":"";
  const bodyRows=Array.from({length:rows-(header?1:0)},()=>makeRow("td")).join("");
  const tableMarkup="<table>"+headMarkup+"<tbody>"+bodyRows+"</tbody></table><p><br></p>";
  el.editor.focus();
  document.execCommand("insertHTML",false,tableMarkup);
  markDirty();
});
writerToolbar.querySelector('[data-action="page-break"]').addEventListener("click",()=>{
  el.editor.focus();
  document.execCommand("insertHTML",false,'<hr data-orb-page-break="true"><p><br></p>');
  markDirty();
});
writerToolbar.querySelector('[data-action="header-footer"]').addEventListener("click",()=>{
  el.headerFooterDialog.showModal();
  el.pageHeader.focus();
  el.pageHeader.select();
});
document.querySelector("#header-footer-form").addEventListener("submit",event=>{
  event.preventDefault();
  const layout=readPageLayout();
  applyPageLayout(layout);
  if(state.activeDocument){
    state.activeDocument.pageLayout=layout;
    markDirty();
  }
  el.headerFooterDialog.close();
});
el.headerFooterDialog.addEventListener("close",()=>{
  const layout=state.activeDocument?.pageLayout||DEFAULT_PAGE_LAYOUT;
  el.pageHeader.value=layout.header||"";
  el.pageFooter.value=layout.footer||"";
  el.printHeader.textContent=el.pageHeader.value;
  el.printFooter.textContent=el.pageFooter.value;
  el.printHeader.hidden=!el.pageHeader.value;
  el.printFooter.hidden=!el.pageFooter.value;
});

function nearestTextBlock(node){
  let element=node?.parentElement;
  while(element&&element!==el.editor){
    if(["P","DIV","H1","H2","H3","LI","BLOCKQUOTE","TD","TH"].includes(element.tagName))return element;
    element=element.parentElement;
  }
  return el.editor;
}

function collectFindMatches(query){
  state.findTruncated=false;
  if(!query)return [];
  const walker=document.createTreeWalker(el.editor,NodeFilter.SHOW_TEXT);
  const segments=[];
  let text="";
  let previousBlock=null;
  let node;
  while((node=walker.nextNode())){
    const value=node.nodeValue||"";
    if(!value)continue;
    const block=nearestTextBlock(node);
    if(previousBlock&&block!==previousBlock)text+="\n";
    const start=text.length;
    text+=value;
    segments.push({node,start,end:text.length});
    previousBlock=block;
  }

  const matches=[];
  const maxMatches=10000;
  let startSegmentIndex=0;
  let endSegmentIndex=0;
  let cursor=0;
  let position;
  while((position=text.indexOf(query,cursor))!==-1){
    if(matches.length>=maxMatches){
      state.findTruncated=true;
      break;
    }
    const end=position+query.length;
    while(startSegmentIndex<segments.length&&position>=segments[startSegmentIndex].end){
      startSegmentIndex++;
    }
    while(endSegmentIndex<segments.length&&end>segments[endSegmentIndex].end){
      endSegmentIndex++;
    }
    const startSegment=segments[startSegmentIndex];
    const endSegment=segments[endSegmentIndex];
    if(startSegment&&endSegment&&position>=startSegment.start&&end> endSegment.start&&end<=endSegment.end){
      matches.push({
        startNode:startSegment.node,
        startOffset:position-startSegment.start,
        endNode:endSegment.node,
        endOffset:end-endSegment.start
      });
    }
    cursor=position+Math.max(1,query.length);
  }
  return matches;
}

function rangeForMatch(match){
  const range=document.createRange();
  range.setStart(match.startNode,match.startOffset);
  range.setEnd(match.endNode,match.endOffset);
  return range;
}

function selectFindMatch(match){
  const range=rangeForMatch(match);
  const selection=window.getSelection();
  selection.removeAllRanges();
  selection.addRange(range);
  el.editor.focus();
  const element=match.startNode.parentElement;
  element?.scrollIntoView({block:"nearest",behavior:"auto"});
}

function openFindDialog(replace=false){
  if(!state.activeDocument)return;
  if(!el.findDialog.open)el.findDialog.show();
  if(replace){
    el.replaceInput.focus();
    el.replaceInput.select();
  }else{
    el.findInput.focus();
    el.findInput.select();
  }
}

function findNextMatch(){
  const query=el.findInput.value;
  if(!query){
    state.findMatches=[];
    state.findIndex=-1;
    state.findQuery="";
    el.findStatus.textContent="Enter text to search.";
    return;
  }
  if(query!==state.findQuery){
    state.findQuery=query;
    state.findMatches=collectFindMatches(query);
    state.findIndex=-1;
  }
  if(!state.findMatches.length){
    el.findStatus.textContent="No matches found.";
    return;
  }
  state.findIndex=(state.findIndex+1)%state.findMatches.length;
  selectFindMatch(state.findMatches[state.findIndex]);
  el.findStatus.textContent=state.findTruncated
    ?"Match "+(state.findIndex+1)+" of 10,000+. Refine the search for full coverage."
    :"Match "+(state.findIndex+1)+" of "+state.findMatches.length+".";
}

function replaceCurrentMatch(){
  const query=el.findInput.value;
  if(!query){
    el.findStatus.textContent="Enter text to search.";
    return;
  }
  if(query!==state.findQuery||state.findIndex<0||!state.findMatches[state.findIndex]){
    findNextMatch();
    if(!state.findMatches.length||state.findIndex<0||!state.findMatches[state.findIndex])return;
  }
  const match=state.findMatches[state.findIndex];
  const range=rangeForMatch(match);
  range.deleteContents();
  range.insertNode(document.createTextNode(el.replaceInput.value));
  markDirty();
  state.findQuery="";
  state.findMatches=[];
  state.findIndex=-1;
  state.findTruncated=false;
  el.findStatus.textContent="Replaced one occurrence. Select Find next to continue.";
}

function replaceAllMatches(){
  const query=el.findInput.value;
  if(!query){
    el.findStatus.textContent="Enter text to search.";
    return;
  }
  const matches=collectFindMatches(query);
  if(state.findTruncated){
    el.findStatus.textContent="More than 10,000 matches. Narrow the search before using Replace all.";
    return;
  }
  for(let index=matches.length-1;index>=0;index--){
    const range=rangeForMatch(matches[index]);
    range.deleteContents();
    range.insertNode(document.createTextNode(el.replaceInput.value));
  }
  if(matches.length)markDirty();
  state.findQuery="";
  state.findMatches=[];
  state.findIndex=-1;
  state.findTruncated=false;
  el.findStatus.textContent="Replaced "+matches.length+" occurrence"+(matches.length===1?"":"s")+".";
}

function markdownEscapeText(value){
  return String(value||"").replace(/([\\*_{}\[\]<>#+.!|])/gu,"\\$1");
}

function markdownInline(node){
  if(node.nodeType===Node.TEXT_NODE)return markdownEscapeText(node.nodeValue||"");
  if(node.nodeType!==Node.ELEMENT_NODE)return "";
  const children=Array.from(node.childNodes).map(markdownInline).join("");
  switch(node.tagName){
    case "STRONG":
    case "B": return "**"+children+"**";
    case "EM":
    case "I": return "*"+children+"*";
    case "U": return "<u>"+children+"</u>";
    case "BR": return "  \n";
    case "A":{
      const href=node.getAttribute("href")||"";
      if(!/^(https?:|mailto:)/iu.test(href))return children;
      return "["+children+"]("+href.replace(/([)\\])/gu,"\\$1")+")";
    }
    case "HR":
      return node.getAttribute("data-orb-page-break")==="true"
        ?"\n\n<div style=\"page-break-before: always;\"></div>\n\n"
        :"\n\n---\n\n";
    default: return children;
  }
}

function markdownBlocks(node,depth=0){
  if(node.nodeType===Node.TEXT_NODE)return markdownEscapeText(node.nodeValue||"");
  if(node.nodeType!==Node.ELEMENT_NODE)return "";
  const tag=node.tagName;
  if(["STRONG","B","EM","I","U","A","SPAN","BR"].includes(tag))return markdownInline(node);
  if(tag==="UL"||tag==="OL"){
    const items=Array.from(node.children).filter(child=>child.tagName==="LI");
    return items.map((item,index)=>{
      const prefix="  ".repeat(depth)+(tag==="OL"?(index+1)+". ":"- ");
      const parts=[],nested=[];
      Array.from(item.childNodes).forEach(child=>{
        if(child.nodeType===Node.ELEMENT_NODE&&(child.tagName==="UL"||child.tagName==="OL")){
          const nestedText=markdownBlocks(child,depth+1);
          if(nestedText)nested.push(nestedText);
        }else{
          const inline=child.nodeType===Node.ELEMENT_NODE&&["P","DIV"].includes(child.tagName)
            ?Array.from(child.childNodes).map(markdownInline).join("")
            :markdownInline(child);
          if(inline.trim())parts.push(inline);
        }
      });
      return prefix+parts.join(" ")+(nested.length?"\n"+nested.join("\n"):"");
    }).join("\n")+"\n\n";
  }
  if(tag==="TABLE"){
    const rows=Array.from(node.querySelectorAll("tr"));
    if(!rows.length)return "";
    const cellsFor=row=>Array.from(row.children).filter(cell=>["TH","TD"].includes(cell.tagName))
      .map(cell=>Array.from(cell.childNodes).map(markdownInline).join("").replace(/\s*\n\s*/gu," ").trim());
    const firstCells=cellsFor(rows[0]);
    if(!firstCells.length)return "";
    const hasHeader=Array.from(rows[0].children).some(cell=>cell.tagName==="TH");
    const headers=hasHeader?firstCells:firstCells.map((_,index)=>"Column "+(index+1));
    const output=["| "+headers.join(" | ")+" |","| "+headers.map(()=>"---").join(" | ")+" |"];
    rows.slice(hasHeader?1:0).forEach(row=>{
      const cells=cellsFor(row);
      if(cells.length)output.push("| "+headers.map((_,index)=>cells[index]||"").join(" | ")+" |");
    });
    return output.join("\n")+"\n\n";
  }
  if(tag==="HR")return node.getAttribute("data-orb-page-break")==="true"
    ?"\n\n<div style=\"page-break-before: always;\"></div>\n\n"
    :"\n\n---\n\n";
  if(tag==="H1"||tag==="H2"||tag==="H3"){
    const level=Number(tag.slice(1));
    return "#".repeat(level)+" "+Array.from(node.childNodes).map(markdownInline).join("").trim()+"\n\n";
  }
  if(tag==="BLOCKQUOTE"){
    const inner=Array.from(node.childNodes).map(child=>markdownBlocks(child,depth)).join("").trim();
    return inner.split("\n").map(line=>line?"> "+line:">").join("\n")+"\n\n";
  }
  if(tag==="P"||tag==="DIV"){
    const inner=Array.from(node.childNodes).map(child=>markdownBlocks(child,depth)).join("").trim();
    return inner?inner+"\n\n":"";
  }
  return Array.from(node.childNodes).map(child=>markdownBlocks(child,depth)).join("");
}

function htmlToMarkdown(root){
  const blocks=Array.from(root.childNodes).map(node=>markdownBlocks(node)).join("");
  return blocks.replace(/\n{3,}/gu,"\n\n").trim()+"\n";
}

function openDocumentOutline(){
  if(!state.activeDocument)return;
  el.outlineList.replaceChildren();
  const headings=Array.from(el.editor.querySelectorAll("h1,h2,h3"))
    .filter(heading=>(heading.textContent||"").trim());
  if(!headings.length){
    const empty=document.createElement("p");
    empty.className="outline-empty";
    empty.textContent="No headings yet. Apply H1, H2, or H3 to create an outline.";
    el.outlineList.append(empty);
  }else{
    headings.forEach((heading,index)=>{
      const button=document.createElement("button");
      button.type="button";
      button.className="outline-item outline-"+heading.tagName.toLowerCase();
      button.textContent=(heading.textContent||"").trim();
      button.title="Go to heading "+(index+1);
      button.addEventListener("click",()=>{
        el.outlineDialog.close();
        heading.scrollIntoView({block:"center",behavior:"auto"});
        const range=document.createRange();
        range.selectNodeContents(heading);
        const selection=window.getSelection();
        selection.removeAllRanges();
        selection.addRange(range);
        el.editor.focus();
        state.savedRange=range.cloneRange();
        updateToolbarState();
      });
      el.outlineList.append(button);
    });
  }
  el.outlineDialog.showModal();
}

writerToolbar.querySelector('[data-action="outline"]').addEventListener("click",openDocumentOutline);
writerToolbar.querySelector('[data-action="find"]').addEventListener("click",()=>openFindDialog(false));
el.findInput.addEventListener("input",()=>{
  state.findQuery="";
  state.findMatches=[];
  state.findIndex=-1;
  state.findTruncated=false;
  el.findStatus.textContent=el.findInput.value?"Ready to search.":"Enter text to search.";
});
document.querySelector("#find-next-button").addEventListener("click",findNextMatch);
document.querySelector("#replace-one-button").addEventListener("click",replaceCurrentMatch);
document.querySelector("#replace-all-button").addEventListener("click",replaceAllMatches);
el.findDialog.addEventListener("close",()=>{state.findQuery="";state.findMatches=[];state.findIndex=-1;});


function updateToolbarState(){
  writerToolbar.querySelectorAll('[data-toggle="true"]').forEach(button=>{
    let active=false;
    try { active=document.queryCommandState(button.dataset.command); } catch {}
    button.setAttribute("aria-pressed",String(Boolean(active)));
  });
}
document.addEventListener("selectionchange",()=>{
  if(document.activeElement===el.editor || el.editor.contains(window.getSelection()?.anchorNode)){
    rememberEditorSelection();
    updateToolbarState();
  }
});
document.querySelectorAll("[data-close]").forEach(button=>button.addEventListener("click",()=>document.getElementById(button.dataset.close)?.close()));
document.querySelectorAll("[data-view]").forEach(button=>button.addEventListener("click",async()=>{
  const view=button.dataset.view;
  if (!(await ensureCurrentDocumentSaved())) {
    toast("Your current document could not be saved. Navigation was cancelled.");
    return;
  }
  if(view==="write"){await createDocument();return;}
  state.activeDocument=null;
  showWorkspace(view);
  if(view==="documents")el.search.focus();
}));
document.addEventListener("keydown",event=>{
  if(!state.activeDocument)return;
  const modifier=event.ctrlKey||event.metaKey;
  if(!modifier)return;
  const key=event.key.toLowerCase();
  if(key==="s"){event.preventDefault();saveDocument();return;}
  if(key==="p"){event.preventDefault();if(el.findDialog.open)el.findDialog.close();window.print();return;}
  if(key==="o"&&event.shiftKey){event.preventDefault();openDocumentOutline();return;}
  if(key==="f"){event.preventDefault();openFindDialog(false);return;}
  if(key==="h"){event.preventDefault();openFindDialog(true);return;}
  if(!el.editor.contains(document.activeElement))return;
  const shortcuts={b:"bold",i:"italic",u:"underline",l:"justifyLeft",e:"justifyCenter",r:"justifyRight",j:"justifyFull"};
  if(key==="k"){
    event.preventDefault();
    writerToolbar.querySelector('[data-action="link"]').click();
    return;
  }
  if(shortcuts[key]){
    event.preventDefault();
    document.execCommand(shortcuts[key],false,null);
    markDirty();
    updateToolbarState();
  }
});
el.renameDialog.addEventListener("close",()=>{state.renameTarget=null;});
el.deleteDialog.addEventListener("close",()=>{state.deleteTarget=null;});
window.addEventListener("beforeunload",event=>{
  if (state.dirty || state.saving) {
    event.preventDefault();
    event.returnValue="";
  }
});

loadDocuments(true);
