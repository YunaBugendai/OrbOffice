const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

function xmlEscape(value) {
  return String(value || "")
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/gu, "")
    .replace(/&/gu, "&amp;")
    .replace(/</gu, "&lt;")
    .replace(/>/gu, "&gt;")
    .replace(/"/gu, "&quot;")
    .replace(/'/gu, "&apos;");
}

function paragraphStyle(node) {
  if (node.tagName === "H1") return "Heading1";
  if (node.tagName === "H2") return "Heading2";
  if (node.tagName === "H3") return "Heading3";
  if (node.tagName === "BLOCKQUOTE") return "Quote";
  return "";
}

function runProperties(state) {
  const properties = [];
  if (state.bold) properties.push("<w:b/>");
  if (state.italic) properties.push("<w:i/>");
  if (state.underline) properties.push('<w:u w:val="single"/>');
  if (state.color && /^[0-9a-f]{6}$/iu.test(state.color)) {
    properties.push('<w:color w:val="' + state.color.toUpperCase() + '"/>');
  }
  if (state.size && /^\d{1,2}(?:\.\d)?pt$/iu.test(state.size)) {
    const halfPoints = Math.round(Number.parseFloat(state.size) * 2);
    if (halfPoints >= 16 && halfPoints <= 144) properties.push('<w:sz w:val="' + halfPoints + '"/>');
  }
  if (state.font) {
    const font = xmlEscape(state.font.slice(0, 80));
    properties.push('<w:rFonts w:ascii="' + font + '" w:hAnsi="' + font + '"/>');
  }
  return properties.length ? "<w:rPr>" + properties.join("") + "</w:rPr>" : "";
}

function inlineRuns(node, state, links) {
  if (node.nodeType === 3) {
    const value = node.nodeValue || "";
    if (!value) return "";
    return "<w:r>" + runProperties(state) + '<w:t xml:space="preserve">' +
      xmlEscape(value) + "</w:t></w:r>";
  }
  if (node.nodeType !== 1) return "";

  const tag = node.tagName;
  if (tag === "BR") return "<w:r>" + runProperties(state) + "<w:br/></w:r>";
  if (tag === "A") {
    const href = node.getAttribute("href") || "";
    const safe = /^(https?:|mailto:)/iu.test(href);
    if (!safe) return Array.from(node.childNodes || []).map(child => inlineRuns(child, state, links)).join("");
    let relationshipId = links.get(href);
    if (!relationshipId) {
      relationshipId = "rId" + (5 + links.size);
      links.set(href, relationshipId);
    }
    const inner = Array.from(node.childNodes || []).map(child => inlineRuns(child, state, links)).join("");
    return '<w:hyperlink r:id="' + relationshipId + '" w:history="1">' + inner + "</w:hyperlink>";
  }

  const next = { ...state };
  if (tag === "STRONG" || tag === "B") next.bold = true;
  if (tag === "EM" || tag === "I") next.italic = true;
  if (tag === "U") next.underline = true;
  if (tag === "SPAN") {
    const style = node.style || {};
    const family = (style.fontFamily || "").replace(/["']/gu, "").split(",")[0].trim();
    if (["Arial", "Georgia", "Times New Roman", "Verdana", "Courier New", "Trebuchet MS"].includes(family)) {
      next.font = family;
    }
    const size = (style.fontSize || "").toLowerCase();
    if (/^(?:8|9|10|11|12|14|16|18|20|24|28|32|36|48|72)pt$/u.test(size)) next.size = size;
    const rawColor = style.color || "";
    const hexColor = rawColor.match(/^#?([0-9a-f]{6})$/iu);
    const rgbColor = rawColor.match(/^rgb\(\s*(\d{1,3})\s*,\s*(\d{1,3})\s*,\s*(\d{1,3})\s*\)$/iu);
    if (hexColor) {
      next.color = hexColor[1];
    } else if (rgbColor) {
      const channels = rgbColor.slice(1).map(Number);
      if (channels.every(value => value >= 0 && value <= 255)) {
        next.color = channels.map(value => value.toString(16).padStart(2, "0")).join("");
      }
    }
  }
  return Array.from(node.childNodes || []).map(child => inlineRuns(child, next, links)).join("");
}

function paragraphProperties(node, extra = "") {
  const properties = [];
  const style = paragraphStyle(node);
  if (style) properties.push('<w:pStyle w:val="' + style + '"/>');
  const align = (node.style?.textAlign || "").toLowerCase();
  if (["left", "center", "right", "justify"].includes(align)) {
    const value = align === "justify" ? "both" : align;
    properties.push('<w:jc w:val="' + value + '"/>');
  }
  const lineHeight = (node.style?.lineHeight || "").trim();
  const lineValues = { "1": 240, "1.15": 276, "1.5": 360, "2": 480 };
  if (lineValues[lineHeight]) properties.push('<w:spacing w:line="' + lineValues[lineHeight] + '" w:lineRule="auto"/>');
  if (node.tagName === "BLOCKQUOTE") properties.push('<w:ind w:left="720"/>');
  if (extra) properties.push(extra);
  return properties.length ? "<w:pPr>" + properties.join("") + "</w:pPr>" : "";
}

function paragraph(node, links, options = {}) {
  const properties = paragraphProperties(node, options.properties || "");
  const runs = Array.from(node.childNodes || []).map(child => inlineRuns(child, options.state || {}, links)).join("");
  return "<w:p>" + properties + (runs || "<w:r><w:t></w:t></w:r>") + "</w:p>";
}

function listParagraph(item, links, numId, depth) {
  const level = Math.max(0, Math.min(8, depth));
  const pPr = '<w:numPr><w:ilvl w:val="' + level + '"/><w:numId w:val="' + numId + '"/></w:numPr>';
  const children = [];
  const nested = [];
  Array.from(item.childNodes || []).forEach(child => {
    if (child.nodeType === 1 && (child.tagName === "UL" || child.tagName === "OL")) {
      nested.push(blocks(child, links, depth + 1));
    } else if (child.nodeType === 1 && (child.tagName === "P" || child.tagName === "DIV")) {
      children.push(Array.from(child.childNodes || []).map(part => inlineRuns(part, {}, links)).join(""));
    } else {
      children.push(inlineRuns(child, {}, links));
    }
  });
  const result = "<w:p><w:pPr>" + pPr + "</w:pPr>" +
    (children.join("") || "<w:r><w:t></w:t></w:r>") + "</w:p>";
  return result + nested.join("");
}

function tableBlock(node, links) {
  const rows = Array.from(node.querySelectorAll?.("tr") || []);
  if (!rows.length) return "";
  const columnCount = Math.max(1, ...rows.map(row => Array.from(row.children || []).filter(cell => ["TD", "TH"].includes(cell.tagName)).length));
  const columnWidth = Math.floor(9000 / columnCount);
  const grid = Array.from({ length: columnCount }, () => '<w:gridCol w:w="' + columnWidth + '"/>').join("");
  const output = ['<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>' +
    '<w:top w:val="single" w:sz="4" w:color="B7B7C5"/>' +
    '<w:left w:val="single" w:sz="4" w:color="B7B7C5"/>' +
    '<w:bottom w:val="single" w:sz="4" w:color="B7B7C5"/>' +
    '<w:right w:val="single" w:sz="4" w:color="B7B7C5"/>' +
    '<w:insideH w:val="single" w:sz="4" w:color="B7B7C5"/>' +
    '<w:insideV w:val="single" w:sz="4" w:color="B7B7C5"/>' +
    '</w:tblBorders></w:tblPr><w:tblGrid>' + grid + '</w:tblGrid>'];
  rows.forEach(row => {
    output.push("<w:tr>");
    Array.from(row.children || []).filter(cell => ["TD", "TH"].includes(cell.tagName)).forEach(cell => {
      const isHeader = cell.tagName === "TH";
      const shading = isHeader ? '<w:shd w:fill="EAEAF0"/>' : "";
      const state = isHeader ? { bold: true } : {};
      const content = Array.from(cell.childNodes || []).map(child => inlineRuns(child, state, links)).join("");
      output.push("<w:tc><w:tcPr>" + shading + "</w:tcPr><w:p>" +
        (content || "<w:r><w:t></w:t></w:r>") + "</w:p></w:tc>");
    });
    output.push("</w:tr>");
  });
  output.push("</w:tbl>");
  return output.join("");
}

function blocks(node, links, depth = 0) {
  if (node.nodeType === 3) {
    const value = node.nodeValue || "";
    if (!value.trim()) return "";
    return "<w:p><w:r><w:t xml:space=\"preserve\">" + xmlEscape(value) + "</w:t></w:r></w:p>";
  }
  if (node.nodeType !== 1) return "";
  const tag = node.tagName;
  if (tag === "UL" || tag === "OL") {
    const numId = tag === "UL" ? 1 : 2;
    return Array.from(node.children || [])
      .filter(child => child.tagName === "LI")
      .map(item => listParagraph(item, links, numId, depth))
      .join("");
  }
  if (tag === "TABLE") return tableBlock(node, links);
  if (tag === "HR") {
    if (node.getAttribute("data-orb-page-break") === "true") {
      return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
    }
    return '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="B7B7C5"/></w:pBdr></w:pPr><w:r><w:t></w:t></w:r></w:p>';
  }
  if (tag === "P" || tag === "DIV" || tag === "H1" || tag === "H2" || tag === "H3" || tag === "BLOCKQUOTE") {
    return paragraph(node, links);
  }
  return Array.from(node.childNodes || []).map(child => blocks(child, links, depth)).join("");
}

function headerFooterXml(rootTag, text) {
  const safeText = xmlEscape(text || "");
  const paragraph = safeText
    ? '<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:sz w:val="18"/><w:color w:val="666666"/></w:rPr><w:t xml:space="preserve">' + safeText + "</w:t></w:r></w:p>"
    : "<w:p/>";
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:' + rootTag + ' xmlns:w="' + W_NS + '">' + paragraph + "</w:" + rootTag + ">";
}

function numberingXml() {
  const levels = Array.from({ length: 9 }, (_, level) =>
    '<w:lvl w:ilvl="' + level + '"><w:start w:val="1"/><w:numFmt w:val="bullet"/>' +
    '<w:lvlText w:val="' + ["•", "◦", "▪"][level % 3] + '"/><w:lvlJc w:val="left"/>' +
    '<w:pPr><w:ind w:left="' + (720 + level * 360) + '" w:hanging="360"/></w:pPr></w:lvl>'
  ).join("");
  const decimalLevels = Array.from({ length: 9 }, (_, level) =>
    '<w:lvl w:ilvl="' + level + '"><w:start w:val="1"/><w:numFmt w:val="decimal"/>' +
    '<w:lvlText w:val="' + (level ? "%" + (level + 1) + "." : "%1.") + '"/><w:lvlJc w:val="left"/>' +
    '<w:pPr><w:ind w:left="' + (720 + level * 360) + '" w:hanging="360"/></w:pPr></w:lvl>'
  ).join("");
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:numbering xmlns:w="' + W_NS + '">' +
    '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>' + levels + "</w:abstractNum>" +
    '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="multilevel"/>' + decimalLevels + "</w:abstractNum>" +
    '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
    '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>' +
    "</w:numbering>";
}

function stylesXml(proofingLanguage = "auto") {
  const languages = new Set(["auto", "en-US", "tr-TR", "de-DE", "fr-FR", "es-ES"]);
  const language = languages.has(proofingLanguage) && proofingLanguage !== "auto"
    ? '<w:lang w:val="' + proofingLanguage + '"/>'
    : "";
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:styles xmlns:w="' + W_NS + '">' +
    '<w:docDefaults><w:rPrDefault><w:rPr>' + language + '</w:rPr></w:rPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:rPr><w:sz w:val="24"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:rPr><w:b/><w:sz w:val="36"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:rPr><w:b/><w:sz w:val="24"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Quote"><w:name w:val="Quote"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720"/></w:pPr><w:rPr><w:i/><w:color w:val="666666"/></w:rPr></w:style>' +
    "</w:styles>";
}

export function buildDocxParts(root, pageLayout = {}, title = "") {
  const links = new Map();
  const titleParagraph = title
    ? '<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr><w:r><w:t xml:space="preserve">' + xmlEscape(title) + "</w:t></w:r></w:p>"
    : "";
  const body = Array.from(root?.childNodes || []).map(node => blocks(node, links)).join("");
  const sizes = {
    A4: [11906, 16838],
    Letter: [12240, 15840]
  };
  const margins = { narrow: 680, normal: 1020, wide: 1417 };
  let [width, height] = sizes[pageLayout.pageSize] || sizes.A4;
  const orientation = pageLayout.orientation === "landscape" ? "landscape" : "portrait";
  if (orientation === "landscape") [width, height] = [height, width];
  const margin = margins[pageLayout.margin] || margins.normal;
  const hyperlinkRelationships = Array.from(links.entries()).map(([href, id]) =>
    '<Relationship Id="' + id + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="' +
    xmlEscape(href) + '" TargetMode="External"/>'
  ).join("");
  const documentRelationshipsXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>' +
    '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>' +
    '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>' +
    hyperlinkRelationships +
    "</Relationships>";
  const section =
    '<w:sectPr><w:headerReference w:type="default" r:id="rId3"/>' +
    '<w:footerReference w:type="default" r:id="rId4"/>' +
    '<w:pgSz w:w="' + width + '" w:h="' + height + '" w:orient="' + orientation + '"/>' +
    '<w:pgMar w:top="' + margin + '" w:right="' + margin + '" w:bottom="' + margin + '" w:left="' + margin + '" w:header="720" w:footer="720" w:gutter="0"/>' +
    "</w:sectPr>";
  const documentXml =
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="' + W_NS + '" xmlns:r="' + R_NS + '"><w:body>' +
    titleParagraph + body + section + "</w:body></w:document>";

  return {
    documentXml,
    documentRelationshipsXml,
    stylesXml: stylesXml(pageLayout.proofingLanguage || "auto"),
    numberingXml: numberingXml(),
    headerXml: headerFooterXml("hdr", pageLayout.header || ""),
    footerXml: headerFooterXml("ftr", pageLayout.footer || "")
  };
}


const WML = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
const SAFE_FONTS = new Set(["Arial", "Georgia", "Times New Roman", "Verdana", "Courier New", "Trebuchet MS"]);

function wordChild(node, localName) {
  return Array.from(node?.children || []).find(child =>
    child.namespaceURI === WML && child.localName === localName
  ) || null;
}

function wordChildren(node, localName) {
  return Array.from(node?.children || []).filter(child =>
    child.namespaceURI === WML && child.localName === localName
  );
}

function wordAttr(node, name) {
  return node?.getAttributeNS(WML, name) || node?.getAttribute("w:" + name) || "";
}

function htmlEscape(value) {
  return String(value || "")
    .replace(/&/gu, "&amp;")
    .replace(/</gu, "&lt;")
    .replace(/>/gu, "&gt;")
    .replace(/"/gu, "&quot;")
    .replace(/'/gu, "&#39;");
}

function parseWordXml(value, partName) {
  if (!value) return null;
  const document = new DOMParser().parseFromString(value, "application/xml");
  if (document.getElementsByTagName("parsererror").length) {
    throw new Error("The Word document contains invalid " + partName + " XML.");
  }
  return document;
}

function relationshipMap(xml) {
  const document = parseWordXml(xml, "relationship");
  const map = new Map();
  if (!document) return map;
  Array.from(document.getElementsByTagNameNS(RELS, "Relationship")).forEach(relation => {
    const id = relation.getAttribute("Id") || "";
    const target = relation.getAttribute("Target") || "";
    const mode = relation.getAttribute("TargetMode") || "";
    if (id && mode === "External" && /^(https?:|mailto:)/iu.test(target)) map.set(id, target);
  });
  return map;
}

function numberingMap(xml) {
  const document = parseWordXml(xml, "numbering");
  const formats = new Map();
  if (!document) return formats;

  const abstractFormats = new Map();
  Array.from(document.getElementsByTagNameNS(WML, "abstractNum")).forEach(abstractNum => {
    const id = wordAttr(abstractNum, "abstractNumId");
    const level = wordChild(abstractNum, "lvl");
    const numFmt = wordChild(level, "numFmt");
    abstractFormats.set(id, wordAttr(numFmt, "val") || "bullet");
  });

  Array.from(document.getElementsByTagNameNS(WML, "num")).forEach(num => {
    const id = wordAttr(num, "numId");
    const abstractNumId = wordAttr(wordChild(num, "abstractNumId"), "val");
    const format = abstractFormats.get(abstractNumId) || "bullet";
    formats.set(id, format === "bullet" ? "ul" : "ol");
  });
  return formats;
}

function convertWordRun(run, links) {
  const rPr = wordChild(run, "rPr");
  const bold = Boolean(wordChild(rPr, "b"));
  const italic = Boolean(wordChild(rPr, "i"));
  const underline = wordChild(rPr, "u") && wordAttr(wordChild(rPr, "u"), "val") !== "none";
  const style = [];
  const fonts = wordChild(rPr, "rFonts");
  const font = wordAttr(fonts, "ascii") || wordAttr(fonts, "hAnsi");
  if (SAFE_FONTS.has(font)) style.push("font-family:" + font);
  const sizeValue = Number(wordAttr(wordChild(rPr, "sz"), "val"));
  const size = sizeValue > 0 ? sizeValue / 2 : 0;
  if ([8,9,10,11,12,14,16,18,20,24,28,32,36,48,72].includes(size)) style.push("font-size:" + size + "pt");
  const color = wordAttr(wordChild(rPr, "color"));
  if (/^[0-9a-f]{6}$/iu.test(color)) style.push("color:#" + color);

  let content = "";
  Array.from(run.children || []).forEach(child => {
    if (child.namespaceURI !== WML) return;
    if (child.localName === "t" || child.localName === "delText") {
      content += htmlEscape(child.textContent || "");
    } else if (child.localName === "tab") {
      content += "&#9;";
    } else if (child.localName === "br") {
      content += wordAttr(child, "type") === "page"
        ? '<hr data-orb-page-break="true"><p><br></p>'
        : "<br>";
    } else if (child.localName === "lastRenderedPageBreak") {
      content += '<hr data-orb-page-break="true"><p><br></p>';
    }
  });

  if (style.length) content = '<span style="' + style.join(";") + '">' + content + "</span>";
  if (underline) content = "<u>" + content + "</u>";
  if (italic) content = "<em>" + content + "</em>";
  if (bold) content = "<strong>" + content + "</strong>";
  return content;
}

function convertWordInline(parent, links) {
  let html = "";
  Array.from(parent?.children || []).forEach(child => {
    if (child.namespaceURI !== WML) return;
    if (child.localName === "r") {
      html += convertWordRun(child, links);
    } else if (child.localName === "hyperlink") {
      const id = child.getAttributeNS(R_NS, "id") || child.getAttribute("r:id") || "";
      const href = links.get(id);
      const content = convertWordInline(child, links);
      html += href ? '<a href="' + htmlEscape(href) + '">' + content + "</a>" : content;
    }
  });
  return html;
}

function paragraphInfo(paragraph, links, nums) {
  const pPr = wordChild(paragraph, "pPr");
  const styleId = wordAttr(wordChild(pPr, "pStyle"), "val");
  const numPr = wordChild(pPr, "numPr");
  const numId = wordAttr(wordChild(numPr, "numId"), "val");
  const level = Number(wordAttr(wordChild(numPr, "ilvl"), "val")) || 0;
  const listType = numId ? (nums.get(numId) || "ul") : "";
  let tag = "p";
  if (/^Heading1$/iu.test(styleId)) tag = "h1";
  else if (/^Heading2$/iu.test(styleId)) tag = "h2";
  else if (/^Heading3$/iu.test(styleId)) tag = "h3";
  else if (/^Title$/iu.test(styleId)) tag = "h1";
  else if (/^Quote$/iu.test(styleId)) tag = "blockquote";

  const style = [];
  const alignment = wordAttr(wordChild(pPr, "jc"), "val");
  if (alignment === "center" || alignment === "right" || alignment === "left") style.push("text-align:" + alignment);
  else if (alignment === "both" || alignment === "distribute") style.push("text-align:justify");

  const spacing = Number(wordAttr(wordChild(pPr, "spacing"), "line"));
  if (spacing > 0) {
    const ratio = spacing / 240;
    const allowed = [1,1.15,1.5,2];
    const closest = allowed.reduce((best, candidate) =>
      Math.abs(candidate - ratio) < Math.abs(best - ratio) ? candidate : best, allowed[0]);
    if (Math.abs(closest - ratio) < 0.06) style.push("line-height:" + closest);
  }

  const content = convertWordInline(paragraph, links);
  const styleAttribute = style.length ? ' style="' + style.join(";") + '"' : "";
  return {
    html: "<" + tag + styleAttribute + ">" + content + "</" + tag + ">",
    listType,
    level
  };
}

function convertWordTable(table, links) {
  const rows = wordChildren(table, "tr");
  const htmlRows = rows.map((row, rowIndex) => {
    const cells = wordChildren(row, "tc").map(cell => {
      const paragraphs = wordChildren(cell, "p").map(paragraph => paragraphInfo(paragraph, links, new Map()).html).join("");
      const isHeader = rowIndex === 0 && Boolean(wordChild(wordChild(cell, "tcPr"), "shd"));
      const tag = isHeader ? "th" : "td";
      return "<" + tag + ">" + paragraphs + "</" + tag + ">";
    }).join("");
    return "<tr>" + cells + "</tr>";
  }).join("");
  return "<table><tbody>" + htmlRows + "</tbody></table>";
}

function readPartText(xml, rootName) {
  const document = parseWordXml(xml, rootName);
  if (!document) return "";
  return Array.from(document.getElementsByTagNameNS(WML, "t"))
    .map(node => node.textContent || "")
    .join("");
}

export function normalizeImportedPageLabel(value) {
  return String(value || "")
    .replace(/[\u0000-\u001F\u007F]/gu, " ")
    .replace(/\s+/gu, " ")
    .trim()
    .slice(0, 120);
}

function proofingLanguageFromStyles(xml) {
  const document = parseWordXml(xml, "styles");
  if (!document) return "auto";
  const defaults = document.getElementsByTagNameNS(WML, "docDefaults")[0];
  const runDefault = wordChild(defaults, "rPrDefault");
  const runProperties = wordChild(runDefault, "rPr");
  const language = wordAttr(wordChild(runProperties, "lang"), "val");
  return ["en-US", "tr-TR", "de-DE", "fr-FR", "es-ES"].includes(language) ? language : "auto";
}

function pageLayoutFromSection(section, header, footer, proofingLanguage = "auto") {
  const size = wordChild(section, "pgSz");
  const margin = wordChild(section, "pgMar");
  const width = Number(wordAttr(size, "w"));
  const height = Number(wordAttr(size, "h"));
  const orientation = wordAttr(size, "orient") === "landscape" || width > height ? "landscape" : "portrait";
  let pageSize = "A4";
  if ((Math.abs(width - 12240) < 100 && Math.abs(height - 15840) < 100) ||
      (Math.abs(width - 15840) < 100 && Math.abs(height - 12240) < 100)) {
    pageSize = "Letter";
  }
  const left = Number(wordAttr(margin, "left")) || 1020;
  const marginOptions = { narrow: 680, normal: 1020, wide: 1417 };
  const marginName = Object.entries(marginOptions).reduce((best, [name, value]) =>
    Math.abs(value - left) < Math.abs(marginOptions[best] - left) ? name : best, "normal");
  return { pageSize, orientation, margin: marginName, header, footer, proofingLanguage };
}

export function docxImportToHtml(parts) {
  const word = parseWordXml(parts.documentXml, "document");
  if (!word) throw new Error("The Word document has no main document part.");
  const body = word.getElementsByTagNameNS(WML, "body")[0];
  if (!body) throw new Error("The Word document has no document body.");

  const links = relationshipMap(parts.documentRelationshipsXml || "");
  const numbers = numberingMap(parts.numberingXml || "");
  const html = [];
  let listRoot = null;
  let listStack = [];

  const renderList = list => {
    const items = list.items.map(item =>
      "<li>" + item.html + item.children.map(renderList).join("") + "</li>"
    ).join("");
    return "<" + list.type + ">" + items + "</" + list.type + ">";
  };

  const flushList = () => {
    if (listRoot) html.push(renderList(listRoot));
    listRoot = null;
    listStack = [];
  };

  const appendListItem = info => {
    const requestedLevel = Math.max(0, Math.min(8, info.level));
    const openingEnd = info.html.indexOf(">");
    const closingStart = info.html.lastIndexOf("</");
    const item = {
      html: openingEnd >= 0 && closingStart > openingEnd
        ? info.html.slice(openingEnd + 1, closingStart)
        : info.html,
      children: []
    };

    if (!listRoot) {
      listRoot = { type: info.listType, items: [] };
      listStack = [listRoot];
    }

    if (requestedLevel === 0) {
      if (listRoot.type !== info.listType) {
        flushList();
        listRoot = { type: info.listType, items: [] };
      }
      listStack = [listRoot];
    } else {
      while (listStack.length > requestedLevel + 1) listStack.pop();
      while (listStack.length < requestedLevel + 1) {
        const parent = listStack[listStack.length - 1];
        const parentItem = parent?.items[parent.items.length - 1];
        if (!parentItem) break;
        const nested = { type: info.listType, items: [] };
        parentItem.children.push(nested);
        listStack.push(nested);
      }

      const current = listStack[listStack.length - 1];
      if (current && current.type !== info.listType) {
        const parent = listStack[listStack.length - 2];
        const parentItem = parent?.items[parent.items.length - 1];
        if (parentItem) {
          const nested = { type: info.listType, items: [] };
          parentItem.children.push(nested);
          listStack[listStack.length - 1] = nested;
        } else {
          flushList();
          listRoot = { type: info.listType, items: [] };
          listStack = [listRoot];
        }
      }
    }

    const target = listStack[listStack.length - 1] || listRoot;
    target.items.push(item);
  };

  Array.from(body.children || []).forEach(child => {
    if (child.namespaceURI !== WML) return;
    if (child.localName === "p") {
      const info = paragraphInfo(child, links, numbers);
      if (info.listType) {
        appendListItem(info);
      } else {
        flushList();
        html.push(info.html);
      }
    } else if (child.localName === "tbl") {
      flushList();
      html.push(convertWordTable(child, links));
    }
  });
  flushList();
  const section = wordChild(body, "sectPr") || word.getElementsByTagNameNS(WML, "sectPr")[0];
  const header = normalizeImportedPageLabel(readPartText(parts.headerXml || "", "header"));
  const footer = normalizeImportedPageLabel(readPartText(parts.footerXml || "", "footer"));
  const proofingLanguage = proofingLanguageFromStyles(parts.stylesXml || "");
  const pageLayout = pageLayoutFromSection(section, header, footer, proofingLanguage);
  return { html: html.join(""), pageLayout };
}
