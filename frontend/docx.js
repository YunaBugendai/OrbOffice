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

function stylesXml() {
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:styles xmlns:w="' + W_NS + '">' +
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
    stylesXml: stylesXml(),
    numberingXml: numberingXml(),
    headerXml: headerFooterXml("hdr", pageLayout.header || ""),
    footerXml: headerFooterXml("ftr", pageLayout.footer || "")
  };
}
