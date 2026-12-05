import test from "node:test";
import assert from "node:assert/strict";
import { buildDocxParts, docxImportToHtml, normalizeImportedPageLabel } from "../frontend/docx.js";

const text = value => ({ nodeType: 3, nodeValue: value });
function element(tagName, children = [], attributes = {}, style = {}) {
  const node = {
    nodeType: 1,
    tagName: tagName.toUpperCase(),
    childNodes: children,
    children: children.filter(child => child.nodeType === 1),
    style,
    getAttribute(name) {
      return Object.hasOwn(attributes, name) ? attributes[name] : null;
    },
    get textContent() {
      return children.map(child => child.textContent ?? child.nodeValue ?? "").join("");
    },
    querySelectorAll(selector) {
      if (selector !== "tr") return [];
      const found = [];
      const visit = child => {
        if (child.nodeType !== 1) return;
        if (child.tagName === "TR") found.push(child);
        child.childNodes.forEach(visit);
      };
      node.childNodes.forEach(visit);
      return found;
    }
  };
  return node;
}

test("builds a Word document with heading, bold text, and a hyperlink relationship", () => {
  const root = element("ROOT", [
    element("H1", [text("Quarterly plan")]),
    element("P", [
      text("A "),
      element("STRONG", [text("fast")]),
      text(" workflow with "),
      element("A", [text("reference")], { href: "https://example.com/guide" })
    ])
  ]);

  const parts = buildDocxParts(root, { pageSize: "A4", orientation: "portrait", margin: "normal" }, "Orb notes");
  assert.match(parts.documentXml, /w:pStyle w:val="Title"/);
  assert.match(parts.documentXml, /w:pStyle w:val="Heading1"/);
  assert.match(parts.stylesXml, /w:styleId="Title"/);
  assert.match(parts.documentXml, /<w:b\/>/);
  assert.match(parts.documentXml, /w:hyperlink r:id="rId5"/);
  assert.match(parts.documentRelationshipsXml, /Target="https:\/\/example\.com\/guide" TargetMode="External"/);
});

test("builds page dimensions, margins, and repeating headers and footers", () => {
  const parts = buildDocxParts(element("ROOT"), {
    pageSize: "Letter",
    orientation: "landscape",
    margin: "wide",
    header: "Internal & confidential",
    footer: "Draft <not final>",
    proofingLanguage: "tr-TR"
  });

  assert.match(parts.documentXml, /w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/);
  assert.match(parts.documentXml, /w:pgMar w:top="1417"/);
  assert.match(parts.headerXml, /Internal &amp; confidential/);
  assert.match(parts.footerXml, /Draft &lt;not final&gt;/);
  assert.match(parts.stylesXml, /w:lang w:val="tr-TR"/);
});

test("writes list numbering, tables, and page breaks", () => {
  const root = element("ROOT", [
    element("UL", [element("LI", [text("Bullet")])]),
    element("OL", [element("LI", [text("Number")])]),
    element("TABLE", [
      element("TR", [element("TH", [text("Name")]), element("TH", [text("Value")])]),
      element("TR", [element("TD", [text("Orb")]), element("TD", [text("1")])])
    ]),
    element("HR", [], { "data-orb-page-break": "true" })
  ]);
  const parts = buildDocxParts(root);
  assert.match(parts.documentXml, /w:numId w:val="1"/);
  assert.match(parts.documentXml, /w:numId w:val="2"/);
  assert.match(parts.documentXml, /<w:tblGrid>/);
  assert.match(parts.documentXml, /w:br w:type="page"/);
  assert.match(parts.numberingXml, /w:numFmt w:val="bullet"/);
  assert.match(parts.numberingXml, /w:numFmt w:val="decimal"/);
});

test("keeps plain text at the document root and drops unsupported link schemes", () => {
  const root = element("ROOT", [
    text("Root text"),
    element("P", [element("A", [text("not clickable")], { href: "javascript:alert(1)" })])
  ]);
  const parts = buildDocxParts(root);
  assert.match(parts.documentXml, /Root text/);
  assert.match(parts.documentXml, /not clickable/);
  assert.doesNotMatch(parts.documentXml, /w:hyperlink/);
  assert.doesNotMatch(parts.documentRelationshipsXml, /javascript:/);
});

test("normalizes imported Word header and footer text", () => {
  const normalized = normalizeImportedPageLabel("  Draft\u0000\n\tVersion  ");
  assert.equal(normalized, "Draft Version");
  assert.equal(normalizeImportedPageLabel("H".repeat(140)).length, 120);
});


test("imports Word headings, hyperlinks, and page settings into editor HTML", () => {
  const wordNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const relNs = "http://schemas.openxmlformats.org/package/2006/relationships";
  const node = (localName, children = [], attributes = {}, namespaceURI = wordNs) => ({
    nodeType: 1,
    localName,
    namespaceURI,
    children,
    getAttributeNS(_namespace, name) { return attributes[name] || ""; },
    getAttribute(name) { return attributes[name] || ""; }
  });
  const textNode = value => ({ nodeType: 3, nodeValue: value, textContent: value });
  const documentNode = root => ({
    getElementsByTagName(name) {
      return name === "parsererror" ? [] : [];
    },
    getElementsByTagNameNS(namespaceURI, localName) {
      const found = [];
      const visit = current => {
        if (current.nodeType === 1 && current.namespaceURI === namespaceURI && current.localName === localName) {
          found.push(current);
        }
        (current.children || []).forEach(visit);
      };
      visit(root);
      return found;
    }
  });

  const heading = node("p", [
    node("pPr", [node("pStyle", [], { val: "Heading1" })]),
    node("r", [node("t", [textNode("Imported heading")])])
  ]);
  const paragraph = node("p", [
    node("r", [node("t", [textNode("Read the ")])]),
    node("hyperlink", [
      node("r", [node("t", [textNode("guide")])])
    ], { id: "rId5" })
  ]);
  const section = node("sectPr", [
    node("pgSz", [], { w: "11906", h: "16838", orient: "portrait" }),
    node("pgMar", [], { left: "1020" })
  ]);
  const body = node("body", [heading, paragraph, section]);
  const wordDocument = documentNode(node("document", [body]));
  const relationshipsDocument = documentNode(node("Relationships", [
    node("Relationship", [], {
      Id: "rId5",
      Target: "https://example.com/help",
      TargetMode: "External"
    }, relNs)
  ], {}, relNs));
  const emptyDocument = documentNode(node("root", []));
  const headerDocument = documentNode(node("hdr", [
    node("p", [node("r", [node("t", [textNode("Internal header")])])])
  ]));
  const turkishStylesDocument = documentNode(node("styles", [
    node("docDefaults", [
      node("rPrDefault", [
        node("rPr", [node("lang", [], { val: "tr-TR" })])
      ])
    ])
  ]));
  const footerDocument = documentNode(node("ftr", [
    node("p", [node("r", [node("t", [textNode("Page footer")])])])
  ]));

  const originalParser = globalThis.DOMParser;
  const documents = new Map([
    ["word", wordDocument],
    ["relationships", relationshipsDocument],
    ["numbering", emptyDocument],
    ["styles", turkishStylesDocument],
    ["header", headerDocument],
    ["footer", footerDocument]
  ]);
  globalThis.DOMParser = class {
    parseFromString(value) {
      return documents.get(value) || emptyDocument;
    }
  };

  try {
    const imported = docxImportToHtml({
      documentXml: "word",
      documentRelationshipsXml: "relationships",
      numberingXml: "numbering",
      stylesXml: "styles",
      headerXml: "header",
      footerXml: "footer"
    });
    assert.match(imported.html, /<h1>Imported heading<\/h1>/);
    assert.match(imported.html, /<a href="https:\/\/example.com\/help">guide<\/a>/);
    assert.equal(imported.pageLayout.pageSize, "A4");
    assert.equal(imported.pageLayout.orientation, "portrait");
    assert.equal(imported.pageLayout.margin, "normal");
    assert.equal(imported.pageLayout.header, "Internal header");
    assert.equal(imported.pageLayout.footer, "Page footer");
    assert.equal(imported.pageLayout.proofingLanguage, "tr-TR");
  } finally {
    globalThis.DOMParser = originalParser;
  }
});
