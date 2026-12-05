import test from "node:test";
import assert from "node:assert/strict";
import { buildDocxParts, normalizeImportedPageLabel } from "../frontend/docx.js";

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
    footer: "Draft <not final>"
  });

  assert.match(parts.documentXml, /w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/);
  assert.match(parts.documentXml, /w:pgMar w:top="1417"/);
  assert.match(parts.headerXml, /Internal &amp; confidential/);
  assert.match(parts.footerXml, /Draft &lt;not final&gt;/);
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
