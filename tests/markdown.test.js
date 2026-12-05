import test from "node:test";
import assert from "node:assert/strict";
import { htmlToMarkdown } from "../frontend/markdown.js";

const text = value => ({ nodeType: 3, nodeValue: value });
function element(tagName, children = [], attributes = {}) {
  const node = {
    nodeType: 1,
    tagName: tagName.toUpperCase(),
    childNodes: children,
    children: children.filter(child => child.nodeType === 1),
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

test("converts headings, emphasis, and safe links", () => {
  const root = element("ROOT", [
    element("H1", [text("Project notes")]),
    element("P", [
      text("A "),
      element("STRONG", [text("fast")]),
      text(" editor with "),
      element("A", [text("documentation")], { href: "https://example.com/docs" }),
      text(".")
    ])
  ]);

  assert.equal(
    htmlToMarkdown(root),
    "# Project notes\n\nA **fast** editor with [documentation](https://example.com/docs)\\.\n"
  );
});

test("converts nested ordered and unordered lists", () => {
  const root = element("ROOT", [
    element("OL", [
      element("LI", [
        text("First"),
        element("UL", [element("LI", [text("Nested item")])])
      ]),
      element("LI", [text("Second")])
    ])
  ]);

  assert.equal(htmlToMarkdown(root), "1. First\n  - Nested item\n2. Second\n");
});

test("converts tables and escapes pipes inside cells", () => {
  const root = element("ROOT", [
    element("TABLE", [
      element("THEAD", [
        element("TR", [
          element("TH", [text("Name")]),
          element("TH", [text("Notes")])
        ])
      ]),
      element("TBODY", [
        element("TR", [
          element("TD", [text("Orb")]),
          element("TD", [text("Fast | local")])
        ])
      ])
    ])
  ]);

  assert.equal(
    htmlToMarkdown(root),
    "| Name | Notes |\n| --- | --- |\n| Orb | Fast \\| local |\n"
  );
});

test("keeps manual page breaks and horizontal rules distinct", () => {
  const root = element("ROOT", [
    element("P", [text("Page one")]),
    element("HR", [], { "data-orb-page-break": "true" }),
    element("P", [text("Page two")]),
    element("HR")
  ]);

  assert.equal(
    htmlToMarkdown(root),
    "Page one\n\n<div style=\"page-break-before: always;\"></div>\n\nPage two\n\n---\n"
  );
});

test("does not export unsafe link schemes as clickable Markdown links", () => {
  const root = element("ROOT", [
    element("P", [
      text("Open "),
      element("A", [text("this")], { href: "javascript:alert(1)" }),
      text(" label")
    ])
  ]);

  assert.equal(htmlToMarkdown(root), "Open this label\n");
});

test("uses generated column headings when a table has no header row", () => {
  const root = element("ROOT", [
    element("TABLE", [
      element("TR", [element("TD", [text("A")]), element("TD", [text("B")])]),
      element("TR", [element("TD", [text("1")]), element("TD", [text("2")])])
    ])
  ]);

  assert.equal(
    htmlToMarkdown(root),
    "| Column 1 | Column 2 |\n| --- | --- |\n| A | B |\n| 1 | 2 |\n"
  );
});
