const TEXT_NODE = 3;
const ELEMENT_NODE = 1;

function escapeMarkdownText(value) {
  return String(value || "").replace(/([\\*_{}\[\]<>#+.!|])/gu, "\\$1");
}

function inlineMarkdown(node) {
  if (node.nodeType === TEXT_NODE) return escapeMarkdownText(node.nodeValue || "");
  if (node.nodeType !== ELEMENT_NODE) return "";

  const children = Array.from(node.childNodes || []).map(inlineMarkdown).join("");
  switch (node.tagName) {
    case "STRONG":
    case "B":
      return "**" + children + "**";
    case "EM":
    case "I":
      return "*" + children + "*";
    case "U":
      return "<u>" + children + "</u>";
    case "BR":
      return "  \n";
    case "A": {
      const href = node.getAttribute?.("href") || "";
      if (!/^(https?:|mailto:)/iu.test(href)) return children;
      const safeHref = href.replace(/([)\\])/gu, "\\$1");
      return "[" + children + "](" + safeHref + ")";
    }
    default:
      return children;
  }
}

function blocksToMarkdown(node, depth = 0) {
  if (node.nodeType === TEXT_NODE) return escapeMarkdownText(node.nodeValue || "");
  if (node.nodeType !== ELEMENT_NODE) return "";

  const tag = node.tagName;
  if (["STRONG", "B", "EM", "I", "U", "A", "SPAN", "BR"].includes(tag)) {
    return inlineMarkdown(node);
  }

  if (tag === "UL" || tag === "OL") {
    const items = Array.from(node.children || []).filter(child => child.tagName === "LI");
    return items.map((item, index) => {
      const prefix = "  ".repeat(depth) + (tag === "OL" ? (index + 1) + ". " : "- ");
      const parts = [];
      const nested = [];

      Array.from(item.childNodes || []).forEach(child => {
        if (child.nodeType === ELEMENT_NODE && (child.tagName === "UL" || child.tagName === "OL")) {
          const nestedText = blocksToMarkdown(child, depth + 1).trimEnd();
          if (nestedText) nested.push(nestedText);
        } else {
          const inline = child.nodeType === ELEMENT_NODE && ["P", "DIV"].includes(child.tagName)
            ? Array.from(child.childNodes || []).map(inlineMarkdown).join("")
            : inlineMarkdown(child);
          if (inline.trim()) parts.push(inline);
        }
      });

      return prefix + parts.join(" ") + (nested.length ? "\n" + nested.join("\n") : "");
    }).join("\n") + "\n\n";
  }

  if (tag === "TABLE") {
    const rows = Array.from(node.querySelectorAll?.("tr") || []);
    if (!rows.length) return "";

    const cellsFor = row => Array.from(row.children || [])
      .filter(cell => ["TH", "TD"].includes(cell.tagName))
      .map(cell => Array.from(cell.childNodes || [])
        .map(inlineMarkdown)
        .join("")
        .replace(/\s*\n\s*/gu, " ")
        .trim());

    const firstCells = cellsFor(rows[0]);
    if (!firstCells.length) return "";

    const hasHeader = Array.from(rows[0].children || []).some(cell => cell.tagName === "TH");
    const headers = hasHeader ? firstCells : firstCells.map((_, index) => "Column " + (index + 1));
    const output = [
      "| " + headers.join(" | ") + " |",
      "| " + headers.map(() => "---").join(" | ") + " |"
    ];

    rows.slice(hasHeader ? 1 : 0).forEach(row => {
      const cells = cellsFor(row);
      if (cells.length) output.push("| " + headers.map((_, index) => cells[index] || "").join(" | ") + " |");
    });

    return output.join("\n") + "\n\n";
  }

  if (tag === "HR") {
    return node.getAttribute?.("data-orb-page-break") === "true"
      ? "\n\n<div style=\"page-break-before: always;\"></div>\n\n"
      : "\n\n---\n\n";
  }

  if (tag === "H1" || tag === "H2" || tag === "H3") {
    const level = Number(tag.slice(1));
    const text = Array.from(node.childNodes || []).map(inlineMarkdown).join("").trim();
    return "#".repeat(level) + " " + text + "\n\n";
  }

  if (tag === "BLOCKQUOTE") {
    const inner = Array.from(node.childNodes || []).map(child => blocksToMarkdown(child, depth)).join("").trim();
    return inner.split("\n").map(line => line ? "> " + line : ">").join("\n") + "\n\n";
  }

  if (tag === "P" || tag === "DIV") {
    const inner = Array.from(node.childNodes || []).map(child => blocksToMarkdown(child, depth)).join("").trim();
    return inner ? inner + "\n\n" : "";
  }

  return Array.from(node.childNodes || []).map(child => blocksToMarkdown(child, depth)).join("");
}

export function htmlToMarkdown(root) {
  const blocks = Array.from(root?.childNodes || []).map(node => blocksToMarkdown(node)).join("");
  return blocks.replace(/\n{3,}/gu, "\n\n").trim() + "\n";
}
