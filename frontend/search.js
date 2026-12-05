const WORD_CHARACTER = /[\\p{L}\\p{N}_]/u;

function escapeRegExp(value) {
  return Array.from(value, character =>
    ".\\\\^$|?*+()[]{}".includes(character) ? "\\\\" + character : character
  ).join("");
}

/**
 * Return UTF-16 offsets for non-overlapping text matches.
 * Query text is always treated literally, never as user-supplied regex.
 */
export function findTextRanges(text, query, options = {}) {
  const caseSensitive = options.caseSensitive !== false;
  const wholeWord = options.wholeWord === true;
  const requestedLimit = Number(options.maxMatches);
  const maxMatches = Number.isInteger(requestedLimit) && requestedLimit > 0
    ? Math.min(requestedLimit, 10000)
    : 10000;
  if (!query) return { matches: [], truncated: false };

  const escaped = escapeRegExp(query);
  const pattern = wholeWord
    ? "(?<![\\p{L}\\p{N}_])" + escaped + "(?![\\p{L}\\p{N}_])"
    : escaped;
  const matcher = new RegExp(pattern, caseSensitive ? "gu" : "giu");
  const matches = [];
  let truncated = false;
  let match;

  while ((match = matcher.exec(text)) !== null) {
    if (matches.length >= maxMatches) {
      truncated = true;
      break;
    }
    const start = match.index;
    const end = start + match[0].length;
    if (wholeWord) {
      const before = start > 0 ? String.fromCodePoint(text.codePointAt(start - (text.charCodeAt(start - 1) >= 0xDC00 && text.charCodeAt(start - 1) <= 0xDFFF ? 2 : 1))) : "";
      const after = end < text.length ? String.fromCodePoint(text.codePointAt(end)) : "";
      if ((before && WORD_CHARACTER.test(before)) || (after && WORD_CHARACTER.test(after))) continue;
    }
    matches.push({ start, end });
  }
  return { matches, truncated };
}
