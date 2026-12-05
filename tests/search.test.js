import test from "node:test";
import assert from "node:assert/strict";
import { findTextRanges } from "../frontend/search.js";

const positions = (text, query, options) =>
  findTextRanges(text, query, options).matches.map(({ start, end }) => text.slice(start, end));

test("matches exact case by default", () => {
  assert.deepEqual(positions("Orb ORB orb", "Orb"), ["Orb"]);
});

test("supports case-insensitive search", () => {
  assert.deepEqual(positions("Orb ORB orb", "orb", { caseSensitive: false }), ["Orb", "ORB", "orb"]);
});

test("whole-word mode excludes embedded matches and respects Unicode letters", () => {
  assert.deepEqual(
    positions("cat catalog bobcat cat café-cat", "cat", { wholeWord: true }),
    ["cat", "cat", "cat"]
  );
});

test("treats regex metacharacters as ordinary query text", () => {
  assert.deepEqual(positions("a.b axb a+b", "a.b"), ["a.b"]);
  assert.deepEqual(positions("a+b aab", "a+b"), ["a+b"]);
});

test("limits returned matches and reports truncation", () => {
  const result = findTextRanges("x x x x", "x", { maxMatches: 2 });
  assert.deepEqual(result.matches, [{ start: 0, end: 1 }, { start: 2, end: 3 }]);
  assert.equal(result.truncated, true);
});

test("does not report truncation when the result count fits the limit", () => {
  const result = findTextRanges("x x", "x", { maxMatches: 2 });
  assert.equal(result.matches.length, 2);
  assert.equal(result.truncated, false);
});

test("empty queries return no matches", () => {
  assert.deepEqual(findTextRanges("anything", ""), { matches: [], truncated: false });
});
