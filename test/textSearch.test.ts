import { describe, expect, it } from "vitest";
import { findMatches, matchContext, toWordSearchText } from "../src/tools/textSearch";

describe("text search", () => {
  const plain = { matchCase: false, wholeWord: false };

  it("finds matches without overlap, ignoring case unless asked", () => {
    expect(findMatches("aaaa", "aa", plain)).toEqual([
      { start: 0, end: 2 },
      { start: 2, end: 4 },
    ]);
    expect(findMatches("Total, total", "total", plain)).toHaveLength(2);
    expect(findMatches("Total, total", "total", { ...plain, matchCase: true })).toEqual([{ start: 7, end: 12 }]);
    expect(findMatches("a+b (c)", "(c)", plain)).toEqual([{ start: 4, end: 7 }]);
    expect(findMatches("text", "", plain)).toEqual([]);
  });

  it("matches whole words only, letters with accents included", () => {
    const whole = { matchCase: false, wholeWord: true };
    expect(findMatches("cat concat cat's", "cat", whole)).toEqual([
      { start: 0, end: 3 },
      { start: 11, end: 14 },
    ]);
    expect(findMatches("été étés", "été", whole)).toEqual([{ start: 0, end: 3 }]);
  });

  it("gives the text around a match and escapes ^ for Word", () => {
    const text = `${"x".repeat(50)} needle ${"y".repeat(50)}`;
    const [match] = findMatches(text, "needle", plain);
    expect(matchContext(text, match, 5)).toEqual({ before: "…xxxx ", match: "needle", after: " yyyy…" });
    expect(toWordSearchText("2^10 ^p")).toBe("2^^10 ^^p");
  });
});
