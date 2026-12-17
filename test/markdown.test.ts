import { describe, expect, it } from "vitest";
import { blocksToPlainText, isInlineContent, parseInline, parseMarkdown } from "../src/tools/markdown";

describe("inline Markdown", () => {
  it("splits bold, italic, strike and code runs", () => {
    expect(parseInline("A **bold** and *italic* or _also_, ~~gone~~ and `x = 1`.")).toEqual([
      { text: "A " },
      { text: "bold", bold: true },
      { text: " and " },
      { text: "italic", italic: true },
      { text: " or " },
      { text: "also", italic: true },
      { text: ", " },
      { text: "gone", strike: true },
      { text: " and " },
      { text: "x = 1", code: true },
      { text: "." },
    ]);
  });

  it("handles nested and combined emphasis", () => {
    expect(parseInline("***both***")).toEqual([{ text: "both", bold: true, italic: true }]);
    expect(parseInline("**bold *and italic***")).toEqual([
      { text: "bold ", bold: true },
      { text: "and italic", bold: true, italic: true },
    ]);
    expect(parseInline("*a **b** c*")).toEqual([
      { text: "a ", italic: true },
      { text: "b", italic: true, bold: true },
      { text: " c", italic: true },
    ]);
  });

  it("leaves unmatched or intraword markers as text", () => {
    expect(parseInline("2 * 3 * 4")).toEqual([{ text: "2 * 3 * 4" }]);
    expect(parseInline("snake_case_name")).toEqual([{ text: "snake_case_name" }]);
    expect(parseInline("**unclosed")).toEqual([{ text: "**unclosed" }]);
    expect(parseInline("\\*not italic\\*")).toEqual([{ text: "*not italic*" }]);
    expect(parseInline("<b>html</b>")).toEqual([{ text: "<b>html</b>" }]);
  });

  it("parses a line full of markers that never close without slowing down", () => {
    // Each unclosed opener used to search the rest of the line again: 40 of them never finished.
    const globs = Array.from({ length: 40 }, (_, i) => `*.ext${i}`).join(", ");
    expect(parseInline(`Supported: ${globs}`)).toEqual([{ text: `Supported: ${globs}` }]);
    const names = Array.from({ length: 40 }, (_, i) => `_n${i}`).join(" ");
    expect(parseInline(`${names} and _this_`)).toEqual([
      { text: `${names} and ` },
      { text: "this", italic: true },
    ]);
    const many = "*a ".repeat(3000);
    expect(parseInline(many)).toEqual([{ text: many }]);
  });

  it("keeps web and mail links and drops other targets", () => {
    expect(parseInline("See [the **docs**](https://example.com/a_(b)) now")).toEqual([
      { text: "See " },
      { text: "the ", link: "https://example.com/a_(b)" },
      { text: "docs", link: "https://example.com/a_(b)", bold: true },
      { text: " now" },
    ]);
    expect(parseInline("[click](javascript:alert(1))")).toEqual([{ text: "click" }]);
    expect(parseInline("<mailto:a@example.com>")).toEqual([
      { text: "a@example.com", link: "mailto:a@example.com" },
    ]);
  });
});

describe("block Markdown", () => {
  it("parses headings, paragraphs, quotes and code", () => {
    const blocks = parseMarkdown(
      "# Title\n\nFirst line\nsame paragraph.\n\n### Sub ###\n> Quoted *text*\n\n```js\nconst a = 1;\n  indented\n```\n---\nEnd"
    );
    expect(blocks).toEqual([
      { type: "heading", level: 1, runs: [{ text: "Title" }] },
      { type: "paragraph", runs: [{ text: "First line same paragraph." }] },
      { type: "heading", level: 3, runs: [{ text: "Sub" }] },
      { type: "quote", runs: [{ text: "Quoted " }, { text: "text", italic: true }] },
      { type: "code", lines: ["const a = 1;", "  indented"] },
      { type: "paragraph", runs: [{ text: "End" }] },
    ]);
  });

  it("parses nested lists with levels, types and start numbers", () => {
    const blocks = parseMarkdown(
      "- one\n- two\n  continued\n  1. sub a\n  2. sub b\n     - deeper\n- three\n\n3. third\n4. fourth"
    );
    expect(blocks).toEqual([
      {
        type: "list",
        items: [
          { level: 0, ordered: false, runs: [{ text: "one" }] },
          { level: 0, ordered: false, runs: [{ text: "two continued" }] },
          { level: 1, ordered: true, runs: [{ text: "sub a" }] },
          { level: 1, ordered: true, runs: [{ text: "sub b" }] },
          { level: 2, ordered: false, runs: [{ text: "deeper" }] },
          { level: 0, ordered: false, runs: [{ text: "three" }] },
        ],
      },
      {
        type: "list",
        items: [
          { level: 0, ordered: true, start: 3, runs: [{ text: "third" }] },
          { level: 0, ordered: true, runs: [{ text: "fourth" }] },
        ],
      },
    ]);
  });

  it("keeps loose list items in one list and ends the list at a paragraph", () => {
    const blocks = parseMarkdown("* a\n\n* **b**\n\nAfter the list.");
    expect(blocks).toEqual([
      {
        type: "list",
        items: [
          { level: 0, ordered: false, runs: [{ text: "a" }] },
          { level: 0, ordered: false, runs: [{ text: "b", bold: true }] },
        ],
      },
      { type: "paragraph", runs: [{ text: "After the list." }] },
    ]);
  });

  it("parses pipe tables, padding short rows and keeping escaped pipes", () => {
    const blocks = parseMarkdown("| Name | **Qty** |\n|:---|---:|\n| Pens | 4 |\n| a \\| b |\nAfter");
    expect(blocks).toEqual([
      {
        type: "table",
        header: ["Name", "Qty"],
        rows: [
          ["Pens", "4"],
          ["a | b", ""],
        ],
      },
      { type: "paragraph", runs: [{ text: "After" }] },
    ]);
  });

  it("does not take a sentence with a pipe for a table", () => {
    expect(parseMarkdown("a | b\n---")).toEqual([{ type: "paragraph", runs: [{ text: "a | b" }] }]);
  });

  it("tells inline content from block content and flattens to plain text", () => {
    expect(isInlineContent(parseMarkdown("Just **one** sentence."))).toBe(true);
    expect(isInlineContent(parseMarkdown("# Heading"))).toBe(false);
    expect(isInlineContent(parseMarkdown("One.\n\nTwo."))).toBe(false);
    expect(blocksToPlainText(parseMarkdown("# T\n- a\n- b\n\n| x | y |\n|---|---|\n| 1 | 2 |"))).toBe(
      "T\na\nb\nx\ty\n1\t2"
    );
  });

  it("returns no blocks for empty text", () => {
    expect(parseMarkdown("  \n\n")).toEqual([]);
  });
});
