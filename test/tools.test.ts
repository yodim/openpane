import { describe, expect, it } from "vitest";
import { detectHost, withSupportedTools } from "../src/host/host";
import {
  AnyToolSpec,
  ToolArgumentError,
  defineTool,
  samePreview,
  supportedTools,
} from "../src/tools/common";
import { createPowerPointToolset } from "../src/tools/powerpoint";
import { createWordToolset } from "../src/tools/word";
import { createFakePowerPoint } from "./fakes/powerpoint";
import { FakeWord, createFakeWord } from "./fakes/word";
import { parseMarkdown } from "../src/tools/markdown";
import { byName, call, expectToolset } from "./helpers";

describe("host detection", () => {
  it("maps Office host names", () => {
    expect(detectHost("Excel")).toBe("excel");
    expect(detectHost("Word")).toBe("word");
    expect(detectHost("PowerPoint")).toBe("powerpoint");
    expect(detectHost("Outlook")).toBe("unknown");
    expect(detectHost(undefined)).toBe("unknown");
  });
});

describe("requirement sets", () => {
  const tool = (name: string, requires?: { set: string; version: string }) =>
    defineTool({
      name,
      description: name,
      parameters: { type: "object" },
      kind: "read",
      requires,
      parse: () => ({}),
      execute: async () => null,
    });
  const tools = [
    tool("basic"),
    tool("needs13", { set: "WordApi", version: "1.3" }),
    tool("needs14", { set: "WordApi", version: "1.4" }),
  ];

  it("keeps only the tools whose requirement set the host supports", () => {
    const upTo13 = (set: string, version: string) => set === "WordApi" && Number(version) <= 1.3;
    expect(supportedTools(tools, upTo13).map((t) => t.name)).toEqual(["basic", "needs13"]);
    expect(supportedTools(tools, () => true)).toHaveLength(3);
  });

  it("treats a failing check as unsupported", () => {
    const throwing = () => {
      throw new Error("Office not ready");
    };
    expect(supportedTools(tools, throwing).map((t) => t.name)).toEqual(["basic"]);
  });

  it("keeps the tracked changes option only when its requirement set is supported", () => {
    const setEnabled = () => undefined;
    const toolset = {
      hostName: "Word",
      tools: [],
      readSelection: async () => "",
      trackChanges: { requires: { set: "WordApi", version: "1.4" }, setEnabled },
    };
    expect(withSupportedTools(toolset, () => true).trackChanges?.setEnabled).toBe(setEnabled);
    expect(withSupportedTools(toolset, () => false).trackChanges).toBeUndefined();
  });

  it("filters a host tool set and keeps the rest of it", async () => {
    const toolset = { hostName: "Word", tools, readSelection: async () => "sel" };
    const filtered = withSupportedTools(toolset, () => false);
    expect(filtered.tools.map((t) => t.name)).toEqual(["basic"]);
    expect(filtered.hostName).toBe("Word");
    expect(await filtered.readSelection()).toBe("sel");
  });
});

describe("Word tools", () => {
  const runsOf = (word: FakeWord, index: number) =>
    word.doc.paragraphs()[index].runs.map(({ text, ...format }) => ({ text, ...format }));

  it("declares the expected tools and the API set of the writing ones", () => {
    const word = createFakeWord({ paragraphs: [] });
    const { tools } = createWordToolset(word.run);
    expectToolset(
      tools,
      [
        "get_selection",
        "get_document_text",
        "get_outline",
        "read_paragraphs",
        "search_text",
        "list_comments",
      ],
      [
        "replace_selection",
        "insert_content",
        "replace_paragraphs",
        "insert_after_paragraph",
        "delete_paragraphs",
        "replace_text",
        "add_comment",
        "set_paragraph_style",
        "format_text",
      ]
    );
    expect(byName(tools, "set_paragraph_style").requires).toEqual({
      set: "WordApi",
      version: "1.3",
    });
    expect(byName(tools, "format_text").requires).toBeUndefined();
    for (const name of ["list_comments", "add_comment"]) {
      expect(byName(tools, name).requires).toEqual({ set: "WordApi", version: "1.4" });
    }
    // Find and replace only need WordApi 1.1.
    expect(byName(tools, "search_text").requires).toBeUndefined();
    expect(byName(tools, "replace_text").requires).toBeUndefined();
    for (const name of [
      "get_outline",
      "read_paragraphs",
      "replace_selection",
      "insert_content",
      "delete_paragraphs",
    ]) {
      expect(byName(tools, name).requires).toEqual({ set: "WordApi", version: "1.3" });
    }
  });

  it("reads the selection and the document text with a limit", async () => {
    const word = createFakeWord({
      paragraphs: ["First paragraph", "Second one"],
      selection: "Second",
    });
    const { tools, readSelection } = createWordToolset(word.run);
    expect(await call(tools, "get_selection")).toEqual({ text: "Second" });
    expect(await call(tools, "get_document_text", { maxChars: 5 })).toEqual({
      text: "First",
      totalChars: 26,
      truncated: true,
    });
    expect(await call(tools, "get_document_text")).toMatchObject({
      truncated: false,
      totalChars: 26,
    });
    expect(await readSelection()).toBe("Selected text:\nSecond");
  });

  describe("outline and paragraphs", () => {
    const sample = () =>
      createFakeWord({
        paragraphs: [
          { text: "Annual report", style: "Title" },
          { text: "Summary", style: "Heading1" },
          "Sales grew.",
          { text: "", style: "Heading2" },
          { text: "Details", style: "Heading2" },
          { text: "first", style: "ListParagraph", list: { id: 3 } },
          { text: "second", style: "ListParagraph", list: { id: 3, level: 1 } },
          { table: [["a", "b"]] },
          "Closing words",
        ],
      });

    it("lists the headings with their paragraph numbers", async () => {
      const { tools } = createWordToolset(sample().run);
      expect(await call(tools, "get_outline")).toEqual({
        paragraphCount: 10,
        headings: [
          { paragraph: 1, level: 0, text: "Annual report" },
          { paragraph: 2, level: 1, text: "Summary" },
          { paragraph: 5, level: 2, text: "Details" },
        ],
      });
      const plain = createFakeWord({ paragraphs: ["Just text"] });
      expect(await call(createWordToolset(plain.run).tools, "get_outline")).toMatchObject({
        headings: [],
        note: expect.stringContaining("read_paragraphs"),
      });
    });

    it("reads paragraphs with style, list marker and table flag", async () => {
      const { tools } = createWordToolset(sample().run);
      expect(await call(tools, "read_paragraphs", { from: 5, to: 9 })).toEqual({
        paragraphCount: 10,
        paragraphs: [
          { n: 5, style: "Heading2", text: "Details" },
          { n: 6, style: "ListParagraph", text: "first", list: { marker: "•", level: 0 } },
          { n: 7, style: "ListParagraph", text: "second", list: { marker: "•", level: 1 } },
          { n: 8, style: "Normal", text: "a", inTable: true },
          { n: 9, style: "Normal", text: "b", inTable: true },
        ],
      });
      expect(await call(tools, "read_paragraphs", { from: 9 })).toMatchObject({
        paragraphs: [{ n: 9 }, { n: 10, text: "Closing words" }],
      });
      await expect(call(tools, "read_paragraphs", { from: 11 })).rejects.toThrow(
        /has 10 paragraphs/
      );
    });

    it("shows custom style names and stops at the size limit", async () => {
      const long = "x".repeat(20000);
      const word = createFakeWord({ paragraphs: [long, long, "c"] });
      word.doc.paragraphs()[0].style = "Corporate Body";
      const result = (await call(createWordToolset(word.run).tools, "read_paragraphs", {
        from: 1,
        to: 3,
      })) as {
        paragraphs: Array<{ style: string }>;
      };
      expect(result).toMatchObject({ truncated: true, next: 2 });
      expect(result.paragraphs).toHaveLength(1);
      expect(result.paragraphs[0].style).toBe("Corporate Body");
    });

    it("replaces a range of paragraphs and reports the new count", async () => {
      const word = sample();
      const replace = byName(createWordToolset(word.run).tools, "replace_paragraphs");
      const args = replace.parse({
        from: 2,
        to: 3,
        markdown: "## Overview\n\nSales grew **12%**.",
      });
      expect(await replace.preview!(args)).toEqual({
        action: "Replace paragraphs",
        target: "Paragraphs 2 to 3",
        content: "## Overview\n\nSales grew **12%**.",
        current: "Summary\nSales grew.",
      });
      expect(await replace.execute(args)).toEqual({
        replaced: "Paragraphs 2 to 3",
        written: { paragraphs: 2, tables: 0 },
        paragraphCount: 10,
      });
      expect(word.describe().slice(0, 4)).toEqual([
        "Title: Annual report",
        "Heading 2: Overview",
        "Normal: Sales grew 12%.",
        "Heading 2: ",
      ]);
    });

    it("leaves the document as it was when writing fails half way", async () => {
      const word = sample();
      const { tools } = createWordToolset(word.run);
      const before = word.describe();
      // Word refuses a table of 64 columns, after the heading, the text and the list are written.
      const columns = Array.from({ length: 64 }, (_, i) => `c${i + 1}`);
      const wide = `| ${columns.join(" | ")} |\n|${" --- |".repeat(64)}\n| ${columns.join(" | ")} |`;
      const markdown = `## Results\n\nText.\n\n- one\n- two\n\n${wide}`;
      await expect(call(tools, "replace_paragraphs", { from: 2, to: 3, markdown })).rejects.toThrow(
        /at most 63 columns/
      );
      expect(word.describe()).toEqual(before);
      for (const location of ["start", "end"]) {
        await expect(call(tools, "insert_content", { markdown, location })).rejects.toThrow(
          /at most 63 columns/
        );
        expect(word.describe()).toEqual(before);
      }
    });

    it("refuses table cells and missing paragraphs, and validates ranges", async () => {
      const { tools } = createWordToolset(sample().run);
      const replace = byName(tools, "replace_paragraphs");
      await expect(
        replace.preview!(replace.parse({ from: 7, to: 8, markdown: "x" }))
      ).rejects.toThrow(/Paragraph 8 is in a table/);
      await expect(call(tools, "delete_paragraphs", { from: 10, to: 12 })).rejects.toThrow(
        /paragraph 12 does not exist/
      );
      expect(() => replace.parse({ from: 3, to: 2, markdown: "x" })).toThrow(ToolArgumentError);
      expect(() => replace.parse({ from: 0, markdown: "x" })).toThrow(ToolArgumentError);
      expect(replace.parse({ from: 4, markdown: "x" })).toMatchObject({ from: 4, to: 4 });
    });

    it("inserts after a paragraph, or after the table that holds it", async () => {
      const word = sample();
      const { tools } = createWordToolset(word.run);
      const insert = byName(tools, "insert_after_paragraph");
      expect((await insert.preview!(insert.parse({ paragraph: 3, markdown: "x" }))).target).toBe(
        'After paragraph 3: "Sales grew."'
      );
      expect((await insert.preview!(insert.parse({ paragraph: 9, markdown: "x" }))).target).toBe(
        "After the table that holds paragraph 9"
      );
      expect(
        await call(tools, "insert_after_paragraph", { paragraph: 3, markdown: "More." })
      ).toEqual({
        inserted: "after paragraph 3",
        written: { paragraphs: 1, tables: 0 },
        paragraphCount: 11,
      });
      await call(tools, "insert_after_paragraph", { paragraph: 10, markdown: "After table." });
      expect(word.texts().slice(2, 4)).toEqual(["Sales grew.", "More."]);
      expect(word.describe().slice(-3)).toEqual([
        "table(Other, header 0): a | b",
        "Normal: After table.",
        "Normal: Closing words",
      ]);
    });

    it("deletes paragraphs and empties the last one instead of removing it", async () => {
      const word = sample();
      const { tools } = createWordToolset(word.run);
      const remove = byName(tools, "delete_paragraphs");
      expect(await remove.preview!(remove.parse({ from: 4, to: 5 }))).toEqual({
        action: "Delete paragraphs",
        target: "Paragraphs 4 to 5",
        content: "",
        current: "\nDetails",
      });
      expect(await call(tools, "delete_paragraphs", { from: 4, to: 5 })).toEqual({
        deleted: "Paragraphs 4 to 5",
        paragraphCount: 8,
      });
      await call(tools, "delete_paragraphs", { from: 8 });
      expect(word.describe().slice(-2)).toEqual(["table(Other, header 0): a | b", "Normal: "]);
    });
  });

  describe("find and replace", () => {
    it("finds text with paragraph numbers and context", async () => {
      const word = createFakeWord({
        paragraphs: [
          "The Acme report.",
          { table: [["acme", "x"]] },
          "Acmeville is not ACME's town.",
        ],
      });
      const { tools } = createWordToolset(word.run);
      expect(await call(tools, "search_text", { text: "acme" })).toEqual({
        count: 4,
        matches: [
          { occurrence: 1, paragraph: 1, before: "The ", match: "Acme", after: " report." },
          { occurrence: 2, paragraph: 2, before: "", match: "acme", after: "" },
          {
            occurrence: 3,
            paragraph: 4,
            before: "",
            match: "Acme",
            after: "ville is not ACME's town.",
          },
          {
            occurrence: 4,
            paragraph: 4,
            before: "Acmeville is not ",
            match: "ACME",
            after: "'s town.",
          },
        ],
      });
      const whole = (await call(tools, "search_text", { text: "acme", wholeWord: true })) as {
        count: number;
      };
      expect(whole.count).toBe(3);
      const exact = (await call(tools, "search_text", { text: "Acme", matchCase: true })) as {
        matches: Array<{ paragraph: number }>;
      };
      expect(exact.matches.map((m) => m.paragraph)).toEqual([1, 4]);
    });

    it("finds the matches the tools that act on a match find, curly quotes included", async () => {
      const word = createFakeWord({
        paragraphs: ["We don\u2019t stop.", "They don't care.", "Don\u2019t panic."],
      });
      const { tools } = createWordToolset(word.run);
      // Word's Find matches straight and curly apostrophes alike: so does search_text now.
      const found = (await call(tools, "search_text", { text: "don't" })) as {
        count: number;
        matches: Array<{ occurrence: number; paragraph: number; match: string }>;
      };
      expect(found.count).toBe(3);
      expect(found.matches.map((m) => [m.occurrence, m.paragraph, m.match])).toEqual([
        [1, 1, "don\u2019t"],
        [2, 2, "don't"],
        [3, 3, "Don\u2019t"],
      ]);
      await call(tools, "add_comment", { text: "Check", find: "don't", occurrence: 2 });
      expect(word.doc.comments[0].range.start.text).toBe("They don't care.");
    });

    it("caps the list of matches and refuses long or multi-line search texts", async () => {
      const word = createFakeWord({ paragraphs: ["a ".repeat(60)] });
      const { tools } = createWordToolset(word.run);
      expect(await call(tools, "search_text", { text: "a" })).toMatchObject({
        count: 60,
        truncated: true,
      });
      const search = byName(tools, "search_text");
      expect(() => search.parse({ text: "x".repeat(256) })).toThrow(/at most 255/);
      expect(() => search.parse({ text: "a\nb" })).toThrow(/one paragraph/);
      expect(() => search.parse({ text: "a", matchCase: "yes" })).toThrow(ToolArgumentError);
    });

    it("replaces every occurrence and keeps each one's formatting", async () => {
      const word = createFakeWord({ paragraphs: ["Acme and acme", "Call Acme."] });
      word.doc.paragraphs()[0].format(0, 4, { bold: true });
      const replace = byName(createWordToolset(word.run).tools, "replace_text");
      const args = replace.parse({ find: "acme", replace: "Initech" });
      expect(await replace.preview!(args)).toEqual({
        action: "Replace text",
        target: "3 occurrences in the document",
        content: "Initech",
        current: "acme",
      });
      expect(await replace.execute(args)).toEqual({ replaced: 3 });
      expect(word.texts()).toEqual(["Initech and Initech", "Call Initech."]);
      expect(runsOf(word, 0)[0]).toEqual({ text: "Initech", bold: true });
    });

    it("passes options and escapes ^ for Word, and refuses a change with no match", async () => {
      const word = createFakeWord({ paragraphs: ["x^2 and X^2"] });
      const { tools } = createWordToolset(word.run);
      const replace = byName(tools, "replace_text");
      const args = replace.parse({ find: "x^2", replace: "", matchCase: true, wholeWord: true });
      expect((await replace.preview!(args)).target).toBe(
        "1 occurrence in the document (matching case, whole words only)"
      );
      await replace.execute(args);
      expect(word.texts()).toEqual([" and X^2"]);
      expect(word.doc.searches.at(-1)).toBe("x^^2");
      await expect(replace.preview!(replace.parse({ find: "zzz", replace: "y" }))).rejects.toThrow(
        /does not appear/
      );
    });
  });

  describe("tracked changes", () => {
    it("records OpenPane's changes as tracked changes and restores the document setting", async () => {
      const word = createFakeWord({ paragraphs: ["Hello world"], selection: "world" });
      const toolset = createWordToolset(word.run);
      expect(toolset.trackChanges?.requires).toEqual({ set: "WordApi", version: "1.4" });
      toolset.trackChanges!.setEnabled(true);
      const replace = byName(toolset.tools, "replace_selection");
      const args = replace.parse({ markdown: "there" });
      await replace.preview!(args);
      expect(word.doc.changeTrackingMode).toBe("Off");
      await replace.execute(args);
      expect(word.doc.edits).toEqual({ tracked: 2, untracked: 0 });
      expect(word.doc.changeTrackingMode).toBe("Off");

      toolset.trackChanges!.setEnabled(false);
      await call(toolset.tools, "insert_content", { markdown: "More", location: "end" });
      expect(word.doc.edits.untracked).toBeGreaterThan(0);
    });

    it("leaves tracking on when the user already tracks changes, and restores it after a failure", async () => {
      const word = createFakeWord({ paragraphs: ["a", { table: [["cell"]] }] });
      const toolset = createWordToolset(word.run);
      toolset.trackChanges!.setEnabled(true);
      word.doc.changeTrackingMode = "TrackMineOnly";
      await call(toolset.tools, "replace_text", { find: "a", replace: "b" });
      expect(word.doc.changeTrackingMode).toBe("TrackMineOnly");
      expect(word.doc.edits.untracked).toBe(0);

      word.doc.changeTrackingMode = "Off";
      await expect(call(toolset.tools, "delete_paragraphs", { from: 2 })).rejects.toThrow(
        /in a table/
      );
      expect(word.doc.changeTrackingMode).toBe("Off");
    });

    it("never turns tracking on for reads", async () => {
      const word = createFakeWord({ paragraphs: ["a"] });
      let seen = "";
      const spy = createWordToolset(async (batch) =>
        word.run(async (context) => {
          const result = await batch(context);
          seen = word.doc.changeTrackingMode;
          return result;
        })
      );
      spy.trackChanges!.setEnabled(true);
      await call(spy.tools, "get_outline");
      expect(seen).toBe("Off");
    });

    /** Paragraph count, texts and note of read_paragraphs over the whole document. */
    const readAll = async (tools: AnyToolSpec[]) => {
      const result = (await call(tools, "read_paragraphs", { from: 1 })) as {
        paragraphCount: number;
        paragraphs: Array<{ text: string }>;
        trackedChanges?: string;
      };
      return {
        count: result.paragraphCount,
        texts: result.paragraphs.map((paragraph) => paragraph.text),
        note: result.trackedChanges,
      };
    };

    it("reads the document as if pending tracked changes were accepted", async () => {
      // The steps of a run in Word that showed deleted text and paragraphs to the model.
      const word = createFakeWord({ paragraphs: ["One,", "Two,", "Three,", "Four,", "Five."] });
      const toolset = createWordToolset(word.run, () => true);
      toolset.trackChanges!.setEnabled(true);
      const { tools } = toolset;

      await call(tools, "delete_paragraphs", { from: 2 });
      // Word keeps the deleted paragraph until someone accepts the change.
      expect(word.texts()).toEqual(["One,", "Two,", "Three,", "Four,", "Five."]);
      expect(await readAll(tools)).toEqual({
        count: 4,
        texts: ["One,", "Three,", "Four,", "Five."],
        note: expect.stringContaining("as if every change were accepted"),
      });

      await call(tools, "replace_paragraphs", { from: 2, markdown: "New three" });
      expect((await readAll(tools)).texts).toEqual(["One,", "New three", "Four,", "Five."]);

      expect(await call(tools, "replace_text", { find: "Four", replace: "4" })).toEqual({
        replaced: 1,
      });
      expect(word.texts()).toContain("4Four,");
      expect((await readAll(tools)).texts).toEqual(["One,", "New three", "4,", "Five."]);

      // Find also matches deleted text; no tool counts those matches.
      expect(await call(tools, "search_text", { text: "Two" })).toMatchObject({ count: 0 });
      expect(await call(tools, "search_text", { text: "Four" })).toMatchObject({ count: 0 });
      expect(await call(tools, "search_text", { text: "4" })).toMatchObject({
        count: 1,
        matches: [{ occurrence: 1, paragraph: 3, before: "", match: "4", after: "," }],
      });
      const replace = byName(tools, "replace_text");
      await expect(
        replace.preview!(replace.parse({ find: "Four", replace: "IV" }))
      ).rejects.toThrow(/does not appear/);

      // Edits use the numbers the model read.
      const comment = byName(tools, "add_comment");
      expect(await comment.preview!(comment.parse({ text: "Check", paragraph: 3 }))).toMatchObject({
        target: 'Paragraph 3: "4,"',
      });
      expect(await call(tools, "get_outline")).toMatchObject({ paragraphCount: 4 });
      expect(await call(tools, "get_document_text")).toMatchObject({
        text: "One,\rNew three\r4,\rFive.",
        totalChars: 23,
        trackedChanges: expect.any(String),
      });

      word.select("4Four");
      expect(await call(tools, "get_selection")).toMatchObject({ text: "4" });
      // Word body order: One, Two (deleted), Three (deleted), New three, 4Four, Five.
      word.select({ paragraphs: [0, 3] });
      const selection = byName(tools, "replace_selection");
      expect(await selection.preview!(selection.parse({ markdown: "# Title" }))).toMatchObject({
        target: "The 2 paragraphs the selection touches",
        current: "One,\nNew three",
      });
    });

    it("leaves out an empty paragraph whose deletion is pending when Word can tell", async () => {
      const make = () => createFakeWord({ paragraphs: ["One", "", "Two"] });
      const word = make();
      const toolset = createWordToolset(word.run, () => true);
      toolset.trackChanges!.setEnabled(true);
      await call(toolset.tools, "delete_paragraphs", { from: 2 });
      expect((await readAll(toolset.tools)).texts).toEqual(["One", "Two"]);

      // Before WordApi 1.6 only text tells a deleted paragraph: an empty one stays numbered.
      const older = make();
      const olderToolset = createWordToolset(older.run, (_set, version) => Number(version) < 1.6);
      olderToolset.trackChanges!.setEnabled(true);
      await call(olderToolset.tools, "delete_paragraphs", { from: 1, to: 2 });
      expect((await readAll(olderToolset.tools)).texts).toEqual(["", "Two"]);
    });

    it("reads a document without tracked deletions as before", async () => {
      const word = createFakeWord({ paragraphs: ["One", "Two"], selection: "Two" });
      const { tools } = createWordToolset(word.run, () => true);
      expect(await readAll(tools)).toEqual({ count: 2, texts: ["One", "Two"], note: undefined });
      expect(await call(tools, "search_text", { text: "One" })).toMatchObject({ count: 1 });
      expect(await call(tools, "get_document_text")).toEqual({
        text: "One\rTwo",
        totalChars: 7,
        truncated: false,
      });
      expect(await call(tools, "get_selection")).toEqual({ text: "Two" });
      expect(word.doc.reviewedReads).toBe(0);

      // Without WordApi 1.4 there is no reviewed text to read: the tools read Word's text.
      word.doc.changeTrackingMode = "TrackAll";
      word.doc.paragraphs()[0].delete();
      const older = createWordToolset(word.run).tools;
      expect((await readAll(older)).texts).toEqual(["One", "Two"]);
      expect(word.doc.reviewedReads).toBe(0);
    });
  });

  describe("comments", () => {
    it("adds a comment on an occurrence of a text or on a paragraph", async () => {
      const word = createFakeWord({
        paragraphs: ["Revenue rose.", "Revenue fell, then revenue rose."],
      });
      const { tools } = createWordToolset(word.run);
      const add = byName(tools, "add_comment");
      const onText = add.parse({ text: "Source?", find: "revenue", occurrence: 2 });
      expect(await add.preview!(onText)).toEqual({
        action: "Add comment",
        target: '"revenue" (occurrence 2 of 3)',
        content: "Source?",
      });
      expect(await add.execute(onText)).toEqual({ commented: '"revenue" (occurrence 2 of 3)' });
      await call(tools, "add_comment", { text: "Too short", paragraph: 1 });
      expect(word.doc.comments.map((c) => [c.content, c.range.start.text, c.range.text])).toEqual([
        ["Source?", "Revenue fell, then revenue rose.", "Revenue"],
        ["Too short", "Revenue rose.", "Revenue rose."],
      ]);
    });

    it("checks the anchor before asking the user", async () => {
      const word = createFakeWord({ paragraphs: ["Only once."] });
      const add = byName(createWordToolset(word.run).tools, "add_comment");
      expect(() => add.parse({ text: "x" })).toThrow(/either "find"/);
      expect(() => add.parse({ text: "x", find: "a", paragraph: 1 })).toThrow(/either "find"/);
      await expect(
        add.preview!(add.parse({ text: "x", find: "once", occurrence: 2 }))
      ).rejects.toThrow(/appears 1 time; there is no occurrence 2/);
      await expect(add.preview!(add.parse({ text: "x", find: "never" }))).rejects.toThrow(
        /does not appear/
      );
      await expect(add.preview!(add.parse({ text: "x", paragraph: 5 }))).rejects.toThrow(
        /has 1 paragraph/
      );
    });

    it("lists comments with the commented text and replies", async () => {
      const word = createFakeWord({ paragraphs: ["Budget for 2027 is final."] });
      const { tools } = createWordToolset(word.run);
      await call(tools, "add_comment", { text: "Is it?", find: "final" });
      word.doc.comments[0].replyItems.push({ content: "Yes, signed off.", authorName: "Sam" });
      word.doc.comments[0].resolved = true;
      expect(await call(tools, "list_comments")).toEqual({
        count: 1,
        comments: [
          {
            id: "c1",
            author: "OpenPane user",
            date: "2026-12-01T09:30:00.000Z",
            resolved: true,
            text: "Is it?",
            commentedText: "final",
            replies: [{ author: "Sam", text: "Yes, signed off." }],
          },
        ],
      });
    });
  });

  describe("formatting", () => {
    it("applies built-in styles by name, in any case, and other styles of the document", async () => {
      const word = createFakeWord({ paragraphs: ["Intro", "Body", { table: [["cell"]] }] });
      const { tools } = createWordToolset(word.run);
      const style = byName(tools, "set_paragraph_style");
      expect(await style.preview!(style.parse({ from: 1, to: 2, style: "heading2" }))).toEqual({
        action: "Set paragraph style",
        target: "Paragraphs 1 to 2",
        content: "heading2",
        note: "Text: Intro\nBody",
      });
      expect(
        await call(tools, "set_paragraph_style", { from: 1, to: 2, style: "heading2" })
      ).toEqual({
        styled: "Paragraphs 1 to 2",
        style: "Heading2",
      });
      await call(tools, "set_paragraph_style", { from: 3, style: "Corporate Table Text" });
      expect(word.describe()).toEqual([
        "Heading 2: Intro",
        "Heading 2: Body",
        "table(Other, header 0): cell",
        "Normal: ",
      ]);
      expect(word.doc.paragraphs()[2].style).toBe("Corporate Table Text");
      await expect(
        call(tools, "set_paragraph_style", { from: 9, style: "Normal" })
      ).rejects.toThrow(/does not exist/);
    });

    it("formats every occurrence of a text, or only one", async () => {
      const word = createFakeWord({ paragraphs: ["Risk: low. Risk: high."] });
      const { tools } = createWordToolset(word.run);
      const format = byName(tools, "format_text");
      const all = format.parse({ find: "Risk", bold: true, color: "#c00000" });
      expect(await format.preview!(all)).toEqual({
        action: "Format text",
        target: 'All 2 occurrences of "Risk"',
        content: "bold, colour #C00000",
      });
      await format.execute(all);
      const one = format.parse({ find: "high", occurrence: 1, highlight: "yellow", italic: false });
      expect((await format.preview!(one)).target).toBe('"high" (occurrence 1 of 1)');
      await format.execute(one);
      expect(runsOf(word, 0)).toEqual([
        { text: "Risk", bold: true, color: "#C00000" },
        { text: ": low. " },
        { text: "Risk", bold: true, color: "#C00000" },
        { text: ": " },
        { text: "high", highlightColor: "#FFFF00", italic: false },
        { text: "." },
      ]);
    });

    it("formats whole paragraphs and removes a highlight", async () => {
      const word = createFakeWord({ paragraphs: ["One", "Two", "Three"] });
      word.doc.paragraphs()[1].format(0, 3, { highlightColor: "#FFFF00" });
      const { tools } = createWordToolset(word.run);
      expect(
        await call(tools, "format_text", {
          from: 2,
          to: 3,
          underline: true,
          strikethrough: true,
          highlight: "none",
        })
      ).toEqual({
        formatted: 'Paragraphs 2 to 3: "Two Three"',
        format: "underlined, struck through, no highlight",
      });
      expect(runsOf(word, 1)).toEqual([
        { text: "Two", highlightColor: null, underline: "Single", strikeThrough: true },
      ]);
      expect(runsOf(word, 0)).toEqual([{ text: "One" }]);
    });

    it("validates the target and the formats", () => {
      const format = byName(
        createWordToolset(createFakeWord({ paragraphs: ["a"] }).run).tools,
        "format_text"
      );
      expect(() => format.parse({ bold: true })).toThrow(/either "find"/);
      expect(() => format.parse({ find: "a", from: 1, bold: true })).toThrow(/either "find"/);
      expect(() => format.parse({ find: "a" })).toThrow(/at least one format/);
      expect(() => format.parse({ find: "a", color: "red" })).toThrow(/hex colour/);
      expect(() => format.parse({ find: "a", highlight: "orange" })).toThrow(/must be one of/);
      expect(() => format.parse({ find: "a", bold: "yes" })).toThrow(ToolArgumentError);
    });
  });

  describe("replace_selection", () => {
    it("replaces selected words in place, with inline formatting", async () => {
      const word = createFakeWord({ paragraphs: ["Hello world, bye"], selection: "world" });
      word.doc.paragraphs()[0].format(6, 11, { italic: true });
      const replace = byName(createWordToolset(word.run).tools, "replace_selection");
      const args = replace.parse({ markdown: "**dear** [friend](https://example.com)" });
      expect(await replace.preview!(args)).toEqual({
        action: "Replace selection",
        target: "Current selection",
        content: "**dear** [friend](https://example.com)",
        current: "world",
      });
      await replace.execute(args);
      expect(word.texts()).toEqual(["Hello dear friend, bye"]);
      // The new words keep the italic of the replaced text and add their own formatting.
      expect(runsOf(word, 0)).toEqual([
        { text: "Hello " },
        { text: "dear", italic: true, bold: true },
        { text: " ", italic: true },
        { text: "friend", italic: true, hyperlink: "https://example.com" },
        { text: ", bye" },
      ]);
    });

    it("inserts inline text at the cursor and deletes the selection for empty Markdown", async () => {
      const word = createFakeWord({
        paragraphs: ["Hello world"],
        selection: { cursorIn: 0, offset: 5 },
      });
      const { tools } = createWordToolset(word.run);
      const preview = await byName(tools, "replace_selection").preview!({
        markdown: ",",
        blocks: parseMarkdown(","),
      });
      expect(preview).toMatchObject({ target: "Cursor position (nothing selected)" });
      expect(preview.current).toBeUndefined();
      await call(tools, "replace_selection", { markdown: "," });
      expect(word.texts()).toEqual(["Hello, world"]);
      word.select("world");
      await call(tools, "replace_selection", { markdown: "" });
      expect(word.texts()).toEqual(["Hello, "]);
    });

    it("replaces the paragraphs the selection touches with block content", async () => {
      const word = createFakeWord({
        paragraphs: ["Intro", "Old one", "Old two", "Outro"],
        selection: { paragraphs: [1, 2] },
      });
      const replace = byName(createWordToolset(word.run).tools, "replace_selection");
      const args = replace.parse({ markdown: "## New\n\n- a\n- b" });
      expect(await replace.preview!(args)).toEqual({
        action: "Replace selection",
        target: "The 2 paragraphs the selection touches",
        content: "## New\n\n- a\n- b",
        current: "Old one\nOld two",
      });
      expect(await replace.execute(args)).toEqual({
        replaced: "2 paragraphs",
        written: { paragraphs: 3, tables: 0 },
      });
      expect(word.describe()).toEqual([
        "Normal: Intro",
        "Heading 2: New",
        "List Paragraph [list 1.0]: a",
        "List Paragraph [list 1.0]: b",
        "Normal: Outro",
      ]);
    });

    it("fills an empty paragraph at the cursor, or writes after a paragraph with text", async () => {
      const word = createFakeWord({ paragraphs: ["Title", "", "End"], selection: { cursorIn: 1 } });
      const { tools } = createWordToolset(word.run);
      const replace = byName(tools, "replace_selection");
      expect((await replace.preview!(replace.parse({ markdown: "# A\n\nB" }))).target).toBe(
        "The empty paragraph with the cursor"
      );
      await call(tools, "replace_selection", { markdown: "# A\n\nB" });
      expect(word.describe()).toEqual([
        "Normal: Title",
        "Heading 1: A",
        "Normal: B",
        "Normal: End",
      ]);

      word.select({ cursorIn: 0, offset: 2 });
      expect((await replace.preview!(replace.parse({ markdown: "- x\n- y" }))).target).toBe(
        "After the paragraph with the cursor"
      );
      await call(tools, "replace_selection", { markdown: "- x\n- y" });
      expect(word.texts()).toEqual(["Title", "x", "y", "A", "B", "End"]);
    });

    it("refuses block content inside a table", async () => {
      const word = createFakeWord({ paragraphs: [{ table: [["a", "b"]] }], selection: "a" });
      const { tools } = createWordToolset(word.run);
      await expect(call(tools, "replace_selection", { markdown: "- x\n- y" })).rejects.toThrow(
        /in a table/
      );
      await call(tools, "replace_selection", { markdown: "**z**" });
      expect(word.texts()).toEqual(["z", "b", ""]);
    });
  });

  describe("insert_content", () => {
    it("writes headings, paragraphs, quotes and code with Word styles", async () => {
      const word = createFakeWord({ paragraphs: ["A"], selection: "A" });
      const { tools } = createWordToolset(word.run);
      const result = await call(tools, "insert_content", {
        markdown: "# Title\n\nSome **bold** text.\n\n> Quoted\n\n```\nx = 1\n```",
        location: "end",
      });
      expect(result).toEqual({
        inserted: "End of the document",
        written: { paragraphs: 4, tables: 0 },
      });
      expect(word.describe()).toEqual([
        "Normal: A",
        "Heading 1: Title",
        "Normal: Some bold text.",
        "Quote: Quoted",
        "No Spacing: x = 1",
      ]);
      expect(runsOf(word, 2)).toEqual([
        { text: "Some " },
        { text: "bold", bold: true },
        { text: " text." },
      ]);
      expect(runsOf(word, 4)).toEqual([{ text: "x = 1", name: "Consolas" }]);
    });

    it("sets the style of every new paragraph instead of copying the one before", async () => {
      const word = createFakeWord({
        paragraphs: [{ text: "Heading", style: "Heading1" }],
        selection: "Heading",
      });
      await call(createWordToolset(word.run).tools, "insert_content", {
        markdown: "Body text",
        location: "afterSelection",
      });
      expect(word.describe()).toEqual(["Heading 1: Heading", "Normal: Body text"]);
    });

    it("does not add new content to a list it follows", async () => {
      const word = createFakeWord({
        paragraphs: [{ text: "item", style: "ListParagraph", list: { id: 7 } }, "After"],
        selection: "item",
      });
      const { tools } = createWordToolset(word.run);
      await call(tools, "insert_content", { markdown: "Plain", location: "afterSelection" });
      await call(tools, "insert_content", {
        markdown: "1. one\n2. two",
        location: "afterSelection",
      });
      expect(word.describe()).toEqual([
        "List Paragraph [list 7.0]: item",
        "List Paragraph [list 8.0]: one",
        "List Paragraph [list 8.0]: two",
        "Normal: Plain",
        "Normal: After",
      ]);
    });

    it("builds nested lists with bullet and numbering per level", async () => {
      const word = createFakeWord({ paragraphs: ["A"] });
      await call(createWordToolset(word.run).tools, "insert_content", {
        markdown: "3. three\n4. four\n   - sub\n   - sub 2\n5. five",
        location: "end",
      });
      const list = word.doc.lists.get(1)!;
      expect(list.levels).toEqual({ 0: "number:Arabic:0.", 1: "bullet:Hollow" });
      expect(list.starts).toEqual({ 0: 3 });
      const markers = word.doc
        .paragraphs()
        .slice(1)
        .map((p) => `${p.listItemOrNullObject.listString} ${p.text} (${p.level})`);
      expect(markers).toEqual([
        "3. three (0)",
        "4. four (0)",
        "• sub (1)",
        "• sub 2 (1)",
        "5. five (0)",
      ]);
    });

    it("writes tables with a header row and keeps consecutive tables apart", async () => {
      const word = createFakeWord({
        paragraphs: [{ text: "Results", style: "Heading2" }],
        selection: "Results",
      });
      await call(createWordToolset(word.run).tools, "insert_content", {
        markdown: "| Name | Qty |\n|---|---|\n| Pens | 4 |\n\n| Other |\n|---|\n| x |\n\nAfter",
        location: "afterSelection",
      });
      expect(word.describe()).toEqual([
        "Heading 2: Results",
        "table(TableGrid, header 1, bold): Name | Qty / Pens | 4",
        "Normal: ",
        "table(TableGrid, header 1, bold): Other / x",
        "Normal: After",
        "Normal: ", // Word keeps a paragraph after a table that ends the document
      ]);
      // Cells do not keep the heading style of the paragraph the table follows.
      expect(
        word.doc
          .paragraphs()
          .filter((p) => p.table)
          .every((p) => p.styleBuiltIn === "Normal")
      ).toBe(true);
    });

    it("puts a table after a list before a paragraph that the next block reuses", async () => {
      const word = createFakeWord({ paragraphs: ["A", "Z"], selection: "A" });
      await call(createWordToolset(word.run).tools, "insert_content", {
        markdown: "- item\n\n| x |\n|---|\n| 1 |\n\nAfter the table",
        location: "afterSelection",
      });
      expect(word.describe()).toEqual([
        "Normal: A",
        "List Paragraph [list 1.0]: item",
        "table(TableGrid, header 1, bold): x / 1",
        "Normal: After the table",
        "Normal: Z",
      ]);
    });

    it("inserts at the start, and after a table when the selection is in one", async () => {
      const word = createFakeWord({
        paragraphs: [{ table: [["cell"]] }, "Last"],
        selection: "cell",
      });
      const { tools } = createWordToolset(word.run);
      await call(tools, "insert_content", { markdown: "| h |\n|---|\n| v |", location: "start" });
      await call(tools, "insert_content", { markdown: "Below", location: "afterSelection" });
      expect(word.describe()).toEqual([
        "table(TableGrid, header 1, bold): h / v",
        "table(Other, header 0): cell",
        "Normal: Below",
        "Normal: Last",
      ]);
    });

    it("validates its arguments and previews the location", async () => {
      const insert = byName(
        createWordToolset(createFakeWord({ paragraphs: [] }).run).tools,
        "insert_content"
      );
      expect(() => insert.parse({ markdown: "x", location: "middle" })).toThrow(ToolArgumentError);
      expect(() => insert.parse({ markdown: "  ", location: "end" })).toThrow(ToolArgumentError);
      expect(() => insert.parse({ markdown: "---", location: "end" })).toThrow(/no content/);
      expect(
        await insert.preview!(insert.parse({ markdown: "x", location: "afterSelection" }))
      ).toEqual({
        action: "Insert content",
        target: "After the paragraph with the selection",
        content: "x",
      });
    });
  });
});

describe("PowerPoint tools", () => {
  const supports =
    (...versions: string[]) =>
    (set: string, version: string) =>
      set === "PowerPointApi" && versions.includes(version);

  it("declares the expected tools and their API sets", () => {
    const { tools } = createPowerPointToolset(createFakePowerPoint().run);
    expectToolset(
      tools,
      ["get_selected_slide_text", "list_slides", "read_slide", "list_layouts"],
      [
        "add_slides",
        "add_text_box",
        "set_shape_text",
        "format_shape_text",
        "delete_shape",
        "delete_slides",
      ]
    );
    expect(byName(tools, "get_selected_slide_text").requires).toEqual({
      set: "PowerPointApi",
      version: "1.5",
    });
    for (const tool of tools.filter((t) => t.name !== "get_selected_slide_text")) {
      expect(tool.requires).toEqual({ set: "PowerPointApi", version: "1.4" });
    }
  });

  it("reads the selected slide text and lists slides with their layout", async () => {
    const ppt = createFakePowerPoint();
    const { tools, readSelection } = createPowerPointToolset(ppt.run);
    expect(await call(tools, "get_selected_slide_text")).toEqual({
      slides: [
        {
          slideIndex: 2,
          shapes: [
            { name: "Title 1", text: "Agenda" },
            { name: "Content 2", text: "Revenue\nCosts" },
          ],
        },
      ],
    });
    expect(await call(tools, "list_slides")).toEqual({
      count: 2,
      slides: [
        { slideIndex: 1, layout: "Title Slide", text: "Quarterly review" },
        { slideIndex: 2, layout: "Title and Content", text: "Agenda | Revenue Costs" },
      ],
    });
    expect(await readSelection()).toBe("Slide 2 text:\nAgenda\nRevenue\nCosts");
  });

  it("reads every shape of a slide with its role, position and text", async () => {
    const ppt = createFakePowerPoint();
    const { tools } = createPowerPointToolset(ppt.run);
    const [title, picture] = ppt.slides[0].shapeItems;
    expect(await call(tools, "read_slide", { slideIndex: 1 })).toEqual({
      slideIndex: 1,
      layout: "Title Slide",
      shapes: [
        {
          id: title.id,
          name: "Title 1",
          type: "Placeholder",
          left: 120,
          top: 140,
          width: 720,
          height: 120,
          text: "Quarterly review",
          role: "title",
        },
        {
          id: "pic",
          name: "Picture 2",
          type: "Image",
          left: 600,
          top: 300,
          width: 200,
          height: 150,
        },
      ],
    });
    expect(picture.id).toBe("pic");
    const typed = createPowerPointToolset(ppt.run, supports("1.8")).tools;
    const slide2 = (await call(typed, "read_slide", { slideIndex: 2 })) as {
      shapes: Array<Record<string, unknown>>;
    };
    expect(slide2.shapes.map((s) => [s.name, s.placeholder, s.role])).toEqual([
      ["Title 1", "Title", "title"],
      ["Content 2", "Body", "body"],
    ]);
    await expect(call(tools, "read_slide", { slideIndex: 3 })).rejects.toThrow(
      /no slide 3; the presentation has 2 slides/
    );
  });

  it("replaces a shape's text with bullets and bold, and shows the current text", async () => {
    const ppt = createFakePowerPoint();
    const { tools } = createPowerPointToolset(ppt.run);
    const body = ppt.slides[1].shapeItems[1];
    const set = byName(tools, "set_shape_text");
    const args = set.parse({
      slideIndex: 2,
      shapeId: body.id,
      text: "Intro line\n- **Growth** up\n  - in EMEA\n1. First",
    });
    expect(await set.preview!(args)).toEqual({
      action: "Replace shape text",
      target: 'Slide 2, shape "Content 2"',
      content: "Intro line\n- **Growth** up\n  - in EMEA\n1. First",
      current: "Revenue\nCosts",
      basis: `slide s2, shape ${body.id}`,
    });
    expect(await set.execute(args)).toEqual({ replaced: 'Slide 2, shape "Content 2"' });
    const frame = ppt.frame(1, "Content 2");
    // Without PowerPointApi 1.10, sub-bullets stay at the top level.
    expect(frame.describe()).toEqual([
      "-0 Intro line",
      "•0 Growth up",
      "•0 in EMEA",
      "-0 1. First",
    ]);
    expect(frame.formatted("bold")).toEqual(["Growth"]);
  });

  it("sets sub-bullet levels from the level PowerPoint reports for top-level text", async () => {
    const ppt = createFakePowerPoint({ baseLevel: 1 });
    const { tools } = createPowerPointToolset(ppt.run, supports("1.10"));
    const body = ppt.slides[1].shapeItems[1];
    await call(tools, "set_shape_text", {
      slideIndex: 2,
      shapeId: body.id,
      text: "- a\n  - b\n    - c\n- d",
    });
    expect(ppt.frame(1, "Content 2").describe()).toEqual(["•1 a", "•2 b", "•3 c", "•1 d"]);
  });

  it("refuses unknown shapes and shapes without text", async () => {
    const { tools } = createPowerPointToolset(createFakePowerPoint().run);
    const set = byName(tools, "set_shape_text");
    await expect(
      set.preview!(set.parse({ slideIndex: 1, shapeId: "nope", text: "x" }))
    ).rejects.toThrow(/no shape with id "nope". Call read_slide/);
    await expect(
      set.preview!(set.parse({ slideIndex: 1, shapeId: "pic", text: "x" }))
    ).rejects.toThrow(/cannot hold text/);
  });

  it("deletes a shape and slides after showing what goes", async () => {
    const ppt = createFakePowerPoint();
    const { tools } = createPowerPointToolset(ppt.run);
    const removeShape = byName(tools, "delete_shape");
    expect(
      await removeShape.preview!(removeShape.parse({ slideIndex: 1, shapeId: "pic" }))
    ).toEqual({
      action: "Delete shape",
      target: 'Slide 1, shape "Picture 2"',
      content: "",
      current: "(Image, no text)",
      basis: "slide s1, shape pic",
    });
    await removeShape.execute(removeShape.parse({ slideIndex: 1, shapeId: "pic" }));
    expect(ppt.slides[0].shapeItems.map((s) => s.name)).toEqual(["Title 1"]);

    const removeSlides = byName(tools, "delete_slides");
    expect(await removeSlides.preview!(removeSlides.parse({ from: 1, to: 2 }))).toEqual({
      action: "Delete slides",
      target: "Slides 1 to 2",
      content: "",
      current: "Slide 1: Quarterly review\nSlide 2: Agenda | Revenue Costs",
      basis: "slides s1, s2",
    });
    expect(await call(tools, "delete_slides", { from: 2 })).toEqual({
      deleted: "1 slide",
      slideCount: 1,
    });
    expect(ppt.slides.map((s) => s.id)).toEqual(["s1"]);
    await expect(call(tools, "delete_slides", { from: 1, to: 3 })).rejects.toThrow(/no slide 3/);
    expect(() => removeSlides.parse({ from: 2, to: 1 })).toThrow(ToolArgumentError);
  });

  it("lists the template's layouts with their placeholders and use", async () => {
    const expected = {
      layouts: [
        { name: "Title Slide", title: true, body: "subtitle", usedBy: 1 },
        { name: "Title and Content", title: true, body: "body", usedBy: 1 },
        { name: "Title Only", title: true, body: "none", usedBy: 0 },
        { name: "Blank", title: false, body: "none", usedBy: 0 },
      ],
    };
    // Same answer from placeholder types (1.8) and from position and size.
    for (const isSupported of [undefined, supports("1.8")]) {
      const { tools } = createPowerPointToolset(createFakePowerPoint().run, isSupported);
      expect(await call(tools, "list_layouts")).toEqual(expected);
    }
  });

  it("adds slides from the deck's layouts and fills their placeholders", async () => {
    const ppt = createFakePowerPoint();
    const { tools } = createPowerPointToolset(ppt.run);
    const add = byName(tools, "add_slides");
    const args = add.parse({
      slides: [
        { title: "Next steps", body: "- Hire\n- **Ship**" },
        { title: "Questions?" },
        { layout: "title slide", title: "Thanks", body: "The team" },
      ],
    });
    expect(add.parameters.properties).not.toHaveProperty("afterSlide");
    expect(await add.preview!(args)).toEqual({
      action: "Add slides",
      target: "3 new slides at the end of the presentation",
      content:
        "Slide 3 (Title and Content)\nNext steps\n- Hire\n- **Ship**\n\nSlide 4 (Title Only)\nQuestions?\n\nSlide 5 (Title Slide)\nThanks\nThe team",
    });
    const result = (await add.execute(args)) as { slides: Array<Record<string, unknown>> };
    expect(ppt.slides.map((slide) => slide.layout.name)).toEqual([
      "Title Slide",
      "Title and Content",
      "Title and Content",
      "Title Only",
      "Title Slide",
    ]);
    const [content, titleOnly, closing] = ppt.slides.slice(2);
    expect(result).toEqual({
      added: "3 slides",
      slides: [
        {
          slideIndex: 3,
          layout: "Title and Content",
          titleShapeId: content.shapeItems[0].id,
          bodyShapeId: content.shapeItems[1].id,
        },
        { slideIndex: 4, layout: "Title Only", titleShapeId: titleOnly.shapeItems[0].id },
        {
          slideIndex: 5,
          layout: "Title Slide",
          titleShapeId: closing.shapeItems[0].id,
          bodyShapeId: closing.shapeItems[1].id,
        },
      ],
    });
    expect(content.shapeItems[0].textFrame.text).toBe("Next steps");
    expect(content.shapeItems[1].textFrame.describe()).toEqual(["•0 Hire", "•0 Ship"]);
    expect(content.shapeItems[1].textFrame.formatted("bold")).toEqual(["Ship"]);
    expect(closing.shapeItems.map((shape) => shape.textFrame.text)).toEqual(["Thanks", "The team"]);
    expect(titleOnly.shapeItems.every((shape) => shape.type === "Placeholder")).toBe(true);
  });

  it("puts text in text boxes when the layout has no placeholder for it", async () => {
    const ppt = createFakePowerPoint();
    const { tools } = createPowerPointToolset(ppt.run);
    await call(tools, "add_slides", {
      slides: [{ layout: "Blank", title: "Big idea", body: "Detail" }],
    });
    const boxes = ppt.slides[2].shapeItems;
    expect(boxes.map((shape) => [shape.type, shape.textFrame.text])).toEqual([
      ["TextBox", "Big idea"],
      ["TextBox", "Detail"],
    ]);
    expect(boxes[0].textFrame.formatted("size", 32)).toEqual(["Big idea"]);
    expect(boxes[0].textFrame.formatted("bold")).toEqual(["Big idea"]);
    expect(boxes[1].textFrame.formatted("size", 20)).toEqual(["Detail"]);
  });

  it("places new slides after a given slide when PowerPoint can move slides", async () => {
    const ppt = createFakePowerPoint();
    const { tools } = createPowerPointToolset(ppt.run, supports("1.8"));
    const add = byName(tools, "add_slides");
    expect(add.parameters.properties).toHaveProperty("afterSlide");
    const args = add.parse({ afterSlide: 1, slides: [{ title: "A" }, { title: "B" }] });
    expect(await add.preview!(args)).toMatchObject({
      target: "2 new slides after slide 1",
      basis: "after slide s1",
    });
    const result = (await add.execute(args)) as { slides: Array<{ slideIndex: number }> };
    expect(result.slides.map((slide) => slide.slideIndex)).toEqual([2, 3]);
    expect(ppt.slides.map((slide) => slide.shapeItems[0].textFrame.text)).toEqual([
      "Quarterly review",
      "A",
      "B",
      "Agenda",
    ]);
    expect(
      (await add.preview!(add.parse({ afterSlide: 0, slides: [{ title: "C" }] }))).target
    ).toBe("1 new slide at the beginning of the presentation");
    await expect(
      call(tools, "add_slides", { afterSlide: 9, slides: [{ title: "C" }] })
    ).rejects.toThrow(/no slide 9/);
  });

  it("refuses unknown layouts and malformed slide lists", async () => {
    const { tools } = createPowerPointToolset(createFakePowerPoint().run);
    const add = byName(tools, "add_slides");
    await expect(
      add.preview!(add.parse({ slides: [{ layout: "Fancy", title: "x" }] }))
    ).rejects.toThrow(
      /no layout named "Fancy". Layouts: "Title Slide", "Title and Content", "Title Only", "Blank"/
    );
    expect(() => add.parse({ slides: [] })).toThrow(ToolArgumentError);
    expect(() => add.parse({ slides: [{}] })).toThrow(/needs a title, a body or a layout/);
    expect(() => add.parse({ slides: [{ title: 3 }] })).toThrow(
      /slides\[0\].title must be a string/
    );
    expect(() => add.parse({ slides: Array.from({ length: 21 }, () => ({ title: "x" })) })).toThrow(
      /At most 20/
    );
    expect(add.parse({ slides: [{ layout: "Blank" }] })).toEqual({
      slides: [{ layout: "Blank", title: "", body: "" }],
    });
  });

  it("adds a text box with bullets to an existing slide and refuses a missing one", async () => {
    const ppt = createFakePowerPoint();
    const { tools } = createPowerPointToolset(ppt.run);
    const addTextBox = byName(tools, "add_text_box");
    expect(await addTextBox.preview!(addTextBox.parse({ slideIndex: 1, text: "Note" }))).toEqual({
      action: "Add text box",
      target: "Slide 1, at left 60, top 120 (600 × 200 pt)",
      content: "Note",
      basis: "slide s1",
    });
    const result = (await call(tools, "add_text_box", {
      slideIndex: 1,
      text: "Key points\n- one\n- *two*",
    })) as {
      shapeId: string;
    };
    const box = ppt.slides[0].shapeItems.at(-1)!;
    expect(result).toEqual({ added: true, slideIndex: 1, shapeId: box.id });
    expect(box.textFrame.describe()).toEqual(["-0 Key points", "•0 one", "•0 two"]);
    expect(box.textFrame.formatted("italic")).toEqual(["two"]);
    await expect(call(tools, "add_text_box", { slideIndex: 9, text: "x" })).rejects.toThrow(
      /no slide 9/
    );
    expect(() => addTextBox.parse({ slideIndex: 0, text: "x" })).toThrow(ToolArgumentError);
    expect(() => addTextBox.parse({ slideIndex: 1, text: "  " })).toThrow(ToolArgumentError);
  });
  it("tells a slide that moved from the one the user approved, even when the card reads the same", async () => {
    const ppt = createFakePowerPoint();
    const { tools } = createPowerPointToolset(ppt.run);
    const addTextBox = byName(tools, "add_text_box");
    const args = addTextBox.parse({ slideIndex: 1, text: "Note" });
    const approved = await addTextBox.preview!(args);
    await call(tools, "delete_slides", { from: 1 });
    const now = await addTextBox.preview!(args);
    expect(now.target).toBe(approved.target);
    expect(now.content).toBe(approved.content);
    expect(samePreview(now, approved)).toBe(false);
    expect(samePreview(await addTextBox.preview!(args), now)).toBe(true);
  });

  it("leaves the slides as they were when adding fails half way", async () => {
    const ppt = createFakePowerPoint();
    const { tools } = createPowerPointToolset(ppt.run, supports("1.8"));
    const describe = () =>
      ppt.slides.map((slide) => slide.shapeItems.map((shape) => shape.name).join(", "));
    const before = describe();

    // The slides are added, then filled, then moved: a failure at any step removes them all.
    ppt.failing.add("slide.moveTo");
    await expect(
      call(tools, "add_slides", { afterSlide: 1, slides: [{ title: "A" }, { title: "B" }] })
    ).rejects.toThrow(/refused/);
    expect(describe()).toEqual(before);
    ppt.failing.add("text");
    await expect(call(tools, "add_slides", { slides: [{ title: "C" }] })).rejects.toThrow(
      /refused/
    );
    expect(describe()).toEqual(before);

    // A text box whose text cannot be written is not left empty on the slide.
    await expect(call(tools, "add_text_box", { slideIndex: 1, text: "Note" })).rejects.toThrow(
      /refused/
    );
    expect(describe()).toEqual(before);
  });

  it("places a text box where it is asked to", async () => {
    const ppt = createFakePowerPoint();
    const { tools } = createPowerPointToolset(ppt.run);
    const addTextBox = byName(tools, "add_text_box");
    const args = addTextBox.parse({
      slideIndex: 2,
      text: "Source: survey",
      left: 40,
      top: 480,
      width: 300.5,
    });
    expect((await addTextBox.preview!(args)).target).toBe(
      "Slide 2, at left 40, top 480 (300.5 × 200 pt)"
    );
    await addTextBox.execute(args);
    const box = ppt.slides[1].shapeItems.at(-1)!;
    expect([box.left, box.top, box.width, box.height]).toEqual([40, 480, 300.5, 200]);
    expect(() => addTextBox.parse({ slideIndex: 1, text: "x", width: 0 })).toThrow(
      /"width" must be a number from 1/
    );
    expect(() => addTextBox.parse({ slideIndex: 1, text: "x", left: "10" })).toThrow(
      ToolArgumentError
    );
  });

  it("formats a whole shape or the occurrences of a text in it", async () => {
    const ppt = createFakePowerPoint();
    const { tools } = createPowerPointToolset(ppt.run);
    const body = ppt.slides[1].shapeItems[1];
    body.textFrame.setText("Revenue grew\nCosts fell, revenue held");
    const format = byName(tools, "format_shape_text");

    const whole = format.parse({
      slideIndex: 2,
      shapeId: body.id,
      size: 24,
      align: "center",
      underline: false,
    });
    expect(await format.preview!(whole)).toEqual({
      action: "Format text",
      target: 'Slide 2, shape "Content 2"',
      content: "not underlined, 24 pt, centred",
      current: "Revenue grew\nCosts fell, revenue held",
      basis: `slide s2, shape ${body.id}`,
    });
    await format.execute(whole);
    expect(body.textFrame.formatted("size", 24)).toEqual([
      "Revenue grew\nCosts fell, revenue held",
    ]);
    expect(body.textFrame.formatted("underline", "None")).toHaveLength(1);
    expect(body.textFrame.paragraphs.map((p) => p.align)).toEqual(["Center", "Center"]);

    const all = format.parse({
      slideIndex: 2,
      shapeId: body.id,
      find: "revenue",
      bold: true,
      color: "#c00000",
    });
    expect((await format.preview!(all)).target).toBe(
      'Slide 2, shape "Content 2", "revenue" (all 2 occurrences)'
    );
    expect(await format.execute(all)).toEqual({
      formatted: 'Slide 2, shape "Content 2", "revenue" (all 2 occurrences)',
      format: "bold, colour #C00000",
    });
    expect(body.textFrame.formatted("bold")).toEqual(["Revenue", "revenue"]);
    expect(body.textFrame.formatted("color", "#C00000")).toEqual(["Revenue", "revenue"]);

    await call(tools, "format_shape_text", {
      slideIndex: 2,
      shapeId: body.id,
      find: "revenue",
      matchCase: true,
      italic: true,
      font: "Georgia",
    });
    expect(body.textFrame.formatted("italic")).toEqual(["revenue"]);
    expect(body.textFrame.formatted("name", "Georgia")).toEqual(["revenue"]);

    await call(tools, "format_shape_text", {
      slideIndex: 2,
      shapeId: body.id,
      find: "Revenue",
      occurrence: 2,
      underline: true,
    });
    expect(body.textFrame.formatted("underline", "Single")).toEqual(["revenue"]);
  });

  it("refuses formats it cannot apply", async () => {
    const ppt = createFakePowerPoint();
    const { tools } = createPowerPointToolset(ppt.run);
    const format = byName(tools, "format_shape_text");
    const title = ppt.slides[1].shapeItems[0].id;
    expect(() => format.parse({ slideIndex: 2, shapeId: title })).toThrow(/at least one format/);
    expect(() => format.parse({ slideIndex: 2, shapeId: title, color: "red" })).toThrow(
      /hex colour/
    );
    expect(() => format.parse({ slideIndex: 2, shapeId: title, align: "middle" })).toThrow(
      /left, center, right, justify/
    );
    expect(() => format.parse({ slideIndex: 2, shapeId: title, size: 0 })).toThrow(
      /"size" must be a number from 1 to 400/
    );
    expect(() =>
      format.parse({ slideIndex: 2, shapeId: title, occurrence: 1, bold: true })
    ).toThrow(/needs "find"/);
    await expect(
      call(tools, "format_shape_text", {
        slideIndex: 2,
        shapeId: title,
        find: "Budget",
        bold: true,
      })
    ).rejects.toThrow(/does not contain "Budget"/);
    await expect(
      call(tools, "format_shape_text", {
        slideIndex: 2,
        shapeId: title,
        find: "Agenda",
        occurrence: 2,
        bold: true,
      })
    ).rejects.toThrow(/contains "Agenda" 1 time, not 2/);
    await expect(
      call(tools, "format_shape_text", { slideIndex: 1, shapeId: "pic", bold: true })
    ).rejects.toThrow(/cannot hold text/);
  });
});
