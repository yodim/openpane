/* global Word */

import {
  AnyToolSpec,
  HostToolset,
  Requirement,
  ToolArgumentError,
  clip,
  defineTool,
  optionalInteger,
  requireString,
  truncate,
} from "./common";
import { MarkdownBlock, isInlineContent, parseMarkdown } from "./markdown";
import { WriteAnchor, writeBlocks, writeInline } from "./wordWriter";

export type WordRun = <T>(batch: (context: Word.RequestContext) => Promise<T>) => Promise<T>;

export type ContentLocation = "start" | "end" | "afterSelection";

const LOCATIONS: ContentLocation[] = ["start", "end", "afterSelection"];
const DEFAULT_MAX_CHARS = 20000;
const LIMIT_MAX_CHARS = 200000;
const LOCATION_LABELS: Record<ContentLocation, string> = {
  start: "Start of the document",
  end: "End of the document",
  afterSelection: "After the paragraph with the selection",
};

/** Styles, lists and tables. */
const WORD_1_3: Requirement = { set: "WordApi", version: "1.3" };

const MARKDOWN_HELP =
  "Markdown: # to ###### headings, - or 1. lists (indent for sub-items), | tables |, > quotes, ``` code blocks, **bold**, *italic*, ~~strikethrough~~, `code` and [links](https://...). They become native Word headings, lists and tables.";

async function selectionText(run: WordRun): Promise<string> {
  return run(async (context) => {
    const selection = context.document.getSelection();
    selection.load("text");
    await context.sync();
    return selection.text;
  });
}

function parseContent(raw: Record<string, unknown>, options: { allowEmpty?: boolean } = {}) {
  const markdown = requireString(raw, "markdown", options);
  const blocks = parseMarkdown(markdown);
  if (blocks.length === 0 && !options.allowEmpty) {
    throw new ToolArgumentError('"markdown" has no content to write.');
  }
  return { markdown, blocks };
}

/** What replacing the selection with some content changes, worked out from the document. */
type SelectionTarget =
  /** The selected text (or the cursor position) inside its paragraph. */
  | { kind: "inline"; selection: Word.Range; current: string }
  /** Whole paragraphs: those the selection touches, or the empty one the cursor is in. */
  | { kind: "paragraphs"; paragraphs: Word.Paragraph[]; current: string }
  /** The cursor is in a paragraph with text and nothing is selected: insert after it. */
  | { kind: "after"; paragraph: Word.Paragraph };

async function resolveSelection(
  context: Word.RequestContext,
  blocks: MarkdownBlock[]
): Promise<SelectionTarget> {
  const selection = context.document.getSelection();
  selection.load("text");
  const paragraphs = context.document.getSelection().paragraphs;
  paragraphs.load("text,tableNestingLevel");
  await context.sync();
  if (blocks.length === 0 || isInlineContent(blocks)) {
    return { kind: "inline", selection, current: selection.text };
  }
  const items = paragraphs.items;
  if (items.some((paragraph) => paragraph.tableNestingLevel > 0)) {
    throw new Error(
      "The selection is in a table. Headings, lists, tables and several paragraphs cannot go in a table cell: write a single paragraph, or ask the user to select text outside the table."
    );
  }
  if (selection.text === "") {
    const paragraph = items[0];
    return paragraph.text.trim() === ""
      ? { kind: "paragraphs", paragraphs: [paragraph], current: "" }
      : { kind: "after", paragraph };
  }
  return {
    kind: "paragraphs",
    paragraphs: items,
    current: items.map((paragraph) => paragraph.text).join("\n"),
  };
}

function plural(count: number, word: string): string {
  return `${count} ${word}${count === 1 ? "" : "s"}`;
}

export function createWordTools(run: WordRun): AnyToolSpec[] {
  const getSelection = defineTool<Record<string, never>>({
    name: "get_selection",
    description:
      "Returns the text currently selected in the Word document (empty when nothing is selected).",
    parameters: { type: "object", properties: {}, additionalProperties: false },
    kind: "read",
    parse: () => ({}),
    execute: async () => ({ text: await selectionText(run) }),
  });

  const getDocumentText = defineTool<{ maxChars: number }>({
    name: "get_document_text",
    description: "Returns the plain text of the document body, cut to maxChars characters.",
    parameters: {
      type: "object",
      properties: {
        maxChars: {
          type: "integer",
          description: `Maximum number of characters to return (default ${DEFAULT_MAX_CHARS}).`,
          minimum: 1,
          maximum: LIMIT_MAX_CHARS,
        },
      },
      additionalProperties: false,
    },
    kind: "read",
    parse: (raw) => ({
      maxChars: optionalInteger(raw, "maxChars", 1, LIMIT_MAX_CHARS) ?? DEFAULT_MAX_CHARS,
    }),
    execute: ({ maxChars }) =>
      run(async (context) => {
        const body = context.document.body;
        body.load("text");
        await context.sync();
        const { text, truncated } = truncate(body.text, maxChars);
        return { text, totalChars: body.text.length, truncated };
      }),
  });

  const replaceSelection = defineTool<{ markdown: string; blocks: MarkdownBlock[] }>({
    name: "replace_selection",
    description: `Replaces the current selection. A single paragraph of text replaces the selected words in place and keeps the surrounding formatting. Headings, lists, tables or several paragraphs replace the whole paragraphs the selection touches (or are inserted after the cursor's paragraph when nothing is selected). ${MARKDOWN_HELP}`,
    parameters: {
      type: "object",
      properties: {
        markdown: { type: "string", description: "New content, in Markdown." },
      },
      required: ["markdown"],
      additionalProperties: false,
    },
    kind: "write",
    requires: WORD_1_3,
    parse: (raw) => parseContent(raw, { allowEmpty: true }),
    preview: ({ markdown, blocks }) =>
      run(async (context) => {
        const target = await resolveSelection(context, blocks);
        switch (target.kind) {
          case "inline":
            return {
              action: "Replace selection",
              target:
                target.current === "" ? "Cursor position (nothing selected)" : "Current selection",
              content: clip(markdown),
              ...(target.current === "" ? {} : { current: clip(target.current, 500) }),
            };
          case "paragraphs":
            return {
              action: "Replace selection",
              target:
                target.current === ""
                  ? "The empty paragraph with the cursor"
                  : `The ${plural(target.paragraphs.length, "paragraph")} the selection touches`,
              content: clip(markdown),
              ...(target.current === "" ? {} : { current: clip(target.current, 1000) }),
            };
          case "after":
            return {
              action: "Insert content",
              target: "After the paragraph with the cursor",
              content: clip(markdown),
            };
        }
      }),
    execute: ({ blocks }) =>
      run(async (context) => {
        const target = await resolveSelection(context, blocks);
        if (target.kind === "inline") {
          writeInline(target.selection, blocks.length === 0 ? [] : blockRunsOf(blocks[0]));
          await context.sync();
          return { replaced: "selection" };
        }
        const anchor =
          target.kind === "after"
            ? target.paragraph
            : target.paragraphs[target.paragraphs.length - 1];
        const written = await writeBlocks(context, blocks, {
          at: "afterParagraph",
          paragraph: anchor,
        });
        if (target.kind === "paragraphs") {
          for (const paragraph of target.paragraphs) paragraph.delete();
          await context.sync();
          return {
            replaced: plural(target.paragraphs.length, "paragraph"),
            written,
          };
        }
        return { inserted: "after the paragraph with the cursor", written };
      }),
  });

  const insertContent = defineTool<{
    markdown: string;
    blocks: MarkdownBlock[];
    location: ContentLocation;
  }>({
    name: "insert_content",
    description: `Inserts new content at the start or end of the document, or after the paragraph that holds the selection. ${MARKDOWN_HELP}`,
    parameters: {
      type: "object",
      properties: {
        markdown: { type: "string", description: "Content to insert, in Markdown." },
        location: {
          type: "string",
          enum: LOCATIONS,
          description: "Where to insert the content.",
        },
      },
      required: ["markdown", "location"],
      additionalProperties: false,
    },
    kind: "write",
    requires: WORD_1_3,
    parse: (raw) => {
      const location = raw.location;
      if (typeof location !== "string" || !LOCATIONS.includes(location as ContentLocation)) {
        throw new ToolArgumentError(`"location" must be one of ${LOCATIONS.join(", ")}.`);
      }
      return { ...parseContent(raw), location: location as ContentLocation };
    },
    preview: ({ markdown, location }) => ({
      action: "Insert content",
      target: LOCATION_LABELS[location],
      content: clip(markdown),
    }),
    execute: ({ blocks, location }) =>
      run(async (context) => {
        let anchor: WriteAnchor;
        if (location === "afterSelection") {
          const paragraph = context.document.getSelection().paragraphs.getLast();
          // eslint-disable-next-line office-addins/no-navigational-load -- a scalar property
          paragraph.load("tableNestingLevel");
          await context.sync();
          anchor =
            paragraph.tableNestingLevel > 0
              ? { at: "afterTable", table: paragraph.parentTable }
              : { at: "afterParagraph", paragraph };
        } else {
          anchor = { at: location };
        }
        const written = await writeBlocks(context, blocks, anchor);
        return { inserted: LOCATION_LABELS[location], written };
      }),
  });

  return [getSelection, getDocumentText, replaceSelection, insertContent];
}

function blockRunsOf(block: MarkdownBlock) {
  return block.type === "paragraph" ? block.runs : [];
}

export function createWordToolset(run: WordRun): HostToolset {
  return {
    hostName: "Word",
    tools: createWordTools(run),
    readSelection: async () => {
      const text = await selectionText(run);
      return text === "" ? "" : `Selected text:\n${text}`;
    },
  };
}
