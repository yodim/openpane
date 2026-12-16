/* global Word */

import {
  AnyToolSpec,
  HostToolset,
  Requirement,
  ToolArgumentError,
  clip,
  defineTool,
  optionalBoolean,
  optionalInteger,
  requireInteger,
  requireString,
  truncate,
} from "./common";
import { MarkdownBlock, isInlineContent, parseMarkdown } from "./markdown";
import {
  MAX_SEARCH_LENGTH,
  SearchOptions,
  findMatches,
  matchContext,
  toWordSearchText,
} from "./textSearch";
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
/** Tracked changes and comments. */
const WORD_1_4: Requirement = { set: "WordApi", version: "1.4" };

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

const HEADING_LEVELS: Record<string, number> = {
  Title: 0,
  Heading1: 1,
  Heading2: 2,
  Heading3: 3,
  Heading4: 4,
  Heading5: 5,
  Heading6: 6,
  Heading7: 7,
  Heading8: 8,
  Heading9: 9,
};
const MAX_OUTLINE_HEADINGS = 500;
const DEFAULT_READ_PARAGRAPHS = 50;
const MAX_READ_PARAGRAPHS = 200;
const MAX_READ_CHARS = 30000;

const PARAGRAPH_NUMBERS =
  "Paragraphs are numbered from 1 in document order, table cells included, as get_outline and read_paragraphs show them.";
const NUMBERS_SHIFT =
  "Paragraph numbers after the edit change: read them again before another edit, or edit from the end of the document backwards.";

/** Every paragraph of the body, table cells included, with the given properties loaded. */
async function loadParagraphs(
  context: Word.RequestContext,
  properties: string
): Promise<Word.Paragraph[]> {
  const paragraphs = context.document.body.paragraphs;
  paragraphs.load(properties);
  await context.sync();
  return paragraphs.items;
}

async function countParagraphs(context: Word.RequestContext): Promise<number> {
  return (await loadParagraphs(context, "$none")).length;
}

function parseRange(raw: Record<string, unknown>): { from: number; to: number } {
  const from = requireInteger(raw, "from", 1);
  const to = raw.to === undefined || raw.to === null ? from : requireInteger(raw, "to", 1);
  if (to < from) throw new ToolArgumentError('"to" must be greater than or equal to "from".');
  return { from, to };
}

const RANGE_PROPERTIES = {
  from: { type: "integer", minimum: 1, description: "First paragraph number." },
  to: {
    type: "integer",
    minimum: 1,
    description: "Last paragraph number, included (default: same as from).",
  },
};

/** Picks paragraphs from..to (numbered from 1) and checks that they can be edited whole. */
function pickParagraphs(items: Word.Paragraph[], from: number, to: number): Word.Paragraph[] {
  if (to > items.length) {
    throw new Error(
      `The document has ${plural(items.length, "paragraph")}: paragraph ${to} does not exist.`
    );
  }
  const picked = items.slice(from - 1, to);
  const inTable = picked.findIndex((paragraph) => paragraph.tableNestingLevel > 0);
  if (inTable !== -1) {
    throw new Error(
      `Paragraph ${from + inTable} is in a table. Table cells cannot be edited by paragraph number: use replace_selection or replace_text for text in a table.`
    );
  }
  return picked;
}

function rangeLabel(from: number, to: number): string {
  return from === to ? `Paragraph ${from}` : `Paragraphs ${from} to ${to}`;
}

function excerpt(text: string, maxChars = 60): string {
  const trimmed = text.trim().replace(/\s+/g, " ");
  return trimmed.length <= maxChars ? trimmed : `${trimmed.slice(0, maxChars)}…`;
}

function joinText(paragraphs: Word.Paragraph[]): string {
  return paragraphs.map((paragraph) => paragraph.text).join("\n");
}

const MAX_SEARCH_RESULTS = 50;

const SEARCH_OPTION_PROPERTIES = {
  matchCase: {
    type: "boolean",
    description: "Match upper and lower case exactly (default false).",
  },
  wholeWord: {
    type: "boolean",
    description: "Match whole words only, not parts of longer words (default false).",
  },
};

function parseSearchText(raw: Record<string, unknown>, key: string): string {
  const text = requireString(raw, key);
  if (text.length > MAX_SEARCH_LENGTH) {
    throw new ToolArgumentError(`"${key}" must be at most ${MAX_SEARCH_LENGTH} characters.`);
  }
  if (/[\r\n]/.test(text)) {
    throw new ToolArgumentError(`"${key}" must be text within one paragraph (no line breaks).`);
  }
  return text;
}

function parseSearchOptions(raw: Record<string, unknown>): SearchOptions {
  return {
    matchCase: optionalBoolean(raw, "matchCase", false),
    wholeWord: optionalBoolean(raw, "wholeWord", false),
  };
}

/** Runs Word's Find on the body and loads the matches. */
async function searchBody(
  context: Word.RequestContext,
  text: string,
  options: SearchOptions
): Promise<Word.Range[]> {
  const results = context.document.body.search(toWordSearchText(text), {
    matchCase: options.matchCase,
    matchWholeWord: options.wholeWord,
  });
  results.load("text");
  await context.sync();
  return results.items;
}

const MAX_COMMENTS = 200;

/** One occurrence of a text, or one paragraph: where a comment goes. */
type CommentAnchor =
  | ({ kind: "text"; find: string; occurrence: number } & SearchOptions)
  | { kind: "paragraph"; paragraph: number };

function parseCommentAnchor(raw: Record<string, unknown>): CommentAnchor {
  const hasFind = raw.find !== undefined && raw.find !== null;
  const hasParagraph = raw.paragraph !== undefined && raw.paragraph !== null;
  if (hasFind === hasParagraph) {
    throw new ToolArgumentError('Give either "find" (a text to comment on) or "paragraph".');
  }
  if (hasParagraph) return { kind: "paragraph", paragraph: requireInteger(raw, "paragraph", 1) };
  return {
    kind: "text",
    find: parseSearchText(raw, "find"),
    occurrence: raw.occurrence === undefined ? 1 : requireInteger(raw, "occurrence", 1),
    ...parseSearchOptions(raw),
  };
}

/** Finds the range a comment is anchored on, with a label for the confirmation card. */
async function resolveCommentAnchor(
  context: Word.RequestContext,
  anchor: CommentAnchor
): Promise<{ range: Word.Range; label: string }> {
  if (anchor.kind === "paragraph") {
    const items = await loadParagraphs(context, "text");
    const paragraph = items[anchor.paragraph - 1];
    if (!paragraph) throw new Error(`The document has ${plural(items.length, "paragraph")}.`);
    return {
      range: paragraph.getRange("Content"),
      label: `Paragraph ${anchor.paragraph}: "${excerpt(paragraph.text)}"`,
    };
  }
  const matches = await searchBody(context, anchor.find, anchor);
  if (matches.length === 0) throw new Error(`"${anchor.find}" does not appear in the document.`);
  if (anchor.occurrence > matches.length) {
    throw new Error(
      `"${anchor.find}" appears ${plural(matches.length, "time")}; there is no occurrence ${anchor.occurrence}.`
    );
  }
  const position =
    matches.length > 1 ? ` (occurrence ${anchor.occurrence} of ${matches.length})` : "";
  return { range: matches[anchor.occurrence - 1], label: `"${excerpt(anchor.find)}"${position}` };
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

  const getOutline = defineTool<Record<string, never>>({
    name: "get_outline",
    description:
      "Returns the structure of the document: its number of paragraphs and every heading with its paragraph number and level (0 for the Title style, 1 to 9 for Heading 1 to 9). Call it first in a long document, then read_paragraphs for the part you need.",
    parameters: { type: "object", properties: {}, additionalProperties: false },
    kind: "read",
    requires: WORD_1_3,
    parse: () => ({}),
    execute: () =>
      run(async (context) => {
        const items = await loadParagraphs(context, "text,styleBuiltIn");
        const headings: Array<{ paragraph: number; level: number; text: string }> = [];
        items.forEach((paragraph, index) => {
          const level = HEADING_LEVELS[paragraph.styleBuiltIn];
          if (level !== undefined && paragraph.text.trim() !== "") {
            headings.push({ paragraph: index + 1, level, text: excerpt(paragraph.text, 200) });
          }
        });
        return {
          paragraphCount: items.length,
          headings: headings.slice(0, MAX_OUTLINE_HEADINGS),
          ...(headings.length > MAX_OUTLINE_HEADINGS ? { truncated: true } : {}),
          ...(headings.length === 0
            ? {
                note: "No paragraph uses a heading style. Read the document by paragraph number with read_paragraphs.",
              }
            : {}),
        };
      }),
  });

  const readParagraphs = defineTool<{ from: number; to: number }>({
    name: "read_paragraphs",
    description: `Returns paragraphs from..to with their number, style, list marker and whether they are in a table. ${PARAGRAPH_NUMBERS} Reads up to ${MAX_READ_PARAGRAPHS} paragraphs per call (default ${DEFAULT_READ_PARAGRAPHS}).`,
    parameters: {
      type: "object",
      properties: {
        from: RANGE_PROPERTIES.from,
        to: {
          type: "integer",
          minimum: 1,
          description: `Last paragraph number, included (default: from + ${DEFAULT_READ_PARAGRAPHS - 1}).`,
        },
      },
      required: ["from"],
      additionalProperties: false,
    },
    kind: "read",
    requires: WORD_1_3,
    parse: (raw) => {
      const from = requireInteger(raw, "from", 1);
      const to =
        optionalInteger(raw, "to", from, from + MAX_READ_PARAGRAPHS - 1) ??
        from + DEFAULT_READ_PARAGRAPHS - 1;
      return { from, to };
    },
    execute: ({ from, to }) =>
      run(async (context) => {
        const items = await loadParagraphs(
          context,
          "text,style,styleBuiltIn,tableNestingLevel,isListItem"
        );
        if (from > items.length) {
          throw new Error(`The document has ${plural(items.length, "paragraph")}.`);
        }
        const picked = items.slice(from - 1, Math.min(to, items.length));
        const listItems = picked.map((paragraph) =>
          paragraph.isListItem ? paragraph.listItem.load("level,listString") : null
        );
        if (listItems.some((item) => item !== null)) await context.sync();

        const paragraphs: Array<Record<string, unknown>> = [];
        let chars = 0;
        for (const [index, paragraph] of picked.entries()) {
          chars += paragraph.text.length;
          if (chars > MAX_READ_CHARS && paragraphs.length > 0) break;
          const listItem = listItems[index];
          paragraphs.push({
            n: from + index,
            style: paragraph.styleBuiltIn === "Other" ? paragraph.style : paragraph.styleBuiltIn,
            text: paragraph.text,
            ...(listItem ? { list: { marker: listItem.listString, level: listItem.level } } : {}),
            ...(paragraph.tableNestingLevel > 0 ? { inTable: true } : {}),
          });
        }
        const next = from + paragraphs.length;
        return {
          paragraphCount: items.length,
          paragraphs,
          ...(paragraphs.length < picked.length ? { truncated: true, next } : {}),
        };
      }),
  });

  const replaceParagraphs = defineTool<{
    from: number;
    to: number;
    markdown: string;
    blocks: MarkdownBlock[];
  }>({
    name: "replace_paragraphs",
    description: `Replaces paragraphs from..to with new content. ${PARAGRAPH_NUMBERS} ${MARKDOWN_HELP} ${NUMBERS_SHIFT}`,
    parameters: {
      type: "object",
      properties: {
        ...RANGE_PROPERTIES,
        markdown: { type: "string", description: "New content, in Markdown." },
      },
      required: ["from", "markdown"],
      additionalProperties: false,
    },
    kind: "write",
    requires: WORD_1_3,
    parse: (raw) => ({ ...parseRange(raw), ...parseContent(raw) }),
    preview: ({ from, to, markdown }) =>
      run(async (context) => {
        const items = await loadParagraphs(context, "text,tableNestingLevel");
        const picked = pickParagraphs(items, from, to);
        return {
          action: "Replace paragraphs",
          target: rangeLabel(from, to),
          content: clip(markdown),
          current: clip(joinText(picked), 1000),
        };
      }),
    execute: ({ from, to, blocks }) =>
      run(async (context) => {
        const items = await loadParagraphs(context, "text,tableNestingLevel");
        const picked = pickParagraphs(items, from, to);
        const written = await writeBlocks(context, blocks, {
          at: "afterParagraph",
          paragraph: picked[picked.length - 1],
        });
        for (const paragraph of picked) paragraph.delete();
        await context.sync();
        return {
          replaced: rangeLabel(from, to),
          written,
          paragraphCount: await countParagraphs(context),
        };
      }),
  });

  const insertAfterParagraph = defineTool<{
    paragraph: number;
    markdown: string;
    blocks: MarkdownBlock[];
  }>({
    name: "insert_after_paragraph",
    description: `Inserts new content after a paragraph; after the whole table when the paragraph is in a table. ${PARAGRAPH_NUMBERS} ${MARKDOWN_HELP} ${NUMBERS_SHIFT}`,
    parameters: {
      type: "object",
      properties: {
        paragraph: {
          type: "integer",
          minimum: 1,
          description: "Number of the paragraph after which the content goes.",
        },
        markdown: { type: "string", description: "Content to insert, in Markdown." },
      },
      required: ["paragraph", "markdown"],
      additionalProperties: false,
    },
    kind: "write",
    requires: WORD_1_3,
    parse: (raw) => ({ paragraph: requireInteger(raw, "paragraph", 1), ...parseContent(raw) }),
    preview: ({ paragraph, markdown }) =>
      run(async (context) => {
        const items = await loadParagraphs(context, "text,tableNestingLevel");
        const target = items[paragraph - 1];
        if (!target) {
          throw new Error(`The document has ${plural(items.length, "paragraph")}.`);
        }
        return {
          action: "Insert content",
          target:
            target.tableNestingLevel > 0
              ? `After the table that holds paragraph ${paragraph}`
              : `After paragraph ${paragraph}: "${excerpt(target.text)}"`,
          content: clip(markdown),
        };
      }),
    execute: ({ paragraph, blocks }) =>
      run(async (context) => {
        const items = await loadParagraphs(context, "tableNestingLevel");
        const target = items[paragraph - 1];
        if (!target) {
          throw new Error(`The document has ${plural(items.length, "paragraph")}.`);
        }
        const anchor: WriteAnchor =
          target.tableNestingLevel > 0
            ? { at: "afterTable", table: target.parentTable }
            : { at: "afterParagraph", paragraph: target };
        const written = await writeBlocks(context, blocks, anchor);
        return {
          inserted: `after paragraph ${paragraph}`,
          written,
          paragraphCount: await countParagraphs(context),
        };
      }),
  });

  const deleteParagraphs = defineTool<{ from: number; to: number }>({
    name: "delete_paragraphs",
    description: `Deletes paragraphs from..to. ${PARAGRAPH_NUMBERS} ${NUMBERS_SHIFT}`,
    parameters: {
      type: "object",
      properties: RANGE_PROPERTIES,
      required: ["from"],
      additionalProperties: false,
    },
    kind: "write",
    requires: WORD_1_3,
    parse: parseRange,
    preview: ({ from, to }) =>
      run(async (context) => {
        const items = await loadParagraphs(context, "text,tableNestingLevel");
        const picked = pickParagraphs(items, from, to);
        return {
          action: "Delete paragraphs",
          target: rangeLabel(from, to),
          content: "",
          current: clip(joinText(picked), 1000),
        };
      }),
    execute: ({ from, to }) =>
      run(async (context) => {
        const items = await loadParagraphs(context, "text,tableNestingLevel,isListItem");
        const picked = pickParagraphs(items, from, to);
        for (const [index, paragraph] of picked.entries()) {
          if (to === items.length && index === picked.length - 1) {
            // Word always keeps a last paragraph: empty it instead.
            paragraph.insertText("", "Replace");
            paragraph.styleBuiltIn = "Normal";
            if (paragraph.isListItem) paragraph.detachFromList();
          } else {
            paragraph.delete();
          }
        }
        await context.sync();
        return { deleted: rangeLabel(from, to), paragraphCount: await countParagraphs(context) };
      }),
  });

  const searchText = defineTool<{ text: string } & SearchOptions>({
    name: "search_text",
    description: `Finds text in the document and returns the number of matches and, for each of the first ${MAX_SEARCH_RESULTS}, its paragraph number and the text around it. Searches within paragraphs, table cells included.`,
    parameters: {
      type: "object",
      properties: {
        text: {
          type: "string",
          description: `Text to find, within one paragraph, at most ${MAX_SEARCH_LENGTH} characters.`,
        },
        ...SEARCH_OPTION_PROPERTIES,
      },
      required: ["text"],
      additionalProperties: false,
    },
    kind: "read",
    parse: (raw) => ({ text: parseSearchText(raw, "text"), ...parseSearchOptions(raw) }),
    execute: ({ text, ...options }) =>
      run(async (context) => {
        const items = await loadParagraphs(context, "text");
        const matches: Array<Record<string, unknown>> = [];
        let count = 0;
        items.forEach((paragraph, index) => {
          for (const match of findMatches(paragraph.text, text, options)) {
            count += 1;
            if (matches.length < MAX_SEARCH_RESULTS) {
              matches.push({ paragraph: index + 1, ...matchContext(paragraph.text, match) });
            }
          }
        });
        return { count, matches, ...(count > matches.length ? { truncated: true } : {}) };
      }),
  });

  const replaceText = defineTool<{ find: string; replace: string } & SearchOptions>({
    name: "replace_text",
    description:
      "Replaces every occurrence of a text in the document, table cells included, keeping the formatting of each occurrence. Use it for a word, name or phrase that appears in several places; use search_text first to check the matches.",
    parameters: {
      type: "object",
      properties: {
        find: {
          type: "string",
          description: `Text to replace, within one paragraph, at most ${MAX_SEARCH_LENGTH} characters.`,
        },
        replace: {
          type: "string",
          description: "Replacement text, plain text (empty to delete the matches).",
        },
        ...SEARCH_OPTION_PROPERTIES,
      },
      required: ["find", "replace"],
      additionalProperties: false,
    },
    kind: "write",
    parse: (raw) => ({
      find: parseSearchText(raw, "find"),
      replace: requireString(raw, "replace", { allowEmpty: true }),
      ...parseSearchOptions(raw),
    }),
    preview: ({ find, replace, ...options }) =>
      run(async (context) => {
        const matches = await searchBody(context, find, options);
        if (matches.length === 0) throw new Error(`"${find}" does not appear in the document.`);
        const settings = [
          options.matchCase ? "matching case" : "",
          options.wholeWord ? "whole words only" : "",
        ].filter(Boolean);
        return {
          action: "Replace text",
          target: `${plural(matches.length, "occurrence")} in the document${settings.length > 0 ? ` (${settings.join(", ")})` : ""}`,
          content: clip(replace),
          current: clip(find),
        };
      }),
    execute: ({ find, replace, ...options }) =>
      run(async (context) => {
        const matches = await searchBody(context, find, options);
        for (const match of matches) match.insertText(replace, "Replace");
        await context.sync();
        return { replaced: matches.length };
      }),
  });

  const listComments = defineTool<Record<string, never>>({
    name: "list_comments",
    description:
      "Returns the comments of the document: author, date, whether resolved, the commented text and the replies.",
    parameters: { type: "object", properties: {}, additionalProperties: false },
    kind: "read",
    requires: WORD_1_4,
    parse: () => ({}),
    execute: () =>
      run(async (context) => {
        const comments = context.document.body.getComments();
        comments.load("id,content,authorName,creationDate,resolved");
        await context.sync();
        const shown = comments.items.slice(0, MAX_COMMENTS);
        const anchors = shown.map((comment) => comment.getRange().load("text"));
        const replies = shown.map((comment) => comment.replies.load("content,authorName"));
        await context.sync();
        return {
          count: comments.items.length,
          comments: shown.map((comment, index) => ({
            id: comment.id,
            author: comment.authorName,
            date: isoDate(comment.creationDate),
            resolved: comment.resolved,
            text: comment.content,
            commentedText: clip(anchors[index].text, 300),
            replies: replies[index].items.map((reply) => ({
              author: reply.authorName,
              text: reply.content,
            })),
          })),
          ...(comments.items.length > shown.length ? { truncated: true } : {}),
        };
      }),
  });

  const addComment = defineTool<{ text: string; anchor: CommentAnchor }>({
    name: "add_comment",
    description: `Adds a comment in the margin, anchored on a passage: an occurrence of a text (find, plus occurrence when it appears several times) or a whole paragraph. ${PARAGRAPH_NUMBERS} Use comments to suggest or question without changing the text.`,
    parameters: {
      type: "object",
      properties: {
        text: { type: "string", description: "The comment, in plain text." },
        find: {
          type: "string",
          description: `Text to comment on, within one paragraph, at most ${MAX_SEARCH_LENGTH} characters.`,
        },
        occurrence: {
          type: "integer",
          minimum: 1,
          description: "Which occurrence of the text, counted from the start (default 1).",
        },
        ...SEARCH_OPTION_PROPERTIES,
        paragraph: {
          type: "integer",
          minimum: 1,
          description: "Number of the paragraph to comment on, instead of find.",
        },
      },
      required: ["text"],
      additionalProperties: false,
    },
    kind: "write",
    requires: WORD_1_4,
    parse: (raw) => ({ text: requireString(raw, "text"), anchor: parseCommentAnchor(raw) }),
    preview: ({ text, anchor }) =>
      run(async (context) => {
        const { label } = await resolveCommentAnchor(context, anchor);
        return { action: "Add comment", target: label, content: clip(text) };
      }),
    execute: ({ text, anchor }) =>
      run(async (context) => {
        const { range, label } = await resolveCommentAnchor(context, anchor);
        range.insertComment(text);
        await context.sync();
        return { commented: label };
      }),
  });

  return [
    getSelection,
    getDocumentText,
    getOutline,
    readParagraphs,
    searchText,
    listComments,
    replaceSelection,
    insertContent,
    replaceParagraphs,
    insertAfterParagraph,
    deleteParagraphs,
    replaceText,
    addComment,
  ];
}

function isoDate(value: Date | string | undefined): string | undefined {
  const date = value === undefined ? undefined : new Date(value);
  return date && !isNaN(date.getTime()) ? date.toISOString() : undefined;
}

function blockRunsOf(block: MarkdownBlock) {
  return block.type === "paragraph" ? block.runs : [];
}

/**
 * Runs a batch with change tracking on, then puts the document's own setting back, so OpenPane's
 * changes show as tracked changes while the user's tracking choice stays as it was.
 */
async function withTracking<T>(
  context: Word.RequestContext,
  batch: (context: Word.RequestContext) => Promise<T>
): Promise<T> {
  const document = context.document;
  document.load("changeTrackingMode");
  await context.sync();
  if (document.changeTrackingMode !== "Off") return batch(context); // already tracked
  document.changeTrackingMode = "TrackAll";
  try {
    return await batch(context);
  } finally {
    document.changeTrackingMode = "Off";
    await context.sync();
  }
}

export function createWordToolset(run: WordRun): HostToolset {
  let trackChanges = false;
  let writing = false;
  const tracked: WordRun = (batch) =>
    run((context) => (writing && trackChanges ? withTracking(context, batch) : batch(context)));
  // Every write tool runs its changes through `tracked`; previews and reads never do.
  const tools = createWordTools(tracked).map((tool) =>
    tool.kind !== "write"
      ? tool
      : {
          ...tool,
          execute: async (args: unknown) => {
            writing = true;
            try {
              return await tool.execute(args);
            } finally {
              writing = false;
            }
          },
        }
  );
  return {
    hostName: "Word",
    tools,
    readSelection: async () => {
      const text = await selectionText(run);
      return text === "" ? "" : `Selected text:\n${text}`;
    },
    trackChanges: {
      requires: WORD_1_4,
      setEnabled: (enabled) => {
        trackChanges = enabled;
      },
    },
  };
}
