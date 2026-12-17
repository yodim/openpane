/* global Word */

import {
  AnyToolSpec,
  HostToolset,
  Requirement,
  RequirementCheck,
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
  SEARCH_OPTION_PROPERTIES,
  SearchOptions,
  matchContext,
  parseSearchOptions,
  parseSearchText,
  toWordSearchText,
} from "./textSearch";
import {
  DocParagraph,
  PENDING_DELETIONS_NOTE,
  WordView,
  findInBody,
  keepCurrentMatches,
  loadParagraphs,
  readSelection,
  readText,
  wordView,
} from "./wordView";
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

async function selectionText(run: WordRun, view: WordView): Promise<string> {
  return run(
    async (context) => (await readText(context, view, context.document.getSelection())).text
  );
}

/** Tells the model, with what it reads, that pending tracked changes leave text out. */
function pendingNote(pendingDeletions: boolean): { trackedChanges?: string } {
  return pendingDeletions ? { trackedChanges: PENDING_DELETIONS_NOTE } : {};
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
  | { kind: "paragraphs"; paragraphs: Word.Paragraph[]; current: string; count: number }
  /** The cursor is in a paragraph with text and nothing is selected: insert after it. */
  | { kind: "after"; paragraph: Word.Paragraph };

async function resolveSelection(
  context: Word.RequestContext,
  view: WordView,
  blocks: MarkdownBlock[]
): Promise<SelectionTarget> {
  const { selection, selected, text, paragraphs } = await readSelection(context, view);
  if (blocks.length === 0 || isInlineContent(blocks)) {
    return { kind: "inline", selection, current: text };
  }
  const items = paragraphs.map((item) => item.paragraph);
  if (items.some((paragraph) => paragraph.tableNestingLevel > 0)) {
    throw new Error(
      "The selection is in a table. Headings, lists, tables and several paragraphs cannot go in a table cell: write a single paragraph, or ask the user to select text outside the table."
    );
  }
  if (selected === "") {
    return paragraphs[0].text.trim() === ""
      ? { kind: "paragraphs", paragraphs: [items[0]], current: "", count: 1 }
      : { kind: "after", paragraph: items[0] };
  }
  // Paragraphs a pending tracked change deletes whole go too, but are not shown.
  const shown = paragraphs.filter((item) => !item.deleted);
  return {
    kind: "paragraphs",
    paragraphs: items,
    current: shown.map((item) => item.text).join("\n"),
    count: shown.length,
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
  "Paragraphs are numbered from 1 in document order, table cells included, as get_outline and read_paragraphs show them; pending tracked changes count as accepted.";
const NUMBERS_SHIFT =
  "Paragraph numbers after the edit change: read them again before another edit, or edit from the end of the document backwards.";

async function countParagraphs(context: Word.RequestContext, view: WordView): Promise<number> {
  return (await loadParagraphs(context, view)).items.length;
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

/**
 * Picks paragraphs from..to (numbered from 1). Unless `allowTables`, checks that none is in a
 * table, so that they can be replaced or deleted whole.
 */
function pickParagraphs(
  items: DocParagraph[],
  from: number,
  to: number,
  allowTables = false
): DocParagraph[] {
  if (to > items.length) {
    throw new Error(
      `The document has ${plural(items.length, "paragraph")}: paragraph ${to} does not exist.`
    );
  }
  const picked = items.slice(from - 1, to);
  if (allowTables) return picked;
  const inTable = picked.findIndex((item) => item.paragraph.tableNestingLevel > 0);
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

/**
 * Deletes the paragraphs that new content replaces, once that content is written. New content goes
 * first so that a failure never loses text; if the old paragraphs then cannot all go, the error
 * says so, so that the model reads the document again rather than writing the content twice.
 */
async function deleteReplaced(
  context: Word.RequestContext,
  paragraphs: Word.Paragraph[]
): Promise<void> {
  try {
    for (const paragraph of paragraphs) paragraph.delete();
    await context.sync();
  } catch (error) {
    const reason = error instanceof Error ? error.message : String(error);
    throw new Error(
      `${reason} The new content was written, but the paragraphs it replaces were not all deleted: read the paragraphs again before changing anything.`
    );
  }
}

function joinText(items: DocParagraph[]): string {
  return items.map((item) => item.text).join("\n");
}

const MAX_SEARCH_RESULTS = 50;

/** Options for Word's Find. search_text and the tools that act on a match must use the same. */
function findOptions(options: SearchOptions): { matchCase: boolean; matchWholeWord: boolean } {
  return { matchCase: options.matchCase, matchWholeWord: options.wholeWord };
}

/** Runs Word's Find on the body and loads the matches, leaving out deleted text. */
function searchBody(
  context: Word.RequestContext,
  view: WordView,
  text: string,
  options: SearchOptions
): Promise<Word.Range[]> {
  return findInBody(context, view, toWordSearchText(text), findOptions(options));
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
  view: WordView,
  anchor: CommentAnchor
): Promise<{ range: Word.Range; label: string }> {
  if (anchor.kind === "paragraph") {
    const { items } = await loadParagraphs(context, view);
    const item = items[anchor.paragraph - 1];
    if (!item) throw new Error(`The document has ${plural(items.length, "paragraph")}.`);
    return {
      range: item.paragraph.getRange("Content"),
      label: `Paragraph ${anchor.paragraph}: "${excerpt(item.text)}"`,
    };
  }
  const matches = await searchBody(context, view, anchor.find, anchor);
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

/** Paragraph styles every document has, by their language-independent names. */
const PARAGRAPH_STYLES = [
  "Normal",
  "Title",
  "Subtitle",
  "Heading1",
  "Heading2",
  "Heading3",
  "Heading4",
  "Heading5",
  "Heading6",
  "Heading7",
  "Heading8",
  "Heading9",
  "Quote",
  "IntenseQuote",
  "NoSpacing",
  "ListParagraph",
  "Caption",
];

const HIGHLIGHTS: Record<string, string | null> = {
  yellow: "#FFFF00",
  green: "#00FF00",
  turquoise: "#00FFFF",
  pink: "#FF00FF",
  blue: "#0000FF",
  red: "#FF0000",
  gray: "#C0C0C0",
  none: null,
};

interface TextFormat {
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  /** "#RRGGBB". */
  color?: string;
  /** "#RRGGBB", or null to remove the highlight. */
  highlight?: string | null;
}

/** Text to format: the occurrences of a text (all, or one), or whole paragraphs. */
type FormatTarget =
  | ({ kind: "text"; find: string; occurrence?: number } & SearchOptions)
  | { kind: "paragraphs"; from: number; to: number };

function parseFormatTarget(raw: Record<string, unknown>): FormatTarget {
  const hasFind = raw.find !== undefined && raw.find !== null;
  const hasFrom = raw.from !== undefined && raw.from !== null;
  if (hasFind === hasFrom) {
    throw new ToolArgumentError('Give either "find" (a text to format) or "from" (paragraphs).');
  }
  if (hasFrom) return { kind: "paragraphs", ...parseRange(raw) };
  return {
    kind: "text",
    find: parseSearchText(raw, "find"),
    ...(raw.occurrence === undefined ? {} : { occurrence: requireInteger(raw, "occurrence", 1) }),
    ...parseSearchOptions(raw),
  };
}

function parseTextFormat(raw: Record<string, unknown>): TextFormat {
  const format: TextFormat = {};
  for (const key of ["bold", "italic", "underline", "strikethrough"] as const) {
    if (raw[key] !== undefined && raw[key] !== null) format[key] = optionalBoolean(raw, key, false);
  }
  if (raw.color !== undefined && raw.color !== null) {
    const color = requireString(raw, "color");
    if (!/^#[0-9a-f]{6}$/i.test(color)) {
      throw new ToolArgumentError('"color" must be a hex colour such as "#C00000".');
    }
    format.color = color.toUpperCase();
  }
  if (raw.highlight !== undefined && raw.highlight !== null) {
    const highlight = requireString(raw, "highlight").toLowerCase();
    if (!(highlight in HIGHLIGHTS)) {
      throw new ToolArgumentError(
        `"highlight" must be one of ${Object.keys(HIGHLIGHTS).join(", ")}.`
      );
    }
    format.highlight = HIGHLIGHTS[highlight];
  }
  if (Object.keys(format).length === 0) {
    throw new ToolArgumentError("Give at least one format to apply.");
  }
  return format;
}

function describeFormat(format: TextFormat): string {
  const parts: string[] = [];
  const flag = (value: boolean | undefined, name: string) => {
    if (value !== undefined) parts.push(value ? name : `not ${name}`);
  };
  flag(format.bold, "bold");
  flag(format.italic, "italic");
  flag(format.underline, "underlined");
  flag(format.strikethrough, "struck through");
  if (format.color) parts.push(`colour ${format.color}`);
  if (format.highlight !== undefined) {
    const name = Object.keys(HIGHLIGHTS).find((key) => HIGHLIGHTS[key] === format.highlight);
    parts.push(format.highlight === null ? "no highlight" : `highlight ${name}`);
  }
  return parts.join(", ");
}

function applyTextFormat(font: Word.Font, format: TextFormat): void {
  if (format.bold !== undefined) font.bold = format.bold;
  if (format.italic !== undefined) font.italic = format.italic;
  if (format.underline !== undefined) font.underline = format.underline ? "Single" : "None";
  if (format.strikethrough !== undefined) font.strikeThrough = format.strikethrough;
  if (format.color !== undefined) font.color = format.color;
  if (format.highlight !== undefined) font.highlightColor = format.highlight as string;
}

/** Finds the text to format, with a label for the confirmation card. */
async function resolveFormatTarget(
  context: Word.RequestContext,
  view: WordView,
  target: FormatTarget
): Promise<{ fonts: Word.Font[]; label: string }> {
  if (target.kind === "paragraphs") {
    const { items } = await loadParagraphs(context, view);
    const picked = pickParagraphs(items, target.from, target.to, true);
    return {
      fonts: picked.map((item) => item.paragraph.font),
      label: `${rangeLabel(target.from, target.to)}: "${excerpt(joinText(picked))}"`,
    };
  }
  const matches = await searchBody(context, view, target.find, target);
  if (matches.length === 0) throw new Error(`"${target.find}" does not appear in the document.`);
  if (target.occurrence === undefined) {
    return {
      fonts: matches.map((match) => match.font),
      label:
        matches.length === 1
          ? `"${excerpt(target.find)}" (1 occurrence)`
          : `All ${matches.length} occurrences of "${excerpt(target.find)}"`,
    };
  }
  if (target.occurrence > matches.length) {
    throw new Error(
      `"${target.find}" appears ${plural(matches.length, "time")}; there is no occurrence ${target.occurrence}.`
    );
  }
  return {
    fonts: [matches[target.occurrence - 1].font],
    label: `"${excerpt(target.find)}" (occurrence ${target.occurrence} of ${matches.length})`,
  };
}

export function createWordTools(run: WordRun, view: WordView): AnyToolSpec[] {
  const getSelection = defineTool<Record<string, never>>({
    name: "get_selection",
    description:
      "Returns the text currently selected in the Word document (empty when nothing is selected).",
    parameters: { type: "object", properties: {}, additionalProperties: false },
    kind: "read",
    parse: () => ({}),
    execute: () =>
      run(async (context) => {
        const { text, pendingDeletions } = await readText(
          context,
          view,
          context.document.getSelection()
        );
        return { text, ...pendingNote(pendingDeletions) };
      }),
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
        const body = await readText(context, view, context.document.body);
        const { text, truncated } = truncate(body.text, maxChars);
        return {
          text,
          totalChars: body.text.length,
          truncated,
          ...pendingNote(body.pendingDeletions),
        };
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
        const target = await resolveSelection(context, view, blocks);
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
                  : `The ${plural(target.count, "paragraph")} the selection touches`,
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
        const target = await resolveSelection(context, view, blocks);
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
          await deleteReplaced(context, target.paragraphs);
          return {
            replaced: plural(target.count, "paragraph"),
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
        const { items, pendingDeletions } = await loadParagraphs(context, view, "styleBuiltIn");
        const headings: Array<{ paragraph: number; level: number; text: string }> = [];
        items.forEach(({ paragraph, text }, index) => {
          const level = HEADING_LEVELS[paragraph.styleBuiltIn];
          if (level !== undefined && text.trim() !== "") {
            headings.push({ paragraph: index + 1, level, text: excerpt(text, 200) });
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
          ...pendingNote(pendingDeletions),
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
        const { items, pendingDeletions } = await loadParagraphs(
          context,
          view,
          "style,styleBuiltIn,tableNestingLevel,isListItem"
        );
        if (from > items.length) {
          throw new Error(`The document has ${plural(items.length, "paragraph")}.`);
        }
        const picked = items.slice(from - 1, Math.min(to, items.length));
        const listItems = picked.map(({ paragraph }) =>
          paragraph.isListItem ? paragraph.listItem.load("level,listString") : null
        );
        if (listItems.some((item) => item !== null)) await context.sync();

        const paragraphs: Array<Record<string, unknown>> = [];
        let chars = 0;
        for (const [index, { paragraph, text }] of picked.entries()) {
          chars += text.length;
          if (chars > MAX_READ_CHARS && paragraphs.length > 0) break;
          const listItem = listItems[index];
          paragraphs.push({
            n: from + index,
            style: paragraph.styleBuiltIn === "Other" ? paragraph.style : paragraph.styleBuiltIn,
            text,
            ...(listItem ? { list: { marker: listItem.listString, level: listItem.level } } : {}),
            ...(paragraph.tableNestingLevel > 0 ? { inTable: true } : {}),
          });
        }
        const next = from + paragraphs.length;
        return {
          paragraphCount: items.length,
          paragraphs,
          ...(paragraphs.length < picked.length ? { truncated: true, next } : {}),
          ...pendingNote(pendingDeletions),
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
        const { items } = await loadParagraphs(context, view, "tableNestingLevel");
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
        const { items } = await loadParagraphs(context, view, "tableNestingLevel");
        const picked = pickParagraphs(items, from, to).map((item) => item.paragraph);
        const written = await writeBlocks(context, blocks, {
          at: "afterParagraph",
          paragraph: picked[picked.length - 1],
        });
        await deleteReplaced(context, picked);
        return {
          replaced: rangeLabel(from, to),
          written,
          paragraphCount: await countParagraphs(context, view),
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
        const { items } = await loadParagraphs(context, view, "tableNestingLevel");
        const target = items[paragraph - 1];
        if (!target) {
          throw new Error(`The document has ${plural(items.length, "paragraph")}.`);
        }
        return {
          action: "Insert content",
          target:
            target.paragraph.tableNestingLevel > 0
              ? `After the table that holds paragraph ${paragraph}`
              : `After paragraph ${paragraph}: "${excerpt(target.text)}"`,
          content: clip(markdown),
        };
      }),
    execute: ({ paragraph, blocks }) =>
      run(async (context) => {
        const { items } = await loadParagraphs(context, view, "tableNestingLevel");
        const target = items[paragraph - 1]?.paragraph;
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
          paragraphCount: await countParagraphs(context, view),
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
        const { items } = await loadParagraphs(context, view, "tableNestingLevel");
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
        const { items } = await loadParagraphs(context, view, "tableNestingLevel,isListItem");
        const picked = pickParagraphs(items, from, to);
        for (const { paragraph, last } of picked) {
          if (last) {
            // Word always keeps a last paragraph: empty it instead.
            paragraph.insertText("", "Replace");
            paragraph.styleBuiltIn = "Normal";
            if (paragraph.isListItem) paragraph.detachFromList();
          } else {
            paragraph.delete();
          }
        }
        await context.sync();
        return {
          deleted: rangeLabel(from, to),
          paragraphCount: await countParagraphs(context, view),
        };
      }),
  });

  const searchText = defineTool<{ text: string } & SearchOptions>({
    name: "search_text",
    description: `Finds text in the document with Word's Find, as replace_text, add_comment and format_text do, and returns the number of matches and, for each of the first ${MAX_SEARCH_RESULTS}, its occurrence number (the one add_comment and format_text take), its paragraph number and the text around it. Searches within paragraphs, table cells included.`,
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
        const { items, reviewed, pendingDeletions } = await loadParagraphs(context, view);
        // Word's Find, paragraph by paragraph, so that the matches, their number and their order
        // are those of the tools that act on a match: Find treats straight and curly quotes alike,
        // which a plain text search would not.
        const found = items.map(({ paragraph, text: paragraphText }) =>
          paragraphText === ""
            ? null
            : paragraph.search(toWordSearchText(text), findOptions(options)).load("text")
        );
        await context.sync();
        // Find also matches deleted text, which the tools that act on a match leave out too.
        const current = reviewed
          ? new Set(
              await keepCurrentMatches(
                context,
                found.flatMap((results) => results?.items ?? [])
              )
            )
          : null;
        const matches: Array<Record<string, unknown>> = [];
        let count = 0;
        found.forEach((results, index) => {
          const paragraphText = items[index].text;
          let from = 0;
          for (const result of results?.items ?? []) {
            if (current && !current.has(result)) continue;
            count += 1;
            if (matches.length >= MAX_SEARCH_RESULTS) continue;
            const start = paragraphText.indexOf(result.text, from);
            const around =
              start === -1
                ? { before: "", match: result.text, after: "" }
                : matchContext(paragraphText, { start, end: start + result.text.length });
            if (start !== -1) from = start + result.text.length;
            matches.push({ occurrence: count, paragraph: index + 1, ...around });
          }
        });
        return {
          count,
          matches,
          ...(count > matches.length ? { truncated: true } : {}),
          ...pendingNote(pendingDeletions),
        };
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
        const matches = await searchBody(context, view, find, options);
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
        const matches = await searchBody(context, view, find, options);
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
        const { label } = await resolveCommentAnchor(context, view, anchor);
        return { action: "Add comment", target: label, content: clip(text) };
      }),
    execute: ({ text, anchor }) =>
      run(async (context) => {
        const { range, label } = await resolveCommentAnchor(context, view, anchor);
        range.insertComment(text);
        await context.sync();
        return { commented: label };
      }),
  });

  const setParagraphStyle = defineTool<{ from: number; to: number; style: string }>({
    name: "set_paragraph_style",
    description: `Applies a paragraph style to paragraphs from..to, without changing their text. ${PARAGRAPH_NUMBERS} Use a built-in style (${PARAGRAPH_STYLES.join(", ")}), which works in any language of Word, or the exact name of another style of the document, as read_paragraphs shows it.`,
    parameters: {
      type: "object",
      properties: {
        ...RANGE_PROPERTIES,
        style: { type: "string", description: "Style to apply." },
      },
      required: ["from", "style"],
      additionalProperties: false,
    },
    kind: "write",
    requires: WORD_1_3,
    parse: (raw) => ({ ...parseRange(raw), style: requireString(raw, "style").trim() }),
    preview: ({ from, to, style }) =>
      run(async (context) => {
        const { items } = await loadParagraphs(context, view);
        const picked = pickParagraphs(items, from, to, true);
        return {
          action: "Set paragraph style",
          target: rangeLabel(from, to),
          content: style,
          note: `Text: ${clip(joinText(picked), 300)}`,
        };
      }),
    execute: ({ from, to, style }) =>
      run(async (context) => {
        const { items } = await loadParagraphs(context, view);
        const picked = pickParagraphs(items, from, to, true);
        const builtIn = PARAGRAPH_STYLES.find((name) => name.toLowerCase() === style.toLowerCase());
        for (const { paragraph } of picked) {
          if (builtIn) paragraph.styleBuiltIn = builtIn as Word.Paragraph["styleBuiltIn"];
          else paragraph.style = style;
        }
        await context.sync();
        return { styled: rangeLabel(from, to), style: builtIn ?? style };
      }),
  });

  const formatText = defineTool<{ target: FormatTarget; format: TextFormat }>({
    name: "format_text",
    description: `Changes the character formatting of a text (every occurrence, or one with occurrence) or of whole paragraphs (from..to): bold, italic, underline, strikethrough, font colour and highlight. ${PARAGRAPH_NUMBERS} Only the formats given change.`,
    parameters: {
      type: "object",
      properties: {
        find: {
          type: "string",
          description: `Text to format, within one paragraph, at most ${MAX_SEARCH_LENGTH} characters.`,
        },
        occurrence: {
          type: "integer",
          minimum: 1,
          description: "Only this occurrence of the text, counted from the start (default: all).",
        },
        ...SEARCH_OPTION_PROPERTIES,
        from: { ...RANGE_PROPERTIES.from, description: "First paragraph number, instead of find." },
        to: RANGE_PROPERTIES.to,
        bold: { type: "boolean" },
        italic: { type: "boolean" },
        underline: { type: "boolean" },
        strikethrough: { type: "boolean" },
        color: { type: "string", description: 'Font colour as "#RRGGBB".' },
        highlight: {
          type: "string",
          enum: Object.keys(HIGHLIGHTS),
          description: 'Highlight colour, or "none" to remove the highlight.',
        },
      },
      additionalProperties: false,
    },
    kind: "write",
    parse: (raw) => ({ target: parseFormatTarget(raw), format: parseTextFormat(raw) }),
    preview: ({ target, format }) =>
      run(async (context) => {
        const { label } = await resolveFormatTarget(context, view, target);
        return { action: "Format text", target: label, content: describeFormat(format) };
      }),
    execute: ({ target, format }) =>
      run(async (context) => {
        const { fonts, label } = await resolveFormatTarget(context, view, target);
        for (const font of fonts) applyTextFormat(font, format);
        await context.sync();
        return { formatted: label, format: describeFormat(format) };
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
    setParagraphStyle,
    formatText,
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

export function createWordToolset(
  run: WordRun,
  isSupported: RequirementCheck = () => false
): HostToolset {
  const view = wordView(isSupported);
  let trackChanges = false;
  let writing = false;
  const tracked: WordRun = (batch) =>
    run((context) => (writing && trackChanges ? withTracking(context, batch) : batch(context)));
  // Every write tool runs its changes through `tracked`; previews and reads never do.
  const tools = createWordTools(tracked, view).map((tool) =>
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
      const text = await selectionText(run, view);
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
