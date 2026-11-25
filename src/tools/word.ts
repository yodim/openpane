/* global Word */

import {
  AnyToolSpec,
  HostToolset,
  ToolArgumentError,
  clip,
  defineTool,
  optionalInteger,
  requireString,
  truncate,
} from "./common";

export type WordRun = <T>(batch: (context: Word.RequestContext) => Promise<T>) => Promise<T>;

export type ParagraphLocation = "start" | "end" | "afterSelection";

const LOCATIONS: ParagraphLocation[] = ["start", "end", "afterSelection"];
const DEFAULT_MAX_CHARS = 20000;
const LIMIT_MAX_CHARS = 200000;
const LOCATION_LABELS: Record<ParagraphLocation, string> = {
  start: "Start of the document",
  end: "End of the document",
  afterSelection: "After the current selection",
};

async function selectionText(run: WordRun): Promise<string> {
  return run(async (context) => {
    const selection = context.document.getSelection();
    selection.load("text");
    await context.sync();
    return selection.text;
  });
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

  const replaceSelection = defineTool<{ text: string }>({
    name: "replace_selection",
    description: "Replaces the current selection in the document with the given plain text.",
    parameters: {
      type: "object",
      properties: {
        text: { type: "string", description: "New text that replaces the selection." },
      },
      required: ["text"],
      additionalProperties: false,
    },
    kind: "write",
    parse: (raw) => ({ text: requireString(raw, "text", { allowEmpty: true }) }),
    preview: async ({ text }) => {
      const current = await selectionText(run);
      return {
        action: "Replace selection",
        target: current === "" ? "Cursor position (nothing selected)" : "Current selection",
        content: clip(text),
        note: current === "" ? undefined : `Replaces: ${clip(current, 500)}`,
      };
    },
    execute: ({ text }) =>
      run(async (context) => {
        const range = context.document.getSelection().insertText(text, "Replace");
        range.load("text");
        await context.sync();
        return { replaced: true, characters: range.text.length };
      }),
  });

  const insertParagraph = defineTool<{ text: string; location: ParagraphLocation }>({
    name: "insert_paragraph",
    description:
      "Inserts a new paragraph of plain text at the start or end of the document, or after the selection.",
    parameters: {
      type: "object",
      properties: {
        text: { type: "string", description: "Paragraph text." },
        location: {
          type: "string",
          enum: LOCATIONS,
          description: "Where to insert the paragraph.",
        },
      },
      required: ["text", "location"],
      additionalProperties: false,
    },
    kind: "write",
    parse: (raw) => {
      const location = raw.location;
      if (typeof location !== "string" || !LOCATIONS.includes(location as ParagraphLocation)) {
        throw new ToolArgumentError(`"location" must be one of ${LOCATIONS.join(", ")}.`);
      }
      return { text: requireString(raw, "text"), location: location as ParagraphLocation };
    },
    preview: ({ text, location }) => ({
      action: "Insert paragraph",
      target: LOCATION_LABELS[location],
      content: clip(text),
    }),
    execute: ({ text, location }) =>
      run(async (context) => {
        if (location === "afterSelection") {
          context.document.getSelection().insertParagraph(text, "After");
        } else {
          context.document.body.insertParagraph(text, location === "start" ? "Start" : "End");
        }
        await context.sync();
        return { inserted: true, location };
      }),
  });

  return [getSelection, getDocumentText, replaceSelection, insertParagraph];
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
