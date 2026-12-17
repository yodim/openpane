import type { ToolDefinition } from "../providers/types";

export type ToolKind = "read" | "write";

/** An Office.js requirement set, such as { set: "WordApi", version: "1.3" }. */
export interface Requirement {
  set: string;
  version: string;
}

/** Answers whether the running Office supports a requirement set (Office.context.requirements). */
export type RequirementCheck = (set: string, version: string) => boolean;

/** What a write tool will change, shown to the user before it runs. */
export interface ToolPreview {
  /** Short action label, e.g. "Write values". */
  action: string;
  /** Where the change happens, e.g. "Sheet1!A1:B3" or "End of document". */
  target: string;
  /** The new content, as plain text. Empty when the change only removes content. */
  content: string;
  /** The content that will be replaced or removed, when there is some. */
  current?: string;
  /** Optional note, such as how many places a change touches. */
  note?: string;
  /**
   * What the change applies to that the card does not show, such as slide ids, which stay the same
   * when slides move. Never displayed; checked with the rest of the preview before the write runs.
   */
  basis?: string;
}

const PREVIEW_FIELDS = ["action", "target", "content", "current", "note", "basis"] as const;

/** True when two previews describe the same change. */
export function samePreview(a: ToolPreview, b: ToolPreview): boolean {
  return PREVIEW_FIELDS.every((field) => a[field] === b[field]);
}

export interface ToolSpec<A = Record<string, unknown>> {
  name: string;
  description: string;
  /** JSON schema of the arguments object. */
  parameters: Record<string, unknown>;
  kind: ToolKind;
  /** Requirement set the tool needs; the tool is only offered when the host supports it. */
  requires?: Requirement;
  /** Validates raw arguments from the model; throws ToolArgumentError when they are unusable. */
  parse: (raw: Record<string, unknown>) => A;
  /** Required for write tools: describes the change for the confirmation card. */
  preview?: (args: A) => Promise<ToolPreview> | ToolPreview;
  execute: (args: A) => Promise<unknown>;
}

/**
 * Takes back what a write that failed half way had already done, so the file is left as it was
 * and a retry does not do it twice. Office.js refuses to use an object that a failed batch never
 * created, and the write's own error is the one to report, so errors here are ignored.
 */
export async function undoPartial(
  context: { sync(): Promise<unknown> },
  queue: () => void
): Promise<void> {
  try {
    queue();
    await context.sync();
  } catch {
    // Nothing more can be taken back.
  }
}

/** Type-erased tool, as stored in tool lists. */

export type AnyToolSpec = ToolSpec<any>;

export class ToolArgumentError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "ToolArgumentError";
  }
}

export function defineTool<A>(spec: ToolSpec<A>): ToolSpec<A> {
  if (spec.kind === "write" && !spec.preview) {
    throw new Error(`Write tool ${spec.name} needs a preview for the confirmation card.`);
  }
  return spec;
}

/** Keeps the tools the host can run; tools without a requirement are always kept. */
export function supportedTools(tools: AnyToolSpec[], isSupported: RequirementCheck): AnyToolSpec[] {
  return tools.filter((tool) => {
    if (!tool.requires) return true;
    try {
      return isSupported(tool.requires.set, tool.requires.version);
    } catch {
      return false;
    }
  });
}

export function toToolDefinitions(tools: AnyToolSpec[]): ToolDefinition[] {
  return tools.map((tool) => ({
    type: "function",
    function: { name: tool.name, description: tool.description, parameters: tool.parameters },
  }));
}

export function parseToolArguments(raw: string): Record<string, unknown> {
  if (raw.trim() === "") return {};
  let parsed: unknown;
  try {
    parsed = JSON.parse(raw);
  } catch {
    throw new ToolArgumentError("Arguments are not valid JSON.");
  }
  if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
    throw new ToolArgumentError("Arguments must be a JSON object.");
  }
  return parsed as Record<string, unknown>;
}

export function requireString(
  raw: Record<string, unknown>,
  key: string,
  options: { allowEmpty?: boolean } = {}
): string {
  const value = raw[key];
  if (typeof value !== "string") throw new ToolArgumentError(`"${key}" must be a string.`);
  if (!options.allowEmpty && value.trim() === "")
    throw new ToolArgumentError(`"${key}" must not be empty.`);
  return value;
}

export function optionalInteger(
  raw: Record<string, unknown>,
  key: string,
  min: number,
  max: number
): number | undefined {
  const value = raw[key];
  if (value === undefined || value === null) return undefined;
  if (typeof value !== "number" || !Number.isInteger(value))
    throw new ToolArgumentError(`"${key}" must be an integer.`);
  return Math.min(Math.max(value, min), max);
}

export function requireInteger(raw: Record<string, unknown>, key: string, min: number): number {
  const value = raw[key];
  if (typeof value !== "number" || !Number.isInteger(value) || value < min) {
    throw new ToolArgumentError(`"${key}" must be an integer >= ${min}.`);
  }
  return value;
}

export function optionalBoolean(
  raw: Record<string, unknown>,
  key: string,
  fallback: boolean
): boolean {
  const value = raw[key];
  if (value === undefined || value === null) return fallback;
  if (typeof value !== "boolean") throw new ToolArgumentError(`"${key}" must be true or false.`);
  return value;
}

export function truncate(text: string, maxChars: number): { text: string; truncated: boolean } {
  if (text.length <= maxChars) return { text, truncated: false };
  return { text: text.slice(0, maxChars), truncated: true };
}

/** Shortens text for display in a confirmation card. */
/** Previews show the whole change; this cap only guards the card against huge writes. */
const PREVIEW_MAX_CHARS = 50000;

export function clip(text: string, maxChars = PREVIEW_MAX_CHARS): string {
  return text.length <= maxChars
    ? text
    : `${text.slice(0, maxChars)}\n… (${text.length - maxChars} more characters)`;
}

/** Bundle of tools plus a way to read the current selection for the "Use selection" toggle. */
export interface HostToolset {
  hostName: string;
  tools: AnyToolSpec[];
  readSelection: () => Promise<string>;
  /** Present when the host can record OpenPane's changes as tracked changes (Word). */
  trackChanges?: {
    requires: Requirement;
    /** Turns tracking of OpenPane's own changes on or off. */
    setEnabled: (enabled: boolean) => void;
  };
}
