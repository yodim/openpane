/** Plain-text search used to locate passages, with the options of Word's Find. */

import { ToolArgumentError, optionalBoolean, requireString } from "./common";

export interface SearchOptions {
  matchCase: boolean;
  wholeWord: boolean;
}

export interface TextMatch {
  start: number;
  end: number;
}

/** Longest search text Word accepts. */
export const MAX_SEARCH_LENGTH = 255;

const isWordChar = (char: string | undefined) => char !== undefined && /[\p{L}\p{N}_]/u.test(char);

function escapeRegExp(text: string): string {
  return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
}

/** Every match of `query` in `text`, without overlaps, from left to right. */
export function findMatches(text: string, query: string, options: SearchOptions): TextMatch[] {
  if (query === "") return [];
  const pattern = new RegExp(escapeRegExp(query), options.matchCase ? "gu" : "giu");
  const matches: TextMatch[] = [];
  let found: RegExpExecArray | null;
  while ((found = pattern.exec(text)) !== null) {
    const start = found.index;
    const end = start + found[0].length;
    if (options.wholeWord && (isWordChar(text[start - 1]) || isWordChar(text[end]))) {
      pattern.lastIndex = start + 1;
      continue;
    }
    matches.push({ start, end });
  }
  return matches;
}

/** Text around a match, cut to `radius` characters on each side. */
export function matchContext(
  text: string,
  match: TextMatch,
  radius = 40
): { before: string; match: string; after: string } {
  const from = Math.max(0, match.start - radius);
  const to = Math.min(text.length, match.end + radius);
  return {
    before: (from > 0 ? "…" : "") + text.slice(from, match.start),
    match: text.slice(match.start, match.end),
    after: text.slice(match.end, to) + (to < text.length ? "…" : ""),
  };
}

/** Escapes a literal search text for Word's Find, where ^ starts a special code such as ^p. */
export function toWordSearchText(query: string): string {
  return query.replace(/\^/g, "^^");
}

export const SEARCH_OPTION_PROPERTIES = {
  matchCase: {
    type: "boolean",
    description: "Match upper and lower case exactly (default false).",
  },
  wholeWord: {
    type: "boolean",
    description: "Match whole words only, not parts of longer words (default false).",
  },
};

export function parseSearchText(raw: Record<string, unknown>, key: string): string {
  const text = requireString(raw, key);
  if (text.length > MAX_SEARCH_LENGTH) {
    throw new ToolArgumentError(`"${key}" must be at most ${MAX_SEARCH_LENGTH} characters.`);
  }
  if (/[\r\n]/.test(text)) {
    throw new ToolArgumentError(`"${key}" must be text within one paragraph (no line breaks).`);
  }
  return text;
}

export function parseSearchOptions(raw: Record<string, unknown>): SearchOptions {
  return {
    matchCase: optionalBoolean(raw, "matchCase", false),
    wholeWord: optionalBoolean(raw, "wholeWord", false),
  };
}
