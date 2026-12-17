/**
 * A small Markdown parser for the content the model writes into documents. It covers the subset
 * models use (headings, lists, tables, quotes, code, emphasis, links) and turns it into plain data,
 * so the Office writers stay simple and the result is predictable. Anything it does not recognise
 * stays as literal text. Raw HTML is never interpreted.
 */

export interface TextRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  strike?: boolean;
  code?: boolean;
  /** Link target; only http(s) and mailto links are kept. */
  link?: string;
}

export interface ListItem {
  /** Nesting level, 0 for the outer list. */
  level: number;
  ordered: boolean;
  /** Number written in front of the first item of an ordered list, when it is not 1. */
  start?: number;
  runs: TextRun[];
}

export type MarkdownBlock =
  | { type: "heading"; level: number; runs: TextRun[] }
  | { type: "paragraph"; runs: TextRun[] }
  | { type: "quote"; runs: TextRun[] }
  | { type: "code"; lines: string[] }
  | { type: "list"; items: ListItem[] }
  | { type: "table"; header: string[]; rows: string[][] };

const MAX_LIST_LEVEL = 8;

const FENCE = /^ {0,3}(`{3,}|~{3,})/;
const HEADING = /^ {0,3}(#{1,6})(?:[ \t]+(.*?))?(?:[ \t]+#+)?[ \t]*$/;
const RULE = /^ {0,3}([-*_])(?:[ \t]*\1){2,}[ \t]*$/;
const QUOTE = /^ {0,3}>[ \t]?(.*)$/;
const LIST_ITEM = /^([ \t]*)([-*+]|\d{1,9}[.)])[ \t]+(.*)$/;
const TABLE_DELIMITER = /^[ \t]*\|?[ \t]*:?-+:?[ \t]*(\|[ \t]*:?-+:?[ \t]*)*\|?[ \t]*$/;

export function parseMarkdown(markdown: string): MarkdownBlock[] {
  const lines = markdown.replace(/\r\n?/g, "\n").split("\n");
  const blocks: MarkdownBlock[] = [];
  let i = 0;

  while (i < lines.length) {
    const line = lines[i];
    if (line.trim() === "") {
      i += 1;
      continue;
    }

    const fence = FENCE.exec(line);
    if (fence) {
      const marker = fence[1];
      const code: string[] = [];
      i += 1;
      while (i < lines.length && !lines[i].trimStart().startsWith(marker)) {
        code.push(lines[i]);
        i += 1;
      }
      i += 1; // closing fence (or end of text)
      blocks.push({ type: "code", lines: code.length > 0 ? code : [""] });
      continue;
    }

    const heading = HEADING.exec(line);
    if (heading) {
      blocks.push({
        type: "heading",
        level: heading[1].length,
        runs: parseInline(heading[2] ?? ""),
      });
      i += 1;
      continue;
    }

    if (RULE.test(line)) {
      // Horizontal rules have no direct equivalent in the document: they are dropped.
      i += 1;
      continue;
    }

    if (isTableStart(lines, i)) {
      const header = splitTableRow(lines[i]);
      const rows: string[][] = [];
      i += 2;
      while (i < lines.length && lines[i].trim() !== "" && lines[i].includes("|")) {
        const cells = splitTableRow(lines[i]);
        rows.push(header.map((_, column) => cells[column] ?? ""));
        i += 1;
      }
      blocks.push({ type: "table", header, rows });
      continue;
    }

    if (QUOTE.test(line)) {
      const quoted: string[] = [];
      while (i < lines.length && QUOTE.test(lines[i])) {
        quoted.push(QUOTE.exec(lines[i])![1]);
        i += 1;
      }
      // Nested blocks inside a quote are flattened into quoted paragraphs.
      for (const block of parseMarkdown(quoted.join("\n"))) {
        blocks.push({ type: "quote", runs: blockRuns(block) });
      }
      continue;
    }

    if (LIST_ITEM.test(line)) {
      const result = parseList(lines, i);
      blocks.push({ type: "list", items: result.items });
      i = result.next;
      continue;
    }

    const paragraph: string[] = [];
    while (i < lines.length && lines[i].trim() !== "" && !startsBlock(lines, i)) {
      paragraph.push(lines[i].trim());
      i += 1;
    }
    blocks.push({ type: "paragraph", runs: parseInline(paragraph.join(" ")) });
  }

  return blocks;
}

/** True when the Markdown is a single paragraph, which can be written inline, inside a sentence. */
export function isInlineContent(blocks: MarkdownBlock[]): boolean {
  return blocks.length === 1 && blocks[0].type === "paragraph";
}

/** Plain text of a block list, one line per paragraph, list item or table row. */
export function blocksToPlainText(blocks: MarkdownBlock[]): string {
  const lines: string[] = [];
  for (const block of blocks) {
    switch (block.type) {
      case "code":
        lines.push(...block.lines);
        break;
      case "list":
        for (const item of block.items) lines.push(runsText(item.runs));
        break;
      case "table":
        for (const row of [block.header, ...block.rows]) lines.push(row.join("\t"));
        break;
      default:
        lines.push(runsText(block.runs));
    }
  }
  return lines.join("\n");
}

export function runsText(runs: TextRun[]): string {
  return runs.map((run) => run.text).join("");
}

function blockRuns(block: MarkdownBlock): TextRun[] {
  switch (block.type) {
    case "code":
      return [{ text: block.lines.join(" "), code: true }];
    case "list":
      return block.items.flatMap((item, index) =>
        index === 0 ? item.runs : [{ text: " " }, ...item.runs]
      );
    case "table":
      return [{ text: [block.header, ...block.rows].map((row) => row.join(" ")).join(" ") }];
    default:
      return block.runs;
  }
}

function startsBlock(lines: string[], i: number): boolean {
  const line = lines[i];
  return (
    FENCE.test(line) ||
    HEADING.test(line) ||
    RULE.test(line) ||
    QUOTE.test(line) ||
    LIST_ITEM.test(line) ||
    isTableStart(lines, i)
  );
}

function isTableStart(lines: string[], i: number): boolean {
  const next = lines[i + 1];
  return (
    lines[i].includes("|") &&
    next !== undefined &&
    next.includes("-") &&
    TABLE_DELIMITER.test(next) &&
    (next.includes("|") || lines[i].trim().startsWith("|"))
  );
}

function splitTableRow(line: string): string[] {
  let text = line.trim();
  if (text.startsWith("|")) text = text.slice(1);
  if (text.endsWith("|") && !text.endsWith("\\|")) text = text.slice(0, -1);
  const cells: string[] = [];
  let current = "";
  for (let i = 0; i < text.length; i += 1) {
    if (text[i] === "\\" && text[i + 1] === "|") {
      current += "|";
      i += 1;
    } else if (text[i] === "|") {
      cells.push(current);
      current = "";
    } else {
      current += text[i];
    }
  }
  cells.push(current);
  return cells.map((cell) => runsText(parseInline(cell.trim())));
}

function indentWidth(whitespace: string): number {
  let width = 0;
  for (const char of whitespace) width += char === "\t" ? 4 : 1;
  return width;
}

function parseList(lines: string[], start: number): { items: ListItem[]; next: number } {
  const items: ListItem[] = [];
  // Indentation of each open level; an item's level is the number of open levels it is nested in.
  const indents: number[] = [];
  let i = start;
  let text: string[] = [];

  const flush = () => {
    if (items.length > 0 && text.length > 0) {
      items[items.length - 1].runs = parseInline(text.join(" "));
    }
    text = [];
  };

  while (i < lines.length) {
    const line = lines[i];
    const match = LIST_ITEM.exec(line);
    if (match && !RULE.test(line)) {
      const indent = indentWidth(match[1]);
      while (indents.length > 0 && indent < indents[indents.length - 1]) indents.pop();
      // Two more spaces than the parent item open a nested level; less is the same level.
      if (indents.length === 0 || indent >= indents[indents.length - 1] + 2) indents.push(indent);
      const level = Math.min(indents.length - 1, MAX_LIST_LEVEL);
      const ordered = /\d/.test(match[2]);
      const root = items.find((item) => item.level === 0);
      // A change between bullets and numbers at the outer level starts a new list.
      if (level === 0 && root && root.ordered !== ordered) break;
      flush();
      const number = ordered ? parseInt(match[2], 10) : undefined;
      const previous = items[items.length - 1];
      const startsLevel = !previous || previous.level < level || previous.ordered !== ordered;
      items.push({
        level,
        ordered,
        ...(ordered && startsLevel && number !== 1 ? { start: number } : {}),
        runs: [],
      });
      text.push(match[3].trim());
      i += 1;
      continue;
    }
    if (line.trim() === "") {
      // A blank line ends the list unless the next non-blank line is another item or indented text.
      let next = i + 1;
      while (next < lines.length && lines[next].trim() === "") next += 1;
      const following = lines[next];
      if (
        following !== undefined &&
        (LIST_ITEM.test(following) || /^[ \t]{2,}\S/.test(following))
      ) {
        i = next;
        continue;
      }
      break;
    }
    if (/^[ \t]+\S/.test(line) || !startsBlock(lines, i)) {
      // Continuation of the current item, indented or lazy.
      text.push(line.trim());
      i += 1;
      continue;
    }
    break;
  }
  flush();
  return { items, next: i };
}

const ESCAPABLE = /[\\`*_{}[\]()#+\-.!|~<>]/;

/** Splits inline Markdown into runs. Unmatched markers stay as literal text. */
export function parseInline(text: string, format: Omit<TextRun, "text"> = {}): TextRun[] {
  const runs: TextRun[] = [];
  const closers: CloserMemo = new Map();
  let buffer = "";
  const flush = () => {
    if (buffer !== "") runs.push({ ...format, text: buffer });
    buffer = "";
  };

  let i = 0;
  while (i < text.length) {
    const char = text[i];

    if (char === "\\" && i + 1 < text.length && ESCAPABLE.test(text[i + 1])) {
      buffer += text[i + 1];
      i += 2;
      continue;
    }

    if (char === "`") {
      const ticks = runLength(text, i, "`");
      const close = findCodeClose(text, i + ticks, ticks);
      if (close !== -1) {
        flush();
        let code = text.slice(i + ticks, close);
        if (code.startsWith(" ") && code.endsWith(" ") && code.trim() !== "")
          code = code.slice(1, -1);
        runs.push({ ...format, text: code, code: true });
        i = close + ticks;
        continue;
      }
      buffer += text.slice(i, i + ticks);
      i += ticks;
      continue;
    }

    if (char === "[") {
      const link = matchLink(text, i);
      if (link) {
        flush();
        const inner = parseInline(link.label, link.url ? { ...format, link: link.url } : format);
        runs.push(...inner);
        i = link.end;
        continue;
      }
    }

    if (char === "<") {
      const auto = /^<((?:https?:\/\/|mailto:)[^\s<>]+)>/i.exec(text.slice(i));
      if (auto) {
        flush();
        runs.push({ ...format, text: auto[1].replace(/^mailto:/i, ""), link: auto[1] });
        i += auto[0].length;
        continue;
      }
    }

    if (char === "*" || char === "_" || char === "~") {
      const length = runLength(text, i, char);
      const size = char === "~" ? 2 : Math.min(length, 3);
      if ((char !== "~" || length === 2) && isOpener(text, i, length, char)) {
        const close = findEmphasisClose(text, i + length, char, size, closers);
        if (close !== -1) {
          buffer += char.repeat(length - size); // markers beyond three stay literal
          flush();
          const inner = { ...format };
          if (char === "~") inner.strike = true;
          else {
            if (size !== 2) inner.italic = true;
            if (size !== 1) inner.bold = true;
          }
          runs.push(...parseInline(text.slice(i + length, close), inner));
          i = close + size;
          continue;
        }
      }
      buffer += text.slice(i, i + length);
      i += length;
      continue;
    }

    buffer += char;
    i += 1;
  }
  flush();
  return mergeRuns(runs);
}

function runLength(text: string, at: number, char: string): number {
  let end = at;
  while (text[end] === char) end += 1;
  return end - at;
}

function findCodeClose(text: string, from: number, ticks: number): number {
  let i = text.indexOf("`".repeat(ticks), from);
  while (i !== -1) {
    if (runLength(text, i, "`") === ticks) return i;
    i = text.indexOf("`".repeat(ticks), i + runLength(text, i, "`"));
  }
  return -1;
}

const isSpace = (char: string | undefined) => char === undefined || /\s/.test(char);
const isWordChar = (char: string | undefined) => char !== undefined && /[\p{L}\p{N}]/u.test(char);

function isOpener(text: string, at: number, length: number, char: string): boolean {
  if (isSpace(text[at + length])) return false;
  return !(char === "_" && isWordChar(text[at - 1]));
}

function isCloser(text: string, at: number, length: number, char: string): boolean {
  if (isSpace(text[at - 1])) return false;
  return !(char === "_" && isWordChar(text[at + length]));
}

/** Results of findEmphasisClose for one text, keyed by marker, position and opener size. */
type CloserMemo = Map<string, number>;

/**
 * Finds the closing marker for an opener of `size` characters, skipping nested pairs.
 *
 * Where the search ends depends only on the position it has reached, so every marker it passes is
 * remembered with the result. Without that, each opener that never closes searches the rest of the
 * text again for every opener after it, and a line such as "*.txt, *.csv, …" takes time that
 * doubles with each marker.
 */
function findEmphasisClose(
  text: string,
  from: number,
  char: string,
  size: number,
  memo: CloserMemo
): number {
  const passed: string[] = [];
  let result = -1;
  let i = from;
  while (i < text.length) {
    const current = text[i];
    if (current === "\\") {
      i += 2;
      continue;
    }
    if (current === "`") {
      const ticks = runLength(text, i, "`");
      const close = findCodeClose(text, i + ticks, ticks);
      i = close === -1 ? i + ticks : close + ticks;
      continue;
    }
    if (current !== char) {
      i += 1;
      continue;
    }
    const key = `${char}${i}:${size}`;
    const known = memo.get(key);
    if (known !== undefined) {
      result = known;
      break;
    }
    passed.push(key);
    const length = runLength(text, i, char);
    if (isCloser(text, i, length, char) && length >= size) {
      result = i;
      break;
    }
    if (isOpener(text, i, length, char) && !isCloser(text, i, length, char)) {
      // A nested opener: skip past its own closer.
      const nestedSize = char === "~" ? 2 : Math.min(length, 3);
      const nested = findEmphasisClose(text, i + nestedSize, char, nestedSize, memo);
      if (nested !== -1) {
        i = nested + nestedSize;
        continue;
      }
    }
    i += length;
  }
  for (const key of passed) memo.set(key, result);
  return result;
}

function matchLink(
  text: string,
  at: number
): { label: string; url: string | undefined; end: number } | null {
  let depth = 0;
  let close = -1;
  for (let i = at; i < text.length; i += 1) {
    if (text[i] === "\\") {
      i += 1;
    } else if (text[i] === "[") {
      depth += 1;
    } else if (text[i] === "]") {
      depth -= 1;
      if (depth === 0) {
        close = i;
        break;
      }
    }
  }
  if (close === -1 || text[close + 1] !== "(") return null;
  // Balanced parentheses, so URLs such as .../Word_(software) keep their closing parenthesis.
  let end = -1;
  depth = 0;
  for (let i = close + 1; i < text.length; i += 1) {
    if (text[i] === "(") depth += 1;
    else if (text[i] === ")" && --depth === 0) {
      end = i;
      break;
    }
  }
  if (end === -1) return null;
  const target = text
    .slice(close + 2, end)
    .trim()
    .replace(/\s+["'].*["']$/, "")
    .replace(/^<(.*)>$/, "$1");
  return { label: text.slice(at + 1, close), url: safeUrl(target), end: end + 1 };
}

/** Keeps web and mail links only; anything else (javascript:, file:, relative paths) is dropped. */
export function safeUrl(url: string): string | undefined {
  return /^(https?:\/\/|mailto:)\S+$/i.test(url) ? url : undefined;
}

function sameFormat(a: TextRun, b: TextRun): boolean {
  return (
    !!a.bold === !!b.bold &&
    !!a.italic === !!b.italic &&
    !!a.strike === !!b.strike &&
    !!a.code === !!b.code &&
    a.link === b.link
  );
}

function mergeRuns(runs: TextRun[]): TextRun[] {
  const merged: TextRun[] = [];
  for (const run of runs) {
    if (run.text === "") continue;
    const last = merged[merged.length - 1];
    if (last && sameFormat(last, run)) last.text += run.text;
    else merged.push({ ...run });
  }
  return merged;
}
