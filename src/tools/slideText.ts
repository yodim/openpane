import { TextRun, parseInline } from "./markdown";

/**
 * Text for slides. Unlike document Markdown, every line is its own paragraph, because that is how
 * slide text is written: "- " or "* " starts a bullet, indentation makes sub-bullets, "1. " keeps
 * its number as text, "# " makes a bold line, and **bold**, *italic* and `code` work inside a line.
 */

export interface SlideParagraph {
  runs: TextRun[];
  bullet: boolean;
  /** Nesting level, 0 for top-level text. */
  level: number;
}

/** A paragraph placed in the full text of a shape, with its formatted spans. */
export interface PlacedParagraph extends SlideParagraph {
  start: number;
  length: number;
}

export interface SpanFormat {
  start: number;
  length: number;
  bold?: boolean;
  italic?: boolean;
  code?: boolean;
}

export interface SlideTextLayout {
  /** Paragraphs joined with "\n", which PowerPoint turns into paragraph breaks. */
  text: string;
  paragraphs: PlacedParagraph[];
  spans: SpanFormat[];
}

const MAX_LEVEL = 8;
const BULLET = /^([ \t]*)[-*+•][ \t]+(.*)$/;
const NUMBERED = /^([ \t]*)(\d{1,3}[.)])[ \t]+(.*)$/;
const HEADING = /^[ \t]*#{1,6}[ \t]+(.*)$/;

function indentWidth(whitespace: string): number {
  let width = 0;
  for (const char of whitespace) width += char === "\t" ? 4 : 1;
  return width;
}

export function parseSlideText(text: string): SlideParagraph[] {
  const paragraphs: SlideParagraph[] = [];
  // Indentation of each open list level; two more spaces than the parent open a sub-level.
  const indents: number[] = [];
  const levelFor = (indent: number) => {
    while (indents.length > 0 && indent < indents[indents.length - 1]) indents.pop();
    if (indents.length === 0 || indent >= indents[indents.length - 1] + 2) indents.push(indent);
    return Math.min(indents.length - 1, MAX_LEVEL);
  };

  for (const line of text.replace(/\r\n?/g, "\n").split("\n")) {
    if (line.trim() === "") continue;
    const bullet = BULLET.exec(line);
    if (bullet && !/^[ \t]*([-*_])([ \t]*\1){2,}[ \t]*$/.test(line)) {
      const level = levelFor(indentWidth(bullet[1]));
      paragraphs.push({ runs: parseInline(bullet[2].trim()), bullet: true, level });
      continue;
    }
    const numbered = NUMBERED.exec(line);
    if (numbered) {
      const level = levelFor(indentWidth(numbered[1]));
      const runs = [{ text: `${numbered[2]} ` }, ...parseInline(numbered[3].trim())];
      paragraphs.push({ runs, bullet: false, level });
      continue;
    }
    indents.length = 0;
    const heading = HEADING.exec(line);
    if (heading) {
      const runs = parseInline(heading[1].trim()).map((run) => ({ ...run, bold: true }));
      paragraphs.push({ runs, bullet: false, level: 0 });
      continue;
    }
    paragraphs.push({ runs: parseInline(line.trim()), bullet: false, level: 0 });
  }
  return paragraphs;
}

/** Plain text of slide paragraphs, one line each. */
export function slideTextPlain(paragraphs: SlideParagraph[]): string {
  return layoutSlideText(paragraphs).text;
}

/** Works out the full text and where each paragraph and formatted span sits in it. */
export function layoutSlideText(paragraphs: SlideParagraph[]): SlideTextLayout {
  const placed: PlacedParagraph[] = [];
  const spans: SpanFormat[] = [];
  let offset = 0;
  for (const paragraph of paragraphs) {
    const start = offset;
    for (const run of paragraph.runs) {
      if (run.text !== "" && (run.bold || run.italic || run.code)) {
        spans.push({
          start: offset,
          length: run.text.length,
          ...(run.bold ? { bold: true } : {}),
          ...(run.italic ? { italic: true } : {}),
          ...(run.code ? { code: true } : {}),
        });
      }
      offset += run.text.length;
    }
    placed.push({ ...paragraph, start, length: offset - start });
    offset += 1; // the paragraph break
  }
  return {
    text: placed.map((paragraph) => runsOf(paragraph)).join("\n"),
    paragraphs: placed,
    spans,
  };
}

function runsOf(paragraph: SlideParagraph): string {
  return paragraph.runs.map((run) => run.text).join("");
}
