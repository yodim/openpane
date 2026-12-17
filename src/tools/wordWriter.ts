/* global Word */

import { undoPartial } from "./common";
import type { ListItem, MarkdownBlock, TextRun } from "./markdown";

/**
 * Writes parsed Markdown into a Word document with native styles: headings use Heading 1 to 6,
 * lists are Word lists, tables are Word tables. Needs WordApi 1.3.
 */

/** Where new content goes. */
export type WriteAnchor =
  | { at: "start" }
  | { at: "end" }
  | { at: "afterParagraph"; paragraph: Word.Paragraph }
  | { at: "afterTable"; table: Word.Table };

/** Font used for inline code and code blocks. */
export const CODE_FONT = "Consolas";

/** Built-in style names, such as "Heading1"; they do not depend on the language of Word. */
export type BuiltInStyle = Word.Paragraph["styleBuiltIn"];

const BULLETS = ["Solid", "Hollow", "Square"] as const;
const NUMBERING = ["Arabic", "LowerLetter", "LowerRoman"] as const;

type Cursor =
  | { kind: "start" }
  | { kind: "end" }
  /** `spare`: an empty paragraph left after a table, used by the next block instead of a new one. */
  | { kind: "paragraph"; paragraph: Word.Paragraph; spare: boolean }
  | { kind: "list"; list: Word.List }
  | { kind: "table"; table: Word.Table };

export interface WriteResult {
  /** Paragraphs, list items and table cells written. */
  paragraphs: number;
  tables: number;
}

export async function writeBlocks(
  context: Word.RequestContext,
  blocks: MarkdownBlock[],
  anchor: WriteAnchor
): Promise<WriteResult> {
  const body = context.document.body;
  let cursor: Cursor =
    anchor.at === "afterParagraph"
      ? { kind: "paragraph", paragraph: anchor.paragraph, spare: false }
      : anchor.at === "afterTable"
        ? { kind: "table", table: anchor.table }
        : { kind: anchor.at };
  let first = true;
  const result: WriteResult = { paragraphs: 0, tables: 0 };
  /** Every paragraph and table added, in the order they were added. */
  const inserted: Array<Word.Paragraph | Word.Table> = [];

  /** Adds an empty paragraph after the cursor. */
  const addParagraph = async (): Promise<Word.Paragraph> => {
    let paragraph: Word.Paragraph;
    switch (cursor.kind) {
      case "start":
        paragraph = body.insertParagraph("", "Start");
        break;
      case "end":
        paragraph = body.insertParagraph("", "End");
        break;
      case "paragraph":
        if (cursor.spare) {
          cursor.spare = false;
          return cursor.paragraph;
        }
        paragraph = cursor.paragraph.insertParagraph("", "After");
        break;
      case "list":
        // Inserting after a list (not at its end) gives a paragraph outside the list.
        paragraph = cursor.list.insertParagraph("", "After");
        break;
      case "table":
        paragraph = cursor.table.insertParagraph("", "After");
        break;
    }
    inserted.push(paragraph);
    result.paragraphs += 1;
    if (first) {
      // A new paragraph takes the formatting of the one it follows, list membership included.
      // Only the first one can follow a paragraph of the document; check it once.
      first = false;
      paragraph.load("isListItem");
      await context.sync();
      if (paragraph.isListItem) paragraph.detachFromList();
    }
    return paragraph;
  };

  const writeParagraph = async (style: BuiltInStyle, runs: TextRun[], code = false) => {
    const paragraph = await addParagraph();
    paragraph.styleBuiltIn = style;
    writeRuns(paragraph, code ? runs.map((run) => ({ ...run, code: true })) : runs);
    cursor = { kind: "paragraph", paragraph, spare: false };
  };

  const writeAll = async () => {
    for (const block of blocks) {
      switch (block.type) {
        case "heading":
          await writeParagraph(`Heading${block.level}` as BuiltInStyle, block.runs);
          break;
        case "paragraph":
          await writeParagraph("Normal", block.runs);
          break;
        case "quote":
          await writeParagraph("Quote", block.runs);
          break;
        case "code":
          for (const line of block.lines) await writeParagraph("NoSpacing", [{ text: line }], true);
          break;
        case "list": {
          const head = await addParagraph();
          head.styleBuiltIn = "ListParagraph";
          writeRuns(head, block.items[0].runs);
          const list = head.startNewList();
          list.load("id");
          // eslint-disable-next-line office-addins/no-context-sync-in-loop -- once per list
          await context.sync();
          configureLevels(list, block.items);
          head.listItem.level = block.items[0].level;
          for (const item of block.items.slice(1)) {
            const paragraph = list.insertParagraph("", "End");
            inserted.push(paragraph);
            writeRuns(paragraph, item.runs);
            paragraph.listItem.level = item.level;
            result.paragraphs += 1;
          }
          cursor = { kind: "list", list };
          break;
        }
        case "table": {
          const values = [block.header, ...block.rows];
          const rows = values.length;
          const columns = block.header.length;
          let table: Word.Table;
          if (cursor.kind === "start" || cursor.kind === "end") {
            const location = cursor.kind === "start" ? "Start" : "End";
            table = body.insertTable(rows, columns, location, values);
            cursor = { kind: "table", table };
          } else if (cursor.kind === "paragraph" && !first) {
            // After a paragraph written here, or after the empty paragraph that follows a table
            // written here, which then keeps the two tables apart (Word merges tables that touch).
            table = cursor.paragraph.insertTable(rows, columns, "After", values);
            cursor = { kind: "table", table };
          } else if (cursor.kind === "table") {
            const separator = await addParagraph();
            separator.styleBuiltIn = "Normal";
            table = separator.insertTable(rows, columns, "After", values);
            cursor = { kind: "table", table };
          } else {
            // After a list or after the document's own paragraph: the table goes before a fresh,
            // checked empty paragraph, which the next block then uses.
            const spare = await addParagraph();
            spare.styleBuiltIn = "Normal";
            table = spare.insertTable(rows, columns, "Before", values);
            cursor = { kind: "paragraph", paragraph: spare, spare: true };
          }
          inserted.push(table);
          table.getRange("Whole").styleBuiltIn = "Normal";
          table.styleBuiltIn = "TableGrid";
          table.headerRowCount = 1;
          table.rows.getFirst().font.bold = true;
          result.tables += 1;
          result.paragraphs += rows * columns;
          break;
        }
      }
    }
    await context.sync();
  };

  try {
    await writeAll();
  } catch (error) {
    await removeInserted(context, inserted);
    throw error;
  }
  return result;
}

/**
 * Removes what a failed write inserted. Office.js applies a failed batch up to the step that
 * failed: the objects created before it exist, and it refuses to use those created after it,
 * which never existed. Deleting in creation order therefore removes all that was written.
 */
function removeInserted(
  context: Word.RequestContext,
  inserted: Array<Word.Paragraph | Word.Table>
): Promise<void> {
  return undoPartial(context, () => {
    for (const item of inserted) {
      try {
        item.delete();
      } catch {
        break;
      }
    }
  });
}

/**
 * Replaces a range with formatted runs, inside the paragraph it belongs to. The runs keep the
 * formatting around the range and add their own emphasis on top.
 */
export function writeInline(range: Word.Range, runs: TextRun[]): void {
  if (runs.length === 0) {
    range.insertText("", "Replace");
    return;
  }
  // Insert every run first, then format: a run inserted after a formatted one would inherit it.
  const ranges: Word.Range[] = [];
  let current = range.insertText(runs[0].text, "Replace");
  ranges.push(current);
  for (const run of runs.slice(1)) {
    current = current.insertText(run.text, "After");
    ranges.push(current);
  }
  ranges.forEach((inserted, index) => applyRunFormat(inserted, runs[index]));
}

function writeRuns(paragraph: Word.Paragraph, runs: TextRun[]): void {
  const ranges = runs
    .filter((run) => run.text !== "")
    .map((run) => ({ run, range: paragraph.insertText(run.text, "End") }));
  for (const { run, range } of ranges) applyRunFormat(range, run);
}

function applyRunFormat(range: Word.Range, run: TextRun): void {
  // Only switch formatting on: switching it off would override the paragraph style (a bold heading).
  if (run.bold) range.font.bold = true;
  if (run.italic) range.font.italic = true;
  if (run.strike) range.font.strikeThrough = true;
  if (run.code) range.font.name = CODE_FONT;
  if (run.link) range.hyperlink = run.link;
}

function configureLevels(list: Word.List, items: ListItem[]): void {
  const configured = new Set<number>();
  for (const item of items) {
    if (configured.has(item.level)) continue;
    configured.add(item.level);
    if (item.ordered) {
      list.setLevelNumbering(item.level, NUMBERING[item.level % 3], [item.level, "."]);
      list.setLevelStartingNumber(item.level, item.start ?? 1);
    } else {
      list.setLevelBullet(item.level, BULLETS[item.level % 3]);
    }
  }
}
