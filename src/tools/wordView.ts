/* global Word, OfficeExtension */

import type { RequirementCheck } from "./common";

/**
 * The document as the Word tools read it: as if every pending tracked change were accepted, as
 * Word's No Markup view shows it. Word's own text keeps the text a tracked change deletes, and its
 * paragraph list keeps a paragraph deleted whole, until someone accepts the change. Read as is,
 * the model would see deleted text, count deleted paragraphs and take an edit it had just made for
 * one that failed. Reads and edits number paragraphs from the same list, so that the number the
 * model read is the paragraph an edit changes.
 */

/** What the running Word offers to read tracked changes. */
export interface WordView {
  /** getReviewedText: the text as if every change were accepted (WordApi 1.4). */
  reviewedText: boolean;
  /** getTrackedChanges: a cheap check for deleted text (WordApi 1.6). */
  trackedChanges: boolean;
}

export function wordView(isSupported: RequirementCheck): WordView {
  const supports = (version: string) => {
    try {
      return isSupported("WordApi", version);
    } catch {
      return false;
    }
  };
  return { reviewedText: supports("1.4"), trackedChanges: supports("1.6") };
}

/** Added to what the model reads when a pending tracked change leaves some text out. */
export const PENDING_DELETIONS_NOTE =
  "The document has tracked changes that nobody has accepted or rejected yet. Text is shown as if every change were accepted: deleted text is left out, and a paragraph deleted whole has no number. Word keeps showing deleted text, struck through, until the changes are accepted or rejected: it does not mean that an edit failed, so do not make the edit again.";

/** A range, paragraph or body: what getReviewedText can read. */
interface Reviewable {
  text: string;
  getReviewedText(version: "Current"): OfficeExtension.ClientResult<string>;
}

/**
 * Queues the check for pending tracked deletions; the answer is known after the next sync. Without
 * getTrackedChanges there is no cheap check, so the text is always read as reviewed.
 */
function queueDeletionCheck(context: Word.RequestContext, view: WordView): () => boolean {
  if (!view.reviewedText) return () => false;
  if (!view.trackedChanges) return () => true;
  const changes = context.document.body.getTrackedChanges();
  changes.load("type");
  return () => changes.items.some((change) => change.type === "Deleted");
}

function hasDeletion(changes: Word.TrackedChangeCollection | null | undefined): boolean {
  return changes?.items.some((change) => change.type === "Deleted") ?? false;
}

/** Text that getReviewedText may end with and paragraph.text leaves out: paragraph and cell marks. */
const END_MARKS = "\r\n\u0007";

function withoutEndMarks(text: string): string {
  let end = text.length;
  while (end > 0 && END_MARKS.includes(text[end - 1])) end -= 1;
  return text.slice(0, end);
}

/** The texts as if every change were accepted, in one sync, without a paragraph mark at the end. */
async function reviewedTexts(
  context: Word.RequestContext,
  targets: Reviewable[]
): Promise<string[]> {
  const results = targets.map((target) => target.getReviewedText("Current"));
  await context.sync();
  return results.map((result) => withoutEndMarks(result.value));
}

/** A paragraph as the tools number and show it. */
export interface DocParagraph {
  paragraph: Word.Paragraph;
  /** Its text as if every tracked change were accepted. */
  text: string;
  /** The last paragraph of the body, which Word never deletes. */
  last: boolean;
}

export interface ParagraphList {
  items: DocParagraph[];
  /** The texts are reviewed: check what Find returns in them with keepCurrentMatches. */
  reviewed: boolean;
  /** A pending tracked change leaves some text or a whole paragraph out. */
  pendingDeletions: boolean;
}

/**
 * Every paragraph of the body, table cells included, except those a pending tracked change
 * deletes whole, with their text and the other properties asked for loaded.
 */
export async function loadParagraphs(
  context: Word.RequestContext,
  view: WordView,
  properties = ""
): Promise<ParagraphList> {
  const paragraphs = context.document.body.paragraphs;
  paragraphs.load(properties === "" ? "text" : `text,${properties}`);
  const deletions = queueDeletionCheck(context, view);
  await context.sync();
  const all = paragraphs.items;
  const isLast = (index: number) => index === all.length - 1;
  if (!deletions()) {
    return {
      items: all.map((paragraph, index) => ({
        paragraph,
        text: paragraph.text,
        last: isLast(index),
      })),
      reviewed: false,
      pendingDeletions: false,
    };
  }
  const texts = await reviewedTexts(context, all);
  // An empty paragraph has no deleted text to tell by: only its tracked changes say whether its
  // paragraph mark is deleted.
  const marks = view.trackedChanges
    ? all.map((paragraph) =>
        paragraph.text === "" ? paragraph.getTrackedChanges().load("type") : null
      )
    : [];
  if (marks.some((changes) => changes !== null)) await context.sync();
  const items: DocParagraph[] = [];
  all.forEach((paragraph, index) => {
    const deletedWhole =
      texts[index] === "" && (paragraph.text !== "" || hasDeletion(marks[index]));
    if (!deletedWhole) items.push({ paragraph, text: texts[index], last: isLast(index) });
  });
  return {
    items,
    reviewed: true,
    pendingDeletions:
      items.length < all.length || items.some((item) => item.text !== item.paragraph.text),
  };
}

/** The text of a range or of the body as if every tracked change were accepted. */
export async function readText(
  context: Word.RequestContext,
  view: WordView,
  target: Word.Range | Word.Body
): Promise<{ text: string; pendingDeletions: boolean }> {
  target.load("text");
  const deletions = queueDeletionCheck(context, view);
  await context.sync();
  if (!deletions()) return { text: target.text, pendingDeletions: false };
  const result = target.getReviewedText("Current");
  await context.sync();
  return { text: result.value, pendingDeletions: result.value !== target.text };
}

/**
 * The selection and the paragraphs it touches, with their texts as if every tracked change were
 * accepted. `selected` is the text Word reports, which tells a selection from a cursor; `deleted`
 * marks the paragraphs a pending change deletes whole.
 */
export async function readSelection(
  context: Word.RequestContext,
  view: WordView
): Promise<{
  selection: Word.Range;
  selected: string;
  text: string;
  paragraphs: Array<{ paragraph: Word.Paragraph; text: string; deleted: boolean }>;
}> {
  const selection = context.document.getSelection();
  selection.load("text");
  const paragraphs = context.document.getSelection().paragraphs;
  paragraphs.load("text,tableNestingLevel");
  const deletions = queueDeletionCheck(context, view);
  await context.sync();
  const items = paragraphs.items;
  const reviewed = deletions()
    ? await reviewedTexts(context, [selection, ...items])
    : [selection.text, ...items.map((paragraph) => paragraph.text)];
  return {
    selection,
    selected: selection.text,
    text: reviewed[0],
    paragraphs: items.map((paragraph, index) => {
      const text = reviewed[index + 1];
      return { paragraph, text, deleted: text === "" && paragraph.text !== "" };
    }),
  };
}

/** Runs Word's Find on the body and keeps the matches that are not deleted text. */
export async function findInBody(
  context: Word.RequestContext,
  view: WordView,
  text: string,
  options: { matchCase: boolean; matchWholeWord: boolean }
): Promise<Word.Range[]> {
  const results = context.document.body.search(text, options);
  results.load("text");
  const deletions = queueDeletionCheck(context, view);
  await context.sync();
  return deletions() ? keepCurrentMatches(context, results.items) : results.items;
}

/**
 * Drops the matches of Word's Find that a pending tracked change deletes, in whole or in part:
 * Find also searches deleted text. The matches must have their text loaded.
 */
export async function keepCurrentMatches(
  context: Word.RequestContext,
  matches: Word.Range[]
): Promise<Word.Range[]> {
  if (matches.length === 0) return matches;
  const reviewed = matches.map((match) => match.getReviewedText("Current"));
  await context.sync();
  // Accepting the changes only takes deleted characters away, so a shorter text has some.
  return matches.filter((match, index) => reviewed[index].value.length >= match.text.length);
}
