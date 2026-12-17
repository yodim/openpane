/**
 * Fake of the Word objects used by src/tools/word*.ts: a small document model with paragraphs,
 * runs, lists and tables. Behaviour it copies from Word on purpose, because the tools rely on it:
 * - a paragraph inserted before or after another takes its style and list membership;
 * - text inserted next to a run takes that run's formatting;
 * - body.paragraphs lists table cell paragraphs too, in reading order;
 * - a table at the end of the body is followed by an empty paragraph;
 * - Find matches straight and curly quotes alike;
 * - a table has at most 63 columns;
 * - with change tracking on, deleted text and paragraphs stay in the document, marked deleted:
 *   `text` and Find still include them, getReviewedText("Current") and getTrackedChanges do not.
 *   (Word removes outright text inserted while tracking and then deleted; the fake marks it.)
 * load() is a no-op and properties are live, so sync() only counts calls.
 */

export interface RunFormat {
  bold?: boolean;
  italic?: boolean;
  strikeThrough?: boolean;
  underline?: string;
  name?: string;
  color?: string;
  highlightColor?: string | null;
  hyperlink?: string;
}

export interface FakeRun extends RunFormat {
  text: string;
  /** Deleted while change tracking was on, and not accepted yet. */
  deleted?: boolean;
}

/** Word's ClientResult: the value is read after sync. */
function result<T>(read: () => T) {
  return {
    get value() {
      return read();
    },
  };
}

/** A tracked deletion, as getTrackedChanges lists it. */
const DELETION = {
  type: "Deleted",
  load() {
    return this;
  },
};

type Node = FakeParagraph | FakeTable;

const STYLE_NAMES: Record<string, string> = {
  Normal: "Normal",
  Heading1: "Heading 1",
  Heading2: "Heading 2",
  Heading3: "Heading 3",
  Heading4: "Heading 4",
  Heading5: "Heading 5",
  Heading6: "Heading 6",
  Title: "Title",
  Subtitle: "Subtitle",
  Quote: "Quote",
  NoSpacing: "No Spacing",
  ListParagraph: "List Paragraph",
};

export class FakeComment {
  resolved = false;
  creationDate = new Date("2026-12-01T09:30:00Z");
  replyItems: Array<{ content: string; authorName: string }> = [];

  constructor(
    readonly id: string,
    public content: string,
    readonly authorName: string,
    readonly range: FakeRange
  ) {}

  load() {
    return this;
  }

  getRange(): FakeRange {
    return this.range;
  }

  get replies() {
    return collection(this.replyItems);
  }
}

export class FakeDocument {
  nodes: Node[] = [];
  comments: FakeComment[] = [];
  /** Search texts received by body.search, as Word gets them. */
  searches: string[] = [];
  changeTrackingMode = "Off";
  /** Edits made while change tracking was on, and while it was off. */
  edits = { tracked: 0, untracked: 0 };
  /** Calls to getReviewedText, which a document without tracked deletions should not need. */
  reviewedReads = 0;

  get tracking(): boolean {
    return this.changeTrackingMode !== "Off";
  }

  /** Counts an edit as tracked or not, as Word would record it. */
  edit(): void {
    if (this.changeTrackingMode === "Off") this.edits.untracked += 1;
    else this.edits.tracked += 1;
  }
  lists = new Map<number, FakeList>();
  nextListId = 1;
  syncs = 0;
  selection!: FakeRange;

  /** Paragraphs in reading order, table cells included. */
  paragraphs(): FakeParagraph[] {
    return this.nodes.flatMap((node) => (node instanceof FakeTable ? node.cells.flat() : [node]));
  }

  /** Index in `nodes` of a top-level paragraph or table. */
  nodeIndex(node: Node): number {
    const index = this.nodes.indexOf(node);
    if (index === -1) throw new Error("GeneralException: the object is no longer in the document.");
    return index;
  }

  insertNode(node: Node, index: number): void {
    this.edit();
    this.nodes.splice(index, 0, node);
    if (node instanceof FakeTable && index === this.nodes.length - 1) {
      this.nodes.push(new FakeParagraph(this));
    }
  }
}

export class FakeParagraph {
  runs: FakeRun[] = [];
  /** Ranges that start or end here; like Word's, they move when text before them changes. */
  ranges = new Set<FakeRange>();
  builtIn = "Normal";
  customStyle: string | undefined;
  listId: number | undefined;
  level = 0;
  table: FakeTable | undefined;
  /** The paragraph mark was deleted while change tracking was on. */
  markDeleted = false;

  constructor(
    readonly doc: FakeDocument,
    text = ""
  ) {
    if (text !== "") this.runs.push({ text });
  }

  load() {
    return this;
  }

  get text(): string {
    return this.runs.map((run) => run.text).join("");
  }

  /** The text between two offsets as if every tracked change were accepted. */
  reviewedSlice(start = 0, end = this.text.length): string {
    let position = 0;
    let kept = "";
    for (const run of this.runs) {
      const from = Math.max(start - position, 0);
      const to = Math.min(end - position, run.text.length);
      if (!run.deleted && to > from) kept += run.text.slice(from, to);
      position += run.text.length;
    }
    return kept;
  }

  getReviewedText(version: string) {
    if (version !== "Current") throw new Error("Not supported by the fake: the original text.");
    this.doc.reviewedReads += 1;
    return result(() => this.reviewedSlice());
  }

  getTrackedChanges() {
    const deleted = this.markDeleted || this.runs.some((run) => run.deleted);
    return collection(deleted ? [DELETION] : []);
  }

  get styleBuiltIn(): string {
    return this.customStyle === undefined ? this.builtIn : "Other";
  }

  set styleBuiltIn(style: string) {
    this.builtIn = style;
    this.customStyle = undefined;
  }

  get style(): string {
    return this.customStyle ?? STYLE_NAMES[this.builtIn] ?? this.builtIn;
  }

  set style(name: string) {
    this.customStyle = name;
  }

  get isListItem(): boolean {
    return this.listId !== undefined;
  }

  get tableNestingLevel(): number {
    return this.table ? 1 : 0;
  }

  get listItem() {
    if (this.listId === undefined)
      throw new Error("ItemNotFound: the paragraph is not a list item.");
    return this.listItemOrNullObject;
  }

  get listItemOrNullObject() {
    // eslint-disable-next-line @typescript-eslint/no-this-alias
    const paragraph = this;
    return {
      isNullObject: paragraph.listId === undefined,
      load() {
        return this;
      },
      get level() {
        return paragraph.level;
      },
      set level(value: number) {
        paragraph.level = value;
      },
      get listString() {
        const list =
          paragraph.listId === undefined ? undefined : paragraph.doc.lists.get(paragraph.listId);
        return list ? list.marker(paragraph) : "";
      },
    };
  }

  get parentTable(): FakeTable {
    if (!this.table) throw new Error("ItemNotFound: the paragraph is not in a table.");
    return this.table;
  }

  get parentTableOrNullObject() {
    return this.table ?? { isNullObject: true };
  }

  get font() {
    return this.getRange().font;
  }

  /** Copies the paragraph properties that Word carries over to a new paragraph. */
  private sibling(text: string): FakeParagraph {
    const paragraph = new FakeParagraph(this.doc, text);
    paragraph.builtIn = this.builtIn;
    paragraph.customStyle = this.customStyle;
    paragraph.listId = this.listId;
    paragraph.level = this.level;
    return paragraph;
  }

  insertParagraph(text: string, location: "Before" | "After"): FakeParagraph {
    if (this.table) throw new Error("Not supported by the fake: paragraphs in table cells.");
    const paragraph = this.sibling(text);
    const index = this.doc.nodeIndex(this);
    this.doc.insertNode(paragraph, location === "After" ? index + 1 : index);
    return paragraph;
  }

  insertText(text: string, location: "Start" | "End" | "Replace"): FakeRange {
    if (location === "Replace" && this.doc.tracking) {
      // Word keeps the old text, marked deleted, and puts the new text after it.
      this.removeText(0, this.text.length);
      const at = this.text.length;
      return new FakeRange(this, at, this, this.insertAt(at, text));
    }
    if (location === "Replace") {
      this.runs = [];
      return this.getRange().insertText(text, "Start");
    }
    const at = location === "Start" ? 0 : this.text.length;
    const end = this.insertAt(at, text);
    return new FakeRange(this, at, this, end);
  }

  insertTable(rows: number, columns: number, location: "Before" | "After", values: string[][]) {
    const table = new FakeTable(this.doc, rows, columns, values, this.builtIn);
    const index = this.doc.nodeIndex(this);
    this.doc.insertNode(table, location === "After" ? index + 1 : index);
    return table;
  }

  startNewList(): FakeList {
    if (this.listId !== undefined) {
      throw new Error("InvalidArgument: the paragraph is already a list item.");
    }
    const list = new FakeList(this.doc, this.doc.nextListId++);
    this.doc.lists.set(list.id, list);
    this.listId = list.id;
    this.level = 0;
    return list;
  }

  detachFromList(): void {
    this.listId = undefined;
    this.level = 0;
  }

  delete(): void {
    if (this.doc.tracking) {
      this.removeText(0, this.text.length);
      this.markDeleted = true;
      this.doc.edit();
      return;
    }
    this.doc.edit();
    this.doc.nodes.splice(this.doc.nodeIndex(this), 1);
  }

  getRange(_location?: string): FakeRange {
    return new FakeRange(this, 0, this, this.text.length);
  }

  search(text: string, options: SearchOptions = {}) {
    this.doc.searches.push(text);
    return collection(findInParagraph(this, text, options));
  }

  /**
   * Inserts text at an offset with the formatting of the character before it (or after it, when
   * replacing text); returns the end offset.
   */
  insertAt(offset: number, text: string, inherit: "before" | "after" = "before"): number {
    if (text === "") return offset;
    this.doc.edit();
    const index = this.splitAt(offset);
    const neighbour =
      inherit === "after"
        ? (this.runs[index] ?? this.runs[index - 1])
        : (this.runs[index - 1] ?? this.runs[index]);
    const format: FakeRun = { ...(neighbour ?? {}), text };
    delete format.deleted;
    this.runs.splice(index, 0, format);
    this.moveRanges((position) => (position > offset ? position + text.length : position));
    return offset + text.length;
  }

  removeText(start: number, end: number): void {
    if (end > start) this.doc.edit();
    const from = this.splitAt(start);
    const to = this.splitAt(end);
    if (this.doc.tracking) {
      for (const run of this.runs.slice(from, to)) run.deleted = true;
      return;
    }
    this.runs.splice(from, to - from);
    this.moveRanges((position) =>
      position >= end ? position - (end - start) : Math.min(position, start)
    );
  }

  private moveRanges(move: (position: number) => number): void {
    for (const range of this.ranges) {
      if (range.start === this) range.startOffset = move(range.startOffset);
      if (range.end === this) range.endOffset = move(range.endOffset);
    }
  }

  format(start: number, end: number, format: RunFormat): void {
    this.doc.edit();
    const from = this.splitAt(start);
    const to = this.splitAt(end);
    for (const run of this.runs.slice(from, to)) Object.assign(run, format);
  }

  /** Splits runs so that one starts at `offset`; returns its index. */
  private splitAt(offset: number): number {
    let position = 0;
    for (let i = 0; i < this.runs.length; i += 1) {
      const run = this.runs[i];
      if (offset === position) return i;
      if (offset < position + run.text.length) {
        const cut = offset - position;
        this.runs.splice(
          i,
          1,
          { ...run, text: run.text.slice(0, cut) },
          { ...run, text: run.text.slice(cut) }
        );
        return i + 1;
      }
      position += run.text.length;
    }
    return this.runs.length;
  }
}

/** A range inside one paragraph, or across whole paragraphs from `start` to `end`. */
export class FakeRange {
  constructor(
    readonly start: FakeParagraph,
    public startOffset: number,
    readonly end: FakeParagraph,
    public endOffset: number
  ) {
    start.ranges.add(this);
    end.ranges.add(this);
  }

  load() {
    return this;
  }

  private get doc() {
    return this.start.doc;
  }

  private covered(): FakeParagraph[] {
    const all = this.doc.paragraphs();
    return all.slice(all.indexOf(this.start), all.indexOf(this.end) + 1);
  }

  private segments(): Array<{ paragraph: FakeParagraph; from: number; to: number }> {
    return this.covered().map((paragraph) => ({
      paragraph,
      from: paragraph === this.start ? this.startOffset : 0,
      to: paragraph === this.end ? this.endOffset : paragraph.text.length,
    }));
  }

  get text(): string {
    return this.segments()
      .map(({ paragraph, from, to }) => paragraph.text.slice(from, to))
      .join("\r");
  }

  getReviewedText(version: string) {
    if (version !== "Current") throw new Error("Not supported by the fake: the original text.");
    this.doc.reviewedReads += 1;
    return result(() =>
      this.segments()
        .map(({ paragraph, from, to }) => paragraph.reviewedSlice(from, to))
        .join("\r")
    );
  }

  get isEmpty(): boolean {
    return this.start === this.end && this.startOffset === this.endOffset;
  }

  get paragraphs() {
    return collection(this.covered());
  }

  insertText(text: string, location: "Replace" | "Start" | "End" | "Before" | "After"): FakeRange {
    if (location === "Replace") {
      if (this.start !== this.end)
        throw new Error("Not supported by the fake: replacing across paragraphs.");
      // The new text takes the formatting of the first replaced character.
      const length = this.endOffset - this.startOffset;
      const end = this.start.insertAt(this.startOffset, text, length === 0 ? "before" : "after");
      this.start.removeText(end, end + length);
      return new FakeRange(this.start, this.startOffset, this.start, end);
    }
    const [paragraph, offset] =
      location === "Start" || location === "Before"
        ? [this.start, this.startOffset]
        : [this.end, this.endOffset];
    const end = paragraph.insertAt(offset, text);
    return new FakeRange(paragraph, offset, paragraph, end);
  }

  get font(): RunFormat {
    const apply = (format: RunFormat) => {
      for (const { paragraph, from, to } of this.segments()) paragraph.format(from, to, format);
    };
    const first = this.start.runs[0] ?? {};
    return {
      get bold() {
        return first.bold;
      },
      set bold(value) {
        apply({ bold: value });
      },
      set italic(value: boolean | undefined) {
        apply({ italic: value });
      },
      set strikeThrough(value: boolean | undefined) {
        apply({ strikeThrough: value });
      },
      set underline(value: string | undefined) {
        apply({ underline: value });
      },
      set name(value: string | undefined) {
        apply({ name: value });
      },
      set color(value: string | undefined) {
        apply({ color: value });
      },
      set highlightColor(value: string | null | undefined) {
        apply({ highlightColor: value });
      },
    } as RunFormat;
  }

  set hyperlink(url: string) {
    for (const { paragraph, from, to } of this.segments())
      paragraph.format(from, to, { hyperlink: url });
  }

  set styleBuiltIn(style: string) {
    for (const paragraph of this.covered()) paragraph.styleBuiltIn = style;
  }

  insertComment(text: string): FakeComment {
    const comment = new FakeComment(
      `c${this.doc.comments.length + 1}`,
      text,
      "OpenPane user",
      this
    );
    this.doc.comments.push(comment);
    return comment;
  }

  delete(): void {
    if (this.start !== this.end)
      throw new Error("Not supported by the fake: deleting across paragraphs.");
    this.start.removeText(this.startOffset, this.endOffset);
  }
}

export class FakeTable {
  cells: FakeParagraph[][];
  styleBuiltIn = "Other";
  headerRowCount = 0;
  headerBold = false;

  constructor(
    readonly doc: FakeDocument,
    rows: number,
    columns: number,
    values: string[][],
    inheritedStyle: string
  ) {
    if (values.length !== rows || values.some((row) => row.length !== columns)) {
      throw new Error("InvalidArgument: values do not match the table size.");
    }
    if (columns > 63) throw new Error("InvalidArgument: a table has at most 63 columns.");
    this.cells = values.map((row) =>
      row.map((value) => {
        const cell = new FakeParagraph(doc, value);
        cell.builtIn = inheritedStyle;
        cell.table = this;
        return cell;
      })
    );
  }

  load() {
    return this;
  }

  get values(): string[][] {
    return this.cells.map((row) => row.map((cell) => cell.text));
  }

  get rows() {
    // eslint-disable-next-line @typescript-eslint/no-this-alias
    const table = this;
    return {
      getFirst: () => ({
        font: {
          set bold(value: boolean) {
            table.headerBold = value;
          },
        },
      }),
    };
  }

  getRange(_location?: string): FakeRange {
    const all = this.cells.flat();
    const last = all[all.length - 1];
    return new FakeRange(all[0], 0, last, last.text.length);
  }

  insertParagraph(text: string, location: "Before" | "After"): FakeParagraph {
    const paragraph = new FakeParagraph(this.doc, text);
    const index = this.doc.nodeIndex(this);
    this.doc.insertNode(paragraph, location === "After" ? index + 1 : index);
    return paragraph;
  }
}

export class FakeList {
  levels: Record<number, string> = {};
  starts: Record<number, number> = {};

  constructor(
    readonly doc: FakeDocument,
    readonly id: number
  ) {}

  load() {
    return this;
  }

  items(): FakeParagraph[] {
    return this.doc.paragraphs().filter((paragraph) => paragraph.listId === this.id);
  }

  insertParagraph(text: string, location: "Start" | "End" | "Before" | "After"): FakeParagraph {
    const items = this.items();
    const reference =
      location === "Start" || location === "Before" ? items[0] : items[items.length - 1];
    const paragraph = new FakeParagraph(this.doc, text);
    if (location === "Start" || location === "End") {
      paragraph.builtIn = reference.builtIn;
      paragraph.listId = this.id;
      paragraph.level = reference.level;
    }
    const index = this.doc.nodeIndex(reference);
    this.doc.insertNode(
      paragraph,
      location === "Start" || location === "Before" ? index : index + 1
    );
    return paragraph;
  }

  setLevelBullet(level: number, bullet: string): void {
    this.levels[level] = `bullet:${bullet}`;
  }

  setLevelNumbering(level: number, numbering: string, format: Array<string | number>): void {
    this.levels[level] = `number:${numbering}:${format.join("")}`;
  }

  setLevelStartingNumber(level: number, start: number): void {
    this.starts[level] = start;
  }

  /** The bullet or number Word shows in front of an item. */
  marker(paragraph: FakeParagraph): string {
    const type = this.levels[paragraph.level] ?? "bullet:Solid";
    if (type.startsWith("bullet")) return "•";
    let count = 0;
    for (const item of this.items()) {
      if (item.level < paragraph.level) count = 0;
      else if (item.level === paragraph.level) count += 1;
      if (item === paragraph) break;
    }
    return `${(this.starts[paragraph.level] ?? 1) + count - 1}.`;
  }
}

interface SearchOptions {
  matchCase?: boolean;
  matchWholeWord?: boolean;
}

/** Word's Find within one paragraph; "^^" stands for a literal "^". */
function findInParagraph(
  paragraph: FakeParagraph,
  text: string,
  options: SearchOptions
): FakeRange[] {
  // Same length out as in, so offsets in the folded text are offsets in the paragraph.
  const fold = (value: string) => {
    const quotes = value.replace(/[\u2018\u2019]/g, "'").replace(/[\u201C\u201D]/g, '"');
    return options.matchCase ? quotes : quotes.toLowerCase();
  };
  const query = fold(text.replace(/\^\^/g, "^"));
  const isWord = (char: string | undefined) => char !== undefined && /[A-Za-z0-9_]/.test(char);
  const haystack = fold(paragraph.text);
  const ranges: FakeRange[] = [];
  let at = haystack.indexOf(query);
  while (at !== -1) {
    const end = at + query.length;
    const whole = !isWord(paragraph.text[at - 1]) && !isWord(paragraph.text[end]);
    if (!options.matchWholeWord || whole) {
      ranges.push(new FakeRange(paragraph, at, paragraph, end));
      at = haystack.indexOf(query, end);
    } else {
      at = haystack.indexOf(query, at + 1);
    }
  }
  return ranges;
}

function collection<T>(items: T[]) {
  return {
    items,
    load() {
      return this;
    },
    getFirst: () => items[0],
    getLast: () => items[items.length - 1],
  };
}

export type ParagraphInit =
  | string
  | { text: string; style?: string; list?: { id: number; level?: number } }
  | { table: string[][] };

export type SelectionInit =
  string | { paragraphs: [number, number] } | { cursorIn: number; offset?: number };

/**
 * Builds a fake document. `selection` is a piece of text (the first paragraph that contains it),
 * whole paragraphs by index in body.paragraphs, or a cursor inside a paragraph.
 */
export function createFakeWord(initial: {
  paragraphs: ParagraphInit[];
  selection?: SelectionInit;
}) {
  const doc = new FakeDocument();
  for (const init of initial.paragraphs) {
    if (typeof init === "object" && "table" in init) {
      const columns = init.table[0].length;
      doc.nodes.push(new FakeTable(doc, init.table.length, columns, init.table, "Normal"));
      continue;
    }
    const spec = typeof init === "string" ? { text: init } : init;
    const paragraph = new FakeParagraph(doc, spec.text);
    if (spec.style) paragraph.builtIn = spec.style;
    if (spec.list) {
      if (!doc.lists.has(spec.list.id))
        doc.lists.set(spec.list.id, new FakeList(doc, spec.list.id));
      doc.nextListId = Math.max(doc.nextListId, spec.list.id + 1);
      paragraph.listId = spec.list.id;
      paragraph.level = spec.list.level ?? 0;
    }
    doc.nodes.push(paragraph);
  }
  if (doc.nodes.length === 0 || doc.nodes[doc.nodes.length - 1] instanceof FakeTable) {
    doc.nodes.push(new FakeParagraph(doc));
  }

  const select = (selection: SelectionInit = "") => {
    const all = doc.paragraphs();
    if (typeof selection === "string") {
      const paragraph = all.find((p) => p.text.includes(selection)) ?? all[0];
      const at = Math.max(paragraph.text.indexOf(selection), 0);
      doc.selection = new FakeRange(paragraph, at, paragraph, at + selection.length);
    } else if ("paragraphs" in selection) {
      const [from, to] = selection.paragraphs;
      doc.selection = new FakeRange(all[from], 0, all[to], all[to].text.length);
    } else {
      const paragraph = all[selection.cursorIn];
      const offset = selection.offset ?? paragraph.text.length;
      doc.selection = new FakeRange(paragraph, offset, paragraph, offset);
    }
  };
  select(initial.selection);

  const body = {
    load() {
      return this;
    },
    get text() {
      return doc
        .paragraphs()
        .map((p) => p.text)
        .join("\r");
    },
    get paragraphs() {
      return collection(doc.paragraphs());
    },
    getReviewedText(version: string) {
      if (version !== "Current") throw new Error("Not supported by the fake: the original text.");
      doc.reviewedReads += 1;
      return result(() =>
        doc
          .paragraphs()
          .filter((p) => !p.markDeleted)
          .map((p) => p.reviewedSlice())
          .join("\r")
      );
    },
    getTrackedChanges() {
      return collection(doc.paragraphs().flatMap((p) => p.getTrackedChanges().items));
    },
    insertParagraph(text: string, location: "Start" | "End"): FakeParagraph {
      const all = doc.paragraphs();
      const reference = location === "Start" ? all[0] : all[all.length - 1];
      return reference.table
        ? reference.table.insertParagraph(text, location === "Start" ? "Before" : "After")
        : reference.insertParagraph(text, location === "Start" ? "Before" : "After");
    },
    insertTable(rows: number, columns: number, location: "Start" | "End", values: string[][]) {
      const table = new FakeTable(doc, rows, columns, values, "Normal");
      doc.insertNode(table, location === "Start" ? 0 : doc.nodes.length);
      return table;
    },
    getComments() {
      return collection(doc.comments);
    },
    /** Word's Find within paragraphs, in reading order. */
    search(text: string, options: SearchOptions = {}) {
      doc.searches.push(text);
      return collection(doc.paragraphs().flatMap((p) => findInParagraph(p, text, options)));
    },
  };

  const context = {
    document: {
      body,
      getSelection: () => doc.selection,
      load() {
        return this;
      },
      get changeTrackingMode() {
        return doc.changeTrackingMode;
      },
      set changeTrackingMode(mode: string) {
        doc.changeTrackingMode = mode;
      },
    },
    async sync() {
      doc.syncs += 1;
    },
  };

  return {
    doc,
    select,
    run: <T>(batch: (ctx: Word.RequestContext) => Promise<T>) =>
      batch(context as unknown as Word.RequestContext),
    /** Text of every paragraph in body order, table cells included. */
    texts: () => doc.paragraphs().map((p) => p.text),
    /**
     * One line per paragraph or table: style, list id and level when in a list, then the text.
     * Tables show their rows joined with " / " and cells with " | ".
     */
    describe: () =>
      doc.nodes.map((node) =>
        node instanceof FakeTable
          ? `table(${node.styleBuiltIn}, header ${node.headerRowCount}${node.headerBold ? ", bold" : ""}): ${node.values
              .map((row) => row.join(" | "))
              .join(" / ")}`
          : `${node.style}${node.listId === undefined ? "" : ` [list ${node.listId}.${node.level}]`}: ${node.text}`
      ),
  };
}

export type FakeWord = ReturnType<typeof createFakeWord>;
