/**
 * Fake of the Excel objects used by src/tools/excel.ts: sheets holding a grid of values, formulas
 * and number formats; ranges that sort, shift and clear cells; tables with sorting and filters;
 * charts; conditional formats. Formatting is recorded as a log of (address, property, value).
 * load() is a no-op and properties are live.
 */

import { CellBox, boxCells, cellName, columnIndex, formatA1, parseA1 } from "../../src/tools/a1";

type Cell = string | number | boolean;

const key = (row: number, column: number) => `${row},${column}`;

export interface FormatEntry {
  address: string;
  property: string;
  value: unknown;
}

function quoteSheet(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

/** Converts the cell references of an A1 formula to R1C1, relative to a cell, and back. */
const REF = /(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\d(])/g;
function toR1C1(formula: string, row: number, column: number): string {
  return formula.replace(
    REF,
    (_, absCol: string, letters: string, absRow: string, digits: string) => {
      const r = Number(digits) - 1;
      const c = columnIndex(letters);
      const rowPart = absRow ? `R${r + 1}` : `R[${r - row}]`;
      const colPart = absCol ? `C${c + 1}` : `C[${c - column}]`;
      return rowPart + colPart;
    }
  );
}
function fromR1C1(formula: string, row: number, column: number): string {
  return formula.replace(
    /R(\[-?\d+\]|\d+)C(\[-?\d+\]|\d+)/g,
    (_, rowPart: string, colPart: string) => {
      const r = rowPart.startsWith("[") ? row + Number(rowPart.slice(1, -1)) : Number(rowPart) - 1;
      const c = colPart.startsWith("[")
        ? column + Number(colPart.slice(1, -1))
        : Number(colPart) - 1;
      const cell = cellName(r, c);
      const letters = cell.replace(/\d+$/, "");
      return `${colPart.startsWith("[") ? "" : "$"}${letters}${rowPart.startsWith("[") ? "" : "$"}${r + 1}`;
    }
  );
}

function conditionalFormat(type: string, address: string, sheet: FakeSheet) {
  const format = () => ({
    fill: {} as Record<string, unknown>,
    font: {} as Record<string, unknown>,
  });
  let formula: string | undefined;
  const created = {
    type,
    address,
    colorScale: {} as Record<string, unknown>,
    dataBar: { positiveFormat: {} as Record<string, unknown> } as Record<string, unknown>,
    cellValue: { format: format() } as Record<string, unknown>,
    textComparison: { format: format() } as Record<string, unknown>,
    topBottom: { format: format() } as Record<string, unknown>,
    custom: {
      rule: {
        get formula() {
          return formula;
        },
        set formula(value: string | undefined) {
          sheet.book.check("conditionalFormat.formula");
          formula = value;
        },
      } as Record<string, unknown>,
      format: format(),
    },
    preset: { format: format() } as Record<string, unknown>,
    delete() {
      sheet.conditionalFormats = sheet.conditionalFormats.filter((f) => f !== created);
    },
  };
  return created;
}
export type FakeConditionalFormat = ReturnType<typeof conditionalFormat>;

export class FakeChart {
  name = "Chart 1";
  title = { text: "", visible: true };
  legend = { position: "Right", visible: true };
  position: { start: string; end?: string } | undefined;

  constructor(
    readonly sheet: FakeSheet,
    readonly type: string,
    readonly source: string,
    readonly seriesBy: string | undefined
  ) {}

  load() {
    return this;
  }

  delete() {
    this.sheet.chartItems = this.sheet.chartItems.filter((chart) => chart !== this);
  }

  setPosition(start: FakeRange | string, end?: FakeRange | string) {
    this.sheet.book.check("chart.setPosition");
    const name = (cell: FakeRange | string) =>
      typeof cell === "string" ? cell : formatA1(cell.box);
    this.position = { start: name(start), ...(end ? { end: name(end) } : {}) };
  }
}

export class FakeTable {
  style = "TableStyleMedium2";
  showTotals = false;
  filters: Record<string, unknown> = {};
  private tableName: string;

  constructor(
    readonly sheet: FakeSheet,
    name: string,
    public box: CellBox
  ) {
    this.tableName = name;
  }

  get name() {
    return this.tableName;
  }

  set name(value: string) {
    if (
      this.sheet.book.tables.some((t) => t !== this && t.name.toLowerCase() === value.toLowerCase())
    ) {
      throw new Error(`InvalidArgument: a table named ${value} already exists.`);
    }
    this.tableName = value;
  }

  load() {
    return this;
  }

  getRange() {
    return new FakeRange(this.sheet, this.box);
  }

  getHeaderRowRange() {
    return new FakeRange(this.sheet, { ...this.box, r1: this.box.r0 });
  }

  getDataBodyRange() {
    return new FakeRange(this.sheet, { ...this.box, r0: this.box.r0 + 1 });
  }

  get columns() {
    const table = this;
    const names = this.getHeaderRowRange().values[0].map(String);
    const items = names.map((name, index) => ({
      name,
      index,
      load() {
        return this;
      },
      filter: {
        applyValuesFilter(values: string[]) {
          table.filters[name] = { values };
        },
        applyCustomFilter(criteria1: string, criteria2?: string, operator?: string) {
          table.filters[name] = { criteria1, ...(criteria2 ? { criteria2, operator } : {}) };
        },
        clear() {
          delete table.filters[name];
        },
      },
    }));
    return {
      items,
      load() {
        return this;
      },
      getItem(name: string) {
        const column = items.find((c) => c.name === name);
        if (!column) throw new Error(`ItemNotFound: column ${name}`);
        return column;
      },
    };
  }

  get sort() {
    return {
      apply: (fields: Array<{ key: number; ascending?: boolean }>) =>
        sortRows(this.sheet, { ...this.box, r0: this.box.r0 + 1 }, fields),
    };
  }

  clearFilters() {
    this.filters = {};
  }
}

function compareCells(a: Cell, b: Cell): number {
  if (typeof a === "number" && typeof b === "number") return a - b;
  if (a === "" && b !== "") return 1;
  if (b === "" && a !== "") return -1;
  return String(a).localeCompare(String(b));
}

function sortRows(
  sheet: FakeSheet,
  box: CellBox,
  fields: Array<{ key: number; ascending?: boolean }>
) {
  const rows = new FakeRange(sheet, box).values;
  rows.sort((a, b) => {
    for (const field of fields) {
      const order = compareCells(a[field.key], b[field.key]);
      if (order !== 0) return field.ascending === false ? -order : order;
    }
    return 0;
  });
  new FakeRange(sheet, box).values = rows;
}

export class FakeRange {
  constructor(
    readonly sheet: FakeSheet,
    readonly box: CellBox
  ) {}

  load() {
    return this;
  }

  get rowCount() {
    return this.box.r1 - this.box.r0 + 1;
  }

  get columnCount() {
    return this.box.c1 - this.box.c0 + 1;
  }

  get cellCount() {
    return boxCells(this.box);
  }

  get rowIndex() {
    return this.box.r0;
  }

  get columnIndex() {
    return this.box.c0;
  }

  get address() {
    return `${quoteSheet(this.sheet.name)}!${formatA1(this.box)}`;
  }

  get worksheet() {
    return this.sheet;
  }

  private matrix<T>(cell: (row: number, column: number) => T): T[][] {
    if (this.cellCount > 2_000_000)
      throw new Error("Not supported by the fake: reading a huge range.");
    return Array.from({ length: this.rowCount }, (_, r) =>
      Array.from({ length: this.columnCount }, (_, c) => cell(this.box.r0 + r, this.box.c0 + c))
    );
  }

  private assign<T>(values: T[][], set: (row: number, column: number, value: T) => void) {
    if (values.length !== this.rowCount || values[0].length !== this.columnCount) {
      throw new Error("InvalidArgument: dimensions do not match");
    }
    values.forEach((row, r) =>
      row.forEach((value, c) => set(this.box.r0 + r, this.box.c0 + c, value))
    );
  }

  get values(): Cell[][] {
    return this.matrix((r, c) => this.sheet.cells.get(key(r, c)) ?? "");
  }

  set values(values: Cell[][]) {
    this.assign(values, (r, c, value) => {
      this.sheet.formulas.delete(key(r, c));
      if (typeof value === "string" && value.startsWith("="))
        this.sheet.formulas.set(key(r, c), value);
      this.sheet.cells.set(key(r, c), value);
    });
  }

  get formulas(): Cell[][] {
    return this.matrix(
      (r, c) => this.sheet.formulas.get(key(r, c)) ?? this.sheet.cells.get(key(r, c)) ?? ""
    );
  }

  set formulas(formulas: Cell[][]) {
    this.values = formulas;
  }

  get formulasR1C1(): Cell[][] {
    return this.matrix((r, c) => {
      const formula = this.sheet.formulas.get(key(r, c));
      return formula ? toR1C1(formula, r, c) : (this.sheet.cells.get(key(r, c)) ?? "");
    });
  }

  set formulasR1C1(formulas: Cell[][]) {
    this.sheet.book.check("range.formulasR1C1");
    this.assign(formulas, (r, c, value) => {
      const a1 = typeof value === "string" && value.startsWith("=") ? fromR1C1(value, r, c) : value;
      new FakeRange(this.sheet, { r0: r, c0: c, r1: r, c1: c }).values = [[a1]];
    });
  }

  /** Displayed text: what the test set in sheet.displayed, otherwise the value as a string. */
  get text(): string[][] {
    return this.matrix(
      (r, c) => this.sheet.displayed.get(key(r, c)) ?? String(this.sheet.cells.get(key(r, c)) ?? "")
    );
  }

  get numberFormat(): string[][] {
    return this.matrix((r, c) => this.sheet.numberFormats.get(key(r, c)) ?? "General");
  }

  set numberFormat(formats: string[][]) {
    this.assign(formats, (r, c, format) => this.sheet.numberFormats.set(key(r, c), format));
  }

  getCell(row: number, column: number) {
    const r = this.box.r0 + row;
    const c = this.box.c0 + column;
    return new FakeRange(this.sheet, { r0: r, c0: c, r1: r, c1: c });
  }

  getRow(row: number) {
    return new FakeRange(this.sheet, { ...this.box, r0: this.box.r0 + row, r1: this.box.r0 + row });
  }

  getResizedRange(deltaRows: number, deltaColumns: number) {
    return new FakeRange(this.sheet, {
      ...this.box,
      r1: this.box.r1 + deltaRows,
      c1: this.box.c1 + deltaColumns,
    });
  }

  private record(property: string, value: unknown) {
    this.sheet.formats.push({ address: formatA1(this.box), property, value });
  }

  get format() {
    const range = this;
    const recorder = (prefix: string, properties: string[]) => {
      const target: Record<string, unknown> = {};
      for (const property of properties) {
        Object.defineProperty(target, property, {
          set(value: unknown) {
            range.record(`${prefix}${property}`, value);
          },
          enumerable: true,
        });
      }
      return target;
    };
    const format = recorder("", [
      "horizontalAlignment",
      "verticalAlignment",
      "wrapText",
      "columnWidth",
      "rowHeight",
    ]);
    Object.assign(format, {
      font: recorder("font.", ["bold", "italic", "underline", "color", "size", "name"]),
      fill: Object.assign(recorder("fill.", ["color"]), {
        clear: () => range.record("fill.clear", true),
      }),
      borders: {
        getItem: (index: string) => recorder(`borders.${index}.`, ["style", "weight", "color"]),
      },
      autofitColumns: () => range.record("autofitColumns", true),
      autofitRows: () => range.record("autofitRows", true),
    });
    return format as Record<string, unknown>;
  }

  get sort() {
    return {
      apply: (
        fields: Array<{ key: number; ascending?: boolean }>,
        _matchCase?: boolean,
        hasHeaders?: boolean
      ) =>
        sortRows(this.sheet, hasHeaders ? { ...this.box, r0: this.box.r0 + 1 } : this.box, fields),
    };
  }

  get conditionalFormats() {
    return {
      add: (type: string) => {
        const format = conditionalFormat(type, formatA1(this.box), this.sheet);
        this.sheet.conditionalFormats.push(format);
        return format;
      },
      clearAll: () => {
        const address = formatA1(this.box);
        this.sheet.conditionalFormats = this.sheet.conditionalFormats.filter(
          (f) => f.address !== address
        );
      },
    };
  }

  clear(applyTo = "All") {
    for (let r = this.box.r0; r <= Math.min(this.box.r1, this.sheet.lastRow()); r += 1) {
      for (let c = this.box.c0; c <= Math.min(this.box.c1, this.sheet.lastColumn()); c += 1) {
        if (applyTo === "All" || applyTo === "Contents") {
          this.sheet.cells.delete(key(r, c));
          this.sheet.formulas.delete(key(r, c));
        }
        if (applyTo === "All" || applyTo === "Formats") this.sheet.numberFormats.delete(key(r, c));
      }
    }
    if (applyTo === "All" || applyTo === "Formats") this.record("clearFormats", true);
  }

  insert(shift: "Down" | "Right") {
    this.sheet.shift(this.box, shift === "Down" ? "down" : "right", 1);
    return this;
  }

  delete(shift: "Up" | "Left") {
    this.clear("All");
    this.sheet.shift(this.box, shift === "Up" ? "down" : "right", -1);
  }
}

export class FakeSheet {
  cells = new Map<string, Cell>();
  formulas = new Map<string, string>();
  numberFormats = new Map<string, string>();
  displayed = new Map<string, string>();
  formats: FormatEntry[] = [];
  conditionalFormats: FakeConditionalFormat[] = [];
  chartItems: FakeChart[] = [];
  private sheetName: string;

  constructor(
    readonly book: FakeBook,
    name: string,
    public visibility = "Visible"
  ) {
    this.sheetName = name;
  }

  get name() {
    return this.sheetName;
  }

  set name(value: string) {
    if (this.book.sheets.some((s) => s !== this && s.name.toLowerCase() === value.toLowerCase())) {
      throw new Error(`InvalidArgument: a sheet named ${value} already exists.`);
    }
    this.sheetName = value;
  }

  load() {
    return this;
  }

  getRange(address = "A1"): FakeRange {
    const box = parseA1(address);
    if (!box) throw new Error(`InvalidArgument: bad address ${address}`);
    return new FakeRange(this, box);
  }

  set(address: string, values: Cell[][]) {
    this.getRange(address)
      .getCell(0, 0)
      .getResizedRange(values.length - 1, values[0].length - 1).values = values;
  }

  private occupied(): Array<[number, number]> {
    return [...this.cells.entries()]
      .filter(([, value]) => value !== "")
      .map(([k]) => k.split(",").map(Number) as [number, number]);
  }

  lastRow() {
    return Math.max(0, ...this.occupied().map(([r]) => r));
  }

  lastColumn() {
    return Math.max(0, ...this.occupied().map(([, c]) => c));
  }

  getUsedRange() {
    const cells = this.occupied();
    if (cells.length === 0) return new FakeRange(this, { r0: 0, c0: 0, r1: 0, c1: 0 });
    const rows = cells.map(([r]) => r);
    const columns = cells.map(([, c]) => c);
    return new FakeRange(this, {
      r0: Math.min(...rows),
      c0: Math.min(...columns),
      r1: Math.max(...rows),
      c1: Math.max(...columns),
    });
  }

  /** Moves the cells after a box down or right (count 1), or back over it (count -1). */
  shift(box: CellBox, direction: "down" | "right", count: 1 | -1) {
    const size = direction === "down" ? box.r1 - box.r0 + 1 : box.c1 - box.c0 + 1;
    for (const map of [this.cells, this.formulas, this.numberFormats] as Array<
      Map<string, unknown>
    >) {
      const moved = new Map<string, unknown>();
      for (const [k, value] of map) {
        const [r, c] = k.split(",").map(Number);
        const inBand =
          direction === "down" ? c >= box.c0 && c <= box.c1 : r >= box.r0 && r <= box.r1;
        const after = direction === "down" ? r >= box.r0 : c >= box.c0;
        if (inBand && after) {
          const delta = size * count;
          moved.set(direction === "down" ? key(r + delta, c) : key(r, c + delta), value);
        } else {
          moved.set(k, value);
        }
      }
      map.clear();
      for (const [k, value] of moved) map.set(k, value);
    }
  }

  get tables() {
    const sheet = this;
    return {
      get items() {
        return sheet.book.tables.filter((t) => t.sheet === sheet);
      },
      load() {
        return this;
      },
      add(address: string, hasHeaders: boolean) {
        const box = parseA1(address);
        if (!box) throw new Error(`InvalidArgument: bad address ${address}`);
        if (!hasHeaders) {
          sheet.shift({ ...box, r1: box.r0 }, "down", 1);
          const headers = Array.from({ length: box.c1 - box.c0 + 1 }, (_, i) => `Column${i + 1}`);
          new FakeRange(sheet, { ...box, r1: box.r0 }).values = [headers];
          box.r1 += 1;
        }
        const table = new FakeTable(sheet, `Table${sheet.book.tables.length + 1}`, box);
        sheet.book.tables.push(table);
        return table;
      },
    };
  }

  get charts() {
    const sheet = this;
    return {
      get items() {
        return sheet.chartItems;
      },
      load() {
        return this;
      },
      add(type: string, source: FakeRange, seriesBy?: string) {
        const chart = new FakeChart(sheet, type, source.address, seriesBy);
        chart.name = `Chart ${sheet.book.chartCount + 1}`;
        sheet.book.chartCount += 1;
        sheet.chartItems.push(chart);
        return chart;
      },
    };
  }

  get position() {
    return this.book.sheets.indexOf(this);
  }

  set position(index: number) {
    this.book.check("sheet.position");
    this.book.sheets.splice(this.book.sheets.indexOf(this), 1);
    this.book.sheets.splice(index, 0, this);
  }

  activate() {
    this.book.active = this;
  }

  delete() {
    if (this.book.sheets.length === 1)
      throw new Error("InvalidOperation: a workbook needs one sheet.");
    this.book.sheets.splice(this.book.sheets.indexOf(this), 1);
    this.book.tables = this.book.tables.filter((t) => t.sheet !== this);
    if (this.book.active === this) this.book.active = this.book.sheets[0];
  }
}

export class FakeBook {
  sheets: FakeSheet[] = [];
  tables: FakeTable[] = [];
  chartCount = 0;
  active!: FakeSheet;
  /** Operations that fail, as Excel fails on a value it refuses: to test half-done writes. */
  failing = new Set<string>();

  check(operation: string) {
    if (this.failing.has(operation)) throw new Error(`InvalidArgument: ${operation} refused.`);
  }

  sheet(name: string) {
    const sheet = this.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase());
    if (!sheet) throw new Error(`ItemNotFound: sheet ${name}`);
    return sheet;
  }
}

export function createFakeExcel(sheetNames = ["Sheet1", "Data"]) {
  const book = new FakeBook();
  book.sheets = sheetNames.map((name) => new FakeSheet(book, name));
  book.active = book.sheets[0];
  let selection: { sheet: FakeSheet; address: string } = { sheet: book.sheets[0], address: "A1" };
  let syncs = 0;
  const context = {
    workbook: {
      worksheets: {
        get items() {
          return book.sheets.slice();
        },
        load() {
          return this;
        },
        getItem: (name: string) => book.sheet(name),
        getActiveWorksheet: () => book.active,
        add(name?: string) {
          const sheet = new FakeSheet(book, "");
          sheet.name = name ?? `Sheet${book.sheets.length + 1}`;
          book.sheets.push(sheet);
          return sheet;
        },
      },
      tables: {
        get items() {
          return book.tables.slice();
        },
        load() {
          return this;
        },
        getItem(name: string) {
          const table = book.tables.find((t) => t.name.toLowerCase() === name.toLowerCase());
          if (!table) throw new Error(`ItemNotFound: table ${name}`);
          return table;
        },
      },
      getSelectedRange() {
        return selection.sheet.getRange(selection.address);
      },
    },
    async sync() {
      syncs += 1;
    },
  };
  return {
    book,
    /** The workbook's sheets, live. */
    get sheets() {
      return book.sheets;
    },
    context,
    run: <T>(batch: (ctx: Excel.RequestContext) => Promise<T>) =>
      batch(context as unknown as Excel.RequestContext),
    select(sheet: FakeSheet, address: string) {
      selection = { sheet, address };
    },
    activate(sheet: FakeSheet) {
      book.active = sheet;
    },
    syncCount: () => syncs,
  };
}

export type FakeExcel = ReturnType<typeof createFakeExcel>;
