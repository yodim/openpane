/** Thin fake of the Excel objects used by src/tools/excel.ts: a grid per sheet and A1 ranges. */

type Cell = string | number | boolean;

function columnIndex(letters: string): number {
  let index = 0;
  for (const char of letters.toUpperCase()) index = index * 26 + (char.charCodeAt(0) - 64);
  return index - 1;
}

function columnLetters(index: number): string {
  let n = index + 1;
  let result = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    result = String.fromCharCode(65 + rem) + result;
    n = Math.floor((n - 1) / 26);
  }
  return result;
}

function parseCell(ref: string): [number, number] {
  const match = /^\$?([A-Za-z]+)\$?(\d+)$/.exec(ref);
  if (!match) throw new Error(`InvalidArgument: bad address ${ref}`);
  return [Number(match[2]) - 1, columnIndex(match[1])];
}

export class FakeSheet {
  cells = new Map<string, Cell>();
  formulas = new Map<string, string>();
  constructor(
    public name: string,
    public visibility = "Visible"
  ) {}
  getRange(address: string): FakeRange {
    const [start, end = start] = address.split(":");
    const [r0, c0] = parseCell(start);
    const [r1, c1] = parseCell(end);
    return new FakeRange(this, r0, c0, r1, c1);
  }
  set(address: string, values: Cell[][]) {
    this.getRange(address).values = values;
  }
}

export class FakeRange {
  constructor(
    public sheet: FakeSheet,
    public r0: number,
    public c0: number,
    public r1: number,
    public c1: number
  ) {}
  load() {
    return this;
  }
  get rowCount() {
    return this.r1 - this.r0 + 1;
  }
  get columnCount() {
    return this.c1 - this.c0 + 1;
  }
  get address() {
    const start = `${columnLetters(this.c0)}${this.r0 + 1}`;
    const end = `${columnLetters(this.c1)}${this.r1 + 1}`;
    return `${this.sheet.name}!${start === end ? start : `${start}:${end}`}`;
  }
  get values(): Cell[][] {
    return Array.from({ length: this.rowCount }, (_, r) =>
      Array.from({ length: this.columnCount }, (_, c) => this.sheet.cells.get(`${this.r0 + r},${this.c0 + c}`) ?? "")
    );
  }
  set values(values: Cell[][]) {
    if (values.length !== this.rowCount || values[0].length !== this.columnCount) {
      throw new Error("InvalidArgument: dimensions do not match");
    }
    values.forEach((row, r) => row.forEach((cell, c) => this.sheet.cells.set(`${this.r0 + r},${this.c0 + c}`, cell)));
  }
  get formulas(): string[][] {
    return this.values.map((row, r) => row.map((_, c) => this.sheet.formulas.get(`${this.r0 + r},${this.c0 + c}`) ?? ""));
  }
  set formulas(formulas: string[][]) {
    if (formulas.length !== this.rowCount || formulas[0].length !== this.columnCount) {
      throw new Error("InvalidArgument: dimensions do not match");
    }
    formulas.forEach((row, r) => row.forEach((f, c) => this.sheet.formulas.set(`${this.r0 + r},${this.c0 + c}`, f)));
  }
  getCell(row: number, column: number) {
    return new FakeRange(this.sheet, this.r0 + row, this.c0 + column, this.r0 + row, this.c0 + column);
  }
  getResizedRange(deltaRows: number, deltaColumns: number) {
    return new FakeRange(this.sheet, this.r0, this.c0, this.r1 + deltaRows, this.c1 + deltaColumns);
  }
}

export function createFakeExcel(sheetNames = ["Sheet1", "Data"]) {
  const sheets = sheetNames.map((name) => new FakeSheet(name));
  let active = sheets[0];
  let selection: { sheet: FakeSheet; address: string } = { sheet: sheets[0], address: "A1" };
  let syncs = 0;
  const context = {
    workbook: {
      worksheets: {
        items: sheets,
        load() {
          return this;
        },
        getItem(name: string) {
          const sheet = sheets.find((s) => s.name === name);
          if (!sheet) throw new Error(`ItemNotFound: sheet ${name}`);
          return sheet;
        },
        getActiveWorksheet() {
          return Object.assign(active, { load: () => active });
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
    sheets,
    context,
    run: <T>(batch: (ctx: Excel.RequestContext) => Promise<T>) => batch(context as unknown as Excel.RequestContext),
    select(sheet: FakeSheet, address: string) {
      selection = { sheet, address };
    },
    activate(sheet: FakeSheet) {
      active = sheet;
    },
    syncCount: () => syncs,
  };
}
