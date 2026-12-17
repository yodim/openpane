/* global Excel */

import {
  CellBox,
  SHEET_COLUMNS,
  SHEET_ROWS,
  boxCells,
  cellName,
  columnIndex,
  formatA1,
  intersect,
  parseA1,
} from "./a1";
import {
  AnyToolSpec,
  HostToolset,
  Requirement,
  ToolArgumentError,
  clip,
  defineTool,
  optionalBoolean,
  requireString,
  undoPartial,
} from "./common";

export type ExcelRun = <T>(batch: (context: Excel.RequestContext) => Promise<T>) => Promise<T>;

type CellValue = string | number | boolean;

const MAX_ROWS = 500;
const MAX_COLUMNS = 50;
const MAX_WRITE_CELLS = 10000;
const MAX_FORMULAS = 200;
const MAX_TABLE_COLUMNS = 30;

/** Ranges, used ranges, R1C1 formulas, sorting and autofit. */
const EXCEL_1_2: Requirement = { set: "ExcelApi", version: "1.2" };
/** Conditional formats. */
const EXCEL_1_6: Requirement = { set: "ExcelApi", version: "1.6" };

/** Splits "Sheet1!A1:B2" or "'My sheet'!A1" into sheet name and local address. */
export function splitAddress(address: string): { sheet?: string; range: string } {
  const trimmed = address.trim();
  const bang = trimmed.lastIndexOf("!");
  if (bang === -1) return { range: trimmed };
  let sheet = trimmed.slice(0, bang);
  if (sheet.startsWith("'") && sheet.endsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'");
  return { sheet, range: trimmed.slice(bang + 1) };
}

function getRange(context: Excel.RequestContext, address: string): Excel.Range {
  const { sheet, range } = splitAddress(address);
  if (range === "") throw new ToolArgumentError(`"${address}" is not a valid range address.`);
  const worksheet = sheet
    ? context.workbook.worksheets.getItem(sheet)
    : context.workbook.worksheets.getActiveWorksheet();
  return worksheet.getRange(range);
}

/** Address without the sheet name, e.g. "A1:B2" for "Sheet1!A1:B2". */
export function localAddress(address: string): string {
  return splitAddress(address).range;
}

function boxOf(address: string): CellBox | undefined {
  return parseA1(localAddress(address));
}

/** True for whole rows or columns, such as "C:C" or "3:5", which are mostly empty. */
function isWholeLine(box: CellBox): boolean {
  return box.r1 - box.r0 + 1 === SHEET_ROWS || box.c1 - box.c0 + 1 === SHEET_COLUMNS;
}

/**
 * Narrows whole rows or columns to the part of the sheet in use. Returns null when that part is
 * empty, and the range unchanged when it is not a whole row or column.
 */
async function trimToUsed(
  context: Excel.RequestContext,
  range: Excel.Range
): Promise<Excel.Range | null> {
  range.load("address");
  await context.sync();
  const box = boxOf(range.address);
  if (!box || !isWholeLine(box)) return range;
  const used = range.worksheet.getUsedRange(true);
  used.load("address,cellCount");
  await context.sync();
  if (used.cellCount === 1) {
    // An empty sheet reports A1 as its used range.
    used.load("values");
    await context.sync();
    if (used.values[0][0] === "") return null;
  }
  const usedBox = boxOf(used.address);
  const part = usedBox ? intersect(box, usedBox) : undefined;
  return part ? range.worksheet.getRange(formatA1(part)) : null;
}

/** Formulas of a block of cells by cell name, for the cells that have one. */
function formulaMap(
  formulas: unknown[][],
  origin: CellBox
): { formulas?: Record<string, string>; formulaNote?: string } {
  const map: Record<string, string> = {};
  let count = 0;
  formulas.forEach((row, r) =>
    row.forEach((formula, c) => {
      if (typeof formula !== "string" || !formula.startsWith("=")) return;
      count += 1;
      if (count <= MAX_FORMULAS) map[cellName(origin.r0 + r, origin.c0 + c)] = formula;
    })
  );
  if (count === 0) return {};
  return {
    formulas: map,
    ...(count > MAX_FORMULAS
      ? { formulaNote: `Only the first ${MAX_FORMULAS} of ${count} formulas are included.` }
      : {}),
  };
}

/** Reads address, values and formulas of a range, capped to keep tool results small. */
async function readRangeValues(
  context: Excel.RequestContext,
  target: Excel.Range,
  displayed = false
) {
  const range = await trimToUsed(context, target);
  if (!range) {
    return {
      address: target.address,
      rowCount: 0,
      columnCount: 0,
      values: [],
      note: "The range is empty.",
    };
  }
  range.load(["address", "rowCount", "columnCount"]);
  await context.sync();
  const rows = Math.min(range.rowCount, MAX_ROWS);
  const columns = Math.min(range.columnCount, MAX_COLUMNS);
  const truncated = rows < range.rowCount || columns < range.columnCount;
  const window = truncated ? range.getCell(0, 0).getResizedRange(rows - 1, columns - 1) : range;
  window.load(displayed ? ["text", "formulas"] : ["values", "formulas"]);
  await context.sync();
  const origin = boxOf(range.address);
  return {
    address: range.address,
    rowCount: range.rowCount,
    columnCount: range.columnCount,
    values: (displayed ? window.text : window.values) as CellValue[][],
    ...(origin ? formulaMap(window.formulas, origin) : {}),
    ...(truncated
      ? {
          truncated: true,
          note: `Only the first ${rows} rows and ${columns} columns are included.`,
        }
      : {}),
  };
}

function parseValues(raw: Record<string, unknown>): CellValue[][] {
  const values = raw.values;
  if (!Array.isArray(values) || values.length === 0 || !values.every((row) => Array.isArray(row))) {
    throw new ToolArgumentError('"values" must be a non-empty 2D array (array of rows).');
  }
  const rows = values as unknown[][];
  const width = rows[0].length;
  if (width === 0) throw new ToolArgumentError('"values" rows must not be empty.');
  if (rows.some((row) => row.length !== width))
    throw new ToolArgumentError('All rows of "values" must have the same length.');
  if (rows.length * width > MAX_WRITE_CELLS)
    throw new ToolArgumentError(`At most ${MAX_WRITE_CELLS} cells per write.`);
  return rows.map((row) =>
    row.map((cell) => {
      if (cell === null || cell === undefined) return "";
      if (typeof cell === "string" || typeof cell === "number" || typeof cell === "boolean")
        return cell;
      throw new ToolArgumentError('"values" cells must be strings, numbers or booleans.');
    })
  );
}

const PREVIEW_ROWS = 20;
const PREVIEW_COLUMNS = 10;

/** A short tab-separated excerpt of what a range holds, for confirmation cards. */
async function contentExcerpt(context: Excel.RequestContext, target: Excel.Range): Promise<string> {
  const range = await trimToUsed(context, target);
  if (!range) return "(empty)";
  range.load(["rowCount", "columnCount"]);
  await context.sync();
  const rows = Math.min(range.rowCount, PREVIEW_ROWS);
  const columns = Math.min(range.columnCount, PREVIEW_COLUMNS);
  const window = range.getCell(0, 0).getResizedRange(rows - 1, columns - 1);
  window.load("formulas");
  await context.sync();
  const values = window.formulas as CellValue[][];
  if (values.every((row) => row.every((cell) => cell === ""))) return "(empty)";
  const more =
    rows < range.rowCount || columns < range.columnCount
      ? `\n… (${range.rowCount} rows × ${range.columnCount} columns in all)`
      : "";
  return clip(valuesToTsv(values), 1000) + more;
}

const SHEET_NAME_CHARS = /[:\\/?*[\]]/;

function parseSheetName(raw: Record<string, unknown>, key: string): string {
  const name = requireString(raw, key).trim();
  if (
    name.length > 31 ||
    SHEET_NAME_CHARS.test(name) ||
    name.startsWith("'") ||
    name.endsWith("'")
  ) {
    throw new ToolArgumentError(
      `"${key}" must be a sheet name of at most 31 characters, without : \\ / ? * [ ] and not starting or ending with an apostrophe.`
    );
  }
  return name;
}

/** Loads the sheets and finds one by name (case ignored, as Excel does). */
async function findSheet(
  context: Excel.RequestContext,
  name: string
): Promise<{ sheet: Excel.Worksheet; sheets: Excel.Worksheet[] }> {
  const collection = context.workbook.worksheets;
  collection.load("items/name");
  await context.sync();
  const sheets = collection.items;
  const sheet = sheets.find((item) => item.name.toLowerCase() === name.toLowerCase());
  if (!sheet) {
    throw new Error(
      `There is no sheet named "${name}". Sheets: ${sheets.map((item) => `"${item.name}"`).join(", ")}.`
    );
  }
  return { sheet, sheets };
}

function checkFreeName(sheets: Excel.Worksheet[], name: string, except?: Excel.Worksheet): void {
  if (sheets.some((item) => item !== except && item.name.toLowerCase() === name.toLowerCase())) {
    throw new Error(`A sheet named "${name}" already exists.`);
  }
}

type Shift = "down" | "right" | "up" | "left";

/** Whole rows only move vertically and whole columns horizontally; otherwise the given shift. */
function shiftFor(
  address: string,
  given: Shift | undefined,
  vertical: Shift,
  horizontal: Shift
): Shift {
  const box = boxOf(address);
  if (box && box.c1 - box.c0 + 1 === SHEET_COLUMNS) return vertical;
  if (box && box.r1 - box.r0 + 1 === SHEET_ROWS) return horizontal;
  return given ?? vertical;
}

function parseShift(raw: Record<string, unknown>, allowed: [Shift, Shift]): Shift | undefined {
  if (raw.shift === undefined || raw.shift === null) return undefined;
  const shift = requireString(raw, "shift").toLowerCase() as Shift;
  if (!allowed.includes(shift)) {
    throw new ToolArgumentError(`"shift" must be ${allowed[0]} or ${allowed[1]}.`);
  }
  return shift;
}

const CLEAR_MODES = { contents: "Contents", formats: "Formats", all: "All" } as const;
type ClearMode = keyof typeof CLEAR_MODES;

const MAX_FORMAT_CELLS = 100000;
const H_ALIGN = { left: "Left", center: "Center", right: "Right" } as const;
const V_ALIGN = { top: "Top", center: "Center", bottom: "Bottom" } as const;
const BORDERS = ["all", "outside", "none"] as const;
const EDGES = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"] as const;
const INSIDE = ["InsideVertical", "InsideHorizontal"] as const;

interface CellFormat {
  numberFormat?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  fontColor?: string;
  /** "#RRGGBB", or null to remove the fill. */
  fillColor?: string | null;
  fontSize?: number;
  fontName?: string;
  horizontalAlignment?: keyof typeof H_ALIGN;
  verticalAlignment?: keyof typeof V_ALIGN;
  wrapText?: boolean;
  borders?: (typeof BORDERS)[number];
  borderColor?: string;
  /** Points. */
  columnWidth?: number;
  autofit?: boolean;
}

const present = (raw: Record<string, unknown>, key: string) =>
  raw[key] !== undefined && raw[key] !== null;

function parseColor(raw: Record<string, unknown>, key: string): string {
  const color = requireString(raw, key);
  if (!/^#[0-9a-f]{6}$/i.test(color)) {
    throw new ToolArgumentError(`"${key}" must be a hex colour such as "#C00000".`);
  }
  return color.toUpperCase();
}

function parseChoice<T extends string>(
  raw: Record<string, unknown>,
  key: string,
  choices: readonly T[]
): T {
  const value = requireString(raw, key).trim().toLowerCase();
  const choice = choices.find((item) => item.toLowerCase() === value);
  if (choice === undefined) {
    throw new ToolArgumentError(`"${key}" must be one of ${choices.join(", ")}.`);
  }
  return choice;
}

function parseNumberIn(
  raw: Record<string, unknown>,
  key: string,
  min: number,
  max: number
): number {
  const value = raw[key];
  if (typeof value !== "number" || !Number.isFinite(value) || value < min || value > max) {
    throw new ToolArgumentError(`"${key}" must be a number from ${min} to ${max}.`);
  }
  return value;
}

function parseCellFormat(raw: Record<string, unknown>): CellFormat {
  const format: CellFormat = {};
  if (present(raw, "numberFormat")) {
    const code = requireString(raw, "numberFormat");
    if (code.length > 255) throw new ToolArgumentError('"numberFormat" is too long.');
    format.numberFormat = code;
  }
  for (const key of ["bold", "italic", "underline", "wrapText", "autofit"] as const) {
    if (present(raw, key)) format[key] = optionalBoolean(raw, key, false);
  }
  if (present(raw, "fontColor")) format.fontColor = parseColor(raw, "fontColor");
  if (present(raw, "fillColor")) {
    format.fillColor =
      String(raw.fillColor).toLowerCase() === "none" ? null : parseColor(raw, "fillColor");
  }
  if (present(raw, "fontSize")) format.fontSize = parseNumberIn(raw, "fontSize", 1, 409);
  if (present(raw, "fontName")) format.fontName = requireString(raw, "fontName").trim();
  if (present(raw, "horizontalAlignment")) {
    format.horizontalAlignment = parseChoice(
      raw,
      "horizontalAlignment",
      Object.keys(H_ALIGN) as Array<keyof typeof H_ALIGN>
    );
  }
  if (present(raw, "verticalAlignment")) {
    format.verticalAlignment = parseChoice(
      raw,
      "verticalAlignment",
      Object.keys(V_ALIGN) as Array<keyof typeof V_ALIGN>
    );
  }
  if (present(raw, "borders")) format.borders = parseChoice(raw, "borders", BORDERS);
  if (present(raw, "borderColor")) format.borderColor = parseColor(raw, "borderColor");
  if (present(raw, "columnWidth")) format.columnWidth = parseNumberIn(raw, "columnWidth", 0, 1500);
  if (Object.keys(format).length === 0) {
    throw new ToolArgumentError("Give at least one format to apply.");
  }
  return format;
}

function describeCellFormat(format: CellFormat): string {
  const parts: string[] = [];
  if (format.numberFormat !== undefined) parts.push(`number format ${format.numberFormat}`);
  const flag = (value: boolean | undefined, name: string) => {
    if (value !== undefined) parts.push(value ? name : `not ${name}`);
  };
  flag(format.bold, "bold");
  flag(format.italic, "italic");
  flag(format.underline, "underlined");
  if (format.fontSize !== undefined) parts.push(`${format.fontSize} pt`);
  if (format.fontName) parts.push(`font ${format.fontName}`);
  if (format.fontColor) parts.push(`font colour ${format.fontColor}`);
  if (format.fillColor !== undefined) {
    parts.push(format.fillColor === null ? "no fill" : `fill ${format.fillColor}`);
  }
  if (format.horizontalAlignment) parts.push(`aligned ${format.horizontalAlignment}`);
  if (format.verticalAlignment) parts.push(`vertically ${format.verticalAlignment}`);
  flag(format.wrapText, "wrapped");
  if (format.borders) {
    parts.push(
      format.borders === "none"
        ? "no borders"
        : `${format.borders} borders${format.borderColor ? ` ${format.borderColor}` : ""}`
    );
  }
  if (format.columnWidth !== undefined) parts.push(`column width ${format.columnWidth} pt`);
  if (format.autofit) parts.push("columns fitted to content");
  return parts.join(", ");
}

/** Queues the formats that Excel applies to a whole range at once. */
function applyCellFormat(range: Excel.Range, format: CellFormat): void {
  const style = range.format;
  const font = style.font;
  if (format.bold !== undefined) font.bold = format.bold;
  if (format.italic !== undefined) font.italic = format.italic;
  if (format.underline !== undefined) font.underline = format.underline ? "Single" : "None";
  if (format.fontColor) font.color = format.fontColor;
  if (format.fontSize !== undefined) font.size = format.fontSize;
  if (format.fontName) font.name = format.fontName;
  if (format.fillColor === null) style.fill.clear();
  else if (format.fillColor) style.fill.color = format.fillColor;
  if (format.horizontalAlignment) style.horizontalAlignment = H_ALIGN[format.horizontalAlignment];
  if (format.verticalAlignment) style.verticalAlignment = V_ALIGN[format.verticalAlignment];
  if (format.wrapText !== undefined) style.wrapText = format.wrapText;
  if (format.borders) {
    const edges = format.borders === "outside" ? EDGES : [...EDGES, ...INSIDE];
    for (const edge of edges) {
      const border = style.borders.getItem(edge);
      if (format.borders === "none") {
        border.style = "None";
      } else {
        border.style = "Continuous";
        border.weight = "Thin";
        if (format.borderColor) border.color = format.borderColor;
      }
    }
    if (format.borders === "outside") {
      for (const edge of INSIDE) style.borders.getItem(edge).style = "None";
    }
  }
  if (format.columnWidth !== undefined) style.columnWidth = format.columnWidth;
}

const TABLE_NAME = /^[A-Za-z_\\][A-Za-z0-9_.]{0,254}$/;
/** Built-in table styles and how many of each kind Excel has. */
const TABLE_STYLES: Record<string, number> = { Light: 21, Medium: 28, Dark: 11 };

function isBuiltInTableStyle(style: string): boolean {
  const match = /^TableStyle(Light|Medium|Dark)([1-9]\d?)$/.exec(style);
  return match !== null && Number(match[2]) <= TABLE_STYLES[match[1]];
}
const MAX_SORT_KEYS = 3;

/** Loads the workbook's tables and finds one by name (case ignored). */
async function findTable(context: Excel.RequestContext, name: string): Promise<Excel.Table> {
  const tables = context.workbook.tables;
  tables.load("items/name");
  await context.sync();
  const table = tables.items.find((item) => item.name.toLowerCase() === name.trim().toLowerCase());
  if (!table) {
    const names = tables.items.map((item) => `"${item.name}"`).join(", ");
    throw new Error(`There is no table named "${name}". Tables: ${names || "none"}.`);
  }
  return table;
}

/** Index of a column by header name (case ignored). */
function headerIndex(headers: string[], name: string, where: string): number {
  const index = headers.findIndex(
    (header) => header.trim().toLowerCase() === name.trim().toLowerCase()
  );
  if (index === -1) {
    throw new Error(
      `${where} has no column "${name}". Columns: ${headers.map((h) => `"${h}"`).join(", ")}.`
    );
  }
  return index;
}

interface SortKey {
  column: string;
  descending: boolean;
}

function parseSortKeys(raw: Record<string, unknown>): SortKey[] {
  const by = raw.by;
  if (!Array.isArray(by) || by.length === 0 || by.length > MAX_SORT_KEYS) {
    throw new ToolArgumentError(`"by" must list 1 to ${MAX_SORT_KEYS} columns to sort by.`);
  }
  return by.map((item, index) => {
    if (typeof item !== "object" || item === null || Array.isArray(item)) {
      throw new ToolArgumentError(`by[${index}] must be an object.`);
    }
    const entry = item as Record<string, unknown>;
    return {
      column: requireString(entry, "column").trim(),
      descending: optionalBoolean(entry, "descending", false),
    };
  });
}

function describeSort(keys: SortKey[]): string {
  return keys
    .map((key) => `${key.column} ${key.descending ? "descending" : "ascending"}`)
    .join(", then ");
}

/** Where to sort: a range (with or without a header row) or a table. */
type SortTarget =
  { kind: "range"; address: string; hasHeaders: boolean } | { kind: "table"; table: string };

/** Resolves sort keys to column offsets, reading the header row when columns are named. */
async function resolveSort(
  context: Excel.RequestContext,
  target: SortTarget,
  keys: SortKey[]
): Promise<{
  fields: Excel.SortField[];
  label: string;
  apply: (fields: Excel.SortField[]) => void;
}> {
  if (target.kind === "table") {
    const table = await findTable(context, target.table);
    const columns = table.columns;
    columns.load("items/name");
    await context.sync();
    const headers = columns.items.map((column) => column.name);
    const fields = keys.map((key) => ({
      key: headerIndex(headers, key.column, `Table "${table.name}"`),
      ascending: !key.descending,
    }));
    return { fields, label: `Table "${table.name}"`, apply: (f) => table.sort.apply(f) };
  }
  const range = getRange(context, target.address);
  range.load("address,columnIndex,columnCount");
  await context.sync();
  let headers: string[] | undefined;
  if (target.hasHeaders) {
    const header = range.getRow(0);
    header.load("values");
    await context.sync();
    headers = header.values[0].map(String);
  }
  const fields = keys.map((key) => {
    if (
      /^[A-Za-z]{1,3}$/.test(key.column) &&
      !headers?.some((h) => h.trim().toLowerCase() === key.column.toLowerCase())
    ) {
      const offset = columnIndex(key.column) - range.columnIndex;
      if (offset < 0 || offset >= range.columnCount) {
        throw new Error(`Column ${key.column.toUpperCase()} is outside ${range.address}.`);
      }
      return { key: offset, ascending: !key.descending };
    }
    if (!headers) {
      throw new Error(`Without a header row, give columns by letter, such as "C".`);
    }
    return { key: headerIndex(headers, key.column, range.address), ascending: !key.descending };
  });
  return {
    fields,
    label: `${range.address}${target.hasHeaders ? " (first row kept as headers)" : ""}`,
    apply: (f) => range.sort.apply(f, false, target.hasHeaders, "Rows"),
  };
}

type FilterAction =
  | { kind: "values"; values: string[] }
  | { kind: "criteria"; criteria1: string; criteria2?: string; join: "and" | "or" }
  | { kind: "clear" };

function parseFilterAction(raw: Record<string, unknown>): FilterAction {
  const given = ["values", "criteria", "clear"].filter(
    (key) => present(raw, key) && raw[key] !== false
  );
  if (given.length !== 1) {
    throw new ToolArgumentError('Give exactly one of "values", "criteria" or "clear".');
  }
  if (given[0] === "clear") return { kind: "clear" };
  if (given[0] === "values") {
    const values = raw.values;
    if (!Array.isArray(values) || values.length === 0 || values.length > 500) {
      throw new ToolArgumentError('"values" must list 1 to 500 values to keep.');
    }
    return { kind: "values", values: values.map((value) => String(value)) };
  }
  const criteria1 = requireString(raw, "criteria").trim();
  const criteria2 = present(raw, "criteria2") ? requireString(raw, "criteria2").trim() : undefined;
  const join = present(raw, "join") ? parseChoice(raw, "join", ["and", "or"] as const) : "and";
  return { kind: "criteria", criteria1, ...(criteria2 ? { criteria2 } : {}), join };
}

function describeFilter(action: FilterAction): string {
  if (action.kind === "clear") return "Remove the filter";
  if (action.kind === "values") return `Show only rows with: ${action.values.join(", ")}`;
  return `Show only rows where ${action.criteria1}${
    action.criteria2 ? ` ${action.join} ${action.criteria2}` : ""
  }`;
}

const CHART_TYPES = {
  column: "ColumnClustered",
  stackedColumn: "ColumnStacked",
  bar: "BarClustered",
  stackedBar: "BarStacked",
  line: "Line",
  lineMarkers: "LineMarkers",
  pie: "Pie",
  doughnut: "Doughnut",
  area: "Area",
  scatter: "XYScatter",
} as const;
type ChartKind = keyof typeof CHART_TYPES;
const SERIES_BY = { auto: "Auto", columns: "Columns", rows: "Rows" } as const;
const LEGEND = {
  right: "Right",
  bottom: "Bottom",
  top: "Top",
  left: "Left",
  none: "None",
} as const;

interface ChartSpec {
  address: string;
  type: ChartKind;
  title?: string;
  seriesBy: keyof typeof SERIES_BY;
  legend?: keyof typeof LEGEND;
  /** Top-left cell, optionally on another sheet. */
  position?: string;
}

const CHART_LABELS: Record<ChartKind, string> = {
  column: "Column chart",
  stackedColumn: "Stacked column chart",
  bar: "Bar chart",
  stackedBar: "Stacked bar chart",
  line: "Line chart",
  lineMarkers: "Line chart with markers",
  pie: "Pie chart",
  doughnut: "Doughnut chart",
  area: "Area chart",
  scatter: "Scatter chart",
};

function describeChart(spec: ChartSpec, position: string): string {
  return [
    `${CHART_LABELS[spec.type]}${spec.title ? ` "${spec.title}"` : ""}`,
    `placed at ${position}`,
    spec.seriesBy === "auto" ? "" : `series by ${spec.seriesBy}`,
    spec.legend === undefined ? "" : spec.legend === "none" ? "no legend" : `legend ${spec.legend}`,
  ]
    .filter(Boolean)
    .join(", ");
}

/** Where a chart goes when no position is given: two columns right of its data. */
function defaultChartPosition(source: string): string {
  const box = boxOf(source);
  return box ? cellName(box.r0, Math.min(box.c1 + 2, SHEET_COLUMNS - 1)) : "A1";
}

const CF_RULES = [
  "colorScale",
  "dataBar",
  "cellValue",
  "textContains",
  "topBottom",
  "formula",
  "duplicates",
  "unique",
] as const;
const CF_OPERATORS = {
  greaterThan: "GreaterThan",
  greaterThanOrEqual: "GreaterThanOrEqual",
  lessThan: "LessThan",
  lessThanOrEqual: "LessThanOrEqual",
  equalTo: "EqualTo",
  notEqualTo: "NotEqualTo",
  between: "Between",
  notBetween: "NotBetween",
} as const;
type CfOperator = keyof typeof CF_OPERATORS;
const OPERATOR_WORDS: Record<CfOperator, string> = {
  greaterThan: "greater than",
  greaterThanOrEqual: "at least",
  lessThan: "less than",
  lessThanOrEqual: "at most",
  equalTo: "equal to",
  notEqualTo: "not equal to",
  between: "between",
  notBetween: "not between",
};
/** Excel's defaults: red to yellow to green, blue bars, light red highlight with dark red text. */
const DEFAULT_SCALE = ["#F8696B", "#FFEB84", "#63BE7B"];
const DEFAULT_BAR = "#638EC6";
const DEFAULT_HIGHLIGHT = { fill: "#FFC7CE", font: "#9C0006" };

type CfRule =
  | { kind: "colorScale"; colors: string[] }
  | { kind: "dataBar"; color: string }
  | { kind: "cellValue"; operator: CfOperator; value: string; value2?: string }
  | { kind: "textContains"; text: string }
  | { kind: "topBottom"; rank: number; bottom: boolean; percent: boolean }
  | { kind: "formula"; formula: string }
  | { kind: "duplicates" }
  | { kind: "unique" };

interface CfSpec {
  address: string;
  rule: CfRule;
  /** Highlight for the rules that highlight cells. */
  fill?: string;
  font?: string;
  replace: boolean;
}

/** A comparison value as an Excel formula: numbers and formulas stay, text is quoted. */
function criterionFormula(value: unknown, key: string): string {
  if (typeof value === "number" && Number.isFinite(value)) return `=${value}`;
  if (typeof value !== "string" || value.trim() === "") {
    throw new ToolArgumentError(`"${key}" must be a number, a text or a formula.`);
  }
  const text = value.trim();
  if (text.startsWith("=")) return text;
  if (text !== "" && Number.isFinite(Number(text))) return `=${Number(text)}`;
  return `="${text.replace(/"/g, '""')}"`;
}

function parseCfRule(raw: Record<string, unknown>): CfRule {
  const kind = parseChoice(raw, "rule", CF_RULES);
  switch (kind) {
    case "colorScale": {
      if (!present(raw, "colors")) return { kind, colors: DEFAULT_SCALE };
      const colors = raw.colors;
      if (!Array.isArray(colors) || colors.length < 2 || colors.length > 3) {
        throw new ToolArgumentError('"colors" must list 2 or 3 colours, lowest value first.');
      }
      return {
        kind,
        colors: colors.map((color) => {
          if (typeof color !== "string" || !/^#[0-9a-f]{6}$/i.test(color)) {
            throw new ToolArgumentError('"colors" must be hex colours such as "#63BE7B".');
          }
          return color.toUpperCase();
        }),
      };
    }
    case "dataBar":
      return { kind, color: present(raw, "color") ? parseColor(raw, "color") : DEFAULT_BAR };
    case "cellValue": {
      const operator = parseChoice(raw, "operator", Object.keys(CF_OPERATORS) as CfOperator[]);
      const twoValues = operator === "between" || operator === "notBetween";
      if (twoValues && !present(raw, "value2")) {
        throw new ToolArgumentError(`"${operator}" needs "value" and "value2".`);
      }
      return {
        kind,
        operator,
        value: criterionFormula(raw.value, "value"),
        ...(twoValues ? { value2: criterionFormula(raw.value2, "value2") } : {}),
      };
    }
    case "textContains":
      return { kind, text: requireString(raw, "text") };
    case "topBottom":
      return {
        kind,
        rank: present(raw, "rank") ? Math.round(parseNumberIn(raw, "rank", 1, 1000)) : 10,
        bottom: optionalBoolean(raw, "bottom", false),
        percent: optionalBoolean(raw, "percent", false),
      };
    case "formula": {
      const formula = requireString(raw, "formula").trim();
      if (!formula.startsWith("=")) throw new ToolArgumentError('"formula" must start with "=".');
      return { kind, formula };
    }
    default:
      return { kind };
  }
}

const highlights = (rule: CfRule) => rule.kind !== "colorScale" && rule.kind !== "dataBar";

function parseCfSpec(raw: Record<string, unknown>): CfSpec {
  const rule = parseCfRule(raw);
  const spec: CfSpec = {
    address: requireString(raw, "address"),
    rule,
    replace: optionalBoolean(raw, "replace", false),
  };
  if (highlights(rule)) {
    const fill = present(raw, "fillColor") ? parseColor(raw, "fillColor") : undefined;
    const font = present(raw, "fontColor") ? parseColor(raw, "fontColor") : undefined;
    if (fill || font) {
      if (fill) spec.fill = fill;
      if (font) spec.font = font;
    } else {
      spec.fill = DEFAULT_HIGHLIGHT.fill;
      spec.font = DEFAULT_HIGHLIGHT.font;
    }
  }
  return spec;
}

function describeCf(spec: CfSpec): string {
  const { rule } = spec;
  const look = [spec.fill ? `fill ${spec.fill}` : "", spec.font ? `font ${spec.font}` : ""]
    .filter(Boolean)
    .join(", ");
  const shown = (formula: string) => formula.replace(/^=/, "");
  switch (rule.kind) {
    case "colorScale":
      return `Colour scale ${rule.colors.join(" → ")}, lowest to highest`;
    case "dataBar":
      return `Data bars ${rule.color}`;
    case "cellValue":
      return `Highlight values ${OPERATOR_WORDS[rule.operator]} ${shown(rule.value)}${
        rule.value2 ? ` and ${shown(rule.value2)}` : ""
      } (${look})`;
    case "textContains":
      return `Highlight cells containing "${rule.text}" (${look})`;
    case "topBottom":
      return `Highlight the ${rule.bottom ? "bottom" : "top"} ${rule.rank}${rule.percent ? "%" : ""} (${look})`;
    case "formula":
      return `Highlight cells where ${rule.formula} is true (${look})`;
    case "duplicates":
      return `Highlight duplicate values (${look})`;
    case "unique":
      return `Highlight unique values (${look})`;
  }
}

function setHighlight(format: Excel.ConditionalRangeFormat, spec: CfSpec): void {
  if (spec.fill) format.fill.color = spec.fill;
  if (spec.font) format.font.color = spec.font;
}

/** The kind of conditional format Excel creates for a rule. */
function conditionalFormatType(
  spec: CfSpec
): Parameters<Excel.ConditionalFormatCollection["add"]>[0] {
  switch (spec.rule.kind) {
    case "colorScale":
      return "ColorScale";
    case "dataBar":
      return "DataBar";
    case "cellValue":
      return "CellValue";
    case "textContains":
      return "ContainsText";
    case "topBottom":
      return "TopBottom";
    case "formula":
      return "Custom";
    default:
      return "PresetCriteria";
  }
}

/** Sets up a conditional format created with conditionalFormatType(spec). */
function configureConditionalFormat(added: Excel.ConditionalFormat, spec: CfSpec): void {
  const { rule } = spec;
  switch (rule.kind) {
    case "colorScale": {
      const [low, middle, high] = rule.colors;
      added.colorScale.criteria = {
        minimum: { type: "LowestValue", color: low },
        ...(high ? { midpoint: { type: "Percentile", formula: "50", color: middle } } : {}),
        maximum: { type: "HighestValue", color: high ?? middle },
      };
      return;
    }
    case "dataBar":
      added.dataBar.positiveFormat.fillColor = rule.color;
      return;
    case "cellValue": {
      const format = added.cellValue;
      setHighlight(format.format, spec);
      format.rule = {
        formula1: rule.value,
        ...(rule.value2 ? { formula2: rule.value2 } : {}),
        operator: CF_OPERATORS[rule.operator],
      };
      return;
    }
    case "textContains": {
      const format = added.textComparison;
      setHighlight(format.format, spec);
      format.rule = { operator: "Contains", text: rule.text };
      return;
    }
    case "topBottom": {
      const format = added.topBottom;
      setHighlight(format.format, spec);
      const side = rule.bottom ? "Bottom" : "Top";
      format.rule = { rank: rule.rank, type: `${side}${rule.percent ? "Percent" : "Items"}` };
      return;
    }
    case "formula": {
      const format = added.custom;
      setHighlight(format.format, spec);
      format.rule.formula = rule.formula;
      return;
    }
    default: {
      const format = added.preset;
      setHighlight(format.format, spec);
      format.rule = { criterion: rule.kind === "duplicates" ? "DuplicateValues" : "UniqueValues" };
    }
  }
}

export function valuesToTsv(values: CellValue[][]): string {
  return values.map((row) => row.map((cell) => String(cell)).join("\t")).join("\n");
}

export function createExcelTools(run: ExcelRun): AnyToolSpec[] {
  const getSelection = defineTool<Record<string, never>>({
    name: "get_selection",
    description:
      "Returns the address and values of the cells currently selected in Excel, with the formulas of the cells that have one.",
    parameters: { type: "object", properties: {}, additionalProperties: false },
    kind: "read",
    requires: EXCEL_1_2,
    parse: () => ({}),
    execute: () => run((context) => readRangeValues(context, context.workbook.getSelectedRange())),
  });

  const readRange = defineTool<{ address: string; displayed: boolean }>({
    name: "read_range",
    description:
      'Reads the values of a range, with the formulas of the cells that have one. Use an A1 address, optionally with a sheet name, e.g. "Sheet1!A1:C10"; whole columns ("C:D") or rows ("3:5") are narrowed to the cells in use. Without a sheet name the active sheet is used. Dates, percentages and currencies come as raw numbers unless displayed is true.',
    parameters: {
      type: "object",
      properties: {
        address: { type: "string", description: 'A1-style address, e.g. "Sheet1!A1:C10".' },
        displayed: {
          type: "boolean",
          description:
            "Return the values as Excel shows them (formatted text) instead of raw values.",
        },
      },
      required: ["address"],
      additionalProperties: false,
    },
    kind: "read",
    requires: EXCEL_1_2,
    parse: (raw) => ({
      address: requireString(raw, "address"),
      displayed: optionalBoolean(raw, "displayed", false),
    }),
    execute: ({ address, displayed }) =>
      run((context) => readRangeValues(context, getRange(context, address), displayed)),
  });

  const listSheets = defineTool<Record<string, never>>({
    name: "list_sheets",
    description:
      "Lists the worksheets of the workbook with the range in use on each, their tables (name, range, column names) and charts, and tells which sheet is active.",
    parameters: { type: "object", properties: {}, additionalProperties: false },
    kind: "read",
    requires: EXCEL_1_2,
    parse: () => ({}),
    execute: () =>
      run(async (context) => {
        const sheets = context.workbook.worksheets;
        sheets.load("items/name,items/visibility");
        const active = sheets.getActiveWorksheet();
        active.load("name");
        await context.sync();
        const details = sheets.items.map((sheet) => {
          const used = sheet.getUsedRange(true);
          used.load("address,rowCount,columnCount");
          const tables = sheet.tables;
          tables.load("items/name");
          const charts = sheet.charts;
          charts.load("items/name");
          return { sheet, used, tables, charts };
        });
        await context.sync();
        const more = details.map(({ used, tables }) => {
          // An empty sheet reports A1 as its used range: look at the cell to tell.
          const single = used.rowCount === 1 && used.columnCount === 1;
          if (single) used.load("values");
          return tables.items.map((table) => {
            const range = table.getRange();
            range.load("address");
            const columns = table.columns;
            columns.load("items/name");
            return { name: table.name, range, columns };
          });
        });
        await context.sync();
        return {
          activeSheet: active.name,
          sheets: details.map(({ sheet, used, charts }, index) => {
            const empty = used.rowCount === 1 && used.columnCount === 1 && used.values[0][0] === "";
            const tables = more[index].map(({ name, range, columns }) => ({
              name,
              address: localAddress(range.address),
              columns: columns.items.slice(0, MAX_TABLE_COLUMNS).map((column) => column.name),
            }));
            return {
              name: sheet.name,
              visibility: sheet.visibility,
              usedRange: empty ? null : localAddress(used.address),
              ...(tables.length > 0 ? { tables } : {}),
              ...(charts.items.length > 0
                ? { charts: charts.items.map((chart) => chart.name) }
                : {}),
            };
          }),
        };
      }),
  });

  const writeRange = defineTool<{ address: string; values: CellValue[][] }>({
    name: "write_range",
    description:
      'Writes a 2D array of values (rows of cells) starting at the top-left cell of the given address, e.g. "Sheet1!B2". The written area takes the size of the array. Values starting with "=" are entered as formulas.',
    parameters: {
      type: "object",
      properties: {
        address: {
          type: "string",
          description: "A1-style address of the top-left cell or of the full target range.",
        },
        values: {
          type: "array",
          description: "Rows of cell values. All rows must have the same length.",
          items: { type: "array", items: { type: ["string", "number", "boolean"] } },
        },
      },
      required: ["address", "values"],
      additionalProperties: false,
    },
    kind: "write",
    requires: EXCEL_1_2,
    parse: (raw) => ({ address: requireString(raw, "address"), values: parseValues(raw) }),
    preview: ({ address, values }) => ({
      action: "Write cell values",
      target: `${address} (starting cell), ${values.length} row(s) × ${values[0].length} column(s)`,
      content: clip(valuesToTsv(values)),
    }),
    execute: ({ address, values }) =>
      run(async (context) => {
        const target = getRange(context, address)
          .getCell(0, 0)
          .getResizedRange(values.length - 1, values[0].length - 1);
        target.values = values;
        target.load("address");
        await context.sync();
        return { written: target.address, rows: values.length, columns: values[0].length };
      }),
  });

  const setFormula = defineTool<{ address: string; formula: string }>({
    name: "set_formula",
    description:
      'Enters a formula in every cell of a range, as Excel does when filling: the formula is written for the first (top-left) cell, and its relative references shift for the other cells while absolute ones ($A$1) stay. For a column of results, give the formula of the first row and the whole column range, e.g. address "D2:D20" with formula "=B2*C2".',
    parameters: {
      type: "object",
      properties: {
        address: { type: "string", description: 'A1-style address, e.g. "Sheet1!D2" or "D2:D10".' },
        formula: { type: "string", description: 'Formula of the first cell, starting with "=".' },
      },
      required: ["address", "formula"],
      additionalProperties: false,
    },
    kind: "write",
    requires: EXCEL_1_2,
    parse: (raw) => {
      const formula = requireString(raw, "formula").trim();
      if (!formula.startsWith("=")) throw new ToolArgumentError('"formula" must start with "=".');
      return { address: requireString(raw, "address"), formula };
    },
    preview: ({ address, formula }) => {
      const box = boxOf(address);
      const several = !box || boxCells(box) > 1;
      return {
        action: "Set formula",
        target: address,
        content: several
          ? `${formula}\n(written for the first cell; relative references shift in the other cells)`
          : formula,
      };
    },
    execute: ({ address, formula }) =>
      run(async (context) => {
        const range = getRange(context, address);
        range.load(["address", "rowCount", "columnCount"]);
        const first = range.getCell(0, 0);
        first.load("formulas");
        await context.sync();
        const cells = range.rowCount * range.columnCount;
        if (cells > MAX_WRITE_CELLS) {
          throw new ToolArgumentError(`At most ${MAX_WRITE_CELLS} cells per write.`);
        }
        const previous = first.formulas;
        try {
          first.formulas = [[formula]];
          if (cells > 1) {
            // R1C1 notation is the same in every cell for the same relative formula.
            first.load("formulasR1C1");
            await context.sync();
            const relative = first.formulasR1C1[0][0];
            range.formulasR1C1 = Array.from({ length: range.rowCount }, () =>
              Array.from({ length: range.columnCount }, () => relative)
            );
          }
          await context.sync();
        } catch (error) {
          // The first cell may already hold the formula: put back what it held.
          await undoPartial(context, () => (first.formulas = previous));
          throw error;
        }
        return { address: range.address, formula, cells };
      }),
  });

  const addSheet = defineTool<{ name: string; after?: string; activate: boolean }>({
    name: "add_sheet",
    description:
      "Adds an empty worksheet, at the end or after a given sheet. It becomes the active sheet only if activate is true.",
    parameters: {
      type: "object",
      properties: {
        name: { type: "string", description: "Name of the new sheet (at most 31 characters)." },
        after: {
          type: "string",
          description: "Put the new sheet after this sheet (default: at the end).",
        },
        activate: { type: "boolean", description: "Show the new sheet (default false)." },
      },
      required: ["name"],
      additionalProperties: false,
    },
    kind: "write",
    requires: EXCEL_1_2,
    parse: (raw) => ({
      name: parseSheetName(raw, "name"),
      ...(raw.after === undefined || raw.after === null
        ? {}
        : { after: requireString(raw, "after") }),
      activate: optionalBoolean(raw, "activate", false),
    }),
    preview: ({ name, after }) => ({
      action: "Add sheet",
      target: after === undefined ? "At the end of the workbook" : `After sheet "${after}"`,
      content: `New sheet "${name}"`,
    }),
    execute: ({ name, after, activate }) =>
      run(async (context) => {
        const collection = context.workbook.worksheets;
        collection.load("items/name");
        await context.sync();
        checkFreeName(collection.items, name);
        const anchor = after === undefined ? undefined : (await findSheet(context, after)).sheet;
        if (anchor) anchor.load("position");
        const sheet = collection.add(name);
        if (activate) sheet.activate();
        await context.sync();
        if (anchor) {
          try {
            sheet.position = anchor.position + 1;
            await context.sync();
          } catch (error) {
            // The new sheet is empty: remove it, or a retry would fail on its name.
            await undoPartial(context, () => sheet.delete());
            throw error;
          }
        }
        sheet.load("name,position");
        await context.sync();
        return { added: sheet.name, position: sheet.position + 1, active: activate };
      }),
  });

  const renameSheet = defineTool<{ name: string; newName: string }>({
    name: "rename_sheet",
    description: "Renames a worksheet. Formulas that refer to it follow the new name.",
    parameters: {
      type: "object",
      properties: {
        name: { type: "string", description: "Current name of the sheet." },
        newName: { type: "string", description: "New name (at most 31 characters)." },
      },
      required: ["name", "newName"],
      additionalProperties: false,
    },
    kind: "write",
    requires: EXCEL_1_2,
    parse: (raw) => ({ name: requireString(raw, "name"), newName: parseSheetName(raw, "newName") }),
    preview: ({ name, newName }) => ({
      action: "Rename sheet",
      target: `Sheet "${name}"`,
      current: name,
      content: newName,
    }),
    execute: ({ name, newName }) =>
      run(async (context) => {
        const { sheet, sheets } = await findSheet(context, name);
        checkFreeName(sheets, newName, sheet);
        const oldName = sheet.name;
        sheet.name = newName;
        await context.sync();
        return { renamed: oldName, to: newName };
      }),
  });

  const deleteSheet = defineTool<{ name: string }>({
    name: "delete_sheet",
    description: "Deletes a worksheet with everything on it.",
    parameters: {
      type: "object",
      properties: { name: { type: "string", description: "Name of the sheet to delete." } },
      required: ["name"],
      additionalProperties: false,
    },
    kind: "write",
    requires: EXCEL_1_2,
    parse: (raw) => ({ name: requireString(raw, "name") }),
    preview: ({ name }) =>
      run(async (context) => {
        const { sheet } = await findSheet(context, name);
        const tables = sheet.tables;
        tables.load("items/name");
        const charts = sheet.charts;
        charts.load("items/name");
        const excerpt = await contentExcerpt(context, sheet.getRange("1:1048576"));
        const extras = [
          tables.items.length > 0 ? `Tables: ${tables.items.map((t) => t.name).join(", ")}` : "",
          charts.items.length > 0 ? `Charts: ${charts.items.map((c) => c.name).join(", ")}` : "",
        ].filter(Boolean);
        return {
          action: "Delete sheet",
          target: `Sheet "${sheet.name}"`,
          content: "",
          current: [excerpt, ...extras].join("\n"),
        };
      }),
    execute: ({ name }) =>
      run(async (context) => {
        const { sheet } = await findSheet(context, name);
        const deleted = sheet.name;
        sheet.delete();
        await context.sync();
        return { deleted };
      }),
  });

  const insertCells = defineTool<{ address: string; shift: Shift }>({
    name: "insert_cells",
    description:
      'Inserts blank cells at a range, moving the cells there down or right. Use whole rows ("5:6") to insert rows and whole columns ("C:D") to insert columns. Formulas that refer to moved cells follow them.',
    parameters: {
      type: "object",
      properties: {
        address: { type: "string", description: 'A1-style address, e.g. "Sheet1!5:6" or "C:C".' },
        shift: {
          type: "string",
          enum: ["down", "right"],
          description:
            "Where the existing cells go (default down; implied for whole rows or columns).",
        },
      },
      required: ["address"],
      additionalProperties: false,
    },
    kind: "write",
    requires: EXCEL_1_2,
    parse: (raw) => {
      const address = requireString(raw, "address");
      return {
        address,
        shift: shiftFor(address, parseShift(raw, ["down", "right"]), "down", "right"),
      };
    },
    preview: ({ address, shift }) => ({
      action: "Insert cells",
      target: address,
      content: `Blank cells; the cells there move ${shift}`,
    }),
    execute: ({ address, shift }) =>
      run(async (context) => {
        const inserted = getRange(context, address).insert(shift === "down" ? "Down" : "Right");
        inserted.load("address");
        await context.sync();
        return { inserted: inserted.address, shifted: shift };
      }),
  });

  const deleteCells = defineTool<{ address: string; shift: Shift }>({
    name: "delete_cells",
    description:
      'Deletes cells, moving the cells after them up or left. Use whole rows ("5:6") to delete rows and whole columns ("C:D") to delete columns. To empty cells without moving others, use clear_range.',
    parameters: {
      type: "object",
      properties: {
        address: { type: "string", description: 'A1-style address, e.g. "Sheet1!5:6" or "C:C".' },
        shift: {
          type: "string",
          enum: ["up", "left"],
          description:
            "Where the following cells go (default up; implied for whole rows or columns).",
        },
      },
      required: ["address"],
      additionalProperties: false,
    },
    kind: "write",
    requires: EXCEL_1_2,
    parse: (raw) => {
      const address = requireString(raw, "address");
      return { address, shift: shiftFor(address, parseShift(raw, ["up", "left"]), "up", "left") };
    },
    preview: ({ address, shift }) =>
      run(async (context) => ({
        action: "Delete cells",
        target: `${address} (the cells after move ${shift})`,
        content: "",
        current: await contentExcerpt(context, getRange(context, address)),
      })),
    execute: ({ address, shift }) =>
      run(async (context) => {
        const range = getRange(context, address);
        range.load("address");
        await context.sync();
        const deleted = range.address;
        range.delete(shift === "up" ? "Up" : "Left");
        await context.sync();
        return { deleted, shifted: shift };
      }),
  });

  const clearRange = defineTool<{ address: string; what: ClearMode }>({
    name: "clear_range",
    description:
      "Empties cells without moving others: their contents (values and formulas, the default), their formats, or both.",
    parameters: {
      type: "object",
      properties: {
        address: { type: "string", description: 'A1-style address, e.g. "Sheet1!B2:D20".' },
        what: { type: "string", enum: Object.keys(CLEAR_MODES), description: "Default contents." },
      },
      required: ["address"],
      additionalProperties: false,
    },
    kind: "write",
    requires: EXCEL_1_2,
    parse: (raw) => {
      const what = (
        raw.what === undefined || raw.what === null ? "contents" : requireString(raw, "what")
      ).toLowerCase();
      if (!(what in CLEAR_MODES)) {
        throw new ToolArgumentError(
          `"what" must be one of ${Object.keys(CLEAR_MODES).join(", ")}.`
        );
      }
      return { address: requireString(raw, "address"), what: what as ClearMode };
    },
    preview: ({ address, what }) =>
      run(async (context) => ({
        action:
          what === "formats" ? "Clear formats" : what === "all" ? "Clear cells" : "Clear contents",
        target: address,
        content: what === "formats" ? "Formats removed; values stay" : "",
        ...(what === "formats"
          ? {}
          : { current: await contentExcerpt(context, getRange(context, address)) }),
      })),
    execute: ({ address, what }) =>
      run(async (context) => {
        const range = getRange(context, address);
        range.clear(CLEAR_MODES[what]);
        range.load("address");
        await context.sync();
        return { cleared: range.address, what };
      }),
  });

  const formatRange = defineTool<{ address: string; format: CellFormat }>({
    name: "format_range",
    description:
      'Formats cells: number format (an Excel code such as "#,##0.00", "0.0%", "yyyy-mm-dd" or "#,##0 €"), bold, italic, underline, font, size and colour, fill colour, alignment, text wrapping, borders, and column width or fitting the columns to their content. Only the formats given change. On whole columns or rows, the number format goes to the cells in use.',
    parameters: {
      type: "object",
      properties: {
        address: {
          type: "string",
          description: 'A1-style address, e.g. "Sheet1!B2:D20" or "C:C".',
        },
        numberFormat: { type: "string", description: "Excel number format code." },
        bold: { type: "boolean" },
        italic: { type: "boolean" },
        underline: { type: "boolean" },
        fontColor: { type: "string", description: 'Font colour as "#RRGGBB".' },
        fillColor: { type: "string", description: 'Fill colour as "#RRGGBB", or "none".' },
        fontSize: { type: "number", minimum: 1, maximum: 409, description: "Points." },
        fontName: { type: "string" },
        horizontalAlignment: { type: "string", enum: Object.keys(H_ALIGN) },
        verticalAlignment: { type: "string", enum: Object.keys(V_ALIGN) },
        wrapText: { type: "boolean" },
        borders: {
          type: "string",
          enum: [...BORDERS],
          description: "Thin borders around and between all cells, only around the range, or none.",
        },
        borderColor: { type: "string", description: 'Border colour as "#RRGGBB".' },
        columnWidth: { type: "number", minimum: 0, maximum: 1500, description: "Points." },
        autofit: { type: "boolean", description: "Fit the column widths to their content." },
      },
      required: ["address"],
      additionalProperties: false,
    },
    kind: "write",
    requires: EXCEL_1_2,
    parse: (raw) => ({ address: requireString(raw, "address"), format: parseCellFormat(raw) }),
    preview: ({ address, format }) => ({
      action: "Format cells",
      target: address,
      content: describeCellFormat(format),
    }),
    execute: ({ address, format }) =>
      run(async (context) => {
        const range = getRange(context, address);
        let numberFormatRange: string | undefined;
        if (format.numberFormat !== undefined) {
          const part = await trimToUsed(context, range);
          if (part) {
            part.load("address,rowCount,columnCount");
            await context.sync();
            if (part.rowCount * part.columnCount > MAX_FORMAT_CELLS) {
              throw new ToolArgumentError(
                `A number format can be set on at most ${MAX_FORMAT_CELLS} cells at once.`
              );
            }
            const code = format.numberFormat;
            part.numberFormat = Array.from({ length: part.rowCount }, () =>
              Array.from({ length: part.columnCount }, () => code)
            );
            numberFormatRange = part.address;
          }
        }
        applyCellFormat(range, format);
        // Fit the columns last, once values and number formats are in place.
        if (format.autofit) range.format.autofitColumns();
        range.load("address");
        await context.sync();
        return {
          formatted: range.address,
          format: describeCellFormat(format),
          ...(numberFormatRange && numberFormatRange !== range.address
            ? { numberFormatRange }
            : {}),
        };
      }),
  });

  const createTable = defineTool<{
    address: string;
    hasHeaders: boolean;
    name?: string;
    style?: string;
  }>({
    name: "create_table",
    description:
      "Turns a range into an Excel table, with filter buttons, banded rows and a name that formulas can use. The first row holds the column names unless hasHeaders is false.",
    parameters: {
      type: "object",
      properties: {
        address: { type: "string", description: 'A1-style address, e.g. "Sheet1!A1:D50".' },
        hasHeaders: {
          type: "boolean",
          description: "The first row holds column names (default true).",
        },
        name: {
          type: "string",
          description: 'Table name, e.g. "Sales" (letters, digits, _ and .).',
        },
        style: {
          type: "string",
          description: 'Built-in style such as "TableStyleMedium2" or "TableStyleLight9".',
        },
      },
      required: ["address"],
      additionalProperties: false,
    },
    kind: "write",
    requires: EXCEL_1_2,
    parse: (raw) => {
      const name = present(raw, "name") ? requireString(raw, "name").trim() : undefined;
      if (
        name !== undefined &&
        (!TABLE_NAME.test(name) || parseA1(name) || /^[rRcC]\d*$/.test(name))
      ) {
        throw new ToolArgumentError(
          `"name" must start with a letter or _, use only letters, digits, _ and ., and not look like a cell address.`
        );
      }
      const style = present(raw, "style") ? requireString(raw, "style").trim() : undefined;
      // Checked here so that nothing can fail once the table exists.
      if (style !== undefined && !isBuiltInTableStyle(style)) {
        throw new ToolArgumentError(
          '"style" must be a built-in table style: TableStyleLight1 to 21, TableStyleMedium1 to 28 or TableStyleDark1 to 11.'
        );
      }
      return {
        address: requireString(raw, "address"),
        hasHeaders: optionalBoolean(raw, "hasHeaders", true),
        ...(name ? { name } : {}),
        ...(style ? { style } : {}),
      };
    },
    preview: ({ address, hasHeaders, name, style }) => ({
      action: "Create table",
      target: address,
      content: [
        name ? `Table "${name}"` : "New table",
        hasHeaders ? "first row as column names" : "column names added above the data",
        style ? `style ${style}` : "",
      ]
        .filter(Boolean)
        .join(", "),
    }),
    execute: ({ address, hasHeaders, name, style }) =>
      run(async (context) => {
        if (name) {
          const tables = context.workbook.tables;
          tables.load("items/name");
          await context.sync();
          if (tables.items.some((item) => item.name.toLowerCase() === name.toLowerCase())) {
            throw new Error(`A table named "${name}" already exists.`);
          }
        }
        const { sheet, range } = splitAddress(address);
        const worksheet = sheet
          ? context.workbook.worksheets.getItem(sheet)
          : context.workbook.worksheets.getActiveWorksheet();
        const table = worksheet.tables.add(range, hasHeaders);
        if (name) table.name = name;
        if (style) table.style = style;
        const whole = table.getRange();
        whole.load("address");
        const columns = table.columns;
        columns.load("items/name");
        table.load("name");
        await context.sync();
        return {
          table: table.name,
          address: whole.address,
          columns: columns.items.map((column) => column.name),
        };
      }),
  });

  const sortRange = defineTool<{ target: SortTarget; by: SortKey[] }>({
    name: "sort_range",
    description:
      'Sorts the rows of a table (give table) or of a range (give address) by up to 3 columns. Name columns by their header, or by letter ("C") in a range. A range\'s first row stays in place as headers unless hasHeaders is false.',
    parameters: {
      type: "object",
      properties: {
        table: { type: "string", description: "Table name, instead of address." },
        address: {
          type: "string",
          description: 'A1-style address of the rows to sort, e.g. "A1:D50".',
        },
        hasHeaders: {
          type: "boolean",
          description: "For a range: the first row holds headers (default true).",
        },
        by: {
          type: "array",
          minItems: 1,
          maxItems: MAX_SORT_KEYS,
          items: {
            type: "object",
            properties: {
              column: { type: "string", description: "Header name, or column letter in a range." },
              descending: {
                type: "boolean",
                description: "Largest or last first (default false).",
              },
            },
            required: ["column"],
            additionalProperties: false,
          },
        },
      },
      required: ["by"],
      additionalProperties: false,
    },
    kind: "write",
    requires: EXCEL_1_2,
    parse: (raw) => {
      if (present(raw, "table") === present(raw, "address")) {
        throw new ToolArgumentError('Give either "table" or "address".');
      }
      const target: SortTarget = present(raw, "table")
        ? { kind: "table", table: requireString(raw, "table") }
        : {
            kind: "range",
            address: requireString(raw, "address"),
            hasHeaders: optionalBoolean(raw, "hasHeaders", true),
          };
      return { target, by: parseSortKeys(raw) };
    },
    preview: ({ target, by }) =>
      run(async (context) => {
        const { label } = await resolveSort(context, target, by);
        return { action: "Sort rows", target: label, content: describeSort(by) };
      }),
    execute: ({ target, by }) =>
      run(async (context) => {
        const { fields, label, apply } = await resolveSort(context, target, by);
        apply(fields);
        await context.sync();
        return { sorted: label, by: describeSort(by) };
      }),
  });

  const filterTable = defineTool<{ table: string; column?: string; action: FilterAction }>({
    name: "filter_table",
    description:
      'Filters a table on one column, hiding the other rows: keep given values, or rows matching criteria such as ">100", "<=0", "=North", "<>North" or "=*east*" (wildcards), optionally combined with criteria2. clear removes the column\'s filter, or every filter of the table when no column is given. To filter a plain range, make it a table first with create_table.',
    parameters: {
      type: "object",
      properties: {
        table: { type: "string", description: "Table name." },
        column: { type: "string", description: "Header of the column to filter." },
        values: {
          type: "array",
          items: { type: "string" },
          description: "Values to keep, as displayed in the cells.",
        },
        criteria: { type: "string", description: 'Condition such as ">100".' },
        criteria2: { type: "string", description: "Second condition." },
        join: {
          type: "string",
          enum: ["and", "or"],
          description: "How the two conditions combine (default and).",
        },
        clear: { type: "boolean", description: "Remove the filter instead." },
      },
      required: ["table"],
      additionalProperties: false,
    },
    kind: "write",
    requires: EXCEL_1_2,
    parse: (raw) => {
      const action = parseFilterAction(raw);
      const column = present(raw, "column") ? requireString(raw, "column") : undefined;
      if (column === undefined && action.kind !== "clear") {
        throw new ToolArgumentError('"column" is needed to filter.');
      }
      return { table: requireString(raw, "table"), ...(column ? { column } : {}), action };
    },
    preview: ({ table, column, action }) => ({
      action: action.kind === "clear" ? "Remove filter" : "Filter table",
      target: column ? `Table "${table}", column "${column}"` : `Table "${table}", all columns`,
      content: describeFilter(action),
    }),
    execute: ({ table: name, column, action }) =>
      run(async (context) => {
        const table = await findTable(context, name);
        if (column === undefined) {
          table.clearFilters();
          await context.sync();
          return { cleared: `all filters of table "${table.name}"` };
        }
        const columns = table.columns;
        columns.load("items/name");
        await context.sync();
        const headers = columns.items.map((item) => item.name);
        const filter = columns.items[headerIndex(headers, column, `Table "${table.name}"`)].filter;
        if (action.kind === "clear") filter.clear();
        else if (action.kind === "values") filter.applyValuesFilter(action.values);
        else if (action.criteria2) {
          filter.applyCustomFilter(
            action.criteria1,
            action.criteria2,
            action.join === "or" ? "Or" : "And"
          );
        } else filter.applyCustomFilter(action.criteria1);
        await context.sync();
        return { table: table.name, column, filter: describeFilter(action) };
      }),
  });

  const addChart = defineTool<ChartSpec>({
    name: "add_chart",
    description:
      "Adds a chart of a range. Include the header row and the category column in the range: Excel uses them for series names and axis labels. By default the chart goes two columns to the right of its data; position puts its top-left corner at a cell, possibly on another sheet.",
    parameters: {
      type: "object",
      properties: {
        address: { type: "string", description: 'Data range, e.g. "Sheet1!A1:C13".' },
        type: { type: "string", enum: Object.keys(CHART_TYPES), description: "Default column." },
        title: { type: "string" },
        seriesBy: {
          type: "string",
          enum: Object.keys(SERIES_BY),
          description: "Whether each column or each row is a series (default auto).",
        },
        legend: { type: "string", enum: Object.keys(LEGEND) },
        position: { type: "string", description: 'Top-left cell, e.g. "F2" or "Summary!B2".' },
      },
      required: ["address"],
      additionalProperties: false,
    },
    kind: "write",
    requires: EXCEL_1_2,
    parse: (raw) => ({
      address: requireString(raw, "address"),
      type: present(raw, "type")
        ? parseChoice(raw, "type", Object.keys(CHART_TYPES) as ChartKind[])
        : "column",
      ...(present(raw, "title") ? { title: requireString(raw, "title").trim() } : {}),
      seriesBy: present(raw, "seriesBy")
        ? parseChoice(raw, "seriesBy", Object.keys(SERIES_BY) as Array<keyof typeof SERIES_BY>)
        : "auto",
      ...(present(raw, "legend")
        ? { legend: parseChoice(raw, "legend", Object.keys(LEGEND) as Array<keyof typeof LEGEND>) }
        : {}),
      ...(present(raw, "position") ? { position: requireString(raw, "position").trim() } : {}),
    }),
    preview: (spec) => ({
      action: "Add chart",
      target: spec.address,
      content: describeChart(spec, spec.position ?? defaultChartPosition(spec.address)),
    }),
    execute: (spec) =>
      run(async (context) => {
        const source = await trimToUsed(context, getRange(context, spec.address));
        if (!source) throw new Error(`${spec.address} is empty: there is nothing to chart.`);
        source.load("address");
        await context.sync();
        const position = splitAddress(spec.position ?? defaultChartPosition(source.address));
        const worksheet = position.sheet
          ? context.workbook.worksheets.getItem(position.sheet)
          : source.worksheet;
        const chart = worksheet.charts.add(
          CHART_TYPES[spec.type],
          source,
          SERIES_BY[spec.seriesBy]
        );
        try {
          if (spec.title) chart.title.text = spec.title;
          if (spec.legend === "none") chart.legend.visible = false;
          else if (spec.legend) chart.legend.position = LEGEND[spec.legend];
          chart.setPosition(position.range);
          chart.load("name");
          worksheet.load("name");
          await context.sync();
        } catch (error) {
          // Deleting a chart leaves its data alone; a retry would otherwise add a second chart.
          await undoPartial(context, () => chart.delete());
          throw error;
        }
        return {
          chart: chart.name,
          sheet: worksheet.name,
          source: source.address,
          position: position.range,
        };
      }),
  });

  const addConditionalFormatTool = defineTool<CfSpec>({
    name: "add_conditional_format",
    description:
      'Adds a conditional format to a range: a colour scale, data bars, or a highlight for cells whose value compares to a number or text (cellValue), that contain a text, that rank in the top or bottom n or n%, that are duplicates or unique, or for which a formula is true. A formula is written for the top-left cell, e.g. "=$C2>100" to highlight whole rows. replace removes the range\'s other conditional formats first.',
    parameters: {
      type: "object",
      properties: {
        address: { type: "string", description: 'A1-style address, e.g. "Sheet1!C2:C50".' },
        rule: { type: "string", enum: [...CF_RULES] },
        operator: {
          type: "string",
          enum: Object.keys(CF_OPERATORS),
          description: "For cellValue.",
        },
        value: {
          type: ["number", "string"],
          description: "For cellValue: a number, text or formula.",
        },
        value2: { type: ["number", "string"], description: "For between and notBetween." },
        text: { type: "string", description: "For textContains." },
        rank: { type: "number", minimum: 1, description: "For topBottom (default 10)." },
        bottom: {
          type: "boolean",
          description: "For topBottom: the lowest values (default false).",
        },
        percent: { type: "boolean", description: "For topBottom: rank is a percentage." },
        formula: { type: "string", description: 'For formula, e.g. "=$C2>100".' },
        colors: {
          type: "array",
          items: { type: "string" },
          description:
            'For colorScale: 2 or 3 "#RRGGBB" colours, lowest value first (default red, yellow, green).',
        },
        color: { type: "string", description: 'For dataBar: bar colour "#RRGGBB".' },
        fillColor: { type: "string", description: 'Highlight fill "#RRGGBB" (default light red).' },
        fontColor: { type: "string", description: 'Highlight font colour "#RRGGBB".' },
        replace: {
          type: "boolean",
          description: "Remove the range's other conditional formats first.",
        },
      },
      required: ["address", "rule"],
      additionalProperties: false,
    },
    kind: "write",
    requires: EXCEL_1_6,
    parse: parseCfSpec,
    preview: (spec) => ({
      action: "Add conditional format",
      target: `${spec.address}${spec.replace ? " (replacing its conditional formats)" : ""}`,
      content: describeCf(spec),
    }),
    execute: (spec) =>
      run(async (context) => {
        const range = getRange(context, spec.address);
        // Add the rule on its own first: Excel checks it (a formula, a value) only then, and a
        // rule it refuses must neither stay half made nor cost the range its other rules.
        const added = range.conditionalFormats.add(conditionalFormatType(spec));
        try {
          configureConditionalFormat(added, spec);
          range.load("address");
          await context.sync();
        } catch (error) {
          await undoPartial(context, () => added.delete());
          throw error;
        }
        if (spec.replace) {
          added.delete();
          range.conditionalFormats.clearAll();
          configureConditionalFormat(
            range.conditionalFormats.add(conditionalFormatType(spec)),
            spec
          );
          await context.sync();
        }
        return { address: range.address, format: describeCf(spec) };
      }),
  });

  return [
    getSelection,
    readRange,
    listSheets,
    writeRange,
    setFormula,
    insertCells,
    deleteCells,
    clearRange,
    formatRange,
    createTable,
    sortRange,
    filterTable,
    addChart,
    addConditionalFormatTool,
    addSheet,
    renameSheet,
    deleteSheet,
  ];
}

export function createExcelToolset(run: ExcelRun): HostToolset {
  const tools = createExcelTools(run);
  const getSelection = tools[0];
  return {
    hostName: "Excel",
    tools,
    readSelection: async () => {
      const selection = (await getSelection.execute({})) as {
        address: string;
        values: CellValue[][];
        formulas?: Record<string, string>;
        truncated?: boolean;
      };
      const note = selection.truncated ? " (truncated)" : "";
      const text = `Selected range ${selection.address}${note}, tab-separated values:\n${valuesToTsv(selection.values)}`;
      if (!selection.formulas) return text;
      const formulas = Object.entries(selection.formulas).map(([cell, f]) => `${cell}: ${f}`);
      return `${text}\nFormulas:\n${formulas.join("\n")}`;
    },
  };
}
