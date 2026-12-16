/* global Excel */

import {
  CellBox,
  SHEET_COLUMNS,
  SHEET_ROWS,
  boxCells,
  cellName,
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
  const value = requireString(raw, key).toLowerCase() as T;
  if (!choices.includes(value)) {
    throw new ToolArgumentError(`"${key}" must be one of ${choices.join(", ")}.`);
  }
  return value;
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
        await context.sync();
        const cells = range.rowCount * range.columnCount;
        if (cells > MAX_WRITE_CELLS) {
          throw new ToolArgumentError(`At most ${MAX_WRITE_CELLS} cells per write.`);
        }
        const first = range.getCell(0, 0);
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
          sheet.position = anchor.position + 1;
          await context.sync();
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
