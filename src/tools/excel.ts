/* global Excel */

import {
  AnyToolSpec,
  HostToolset,
  ToolArgumentError,
  clip,
  defineTool,
  requireString,
} from "./common";

export type ExcelRun = <T>(batch: (context: Excel.RequestContext) => Promise<T>) => Promise<T>;

type CellValue = string | number | boolean;

const MAX_ROWS = 500;
const MAX_COLUMNS = 50;
const MAX_WRITE_CELLS = 10000;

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

/** Reads address and values of a range, capped to keep tool results small. */
async function readRangeValues(context: Excel.RequestContext, range: Excel.Range) {
  range.load(["address", "rowCount", "columnCount"]);
  await context.sync();
  const rows = Math.min(range.rowCount, MAX_ROWS);
  const columns = Math.min(range.columnCount, MAX_COLUMNS);
  const truncated = rows < range.rowCount || columns < range.columnCount;
  const window = truncated ? range.getCell(0, 0).getResizedRange(rows - 1, columns - 1) : range;
  window.load("values");
  await context.sync();
  return {
    address: range.address,
    rowCount: range.rowCount,
    columnCount: range.columnCount,
    values: window.values as CellValue[][],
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

export function valuesToTsv(values: CellValue[][]): string {
  return values.map((row) => row.map((cell) => String(cell)).join("\t")).join("\n");
}

export function createExcelTools(run: ExcelRun): AnyToolSpec[] {
  const getSelection = defineTool<Record<string, never>>({
    name: "get_selection",
    description: "Returns the address and values of the cells currently selected in Excel.",
    parameters: { type: "object", properties: {}, additionalProperties: false },
    kind: "read",
    parse: () => ({}),
    execute: () => run((context) => readRangeValues(context, context.workbook.getSelectedRange())),
  });

  const readRange = defineTool<{ address: string }>({
    name: "read_range",
    description:
      'Reads the values of a range. Use an A1 address, optionally with a sheet name, e.g. "Sheet1!A1:C10". Without a sheet name the active sheet is used.',
    parameters: {
      type: "object",
      properties: {
        address: { type: "string", description: 'A1-style address, e.g. "Sheet1!A1:C10".' },
      },
      required: ["address"],
      additionalProperties: false,
    },
    kind: "read",
    parse: (raw) => ({ address: requireString(raw, "address") }),
    execute: ({ address }) =>
      run((context) => readRangeValues(context, getRange(context, address))),
  });

  const listSheets = defineTool<Record<string, never>>({
    name: "list_sheets",
    description: "Lists the worksheets of the workbook and tells which one is active.",
    parameters: { type: "object", properties: {}, additionalProperties: false },
    kind: "read",
    parse: () => ({}),
    execute: () =>
      run(async (context) => {
        const sheets = context.workbook.worksheets;
        sheets.load("items/name,items/visibility");
        const active = sheets.getActiveWorksheet();
        active.load("name");
        await context.sync();
        return {
          activeSheet: active.name,
          sheets: sheets.items.map((sheet) => ({ name: sheet.name, visibility: sheet.visibility })),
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
      'Sets a formula (e.g. "=SUM(A1:A10)") in every cell of the given range. The same formula text is used in each cell; references are not shifted.',
    parameters: {
      type: "object",
      properties: {
        address: { type: "string", description: 'A1-style address, e.g. "Sheet1!D2" or "D2:D10".' },
        formula: { type: "string", description: 'Formula starting with "=".' },
      },
      required: ["address", "formula"],
      additionalProperties: false,
    },
    kind: "write",
    parse: (raw) => {
      const formula = requireString(raw, "formula").trim();
      if (!formula.startsWith("=")) throw new ToolArgumentError('"formula" must start with "=".');
      return { address: requireString(raw, "address"), formula };
    },
    preview: ({ address, formula }) => ({
      action: "Set formula",
      target: address,
      content: formula,
    }),
    execute: ({ address, formula }) =>
      run(async (context) => {
        const range = getRange(context, address);
        range.load(["address", "rowCount", "columnCount"]);
        await context.sync();
        if (range.rowCount * range.columnCount > MAX_WRITE_CELLS) {
          throw new ToolArgumentError(`At most ${MAX_WRITE_CELLS} cells per write.`);
        }
        range.formulas = Array.from({ length: range.rowCount }, () =>
          Array.from({ length: range.columnCount }, () => formula)
        );
        await context.sync();
        return { address: range.address, formula };
      }),
  });

  return [getSelection, readRange, listSheets, writeRange, setFormula];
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
        truncated?: boolean;
      };
      const note = selection.truncated ? " (truncated)" : "";
      return `Selected range ${selection.address}${note}, tab-separated values:\n${valuesToTsv(selection.values)}`;
    },
  };
}
