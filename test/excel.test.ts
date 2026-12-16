import { describe, expect, it } from "vitest";
import { ToolArgumentError } from "../src/tools/common";
import { createExcelToolset, splitAddress } from "../src/tools/excel";
import { createFakeExcel } from "./fakes/excel";
import { SHEET_COLUMNS, SHEET_ROWS, formatA1, intersect, parseA1 } from "../src/tools/a1";
import { byName, call, expectToolset } from "./helpers";

describe("Excel tools", () => {
  it("declares the expected tools", () => {
    const { tools } = createExcelToolset(createFakeExcel().run);
    expectToolset(
      tools,
      ["get_selection", "read_range", "list_sheets"],
      ["write_range", "set_formula"]
    );
    for (const tool of tools) expect(tool.requires).toEqual({ set: "ExcelApi", version: "1.2" });
  });

  it("splits sheet-qualified addresses", () => {
    expect(splitAddress("Sheet1!A1:B2")).toEqual({ sheet: "Sheet1", range: "A1:B2" });
    expect(splitAddress("'My ''data'' sheet'!C3")).toEqual({
      sheet: "My 'data' sheet",
      range: "C3",
    });
    expect(splitAddress("B4")).toEqual({ range: "B4" });
  });

  it("reads the selection, ranges and sheet list", async () => {
    const excel = createFakeExcel();
    const [sheet1, data] = excel.sheets;
    sheet1.set("A1:B2", [
      ["Name", "Qty"],
      ["Pens", 4],
    ]);
    data.set("C3", [[42]]);
    excel.select(sheet1, "A1:B2");
    const { tools, readSelection } = createExcelToolset(excel.run);

    expect(await call(tools, "get_selection")).toMatchObject({
      address: "Sheet1!A1:B2",
      values: [
        ["Name", "Qty"],
        ["Pens", 4],
      ],
    });
    expect(await call(tools, "read_range", { address: "Data!C3" })).toMatchObject({
      address: "Data!C3",
      values: [[42]],
    });
    expect(await call(tools, "read_range", { address: "A2" })).toMatchObject({
      address: "Sheet1!A2",
      values: [["Pens"]],
    });
    expect(await call(tools, "list_sheets")).toEqual({
      activeSheet: "Sheet1",
      sheets: [
        { name: "Sheet1", visibility: "Visible", usedRange: "A1:B2" },
        { name: "Data", visibility: "Visible", usedRange: "C3" },
      ],
    });
    expect(await readSelection()).toBe(
      "Selected range Sheet1!A1:B2, tab-separated values:\nName\tQty\nPens\t4"
    );
  });

  it("caps large reads", async () => {
    const excel = createFakeExcel();
    const result = (await call(createExcelToolset(excel.run).tools, "read_range", {
      address: "A1:BZ600",
    })) as {
      values: unknown[][];
      truncated?: boolean;
    };
    expect(result.truncated).toBe(true);
    expect(result.values).toHaveLength(500);
    expect(result.values[0]).toHaveLength(50);
  });

  it("writes values from the top-left cell and previews the change", async () => {
    const excel = createFakeExcel();
    const { tools } = createExcelToolset(excel.run);
    const writeRange = byName(tools, "write_range");
    const args = writeRange.parse({
      address: "Data!B2",
      values: [
        ["a", 1],
        ["b", null],
      ],
    });
    expect(await writeRange.preview!(args)).toEqual({
      action: "Write cell values",
      target: "Data!B2 (starting cell), 2 row(s) × 2 column(s)",
      content: "a\t1\nb\t",
    });
    expect(await writeRange.execute(args)).toEqual({ written: "Data!B2:C3", rows: 2, columns: 2 });
    expect(excel.sheets[1].getRange("B2:C3").values).toEqual([
      ["a", 1],
      ["b", ""],
    ]);
  });

  it("rejects ragged or empty value arrays", () => {
    const writeRange = byName(createExcelToolset(createFakeExcel().run).tools, "write_range");
    expect(() => writeRange.parse({ address: "A1", values: [[1, 2], [3]] })).toThrow(
      ToolArgumentError
    );
    expect(() => writeRange.parse({ address: "A1", values: [] })).toThrow(ToolArgumentError);
    expect(() => writeRange.parse({ address: "A1", values: [[{}]] })).toThrow(ToolArgumentError);
  });

  it("fills a formula down a range, shifting relative references", async () => {
    const excel = createFakeExcel();
    const { tools } = createExcelToolset(excel.run);
    const setFormula = byName(tools, "set_formula");
    expect(() => setFormula.parse({ address: "A1", formula: "SUM(B1:B3)" })).toThrow(
      /start with "="/
    );
    const args = setFormula.parse({ address: "Sheet1!D2:D4", formula: "=B2*C2*$F$1" });
    expect(await setFormula.preview!(args)).toEqual({
      action: "Set formula",
      target: "Sheet1!D2:D4",
      content:
        "=B2*C2*$F$1\n(written for the first cell; relative references shift in the other cells)",
    });
    expect(await setFormula.execute(args)).toEqual({
      address: "Sheet1!D2:D4",
      formula: "=B2*C2*$F$1",
      cells: 3,
    });
    expect(excel.sheets[0].getRange("D2:D4").formulas).toEqual([
      ["=B2*C2*$F$1"],
      ["=B3*C3*$F$1"],
      ["=B4*C4*$F$1"],
    ]);
    const single = setFormula.parse({ address: "E1", formula: "=SUM(D2:D4)" });
    expect((await setFormula.preview!(single)).content).toBe("=SUM(D2:D4)");
    await setFormula.execute(single);
    expect(excel.sheets[0].getRange("E1").formulas).toEqual([["=SUM(D2:D4)"]]);
  });

  it("returns formulas next to values, and displayed text on request", async () => {
    const excel = createFakeExcel();
    const sheet = excel.sheets[0];
    sheet.set("A1:C2", [
      ["Date", "Qty", "Total"],
      [46000, 4, "=B2*2"],
    ]);
    sheet.displayed.set("1,0", "09/12/2025");
    excel.select(sheet, "A1:C2");
    const { tools, readSelection } = createExcelToolset(excel.run);
    expect(await call(tools, "read_range", { address: "A1:C2" })).toEqual({
      address: "Sheet1!A1:C2",
      rowCount: 2,
      columnCount: 3,
      values: [
        ["Date", "Qty", "Total"],
        [46000, 4, "=B2*2"],
      ],
      formulas: { C2: "=B2*2" },
    });
    const displayed = (await call(tools, "read_range", { address: "A2", displayed: true })) as {
      values: unknown[][];
    };
    expect(displayed.values).toEqual([["09/12/2025"]]);
    expect(await readSelection()).toBe(
      "Selected range Sheet1!A1:C2, tab-separated values:\nDate\tQty\tTotal\n46000\t4\t=B2*2\nFormulas:\nC2: =B2*2"
    );
  });

  it("narrows whole columns and rows to the cells in use", async () => {
    const excel = createFakeExcel();
    excel.sheets[0].set("B2:C4", [
      [1, 2],
      [3, 4],
      [5, 6],
    ]);
    const { tools } = createExcelToolset(excel.run);
    expect(await call(tools, "read_range", { address: "C:C" })).toMatchObject({
      address: "Sheet1!C2:C4",
      values: [[2], [4], [6]],
    });
    expect(await call(tools, "read_range", { address: "3:3" })).toMatchObject({
      address: "Sheet1!B3:C3",
      values: [[3, 4]],
    });
    expect(await call(tools, "read_range", { address: "Data!A:B" })).toMatchObject({
      values: [],
      note: "The range is empty.",
    });
  });

  it("lists each sheet's tables and charts", async () => {
    const excel = createFakeExcel();
    const [sheet1] = excel.sheets;
    sheet1.set("A1:C3", [
      ["Region", "Q1", "Q2"],
      ["North", 1, 2],
      ["South", 3, 4],
    ]);
    sheet1.tables.add("A1:C3", true).name = "Sales";
    sheet1.charts.add("ColumnClustered", sheet1.getRange("A1:C3"));
    const { tools } = createExcelToolset(excel.run);
    expect(await call(tools, "list_sheets")).toEqual({
      activeSheet: "Sheet1",
      sheets: [
        {
          name: "Sheet1",
          visibility: "Visible",
          usedRange: "A1:C3",
          tables: [{ name: "Sales", address: "A1:C3", columns: ["Region", "Q1", "Q2"] }],
          charts: ["Chart 1"],
        },
        { name: "Data", visibility: "Visible", usedRange: null },
      ],
    });
  });

  it("surfaces Office errors such as a missing sheet", async () => {
    const { tools } = createExcelToolset(createFakeExcel().run);
    await expect(call(tools, "read_range", { address: "Missing!A1" })).rejects.toThrow(
      /ItemNotFound/
    );
  });
});

describe("A1 addresses", () => {
  it("parses cells, ranges, whole columns and whole rows", () => {
    expect(parseA1("B2")).toEqual({ r0: 1, c0: 1, r1: 1, c1: 1 });
    expect(parseA1("$C$3:a1")).toEqual({ r0: 0, c0: 0, r1: 2, c1: 2 });
    expect(parseA1("AA:AB")).toEqual({ r0: 0, c0: 26, r1: SHEET_ROWS - 1, c1: 27 });
    expect(parseA1("3:5")).toEqual({ r0: 2, c0: 0, r1: 4, c1: SHEET_COLUMNS - 1 });
    for (const bad of ["", "Sales", "A1:B2:C3", "A0", "C", "A1:3", "XFE1"]) {
      expect(parseA1(bad)).toBeUndefined();
    }
  });

  it("formats boxes back and intersects them", () => {
    for (const address of ["B2", "A1:C3", "AA:AB", "3:5"]) {
      expect(formatA1(parseA1(address)!)).toBe(address);
    }
    expect(formatA1(intersect(parseA1("C:C")!, parseA1("B2:D9")!)!)).toBe("C2:C9");
    expect(intersect(parseA1("A1:B2")!, parseA1("C3:D4")!)).toBeUndefined();
  });
});
