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
      [
        "write_range",
        "set_formula",
        "insert_cells",
        "delete_cells",
        "clear_range",
        "format_range",
        "create_table",
        "sort_range",
        "filter_table",
        "add_chart",
        "add_conditional_format",
        "add_sheet",
        "rename_sheet",
        "delete_sheet",
      ]
    );
    for (const tool of tools) {
      const version = tool.name === "add_conditional_format" ? "1.6" : "1.2";
      expect(tool.requires).toEqual({ set: "ExcelApi", version });
    }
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

  it("adds, renames and deletes sheets", async () => {
    const excel = createFakeExcel();
    const { tools } = createExcelToolset(excel.run);
    const add = byName(tools, "add_sheet");
    const args = add.parse({ name: "Summary", after: "sheet1" });
    expect(await add.preview!(args)).toEqual({
      action: "Add sheet",
      target: 'After sheet "sheet1"',
      content: 'New sheet "Summary"',
    });
    expect(await add.execute(args)).toEqual({ added: "Summary", position: 2, active: false });
    expect(excel.sheets.map((sheet) => sheet.name)).toEqual(["Sheet1", "Summary", "Data"]);
    await call(tools, "add_sheet", { name: "Notes", activate: true });
    expect(excel.book.active.name).toBe("Notes");
    await expect(call(tools, "add_sheet", { name: "data" })).rejects.toThrow(/already exists/);
    expect(() => add.parse({ name: "Q1/Q2" })).toThrow(/at most 31 characters, without/);
    expect(() => add.parse({ name: "x".repeat(32) })).toThrow(ToolArgumentError);

    const rename = byName(tools, "rename_sheet");
    expect(await rename.preview!(rename.parse({ name: "Data", newName: "Raw data" }))).toEqual({
      action: "Rename sheet",
      target: 'Sheet "Data"',
      current: "Data",
      content: "Raw data",
    });
    expect(await call(tools, "rename_sheet", { name: "Data", newName: "Raw data" })).toEqual({
      renamed: "Data",
      to: "Raw data",
    });
    await expect(call(tools, "rename_sheet", { name: "Nope", newName: "x" })).rejects.toThrow(
      /no sheet named "Nope". Sheets: "Sheet1", "Summary", "Raw data", "Notes"/
    );

    excel.sheets[2].set("A1:B2", [
      ["k", "v"],
      ["a", "=1+1"],
    ]);
    excel.sheets[2].tables.add("A1:B2", true);
    const remove = byName(tools, "delete_sheet");
    expect(await remove.preview!(remove.parse({ name: "Raw data" }))).toEqual({
      action: "Delete sheet",
      target: 'Sheet "Raw data"',
      content: "",
      current: "k\tv\na\t=1+1\nTables: Table1",
    });
    expect(await call(tools, "delete_sheet", { name: "raw data" })).toEqual({
      deleted: "Raw data",
    });
    expect(excel.sheets.map((sheet) => sheet.name)).toEqual(["Sheet1", "Summary", "Notes"]);
    expect((await remove.preview!(remove.parse({ name: "Notes" }))).current).toBe("(empty)");
  });

  it("inserts and deletes rows, columns and cells", async () => {
    const excel = createFakeExcel();
    const sheet = excel.sheets[0];
    sheet.set("A1:C3", [
      [1, 2, 3],
      [4, 5, 6],
      [7, 8, 9],
    ]);
    const { tools } = createExcelToolset(excel.run);
    const insert = byName(tools, "insert_cells");
    const rows = insert.parse({ address: "2:2", shift: "right" });
    expect(rows.shift).toBe("down");
    expect(await insert.preview!(rows)).toEqual({
      action: "Insert cells",
      target: "2:2",
      content: "Blank cells; the cells there move down",
    });
    expect(await insert.execute(rows)).toEqual({ inserted: "Sheet1!2:2", shifted: "down" });
    expect(sheet.getRange("A1:C4").values).toEqual([
      [1, 2, 3],
      ["", "", ""],
      [4, 5, 6],
      [7, 8, 9],
    ]);
    await call(tools, "insert_cells", { address: "B:B" });
    expect(sheet.getRange("A1:D1").values).toEqual([[1, "", 2, 3]]);
    await call(tools, "insert_cells", { address: "A3", shift: "right" });
    expect(sheet.getRange("A3:E3").values).toEqual([["", 4, "", 5, 6]]);

    const remove = byName(tools, "delete_cells");
    const column = remove.parse({ address: "B:B" });
    expect(column.shift).toBe("left");
    expect(await remove.preview!(column)).toEqual({
      action: "Delete cells",
      target: "B:B (the cells after move left)",
      content: "",
      current: "\n\n4\n",
    });
    await remove.execute(column);
    await call(tools, "delete_cells", { address: "2:2" });
    expect(sheet.getRange("A1:D3").values).toEqual([
      [1, 2, 3, ""],
      ["", "", 5, 6],
      [7, 8, 9, ""],
    ]);
    const cells = remove.parse({ address: "A2:B2", shift: "left" });
    expect((await remove.preview!(cells)).current).toBe("(empty)");
    expect(() => remove.parse({ address: "A1", shift: "down" })).toThrow(/up or left/);
  });

  it("clears contents or formats and shows what goes", async () => {
    const excel = createFakeExcel();
    const sheet = excel.sheets[0];
    sheet.set("A1:B2", [
      ["x", 1],
      ["y", "=B1*2"],
    ]);
    sheet.numberFormats.set("1,1", "0.00");
    const { tools } = createExcelToolset(excel.run);
    const clear = byName(tools, "clear_range");
    expect(await clear.preview!(clear.parse({ address: "A1:B2" }))).toEqual({
      action: "Clear contents",
      target: "A1:B2",
      content: "",
      current: "x\t1\ny\t=B1*2",
    });
    expect(await clear.preview!(clear.parse({ address: "A1:B2", what: "formats" }))).toEqual({
      action: "Clear formats",
      target: "A1:B2",
      content: "Formats removed; values stay",
    });
    expect(await call(tools, "clear_range", { address: "B1:B2", what: "formats" })).toEqual({
      cleared: "Sheet1!B1:B2",
      what: "formats",
    });
    expect(sheet.numberFormats.size).toBe(0);
    expect(sheet.getRange("B2").formulas).toEqual([["=B1*2"]]);
    await call(tools, "clear_range", { address: "A:A" });
    expect(sheet.getRange("A1:B2").values).toEqual([
      ["", 1],
      ["", "=B1*2"],
    ]);
    expect(() => clear.parse({ address: "A1", what: "comments" })).toThrow(
      /contents, formats, all/
    );
  });

  it("formats cells: number format, font, fill, alignment, borders and widths", async () => {
    const excel = createFakeExcel();
    const sheet = excel.sheets[0];
    sheet.set("A1:B3", [
      ["Item", "Price"],
      ["Pen", 1.5],
      ["Ink", 12],
    ]);
    const { tools } = createExcelToolset(excel.run);
    const format = byName(tools, "format_range");
    const header = format.parse({
      address: "A1:B1",
      bold: true,
      fillColor: "#dde5f0",
      fontColor: "#1F3864",
      horizontalAlignment: "Center",
      borders: "outside",
      borderColor: "#808080",
      autofit: true,
    });
    expect(await format.preview!(header)).toEqual({
      action: "Format cells",
      target: "A1:B1",
      content:
        "bold, font colour #1F3864, fill #DDE5F0, aligned center, outside borders #808080, columns fitted to content",
    });
    expect(await format.execute(header)).toEqual({
      formatted: "Sheet1!A1:B1",
      format:
        "bold, font colour #1F3864, fill #DDE5F0, aligned center, outside borders #808080, columns fitted to content",
    });
    const log = sheet.formats.map(
      ({ address, property, value }) => `${address} ${property}=${String(value)}`
    );
    expect(log).toEqual([
      "A1:B1 font.bold=true",
      "A1:B1 font.color=#1F3864",
      "A1:B1 fill.color=#DDE5F0",
      "A1:B1 horizontalAlignment=Center",
      "A1:B1 borders.EdgeTop.style=Continuous",
      "A1:B1 borders.EdgeTop.weight=Thin",
      "A1:B1 borders.EdgeTop.color=#808080",
      "A1:B1 borders.EdgeBottom.style=Continuous",
      "A1:B1 borders.EdgeBottom.weight=Thin",
      "A1:B1 borders.EdgeBottom.color=#808080",
      "A1:B1 borders.EdgeLeft.style=Continuous",
      "A1:B1 borders.EdgeLeft.weight=Thin",
      "A1:B1 borders.EdgeLeft.color=#808080",
      "A1:B1 borders.EdgeRight.style=Continuous",
      "A1:B1 borders.EdgeRight.weight=Thin",
      "A1:B1 borders.EdgeRight.color=#808080",
      "A1:B1 borders.InsideVertical.style=None",
      "A1:B1 borders.InsideHorizontal.style=None",
      "A1:B1 autofitColumns=true",
    ]);

    sheet.formats = [];
    expect(
      await call(tools, "format_range", {
        address: "B:B",
        numberFormat: "#,##0.00 €",
        fillColor: "none",
        columnWidth: 60,
      })
    ).toEqual({
      formatted: "Sheet1!B:B",
      format: "number format #,##0.00 €, no fill, column width 60 pt",
      numberFormatRange: "Sheet1!B1:B3",
    });
    expect(sheet.getRange("B1:B3").numberFormat).toEqual([
      ["#,##0.00 €"],
      ["#,##0.00 €"],
      ["#,##0.00 €"],
    ]);
    expect(sheet.formats.map((f) => `${f.address} ${f.property}`)).toEqual([
      "B:B fill.clear",
      "B:B columnWidth",
    ]);

    sheet.formats = [];
    await call(tools, "format_range", {
      address: "A2:B3",
      borders: "all",
      italic: false,
      wrapText: true,
      verticalAlignment: "top",
    });
    expect(
      sheet.formats.filter((f) => f.property.endsWith(".style")).map((f) => f.property)
    ).toEqual([
      "borders.EdgeTop.style",
      "borders.EdgeBottom.style",
      "borders.EdgeLeft.style",
      "borders.EdgeRight.style",
      "borders.InsideVertical.style",
      "borders.InsideHorizontal.style",
    ]);
    expect(sheet.formats.slice(0, 3).map((f) => `${f.property}=${String(f.value)}`)).toEqual([
      "font.italic=false",
      "verticalAlignment=Top",
      "wrapText=true",
    ]);
  });

  it("refuses formats it cannot apply", () => {
    const format = byName(createExcelToolset(createFakeExcel().run).tools, "format_range");
    expect(() => format.parse({ address: "A1" })).toThrow(/at least one format/);
    expect(() => format.parse({ address: "A1", fillColor: "yellow" })).toThrow(/hex colour/);
    expect(() => format.parse({ address: "A1", borders: "thick" })).toThrow(/all, outside, none/);
    expect(() => format.parse({ address: "A1", fontSize: 0 })).toThrow(/from 1 to 409/);
    expect(() => format.parse({ address: "A1", horizontalAlignment: "justify" })).toThrow(
      /left, center, right/
    );
  });

  it("turns a range into a named, styled table", async () => {
    const excel = createFakeExcel();
    const sheet = excel.sheets[1];
    sheet.set("A1:C3", [
      ["Region", "Q1", "Q2"],
      ["North", 10, 20],
      ["South", 30, 5],
    ]);
    const { tools } = createExcelToolset(excel.run);
    const create = byName(tools, "create_table");
    const args = create.parse({ address: "Data!A1:C3", name: "Sales", style: "TableStyleLight9" });
    expect(await create.preview!(args)).toEqual({
      action: "Create table",
      target: "Data!A1:C3",
      content: 'Table "Sales", first row as column names, style TableStyleLight9',
    });
    expect(await create.execute(args)).toEqual({
      table: "Sales",
      address: "Data!A1:C3",
      columns: ["Region", "Q1", "Q2"],
    });
    expect(excel.book.tables[0].style).toBe("TableStyleLight9");
    await expect(
      call(tools, "create_table", { address: "Data!E1:F2", name: "sales" })
    ).rejects.toThrow(/already exists/);
    sheet.set("E1:F2", [
      [1, 2],
      [3, 4],
    ]);
    expect(await call(tools, "create_table", { address: "Data!E1:F2", hasHeaders: false })).toEqual(
      {
        table: "Table2",
        address: "Data!E1:F3",
        columns: ["Column1", "Column2"],
      }
    );
    for (const name of ["2023", "A1", "R1", "my table", "Sales-2"]) {
      expect(() => create.parse({ address: "A1:B2", name })).toThrow(/must start with a letter/);
    }
    expect(() => create.parse({ address: "A1:B2", style: "Fancy" })).toThrow(
      /built-in table style/
    );
    // Styles Excel does not have are refused before the table is created.
    for (const style of ["TableStyleMedium29", "TableStyleLight0", "TableStyleDark12"]) {
      expect(() => create.parse({ address: "A1:B2", style })).toThrow(/TableStyleMedium1 to 28/);
    }
    expect(create.parse({ address: "A1:B2", style: "TableStyleDark11" }).style).toBe(
      "TableStyleDark11"
    );
  });

  it("sorts a table or a range by named or lettered columns", async () => {
    const excel = createFakeExcel();
    const sheet = excel.sheets[0];
    sheet.set("A1:C4", [
      ["Region", "Q1", "Q2"],
      ["North", 10, 20],
      ["South", 30, 5],
      ["East", 10, 7],
    ]);
    const { tools } = createExcelToolset(excel.run);
    const sort = byName(tools, "sort_range");
    const byHeader = sort.parse({
      address: "A1:C4",
      by: [{ column: "q1", descending: true }, { column: "Region" }],
    });
    expect(await sort.preview!(byHeader)).toEqual({
      action: "Sort rows",
      target: "Sheet1!A1:C4 (first row kept as headers)",
      content: "q1 descending, then Region ascending",
    });
    expect(await sort.execute(byHeader)).toEqual({
      sorted: "Sheet1!A1:C4 (first row kept as headers)",
      by: "q1 descending, then Region ascending",
    });
    expect(sheet.getRange("A1:A4").values.flat()).toEqual(["Region", "South", "East", "North"]);

    await call(tools, "sort_range", { address: "A2:C4", hasHeaders: false, by: [{ column: "C" }] });
    expect(sheet.getRange("C2:C4").values.flat()).toEqual([5, 7, 20]);
    await expect(
      call(tools, "sort_range", { address: "A2:C4", hasHeaders: false, by: [{ column: "Q1" }] })
    ).rejects.toThrow(/Without a header row/);
    await expect(
      call(tools, "sort_range", { address: "A1:C4", by: [{ column: "F" }] })
    ).rejects.toThrow(/Column F is outside Sheet1!A1:C4/);

    sheet.tables.add("A1:C4", true).name = "Sales";
    expect(await call(tools, "sort_range", { table: "sales", by: [{ column: "Region" }] })).toEqual(
      {
        sorted: 'Table "Sales"',
        by: "Region ascending",
      }
    );
    expect(sheet.getRange("A2:A4").values.flat()).toEqual(["East", "North", "South"]);
    await expect(
      call(tools, "sort_range", { table: "Sales", by: [{ column: "Q3" }] })
    ).rejects.toThrow(/Table "Sales" has no column "Q3". Columns: "Region", "Q1", "Q2"/);
    expect(() => sort.parse({ table: "Sales", address: "A1", by: [{ column: "Q1" }] })).toThrow(
      /either "table" or "address"/
    );
    expect(() => sort.parse({ table: "Sales", by: [] })).toThrow(/1 to 3 columns/);
  });

  it("filters a table by values or criteria and clears filters", async () => {
    const excel = createFakeExcel();
    const sheet = excel.sheets[0];
    sheet.set("A1:B3", [
      ["Region", "Sales"],
      ["North", 10],
      ["South", 30],
    ]);
    const table = sheet.tables.add("A1:B3", true);
    table.name = "Sales";
    const { tools } = createExcelToolset(excel.run);
    const filter = byName(tools, "filter_table");
    const byValues = filter.parse({ table: "Sales", column: "region", values: ["North"] });
    expect(await filter.preview!(byValues)).toEqual({
      action: "Filter table",
      target: 'Table "Sales", column "region"',
      content: "Show only rows with: North",
    });
    expect(await filter.execute(byValues)).toEqual({
      table: "Sales",
      column: "region",
      filter: "Show only rows with: North",
    });
    await call(tools, "filter_table", {
      table: "Sales",
      column: "Sales",
      criteria: ">5",
      criteria2: "<20",
      join: "and",
    });
    expect(table.filters).toEqual({
      Region: { values: ["North"] },
      Sales: { criteria1: ">5", criteria2: "<20", operator: "And" },
    });
    await call(tools, "filter_table", { table: "Sales", column: "Region", clear: true });
    expect(Object.keys(table.filters)).toEqual(["Sales"]);
    expect(await call(tools, "filter_table", { table: "Sales", clear: true })).toEqual({
      cleared: 'all filters of table "Sales"',
    });
    expect(table.filters).toEqual({});
    await expect(call(tools, "filter_table", { table: "Nope", clear: true })).rejects.toThrow(
      /no table named "Nope". Tables: "Sales"/
    );
    expect(() => filter.parse({ table: "Sales", column: "Region" })).toThrow(/exactly one of/);
    expect(() => filter.parse({ table: "Sales", values: ["x"] })).toThrow(/"column" is needed/);
  });

  it("adds a chart next to its data or at a given cell", async () => {
    const excel = createFakeExcel();
    const sheet = excel.sheets[0];
    sheet.set("A1:C4", [
      ["Month", "Sales", "Costs"],
      ["Jan", 10, 8],
      ["Feb", 12, 9],
      ["Mar", 15, 9],
    ]);
    const { tools } = createExcelToolset(excel.run);
    const add = byName(tools, "add_chart");
    const args = add.parse({
      address: "A1:C4",
      type: "line",
      title: "Sales and costs",
      legend: "bottom",
    });
    expect(await add.preview!(args)).toEqual({
      action: "Add chart",
      target: "A1:C4",
      content: 'Line chart "Sales and costs", placed at E1, legend bottom',
    });
    expect(await add.execute(args)).toEqual({
      chart: "Chart 1",
      sheet: "Sheet1",
      source: "Sheet1!A1:C4",
      position: "E1",
    });
    const [chart] = sheet.chartItems;
    expect([
      chart.type,
      chart.source,
      chart.seriesBy,
      chart.title.text,
      chart.legend.position,
    ]).toEqual(["Line", "Sheet1!A1:C4", "Auto", "Sales and costs", "Bottom"]);
    expect(chart.position).toEqual({ start: "E1" });

    expect(
      await call(tools, "add_chart", {
        address: "A:B",
        type: "pie",
        seriesBy: "columns",
        legend: "none",
        position: "Data!B2",
      })
    ).toEqual({ chart: "Chart 2", sheet: "Data", source: "Sheet1!A1:B4", position: "B2" });
    const pie = excel.sheets[1].chartItems[0];
    expect([pie.type, pie.seriesBy, pie.legend.visible, pie.title.text]).toEqual([
      "Pie",
      "Columns",
      false,
      "",
    ]);
    await expect(call(tools, "add_chart", { address: "Data!F:F" })).rejects.toThrow(
      /nothing to chart/
    );
    expect(() => add.parse({ address: "A1:B2", type: "radar" })).toThrow(/column, stackedColumn/);
    expect(add.parse({ address: "A1:B2", type: "stackedColumn" }).type).toBe("stackedColumn");
    expect(add.parse({ address: "A1:B2", type: "LINEMARKERS" }).type).toBe("lineMarkers");
  });

  it("adds colour scales, data bars and highlight rules", async () => {
    const excel = createFakeExcel();
    const sheet = excel.sheets[0];
    const { tools } = createExcelToolset(excel.run);
    const add = byName(tools, "add_conditional_format");

    const scale = add.parse({ address: "C2:C20", rule: "colorScale" });
    expect(await add.preview!(scale)).toEqual({
      action: "Add conditional format",
      target: "C2:C20",
      content: "Colour scale #F8696B → #FFEB84 → #63BE7B, lowest to highest",
    });
    expect(await add.execute(scale)).toEqual({
      address: "Sheet1!C2:C20",
      format: "Colour scale #F8696B → #FFEB84 → #63BE7B, lowest to highest",
    });
    expect(sheet.conditionalFormats[0]).toMatchObject({
      type: "ColorScale",
      address: "C2:C20",
      colorScale: {
        criteria: {
          minimum: { type: "LowestValue", color: "#F8696B" },
          midpoint: { type: "Percentile", formula: "50", color: "#FFEB84" },
          maximum: { type: "HighestValue", color: "#63BE7B" },
        },
      },
    });
    await call(tools, "add_conditional_format", {
      address: "D2:D20",
      rule: "colorScale",
      colors: ["#ffffff", "#63be7b"],
    });
    expect(sheet.conditionalFormats[1].colorScale).toEqual({
      criteria: {
        minimum: { type: "LowestValue", color: "#FFFFFF" },
        maximum: { type: "HighestValue", color: "#63BE7B" },
      },
    });

    await call(tools, "add_conditional_format", { address: "E2:E20", rule: "dataBar" });
    expect(sheet.conditionalFormats[2].dataBar).toEqual({
      positiveFormat: { fillColor: "#638EC6" },
    });

    const between = add.parse({
      address: "C2:C20",
      rule: "cellValue",
      operator: "between",
      value: 10,
      value2: "=$H$1",
    });
    expect((await add.preview!(between)).content).toBe(
      "Highlight values between 10 and $H$1 (fill #FFC7CE, font #9C0006)"
    );
    await add.execute(between);
    expect(sheet.conditionalFormats[3].cellValue).toEqual({
      format: { fill: { color: "#FFC7CE" }, font: { color: "#9C0006" } },
      rule: { formula1: "=10", formula2: "=$H$1", operator: "Between" },
    });
    await call(tools, "add_conditional_format", {
      address: "A2:A20",
      rule: "cellValue",
      operator: "equalTo",
      value: 'Say "hi"',
      fillColor: "#c6efce",
    });
    expect(sheet.conditionalFormats[4].cellValue).toEqual({
      format: { fill: { color: "#C6EFCE" }, font: {} },
      rule: { formula1: '="Say ""hi"""', operator: "EqualTo" },
    });

    await call(tools, "add_conditional_format", {
      address: "A2:A20",
      rule: "textContains",
      text: "late",
    });
    expect(sheet.conditionalFormats[5].textComparison).toMatchObject({
      rule: { operator: "Contains", text: "late" },
    });
    await call(tools, "add_conditional_format", {
      address: "C2:C20",
      rule: "topBottom",
      rank: 5,
      bottom: true,
      percent: true,
    });
    expect(sheet.conditionalFormats[6].topBottom).toMatchObject({
      rule: { rank: 5, type: "BottomPercent" },
    });
    await call(tools, "add_conditional_format", {
      address: "A2:E20",
      rule: "formula",
      formula: "=$C2>100",
    });
    expect(sheet.conditionalFormats[7].custom).toMatchObject({ rule: { formula: "=$C2>100" } });
    await call(tools, "add_conditional_format", { address: "A2:A20", rule: "duplicates" });
    expect(sheet.conditionalFormats[8].preset).toMatchObject({
      rule: { criterion: "DuplicateValues" },
    });

    const replace = add.parse({ address: "A2:A20", rule: "unique", replace: true });
    expect((await add.preview!(replace)).target).toBe("A2:A20 (replacing its conditional formats)");
    await add.execute(replace);
    expect(
      sheet.conditionalFormats.filter((f) => f.address === "A2:A20").map((f) => f.type)
    ).toEqual(["PresetCriteria"]);
    expect(sheet.conditionalFormats.at(-1)!.preset).toMatchObject({
      rule: { criterion: "UniqueValues" },
    });
  });

  it("leaves the workbook as it was when a write fails half way", async () => {
    const excel = createFakeExcel();
    const [sheet] = excel.sheets;
    sheet.getRange("A1:B2").values = [
      ["x", "y"],
      [1, 2],
    ];
    sheet.getRange("D2").values = [[7]];
    const { tools } = createExcelToolset(excel.run);

    // set_formula writes the first cell before filling the range: that cell gets its value back.
    excel.book.failing.add("range.formulasR1C1");
    await expect(
      call(tools, "set_formula", { address: "D2:D4", formula: "=B2*2" })
    ).rejects.toThrow(/refused/);
    expect(sheet.getRange("D2:D4").formulas).toEqual([[7], [""], [""]]);

    // A chart that cannot be placed is not left behind, nor is a sheet that cannot be placed.
    excel.book.failing.add("chart.setPosition");
    await expect(call(tools, "add_chart", { address: "A1:B2" })).rejects.toThrow(/refused/);
    expect(sheet.chartItems).toEqual([]);
    excel.book.failing.add("sheet.position");
    await expect(call(tools, "add_sheet", { name: "Summary", after: "Sheet1" })).rejects.toThrow(
      /refused/
    );
    expect(excel.sheets.map((s) => s.name)).toEqual(["Sheet1", "Data"]);
  });

  it("keeps a range's conditional formats when Excel refuses a new rule", async () => {
    const excel = createFakeExcel();
    const [sheet] = excel.sheets;
    const { tools } = createExcelToolset(excel.run);
    await call(tools, "add_conditional_format", { address: "C2:C9", rule: "dataBar" });
    excel.book.failing.add("conditionalFormat.formula");
    for (const replace of [true, false]) {
      await expect(
        call(tools, "add_conditional_format", {
          address: "C2:C9",
          rule: "formula",
          formula: "=C2>",
          replace,
        })
      ).rejects.toThrow(/refused/);
    }
    // Neither the old rule lost nor a half-made new one left.
    expect(sheet.conditionalFormats.map((f) => f.type)).toEqual(["DataBar"]);
  });

  it("refuses incomplete conditional format rules", () => {
    const add = byName(createExcelToolset(createFakeExcel().run).tools, "add_conditional_format");
    expect(() => add.parse({ address: "A1", rule: "sparkline" })).toThrow(/colorScale, dataBar/);
    expect(() =>
      add.parse({ address: "A1", rule: "cellValue", operator: "between", value: 1 })
    ).toThrow(/needs "value" and "value2"/);
    expect(() => add.parse({ address: "A1", rule: "cellValue", operator: "greaterThan" })).toThrow(
      /"value" must be a number, a text or a formula/
    );
    expect(() => add.parse({ address: "A1", rule: "colorScale", colors: ["#fff"] })).toThrow(
      /2 or 3 colours/
    );
    expect(() =>
      add.parse({ address: "A1", rule: "colorScale", colors: ["red", "green"] })
    ).toThrow(/hex colours/);
    expect(() => add.parse({ address: "A1", rule: "formula", formula: "$C2>100" })).toThrow(
      /start with "="/
    );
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
