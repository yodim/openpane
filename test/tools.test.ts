import { describe, expect, it } from "vitest";
import { detectHost, withSupportedTools } from "../src/host/host";
import {
  AnyToolSpec,
  ToolArgumentError,
  defineTool,
  parseToolArguments,
  supportedTools,
  toToolDefinitions,
} from "../src/tools/common";
import { createExcelToolset, splitAddress } from "../src/tools/excel";
import { createPowerPointToolset } from "../src/tools/powerpoint";
import { createWordToolset } from "../src/tools/word";
import { createFakeExcel } from "./fakes/excel";
import { createFakePowerPoint } from "./fakes/powerpoint";
import { createFakeWord } from "./fakes/word";

function byName(tools: AnyToolSpec[], name: string): AnyToolSpec {
  const tool = tools.find((t) => t.name === name);
  if (!tool) throw new Error(`missing tool ${name}`);
  return tool;
}

/** Runs a tool the way the agent does: parse raw JSON arguments, then execute. */
async function call(tools: AnyToolSpec[], name: string, args: Record<string, unknown> = {}) {
  const tool = byName(tools, name);
  return tool.execute(tool.parse(parseToolArguments(JSON.stringify(args))));
}

function expectToolset(tools: AnyToolSpec[], read: string[], write: string[]) {
  expect(tools.filter((t) => t.kind === "read").map((t) => t.name)).toEqual(read);
  expect(tools.filter((t) => t.kind === "write").map((t) => t.name)).toEqual(write);
  for (const tool of tools) {
    if (tool.kind === "write") expect(tool.preview).toBeTypeOf("function");
  }
  const definitions = toToolDefinitions(tools);
  expect(definitions.every((d) => d.type === "function" && d.function.parameters.type === "object")).toBe(true);
}

describe("host detection", () => {
  it("maps Office host names", () => {
    expect(detectHost("Excel")).toBe("excel");
    expect(detectHost("Word")).toBe("word");
    expect(detectHost("PowerPoint")).toBe("powerpoint");
    expect(detectHost("Outlook")).toBe("unknown");
    expect(detectHost(undefined)).toBe("unknown");
  });
});

describe("requirement sets", () => {
  const tool = (name: string, requires?: { set: string; version: string }) =>
    defineTool({ name, description: name, parameters: { type: "object" }, kind: "read", requires, parse: () => ({}), execute: async () => null });
  const tools = [tool("basic"), tool("needs13", { set: "WordApi", version: "1.3" }), tool("needs14", { set: "WordApi", version: "1.4" })];

  it("keeps only the tools whose requirement set the host supports", () => {
    const upTo13 = (set: string, version: string) => set === "WordApi" && Number(version) <= 1.3;
    expect(supportedTools(tools, upTo13).map((t) => t.name)).toEqual(["basic", "needs13"]);
    expect(supportedTools(tools, () => true)).toHaveLength(3);
  });

  it("treats a failing check as unsupported", () => {
    const throwing = () => {
      throw new Error("Office not ready");
    };
    expect(supportedTools(tools, throwing).map((t) => t.name)).toEqual(["basic"]);
  });

  it("filters a host tool set and keeps the rest of it", async () => {
    const toolset = { hostName: "Word", tools, readSelection: async () => "sel" };
    const filtered = withSupportedTools(toolset, () => false);
    expect(filtered.tools.map((t) => t.name)).toEqual(["basic"]);
    expect(filtered.hostName).toBe("Word");
    expect(await filtered.readSelection()).toBe("sel");
  });
});

describe("Excel tools", () => {
  it("declares the expected tools", () => {
    expectToolset(createExcelToolset(createFakeExcel().run).tools, ["get_selection", "read_range", "list_sheets"], [
      "write_range",
      "set_formula",
    ]);
  });

  it("splits sheet-qualified addresses", () => {
    expect(splitAddress("Sheet1!A1:B2")).toEqual({ sheet: "Sheet1", range: "A1:B2" });
    expect(splitAddress("'My ''data'' sheet'!C3")).toEqual({ sheet: "My 'data' sheet", range: "C3" });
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
    expect(await call(tools, "read_range", { address: "Data!C3" })).toMatchObject({ address: "Data!C3", values: [[42]] });
    expect(await call(tools, "read_range", { address: "A2" })).toMatchObject({ address: "Sheet1!A2", values: [["Pens"]] });
    expect(await call(tools, "list_sheets")).toEqual({
      activeSheet: "Sheet1",
      sheets: [
        { name: "Sheet1", visibility: "Visible" },
        { name: "Data", visibility: "Visible" },
      ],
    });
    expect(await readSelection()).toBe("Selected range Sheet1!A1:B2, tab-separated values:\nName\tQty\nPens\t4");
  });

  it("caps large reads", async () => {
    const excel = createFakeExcel();
    const result = (await call(createExcelToolset(excel.run).tools, "read_range", { address: "A1:BZ600" })) as {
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
    const args = writeRange.parse({ address: "Data!B2", values: [["a", 1], ["b", null]] });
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
    expect(() => writeRange.parse({ address: "A1", values: [[1, 2], [3]] })).toThrow(ToolArgumentError);
    expect(() => writeRange.parse({ address: "A1", values: [] })).toThrow(ToolArgumentError);
    expect(() => writeRange.parse({ address: "A1", values: [[{}]] })).toThrow(ToolArgumentError);
  });

  it("sets a formula on every cell of a range", async () => {
    const excel = createFakeExcel();
    const { tools } = createExcelToolset(excel.run);
    const setFormula = byName(tools, "set_formula");
    expect(() => setFormula.parse({ address: "A1", formula: "SUM(B1:B3)" })).toThrow(/start with "="/);
    const args = setFormula.parse({ address: "Sheet1!D1:D2", formula: "=SUM(B1:C1)" });
    expect(await setFormula.preview!(args)).toEqual({ action: "Set formula", target: "Sheet1!D1:D2", content: "=SUM(B1:C1)" });
    await setFormula.execute(args);
    expect(excel.sheets[0].getRange("D1:D2").formulas).toEqual([["=SUM(B1:C1)"], ["=SUM(B1:C1)"]]);
  });

  it("surfaces Office errors such as a missing sheet", async () => {
    const { tools } = createExcelToolset(createFakeExcel().run);
    await expect(call(tools, "read_range", { address: "Missing!A1" })).rejects.toThrow(/ItemNotFound/);
  });
});

describe("Word tools", () => {
  it("declares the expected tools", () => {
    const word = createFakeWord({ paragraphs: [], selection: "" });
    expectToolset(createWordToolset(word.run).tools, ["get_selection", "get_document_text"], [
      "replace_selection",
      "insert_paragraph",
    ]);
  });

  it("reads the selection and the document text with a limit", async () => {
    const word = createFakeWord({ paragraphs: ["First paragraph", "Second one"], selection: "Second" });
    const { tools, readSelection } = createWordToolset(word.run);
    expect(await call(tools, "get_selection")).toEqual({ text: "Second" });
    expect(await call(tools, "get_document_text", { maxChars: 5 })).toEqual({
      text: "First",
      totalChars: 26,
      truncated: true,
    });
    expect(await call(tools, "get_document_text")).toMatchObject({ truncated: false, totalChars: 26 });
    expect(await readSelection()).toBe("Selected text:\nSecond");
  });

  it("previews and replaces the selection", async () => {
    const word = createFakeWord({ paragraphs: ["Hello world"], selection: "world" });
    const replace = byName(createWordToolset(word.run).tools, "replace_selection");
    const args = replace.parse({ text: "there" });
    expect(await replace.preview!(args)).toEqual({
      action: "Replace selection",
      target: "Current selection",
      content: "there",
      note: "Replaces: world",
    });
    await replace.execute(args);
    expect(word.state.paragraphs).toEqual(["Hello there"]);
  });

  it("inserts paragraphs at start, end and after the selection", async () => {
    const word = createFakeWord({ paragraphs: ["A", "B"], selection: "A" });
    const { tools } = createWordToolset(word.run);
    await call(tools, "insert_paragraph", { text: "end", location: "end" });
    await call(tools, "insert_paragraph", { text: "start", location: "start" });
    await call(tools, "insert_paragraph", { text: "afterA", location: "afterSelection" });
    expect(word.state.paragraphs).toEqual(["start", "A", "afterA", "B", "end"]);
    expect(() => byName(tools, "insert_paragraph").parse({ text: "x", location: "middle" })).toThrow(ToolArgumentError);
    const preview = await byName(tools, "insert_paragraph").preview!({ text: "x", location: "afterSelection" });
    expect(preview.target).toBe("After the current selection");
  });
});

describe("PowerPoint tools", () => {
  it("declares the expected tools", () => {
    expectToolset(createPowerPointToolset(createFakePowerPoint().run).tools, ["get_selected_slide_text", "list_slides"], [
      "add_text_box",
      "add_slide_with_text",
    ]);
  });

  it("reads the selected slide text and lists slides, skipping shapes without text", async () => {
    const ppt = createFakePowerPoint();
    const { tools, readSelection } = createPowerPointToolset(ppt.run);
    expect(await call(tools, "get_selected_slide_text")).toEqual({
      slides: [
        {
          slideIndex: 2,
          shapes: [
            { name: "Title 1", text: "Agenda" },
            { name: "Content 2", text: "Revenue\nCosts" },
          ],
        },
      ],
    });
    expect(await call(tools, "list_slides")).toEqual({
      count: 2,
      slides: [
        { slideIndex: 1, text: "Quarterly review" },
        { slideIndex: 2, text: "Agenda | Revenue Costs" },
      ],
    });
    expect(await readSelection()).toBe("Slide 2 text:\nAgenda\nRevenue\nCosts");
  });

  it("adds a text box to an existing slide and refuses a missing one", async () => {
    const ppt = createFakePowerPoint();
    const { tools } = createPowerPointToolset(ppt.run);
    const addTextBox = byName(tools, "add_text_box");
    expect(await addTextBox.preview!({ slideIndex: 1, text: "Note" })).toEqual({
      action: "Add text box",
      target: "Slide 1",
      content: "Note",
    });
    await call(tools, "add_text_box", { slideIndex: 1, text: "Note" });
    expect(ppt.slides[0].shapeItems.at(-1)?.textFrame.textRange.text).toBe("Note");
    await expect(call(tools, "add_text_box", { slideIndex: 9, text: "x" })).rejects.toThrow(/no slide 9/);
    expect(() => addTextBox.parse({ slideIndex: 0, text: "x" })).toThrow(ToolArgumentError);
  });

  it("adds a slide with a title and body at the end", async () => {
    const ppt = createFakePowerPoint();
    const { tools } = createPowerPointToolset(ppt.run);
    expect(await call(tools, "add_slide_with_text", { title: "Next steps", body: "Ship it" })).toEqual({
      added: true,
      slideIndex: 3,
    });
    const shapes = ppt.slides[2].shapeItems;
    expect(shapes.map((s) => s.textFrame.textRange.text)).toEqual(["Next steps", "Ship it"]);
    expect(shapes[0].textFrame.textRange.font).toEqual({ size: 32, bold: true });
  });
});
