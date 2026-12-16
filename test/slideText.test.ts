import { describe, expect, it } from "vitest";
import { classifyPlaceholders, ShapeInfo } from "../src/tools/powerpoint";
import { layoutSlideText, parseSlideText } from "../src/tools/slideText";

describe("slide text", () => {
  it("makes one paragraph per line with bullets, levels, numbers and headings", () => {
    expect(
      parseSlideText(
        "# Results\nPlain *line*\n- one\n  - sub\n    * deeper\n- two\n\n2) second\n---"
      )
    ).toEqual([
      { runs: [{ text: "Results", bold: true }], bullet: false, level: 0 },
      { runs: [{ text: "Plain " }, { text: "line", italic: true }], bullet: false, level: 0 },
      { runs: [{ text: "one" }], bullet: true, level: 0 },
      { runs: [{ text: "sub" }], bullet: true, level: 1 },
      { runs: [{ text: "deeper" }], bullet: true, level: 2 },
      { runs: [{ text: "two" }], bullet: true, level: 0 },
      { runs: [{ text: "2) " }, { text: "second" }], bullet: false, level: 0 },
      { runs: [{ text: "---" }], bullet: false, level: 0 },
    ]);
  });

  it("places paragraphs and formatted spans in the full text", () => {
    const layout = layoutSlideText(parseSlideText("A **bold** start\n- `code` here"));
    expect(layout.text).toBe("A bold start\ncode here");
    expect(
      layout.paragraphs.map(({ start, length, bullet }) => ({ start, length, bullet }))
    ).toEqual([
      { start: 0, length: 12, bullet: false },
      { start: 13, length: 9, bullet: true },
    ]);
    expect(layout.spans).toEqual([
      { start: 2, length: 4, bold: true },
      { start: 13, length: 4, code: true },
    ]);
  });
});

describe("placeholder roles", () => {
  const shape = (
    name: string,
    top: number,
    height: number,
    extra: Partial<ShapeInfo> = {}
  ): ShapeInfo => ({
    id: name,
    name,
    type: "Placeholder",
    left: 60,
    top,
    width: 840,
    height,
    ...extra,
  });

  it("uses placeholder types when PowerPoint reports them", () => {
    expect(
      classifyPlaceholders([
        shape("b", 130, 340, { placeholder: "Body" }),
        shape("t", 30, 80, { placeholder: "Title" }),
      ])
    ).toEqual({
      title: 1,
      body: 0,
    });
    expect(
      classifyPlaceholders([
        shape("t", 140, 120, { placeholder: "CenterTitle" }),
        shape("s", 280, 80, { placeholder: "Subtitle" }),
      ])
    ).toEqual({ title: 0, body: 1, subtitle: true });
  });

  it("otherwise takes the highest placeholder as title and the largest other one as body, ignoring footers", () => {
    expect(
      classifyPlaceholders([
        shape("footer", 500, 30),
        shape("body", 130, 340),
        shape("title", 30, 80),
        { ...shape("picture", 0, 540), type: "Image" },
      ])
    ).toEqual({ title: 2, body: 1 });
    expect(classifyPlaceholders([shape("title", 30, 80)])).toEqual({ title: 0, body: undefined });
    expect(classifyPlaceholders([])).toEqual({});
  });
});
