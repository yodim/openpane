import { createElement } from "react";
import { renderToString } from "react-dom/server";
import { describe, expect, it } from "vitest";
import { ConfirmationCard } from "../src/taskpane/components/ConfirmationCard";
import type { ToolPreview } from "../src/tools/common";

const first: ToolPreview = {
  action: "Insert paragraph",
  target: "End of document",
  content: "Hello",
};
const second: ToolPreview = {
  action: "Insert paragraph",
  target: "After the selection",
  content: "World",
};

function render(previews: ToolPreview[]): string {
  return renderToString(
    createElement(ConfirmationCard, {
      previews,
      onAccept: () => undefined,
      onReject: () => undefined,
    })
  );
}

describe("ConfirmationCard", () => {
  it("shows one change with a plain Apply button", () => {
    const html = render([first]);
    expect(html).toContain("Insert paragraph?");
    expect(html).toContain("End of document");
    expect(html).toContain(">Apply<");
    // Every reply with changes asks again: the card must not promise otherwise.
    expect(html).not.toContain("without asking again");
  });

  it("lists every change of a batch for one decision", () => {
    const html = render([first, second]);
    expect(html).toContain("Apply 2 changes?");
    expect(html).toContain("End of document");
    expect(html).toContain("After the selection");
    expect(html).toContain("Hello");
    expect(html).toContain("World");
    expect(html).toContain("Apply all");
  });

  it("shows the current content next to the new one, and only the removed content for a deletion", () => {
    const replace = render([{ action: "Replace paragraphs", target: "Paragraphs 2-3", content: "New", current: "Old" }]);
    expect(replace).toContain("Current content");
    expect(replace).toContain("Old");
    expect(replace).toContain("New content");
    const remove = render([{ action: "Delete paragraphs", target: "Paragraph 4", content: "", current: "Gone" }]);
    expect(remove).toContain("Removed content");
    expect(remove).toContain("Gone");
    expect(remove).not.toContain("New content");
  });
});
