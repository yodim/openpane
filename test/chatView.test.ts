import { createElement } from "react";
import { renderToString } from "react-dom/server";
import { describe, expect, it } from "vitest";
import { ChatView, ChatViewProps } from "../src/taskpane/components/ChatView";
import type { HostToolset } from "../src/tools/common";
import { createWordToolset } from "../src/tools/word";
import { createFakeWord } from "./fakes/word";

function render(toolset: HostToolset): string {
  const props: ChatViewProps = {
    settings: {
      baseUrl: "https://gateway.test/v1",
      token: "t",
      model: "m",
      remember: false,
      baseUrlLocked: false,
    },
    models: ["m"],
    modelsError: null,
    toolset,
    approval: "manual",
    onApprovalChange: () => undefined,
    trackChanges: false,
    onTrackChangesChange: () => undefined,
    onModelChange: () => undefined,
    onOpenSettings: () => undefined,
  };
  return renderToString(createElement(ChatView, props));
}

describe("ChatView", () => {
  it("offers the tracked changes switch only when the host supports it", () => {
    const word = createWordToolset(createFakeWord({ paragraphs: ["a"] }).run);
    expect(render(word)).toContain("Track OpenPane");
    const { trackChanges: _unused, ...withoutTracking } = word;
    expect(render(withoutTracking)).not.toContain("Track OpenPane");
    expect(render(withoutTracking)).toContain("How changes are approved");
  });

  it("shows the approval modes as two short buttons", () => {
    const html = render(createWordToolset(createFakeWord({ paragraphs: ["a"] }).run));
    expect(html).toMatch(/<button[^>]*aria-pressed="true"[^>]*>Manual<\/button>/);
    expect(html).toMatch(/<button[^>]*aria-pressed="false"[^>]*>Auto-accept<\/button>/);
    expect(html).not.toContain("once per request");
  });
});
