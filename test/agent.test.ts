import { describe, expect, it, vi } from "vitest";
import {
  DEFAULT_MAX_STEPS,
  TOOLS_FALLBACK_NOTICE,
  AgentEvent,
  ConfirmationRequest,
  runAgent,
} from "../src/agent/loop";
import { buildSystemPrompt, buildUserContent } from "../src/agent/prompt";
import { createOpenAICompatibleProvider } from "../src/providers/openai";
import type { ChatMessage } from "../src/providers/types";
import { AnyToolSpec, ToolSpec, defineTool, requireString } from "../src/tools/common";
import {
  BASE_URL,
  ScriptedReply,
  createMockGateway,
  textReply,
  toolCallReply,
} from "./mockGateway";

function makeTools() {
  const readExecute = vi.fn(async ({ address }: { address: string }) => ({
    address,
    values: [[1, 2]],
  }));
  const writeExecute = vi.fn(async (_args: { address: string; text: string }) => ({
    written: true,
  }));
  const read = defineTool<{ address: string }>({
    name: "read_range",
    description: "Read a range",
    parameters: {
      type: "object",
      properties: { address: { type: "string" } },
      required: ["address"],
    },
    kind: "read",
    parse: (raw) => ({ address: requireString(raw, "address") }),
    execute: readExecute,
  });
  const write = defineTool<{ address: string; text: string }>({
    name: "write_cell",
    description: "Write a cell",
    parameters: {
      type: "object",
      properties: { address: { type: "string" }, text: { type: "string" } },
    },
    kind: "write",
    parse: (raw) => ({ address: requireString(raw, "address"), text: requireString(raw, "text") }),
    preview: ({ address, text }) => ({ action: "Write cell", target: address, content: text }),
    execute: writeExecute,
  });
  return { tools: [read, write] as AnyToolSpec[], readExecute, writeExecute };
}

/**
 * A document of numbered lines and named tables. Like the real tools, previews read what they
 * change, so they show what an earlier change of the same reply did to the document.
 */
function makeDocumentTools(initial: string[]) {
  const lines = [...initial];
  const tables = new Set<string>();
  const sorted: string[] = [];
  const write = <A>(spec: Pick<ToolSpec<A>, "name" | "parse" | "preview" | "execute">) =>
    defineTool<A>({ ...spec, description: spec.name, parameters: { type: "object" }, kind: "write" });
  const tools = [
    write<{ after: number; text: string }>({
      name: "insert_line",
      parse: (raw) => ({ after: raw.after as number, text: requireString(raw, "text") }),
      preview: ({ after, text }) => ({
        action: "Insert line",
        target: `After line ${after}: ${lines[after - 1]}`,
        content: text,
      }),
      execute: async ({ after, text }) => {
        lines.splice(after, 0, text);
        return { ok: true };
      },
    }),
    write<{ line: number }>({
      name: "delete_line",
      parse: (raw) => ({ line: raw.line as number }),
      preview: ({ line }) => {
        if (lines[line - 1] === undefined) throw new Error(`There is no line ${line}.`);
        return { action: "Delete line", target: `Line ${line}`, content: "", current: lines[line - 1] };
      },
      execute: async ({ line }) => {
        lines.splice(line - 1, 1);
        return { ok: true };
      },
    }),
    write<{ name: string }>({
      name: "create_table",
      parse: (raw) => ({ name: requireString(raw, "name") }),
      preview: ({ name }) => ({ action: "Create table", target: name, content: "" }),
      execute: async ({ name }) => {
        tables.add(name);
        return { ok: true };
      },
    }),
    write<{ name: string }>({
      name: "sort_table",
      parse: (raw) => ({ name: requireString(raw, "name") }),
      preview: ({ name }) => {
        if (!tables.has(name)) throw new Error(`There is no table named ${name}.`);
        return { action: "Sort table", target: name, content: "By the first column" };
      },
      execute: async ({ name }) => {
        sorted.push(name);
        return { ok: true };
      },
    }),
  ] as AnyToolSpec[];
  return { tools, lines, tables, sorted };
}

function toolStatuses(messages: ChatMessage[]): string[] {
  return messages
    .filter((m): m is Extract<ChatMessage, { role: "tool" }> => m.role === "tool")
    .map((m) => {
      const value = JSON.parse(m.content);
      return value.status ?? (value.error ? "error" : "ok");
    });
}

const history: ChatMessage[] = [
  { role: "system", content: "system" },
  { role: "user", content: "question" },
];

function setup(replies: ScriptedReply[]) {
  const gateway = createMockGateway({ replies });
  const provider = createOpenAICompatibleProvider({ baseUrl: BASE_URL, fetch: gateway.fetch });
  return { gateway, provider };
}

describe("runAgent", () => {
  it("runs a read tool, sends its result back, then returns the answer", async () => {
    const { gateway, provider } = setup([
      toolCallReply([{ id: "c1", name: "read_range", args: { address: "A1:B1" } }]),
      textReply("The values are 1 and 2."),
    ]);
    const { tools, readExecute } = makeTools();
    const confirm = vi.fn(async (_requests: ConfirmationRequest[]) => true);
    const events: AgentEvent[] = [];
    const result = await runAgent(history, {
      provider,
      model: "m",
      tools,
      useTools: true,
      confirm,
      onEvent: (event) => events.push(event),
    });

    expect(readExecute).toHaveBeenCalledWith({ address: "A1:B1" });
    expect(confirm).not.toHaveBeenCalled();
    expect(result.stoppedByStepLimit).toBe(false);
    expect(result.messages.map((m) => m.role)).toEqual(["assistant", "tool", "assistant"]);
    expect(result.messages[2]).toEqual({ role: "assistant", content: "The values are 1 and 2." });

    const second = gateway.chatRequests()[1].body!;
    const messages = second.messages as ChatMessage[];
    expect(messages.at(-1)).toEqual({
      role: "tool",
      tool_call_id: "c1",
      content: JSON.stringify({ address: "A1:B1", values: [[1, 2]] }),
    });
    expect((second.tools as unknown[]).length).toBe(2);
    expect(events.filter((e) => e.type === "tool_end")).toMatchObject([{ outcome: "ok" }]);
    expect(
      events
        .filter((e): e is Extract<AgentEvent, { type: "text" }> => e.type === "text")
        .map((e) => e.delta)
        .join("")
    ).toBe("The values are 1 and 2.");
  });

  it("stops at the step limit", async () => {
    const replies = Array.from({ length: 5 }, (_, i) =>
      toolCallReply([{ id: `c${i}`, name: "read_range", args: { address: "A1" } }])
    );
    const { gateway, provider } = setup(replies);
    const { tools } = makeTools();
    const events: AgentEvent[] = [];
    const result = await runAgent(history, {
      provider,
      model: "m",
      tools,
      useTools: true,
      maxSteps: 3,
      confirm: async () => true,
      onEvent: (event) => events.push(event),
    });
    expect(result.stoppedByStepLimit).toBe(true);
    expect(gateway.chatRequests()).toHaveLength(3);
    expect(events.some((e) => e.type === "notice" && /3 steps/.test(e.text))).toBe(true);
  });

  it("uses a default step limit of 20", () => {
    expect(DEFAULT_MAX_STEPS).toBe(20);
  });

  it("does not run a rejected write and tells the model", async () => {
    const { gateway, provider } = setup([
      toolCallReply([{ id: "w1", name: "write_cell", args: { address: "B2", text: "new" } }]),
      textReply("OK, nothing changed."),
    ]);
    const { tools, writeExecute } = makeTools();
    const confirm = vi.fn(async (_requests: ConfirmationRequest[]) => false);
    const result = await runAgent(history, {
      provider,
      model: "m",
      tools,
      useTools: true,
      confirm,
    });

    expect(confirm).toHaveBeenCalledTimes(1);
    expect(confirm.mock.calls[0][0].map((request) => request.preview)).toEqual([
      { action: "Write cell", target: "B2", content: "new" },
    ]);
    expect(writeExecute).not.toHaveBeenCalled();
    const toolMessage = result.messages[1] as Extract<ChatMessage, { role: "tool" }>;
    expect(JSON.parse(toolMessage.content)).toMatchObject({ status: "rejected" });
    expect(gateway.chatRequests()).toHaveLength(2);
  });

  it("runs an accepted write", async () => {
    const { provider } = setup([
      toolCallReply([{ id: "w1", name: "write_cell", args: { address: "B2", text: "new" } }]),
      textReply("Done."),
    ]);
    const { tools, writeExecute } = makeTools();
    await runAgent(history, {
      provider,
      model: "m",
      tools,
      useTools: true,
      confirm: async () => true,
    });
    expect(writeExecute).toHaveBeenCalledWith({ address: "B2", text: "new" });
  });

  it("manual mode: asks once for all the changes in one reply", async () => {
    const { provider } = setup([
      toolCallReply([
        { id: "w1", name: "write_cell", args: { address: "A1", text: "one" } },
        { id: "r1", name: "read_range", args: { address: "A1" } },
        { id: "w2", name: "write_cell", args: { address: "A2", text: "two" } },
      ]),
      textReply("Done."),
    ]);
    const { tools, writeExecute, readExecute } = makeTools();
    const confirm = vi.fn(async (_requests: ConfirmationRequest[]) => true);
    await runAgent(history, {
      provider,
      model: "m",
      tools,
      useTools: true,
      approval: "manual",
      confirm,
    });

    expect(confirm).toHaveBeenCalledTimes(1);
    expect(confirm.mock.calls[0][0].map((request) => request.call.id)).toEqual(["w1", "w2"]);
    expect(writeExecute.mock.calls.map((call) => call[0])).toEqual([
      { address: "A1", text: "one" },
      { address: "A2", text: "two" },
    ]);
    expect(readExecute).toHaveBeenCalledTimes(1);
  });

  it("manual mode: asks again for the changes of every later reply", async () => {
    const { provider } = setup([
      toolCallReply([{ id: "w1", name: "write_cell", args: { address: "A1", text: "one" } }]),
      toolCallReply([
        { id: "r1", name: "read_range", args: { address: "A1" } },
        { id: "w2", name: "write_cell", args: { address: "A2", text: "two" } },
      ]),
      toolCallReply([{ id: "r2", name: "read_range", args: { address: "A2" } }]),
      toolCallReply([{ id: "w3", name: "write_cell", args: { address: "A3", text: "three" } }]),
      textReply("Done."),
    ]);
    const { tools, writeExecute } = makeTools();
    const seen: string[][] = [];
    const confirm = vi.fn(async (requests: ConfirmationRequest[]) => {
      seen.push(requests.map((request) => request.call.id));
      // Nothing from the reply under review has been written yet.
      expect(writeExecute).toHaveBeenCalledTimes(seen.length - 1);
      return true;
    });
    await runAgent(history, { provider, model: "m", tools, useTools: true, confirm });

    expect(seen).toEqual([["w1"], ["w2"], ["w3"]]);
    expect(writeExecute).toHaveBeenCalledTimes(3);
  });

  it("manual mode: a rejection refuses that batch and the next change asks again", async () => {
    const { provider } = setup([
      toolCallReply([
        { id: "w1", name: "write_cell", args: { address: "A1", text: "one" } },
        { id: "w2", name: "write_cell", args: { address: "A2", text: "two" } },
      ]),
      toolCallReply([{ id: "w3", name: "write_cell", args: { address: "A3", text: "other" } }]),
      textReply("Done."),
    ]);
    const { tools, writeExecute } = makeTools();
    const confirm = vi.fn(
      async (_requests: ConfirmationRequest[]) => confirm.mock.calls.length > 1
    );
    const result = await runAgent(history, {
      provider,
      model: "m",
      tools,
      useTools: true,
      confirm,
    });

    expect(confirm).toHaveBeenCalledTimes(2);
    expect(writeExecute.mock.calls.map((call) => call[0])).toEqual([
      { address: "A3", text: "other" },
    ]);
    const outcomes = result.messages
      .filter((m): m is Extract<ChatMessage, { role: "tool" }> => m.role === "tool")
      .map((m) => JSON.parse(m.content).status ?? "ok");
    expect(outcomes).toEqual(["rejected", "rejected", "ok"]);
  });

  it("manual mode: refuses an approved change whose target an earlier change of the reply moved", async () => {
    const { provider } = setup([
      toolCallReply([
        { id: "w1", name: "insert_line", args: { after: 1, text: "new" } },
        { id: "w2", name: "delete_line", args: { line: 3 } },
      ]),
      textReply("Done."),
    ]);
    const doc = makeDocumentTools(["a", "b", "c", "d"]);
    const confirm = vi.fn(async (_requests: ConfirmationRequest[]) => true);
    const outcomes: string[] = [];
    const result = await runAgent(history, {
      provider,
      model: "m",
      tools: doc.tools,
      useTools: true,
      confirm,
      onEvent: (event) => {
        if (event.type === "tool_end") outcomes.push(event.outcome);
      },
    });

    // The card showed line 3 as "c"; after the insertion, line 3 is "b": it stays.
    expect(confirm.mock.calls[0][0][1].preview.current).toBe("c");
    expect(doc.lines).toEqual(["a", "new", "b", "c", "d"]);
    expect(outcomes).toEqual(["ok", "outdated"]);
    expect(toolStatuses(result.messages)).toEqual(["ok", "not_applied"]);
  });

  it("manual mode: runs approved changes whose target did not move", async () => {
    const { provider } = setup([
      toolCallReply([
        { id: "w1", name: "delete_line", args: { line: 3 } },
        { id: "w2", name: "insert_line", args: { after: 1, text: "new" } },
      ]),
      textReply("Done."),
    ]);
    const doc = makeDocumentTools(["a", "b", "c", "d"]);
    const result = await runAgent(history, {
      provider,
      model: "m",
      tools: doc.tools,
      useTools: true,
      confirm: async () => true,
    });
    expect(doc.lines).toEqual(["a", "new", "b", "d"]);
    expect(toolStatuses(result.messages)).toEqual(["ok", "ok"]);
  });

  it("manual mode: refuses an approved change that the user's own edit altered", async () => {
    const { provider } = setup([
      toolCallReply([{ id: "w1", name: "delete_line", args: { line: 1 } }]),
      textReply("Done."),
    ]);
    const doc = makeDocumentTools(["a", "b"]);
    const result = await runAgent(history, {
      provider,
      model: "m",
      tools: doc.tools,
      useTools: true,
      confirm: async () => {
        doc.lines[0] = "typed while the card was open";
        return true;
      },
    });
    expect(doc.lines).toEqual(["typed while the card was open", "b"]);
    expect(toolStatuses(result.messages)).toEqual(["not_applied"]);
  });

  it("manual mode: asks about changes that need an earlier change of the reply once it has run", async () => {
    const { provider } = setup([
      toolCallReply([
        { id: "c1", name: "create_table", args: { name: "Sales" } },
        { id: "s1", name: "sort_table", args: { name: "Sales" } },
        { id: "s2", name: "sort_table", args: { name: "Sales" } },
      ]),
      textReply("Done."),
    ]);
    const doc = makeDocumentTools([]);
    const seen: string[][] = [];
    const confirm = vi.fn(async (requests: ConfirmationRequest[]) => {
      seen.push(requests.map((request) => request.call.id));
      return true;
    });
    const result = await runAgent(history, {
      provider,
      model: "m",
      tools: doc.tools,
      useTools: true,
      confirm,
    });

    // The sorts cannot be previewed before the table exists: they get a card of their own after.
    expect(seen).toEqual([["c1"], ["s1", "s2"]]);
    expect(doc.sorted).toEqual(["Sales", "Sales"]);
    expect(toolStatuses(result.messages)).toEqual(["ok", "ok", "ok"]);
  });

  it("manual mode: a rejection refuses only the changes on its card", async () => {
    const { provider } = setup([
      toolCallReply([
        { id: "c1", name: "create_table", args: { name: "Sales" } },
        { id: "s1", name: "sort_table", args: { name: "Sales" } },
      ]),
      textReply("OK."),
    ]);
    const doc = makeDocumentTools([]);
    const confirm = vi.fn(async (_requests: ConfirmationRequest[]) => false);
    const result = await runAgent(history, {
      provider,
      model: "m",
      tools: doc.tools,
      useTools: true,
      confirm,
    });

    expect(confirm).toHaveBeenCalledTimes(1);
    expect(doc.tables.size).toBe(0);
    expect(toolStatuses(result.messages)).toEqual(["rejected", "error"]);
    const sortResult = result.messages[2] as Extract<ChatMessage, { role: "tool" }>;
    expect(JSON.parse(sortResult.content).error).toMatch(
      /Could not prepare the change: There is no table named Sales/
    );
  });

  it("auto mode: applies changes without asking", async () => {
    const { provider } = setup([
      toolCallReply([{ id: "w1", name: "write_cell", args: { address: "A1", text: "one" } }]),
      toolCallReply([{ id: "w2", name: "write_cell", args: { address: "A2", text: "two" } }]),
      textReply("Done."),
    ]);
    const { tools, writeExecute } = makeTools();
    const confirm = vi.fn(async (_requests: ConfirmationRequest[]) => false);
    await runAgent(history, {
      provider,
      model: "m",
      tools,
      useTools: true,
      approval: "auto",
      confirm,
    });

    expect(confirm).not.toHaveBeenCalled();
    expect(writeExecute).toHaveBeenCalledTimes(2);
  });

  it("returns errors for unknown tools and bad arguments instead of crashing", async () => {
    const { provider } = setup([
      toolCallReply([
        { id: "u1", name: "delete_everything", args: {} },
        { id: "u2", name: "read_range", args: { address: 42 } },
      ]),
      textReply("Sorry."),
    ]);
    const { tools, readExecute } = makeTools();
    const result = await runAgent(history, {
      provider,
      model: "m",
      tools,
      useTools: true,
      confirm: async () => true,
    });
    const toolMessages = result.messages.filter(
      (m): m is Extract<ChatMessage, { role: "tool" }> => m.role === "tool"
    );
    expect(JSON.parse(toolMessages[0].content).error).toMatch(/Unknown tool/);
    expect(JSON.parse(toolMessages[1].content).error).toMatch(/Invalid arguments/);
    expect(readExecute).not.toHaveBeenCalled();
  });

  it("falls back to plain chat when the model refuses tools", async () => {
    const refusal = JSON.stringify({ error: { message: "This model does not support tools." } });
    const { gateway, provider } = setup([
      { kind: "error", status: 400, body: refusal },
      textReply("Plain answer."),
    ]);
    const { tools } = makeTools();
    const events: AgentEvent[] = [];
    const result = await runAgent(history, {
      provider,
      model: "m",
      tools,
      useTools: true,
      confirm: async () => true,
      onEvent: (event) => events.push(event),
    });
    expect(result.toolsUnsupported).toBe(true);
    expect(result.messages).toEqual([{ role: "assistant", content: "Plain answer." }]);
    const [first, second] = gateway.chatRequests();
    expect(first.body).toHaveProperty("tools");
    expect(second.body).not.toHaveProperty("tools");
    expect(events).toContainEqual({
      type: "notice",
      level: "warning",
      text: TOOLS_FALLBACK_NOTICE,
    });
  });

  it("does not send tools when they are disabled for the model", async () => {
    const { gateway, provider } = setup([textReply("Hi.")]);
    const { tools } = makeTools();
    await runAgent(history, {
      provider,
      model: "m",
      tools,
      useTools: false,
      confirm: async () => true,
    });
    expect(gateway.chatRequests()[0].body).not.toHaveProperty("tools");
  });

  it("propagates other gateway errors", async () => {
    const { provider } = setup([
      { kind: "error", status: 500, body: '{"error":{"message":"boom"}}' },
    ]);
    await expect(
      runAgent(history, {
        provider,
        model: "m",
        tools: [],
        useTools: true,
        confirm: async () => true,
      })
    ).rejects.toThrow(/boom/);
  });

  it("returns aborted with the partial text when stopped", async () => {
    const reply = textReply("abcdefgh", 4);
    if (reply.kind !== "stream") throw new Error("unexpected");
    const { provider } = setup([
      { kind: "stream", payloads: reply.payloads.slice(0, 1), hang: true },
    ]);
    const controller = new AbortController();
    const result = await runAgent(history, {
      provider,
      model: "m",
      tools: [],
      useTools: false,
      signal: controller.signal,
      confirm: async () => true,
      onEvent: (event) => {
        if (event.type === "text") controller.abort();
      },
    });
    expect(result.aborted).toBe(true);
    expect(result.messages).toEqual([{ role: "assistant", content: "abcd" }]);
  });
});

describe("prompt", () => {
  it("keeps document content out of the system prompt and attaches the selection to the user message", () => {
    const system = buildSystemPrompt("Excel", true);
    expect(system).toContain("Excel");
    expect(system).not.toContain("get_outline");
    expect(system).not.toContain("<selection>");
    expect(buildUserContent("Summarise", "A1: 5")).toBe(
      "Summarise\n\n<selection>\nA1: 5\n</selection>"
    );
    expect(buildUserContent("Summarise", "  ")).toBe("Summarise");
    expect(buildUserContent("Summarise", null)).toBe("Summarise");
  });

  it("tells the model how its changes are approved", () => {
    const manual = buildSystemPrompt("Word", true, [], "manual");
    expect(manual).toContain("accepts or rejects them before anything is written");
    expect(manual).toContain("Make all the changes of a task in one reply");
    expect(manual).toContain("checked against what the user approved");
    expect(buildSystemPrompt("Word", true)).toBe(manual);
    const auto = buildSystemPrompt("Word", true, [], "auto");
    expect(auto).toContain("applied as soon as you make them");
    expect(auto).not.toContain("accepts or rejects");
    expect(buildSystemPrompt("Word", false, [], "manual")).not.toContain("accepts or rejects");
  });

  it("adds guidance for the tools that are offered, and only those", () => {
    const all = buildSystemPrompt("Word", true, [
      "get_outline",
      "read_paragraphs",
      "replace_paragraphs",
      "insert_after_paragraph",
      "delete_paragraphs",
      "insert_content",
    ]);
    expect(all).toContain("call get_outline first");
    expect(all).toContain("from the end of the document backwards");
    expect(all).toContain("becomes native Word formatting");
    const some = buildSystemPrompt("Word", true, ["get_outline", "insert_content"]);
    expect(some).not.toContain("get_outline first");
    expect(some).toContain("becomes native Word formatting");
    expect(buildSystemPrompt("Word", false, ["insert_content"])).not.toContain("native Word");
    const slides = buildSystemPrompt("PowerPoint", true, [
      "read_slide",
      "set_shape_text",
      "list_layouts",
      "add_slides",
    ]);
    expect(slides).toContain("call read_slide to get its shape ids");
    expect(slides).toContain("in a single add_slides call");
    expect(slides).not.toContain("get_outline");
    const sheets = buildSystemPrompt("Excel", true, ["list_sheets", "read_range", "set_formula"]);
    expect(sheets).toContain("call list_sheets first");
    expect(sheets).toContain("call set_formula once on the whole column range");
    expect(sheets).not.toContain("read_slide");
  });
});
