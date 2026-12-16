import { describe, expect, it } from "vitest";
import { ProviderError, looksLikeToolsUnsupported } from "../src/providers/errors";
import { createOpenAICompatibleProvider } from "../src/providers/openai";
import { SseParser } from "../src/providers/sse";
import { BASE_URL, createMockGateway, ssePayloads, textReply, toolCallReply } from "./mockGateway";

const TOKEN = "test-token";

async function expectProviderError(promise: Promise<unknown>, kind: ProviderError["kind"]): Promise<ProviderError> {
  try {
    await promise;
  } catch (error) {
    expect(error).toBeInstanceOf(ProviderError);
    expect((error as ProviderError).kind).toBe(kind);
    return error as ProviderError;
  }
  throw new Error(`Expected a ProviderError of kind ${kind}`);
}

describe("listModels", () => {
  it("returns sorted, unique model ids and sends the bearer token", async () => {
    const gateway = createMockGateway({ token: TOKEN, models: ["zeta", "alpha", "alpha", "mid"] });
    const provider = createOpenAICompatibleProvider({ baseUrl: BASE_URL, token: TOKEN, fetch: gateway.fetch });
    await expect(provider.listModels()).resolves.toEqual(["alpha", "mid", "zeta"]);
    expect(gateway.requests[0].url).toBe(`${BASE_URL}/models`);
    expect(gateway.requests[0].headers.Authorization).toBe(`Bearer ${TOKEN}`);
  });

  it("handles a trailing slash in the base URL", async () => {
    const gateway = createMockGateway({ models: ["a"] });
    const provider = createOpenAICompatibleProvider({ baseUrl: `${BASE_URL}/`, fetch: gateway.fetch });
    await provider.listModels();
    expect(gateway.requests[0].url).toBe(`${BASE_URL}/models`);
  });

  it("maps 401 to an authentication error", async () => {
    const gateway = createMockGateway({ token: TOKEN, models: ["a"] });
    const provider = createOpenAICompatibleProvider({ baseUrl: BASE_URL, token: "wrong", fetch: gateway.fetch });
    const error = await expectProviderError(provider.listModels(), "unauthorized");
    expect(error.status).toBe(401);
    expect(error.message).toMatch(/401/);
    expect(error.message).not.toContain("wrong");
  });

  it("maps 403, 404 and 500 with the gateway's message", async () => {
    for (const [status, kind] of [
      [403, "forbidden"],
      [404, "not_found"],
      [500, "http"],
    ] as const) {
      const gateway = createMockGateway({
        modelsResponse: { status, body: JSON.stringify({ error: { message: "upstream says no" } }) },
      });
      const provider = createOpenAICompatibleProvider({ baseUrl: BASE_URL, fetch: gateway.fetch });
      const error = await expectProviderError(provider.listModels(), kind);
      expect(error.message).toContain("upstream says no");
    }
  });

  it("maps a fetch failure to a network/CORS error", async () => {
    const provider = createOpenAICompatibleProvider({
      baseUrl: "https://unreachable.test/v1",
      fetch: createMockGateway().fetch,
      pageProtocol: "https:",
    });
    const error = await expectProviderError(provider.listModels(), "network");
    expect(error.message).toMatch(/CORS/);
    expect(error.message).toContain("reachable from this network");
  });

  it("names the add-in origin and a local server in network advice", async () => {
    const provider = createOpenAICompatibleProvider({
      baseUrl: "http://localhost:11434/v1",
      fetch: createMockGateway().fetch,
      pageProtocol: "https:",
      pageOrigin: "https://addin.example.com",
    });
    const error = await expectProviderError(provider.listModels(), "network");
    expect(error.message).toContain("running on this computer");
    expect(error.message).toContain("allow requests from https://addin.example.com (CORS)");
  });

  it("recognises mixed content when an https page calls an http URL", async () => {
    const provider = createOpenAICompatibleProvider({
      baseUrl: "http://10.1.2.3:4000/v1",
      fetch: createMockGateway().fetch,
      pageProtocol: "https:",
    });
    const error = await expectProviderError(provider.listModels(), "mixed_content");
    expect(error.message).toMatch(/mixed content/);
  });

  it("rejects responses that are not a model list", async () => {
    const gateway = createMockGateway({ modelsResponse: { status: 200, body: "<html>login</html>" } });
    const provider = createOpenAICompatibleProvider({ baseUrl: BASE_URL, fetch: gateway.fetch });
    await expectProviderError(provider.listModels(), "bad_response");
  });
});

describe("SseParser", () => {
  it("parses events split at arbitrary positions, CRLF, comments and multi-line data", () => {
    const stream = ': keep-alive\r\n\r\ndata: {"a":1}\r\n\r\ndata: line1\ndata: line2\n\nevent: x\ndata: [DONE]\n\n';
    for (const size of [1, 2, 3, 5, 8, 13, stream.length]) {
      const parser = new SseParser();
      const events: string[] = [];
      for (let i = 0; i < stream.length; i += size) events.push(...parser.push(stream.slice(i, i + size)));
      events.push(...parser.flush());
      expect(events).toEqual(['{"a":1}', "line1\nline2", "[DONE]"]);
    }
  });

  it("flushes a final event without a trailing blank line", () => {
    const parser = new SseParser();
    expect(parser.push("data: last")).toEqual([]);
    expect(parser.flush()).toEqual(["last"]);
  });
});

describe("streamChat", () => {
  it("streams text deltas from chunks split in the middle of JSON", async () => {
    const gateway = createMockGateway({ replies: [{ ...textReply("Hello, streaming world!", 3), chunkSize: 5 }] });
    const provider = createOpenAICompatibleProvider({ baseUrl: BASE_URL, fetch: gateway.fetch });
    const deltas: string[] = [];
    const result = await provider.streamChat(
      { model: "m", messages: [{ role: "user", content: "hi" }] },
      { onText: (delta) => deltas.push(delta) }
    );
    expect(result.content).toBe("Hello, streaming world!");
    expect(deltas.join("")).toBe("Hello, streaming world!");
    expect(deltas.length).toBeGreaterThan(1);
    expect(result.toolCalls).toEqual([]);
    expect(result.finishReason).toBe("stop");
    const body = gateway.chatRequests()[0].body!;
    expect(body.stream).toBe(true);
    expect(body).not.toHaveProperty("tools");
  });

  it("assembles tool call deltas across chunks", async () => {
    const gateway = createMockGateway({
      replies: [
        toolCallReply([
          { id: "call_a", name: "read_range", args: { address: "Sheet1!A1:B2" } },
          { id: "call_b", name: "list_sheets", args: {} },
        ]),
      ],
    });
    const provider = createOpenAICompatibleProvider({ baseUrl: BASE_URL, fetch: gateway.fetch });
    const tools = [
      { type: "function" as const, function: { name: "read_range", description: "d", parameters: { type: "object" } } },
    ];
    const result = await provider.streamChat({ model: "m", messages: [{ role: "user", content: "x" }], tools });
    expect(result.finishReason).toBe("tool_calls");
    expect(result.toolCalls).toEqual([
      { id: "call_a", type: "function", function: { name: "read_range", arguments: '{"address":"Sheet1!A1:B2"}' } },
      { id: "call_b", type: "function", function: { name: "list_sheets", arguments: "{}" } },
    ]);
    expect(gateway.chatRequests()[0].body!.tools).toEqual(tools);
  });

  it("stops at [DONE] and ignores anything after it", async () => {
    const payloads = [
      ...ssePayloads([{ choices: [{ delta: { content: "done" } }] }]),
      JSON.stringify({ choices: [{ delta: { content: " IGNORED" } }] }),
    ];
    const gateway = createMockGateway({ replies: [{ kind: "stream", payloads, chunkSize: 4 }] });
    const provider = createOpenAICompatibleProvider({ baseUrl: BASE_URL, fetch: gateway.fetch });
    const result = await provider.streamChat({ model: "m", messages: [] });
    expect(result.content).toBe("done");
  });

  it("surfaces an error object sent inside the stream", async () => {
    const payloads = ssePayloads([{ error: { message: "rate limited" } }]);
    const gateway = createMockGateway({ replies: [{ kind: "stream", payloads }] });
    const provider = createOpenAICompatibleProvider({ baseUrl: BASE_URL, fetch: gateway.fetch });
    const error = await expectProviderError(provider.streamChat({ model: "m", messages: [] }), "http");
    expect(error.message).toContain("rate limited");
  });

  it("maps a 'tools not supported' error only when tools were sent", async () => {
    const body = JSON.stringify({
      error: { message: "litellm.UnsupportedParamsError: model does not support parameters: ['tools']" },
    });
    const tools = [{ type: "function" as const, function: { name: "t", description: "d", parameters: {} } }];
    let gateway = createMockGateway({ replies: [{ kind: "error", status: 400, body }] });
    let provider = createOpenAICompatibleProvider({ baseUrl: BASE_URL, fetch: gateway.fetch });
    await expectProviderError(provider.streamChat({ model: "m", messages: [], tools }), "tools_unsupported");

    gateway = createMockGateway({ replies: [{ kind: "error", status: 400, body }] });
    provider = createOpenAICompatibleProvider({ baseUrl: BASE_URL, fetch: gateway.fetch });
    await expectProviderError(provider.streamChat({ model: "m", messages: [] }), "http");
  });

  it("recognises common 'tools unsupported' messages", () => {
    expect(looksLikeToolsUnsupported("This model does not support tools")).toBe(true);
    expect(looksLikeToolsUnsupported("tool_choice is not supported for this model")).toBe(true);
    expect(looksLikeToolsUnsupported("Function calling is not enabled for this deployment")).toBe(true);
    expect(looksLikeToolsUnsupported("Rate limit exceeded")).toBe(false);
  });
});

describe("abort", () => {
  it("aborts a streaming reply and keeps the partial text", async () => {
    const reply = textReply("partial answer", 7);
    if (reply.kind !== "stream") throw new Error("unexpected");
    const gateway = createMockGateway({
      replies: [{ kind: "stream", payloads: reply.payloads.slice(0, 1), hang: true }],
    });
    const provider = createOpenAICompatibleProvider({ baseUrl: BASE_URL, fetch: gateway.fetch });
    const controller = new AbortController();
    const promise = provider.streamChat(
      { model: "m", messages: [], signal: controller.signal },
      { onText: () => controller.abort() }
    );
    const error = await expectProviderError(promise, "aborted");
    expect(error.partialContent).toBe("partial");
  });

  it("reports an abort that happens before the response", async () => {
    const provider = createOpenAICompatibleProvider({ baseUrl: BASE_URL, fetch: createMockGateway().fetch });
    const controller = new AbortController();
    controller.abort();
    await expectProviderError(provider.listModels(controller.signal), "aborted");
    await expectProviderError(provider.streamChat({ model: "m", messages: [], signal: controller.signal }), "aborted");
  });
});
