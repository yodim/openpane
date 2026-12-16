/* global fetch, globalThis, RequestInfo, URL, RequestInit, Response, AbortSignal, TextDecoder */

import { SseParser } from "./sse";
import { ProviderError, errorFromFetchFailure, errorFromResponse, isAbortError } from "./errors";
import type { ChatProvider, ChatRequest, ChatResult, StreamHandlers, ToolCall } from "./types";

export interface OpenAICompatibleOptions {
  baseUrl: string;
  token?: string;
  fetch?: typeof fetch;
  /** Protocol of the page hosting the add-in, used to recognise mixed-content failures. */
  pageProtocol?: string;
  /** Origin of the page hosting the add-in, named in CORS advice. */
  pageOrigin?: string;
}

interface StreamDelta {
  content?: string | null;
  tool_calls?: Array<{
    index?: number;
    id?: string;
    type?: string;
    function?: { name?: string; arguments?: string };
  }>;
}

interface StreamChunk {
  choices?: Array<{ delta?: StreamDelta; finish_reason?: string | null }>;
  error?: { message?: string } | string;
}

function pageLocation(): { protocol?: string; origin?: string } | undefined {
  return (globalThis as { location?: { protocol?: string; origin?: string } }).location;
}

export function joinUrl(baseUrl: string, path: string): string {
  return `${baseUrl.replace(/\/+$/, "")}/${path.replace(/^\/+/, "")}`;
}

export function createOpenAICompatibleProvider(options: OpenAICompatibleOptions): ChatProvider {
  const fetchFn =
    options.fetch ??
    ((input: RequestInfo | URL, init?: RequestInit) => globalThis.fetch(input, init));
  const pageProtocol = options.pageProtocol ?? pageLocation()?.protocol;
  const pageOrigin = options.pageOrigin ?? pageLocation()?.origin;

  function headers(stream: boolean): Record<string, string> {
    const result: Record<string, string> = {
      Accept: stream ? "text/event-stream" : "application/json",
    };
    if (stream) result["Content-Type"] = "application/json";
    if (options.token) result.Authorization = `Bearer ${options.token}`;
    return result;
  }

  async function send(path: string, init: RequestInit): Promise<Response> {
    try {
      return await fetchFn(joinUrl(options.baseUrl, path), init);
    } catch (error) {
      throw errorFromFetchFailure(error, options.baseUrl, pageProtocol, pageOrigin);
    }
  }

  async function listModels(signal?: AbortSignal): Promise<string[]> {
    const response = await send("models", { method: "GET", headers: headers(false), signal });
    const body = await readText(response, signal);
    if (!response.ok) throw errorFromResponse(response.status, body);
    let parsed: { data?: Array<{ id?: unknown }> };
    try {
      parsed = JSON.parse(body);
    } catch {
      throw new ProviderError(
        "bad_response",
        "The gateway answered /models with something that is not JSON."
      );
    }
    if (!Array.isArray(parsed.data)) {
      throw new ProviderError("bad_response", "The gateway answered /models without a model list.");
    }
    const ids = parsed.data
      .map((model) => model.id)
      .filter((id): id is string => typeof id === "string" && id !== "");
    return Array.from(new Set(ids)).sort((a, b) => a.localeCompare(b));
  }

  async function streamChat(
    request: ChatRequest,
    handlers: StreamHandlers = {}
  ): Promise<ChatResult> {
    const withTools = Boolean(request.tools && request.tools.length > 0);
    const payload: Record<string, unknown> = {
      model: request.model,
      messages: request.messages,
      stream: true,
    };
    if (withTools) payload.tools = request.tools;

    const response = await send("chat/completions", {
      method: "POST",
      headers: headers(true),
      body: JSON.stringify(payload),
      signal: request.signal,
    });
    if (!response.ok) {
      const body = await readText(response, request.signal);
      throw errorFromResponse(response.status, body, { withTools });
    }
    if (!response.body) {
      throw new ProviderError("bad_response", "The gateway returned an empty response.");
    }

    const accumulator = new StreamAccumulator(handlers);
    const parser = new SseParser();
    const decoder = new TextDecoder();
    const reader = response.body.getReader();
    try {
      for (;;) {
        const { value, done } = await reader.read();
        const events = done ? parser.flush() : parser.push(decoder.decode(value, { stream: true }));
        for (const data of events) {
          if (accumulator.handle(data, withTools)) {
            await reader.cancel().catch(() => undefined);
            return accumulator.result();
          }
        }
        if (done) break;
      }
    } catch (error) {
      if (error instanceof ProviderError) throw error;
      if (isAbortError(error) || request.signal?.aborted) {
        throw new ProviderError("aborted", "Request stopped.", {
          partialContent: accumulator.content,
        });
      }
      throw new ProviderError("network", "The connection to the gateway was interrupted.", {
        partialContent: accumulator.content,
      });
    }
    return accumulator.result();
  }

  return { listModels, streamChat };
}

async function readText(response: Response, signal?: AbortSignal): Promise<string> {
  try {
    return await response.text();
  } catch (error) {
    if (isAbortError(error) || signal?.aborted)
      throw new ProviderError("aborted", "Request stopped.");
    throw new ProviderError("network", "The connection to the gateway was interrupted.");
  }
}

class StreamAccumulator {
  content = "";
  private finishReason: string | null = null;
  private calls: ToolCall[] = [];
  private callsByIndex = new Map<number, ToolCall>();

  constructor(private readonly handlers: StreamHandlers) {}

  /** Returns true when the stream signalled its end with [DONE]. */
  handle(data: string, withTools: boolean): boolean {
    if (data.trim() === "[DONE]") return true;
    let chunk: StreamChunk;
    try {
      chunk = JSON.parse(data);
    } catch {
      return false; // ignore non-JSON keep-alive payloads
    }
    if (chunk.error) {
      const message =
        typeof chunk.error === "string" ? chunk.error : (chunk.error.message ?? "Unknown error");
      throw errorFromResponse(500, JSON.stringify({ error: { message } }), { withTools });
    }
    const choice = chunk.choices?.[0];
    if (!choice) return false;
    const delta = choice.delta ?? {};
    if (typeof delta.content === "string" && delta.content !== "") {
      this.content += delta.content;
      this.handlers.onText?.(delta.content);
    }
    for (const part of delta.tool_calls ?? []) {
      this.mergeToolCall(part);
    }
    if (choice.finish_reason) this.finishReason = choice.finish_reason;
    return false;
  }

  private mergeToolCall(part: NonNullable<StreamDelta["tool_calls"]>[number]): void {
    let index = part.index;
    if (index === undefined) {
      // Some gateways omit the index: a new id starts a new call, otherwise extend the last one.
      index = part.id || this.calls.length === 0 ? this.calls.length : this.calls.length - 1;
    }
    let call = this.callsByIndex.get(index);
    if (!call) {
      call = { id: "", type: "function", function: { name: "", arguments: "" } };
      this.callsByIndex.set(index, call);
      this.calls.push(call);
    }
    if (part.id && !call.id) call.id = part.id;
    if (part.function?.name) call.function.name += part.function.name;
    if (part.function?.arguments) call.function.arguments += part.function.arguments;
  }

  result(): ChatResult {
    return {
      content: this.content,
      toolCalls: this.calls
        .filter((call) => call.function.name !== "")
        .map((call, i) => (call.id ? call : { ...call, id: `call_${i}` })),
      finishReason: this.finishReason,
    };
  }
}
