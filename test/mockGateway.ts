/**
 * In-process mock of an OpenAI-compatible gateway, exposed as a fetch function.
 * Chat replies are scripted in order; streamed bodies can be split into arbitrary chunk sizes.
 */

export interface RecordedRequest {
  url: string;
  method: string;
  headers: Record<string, string>;
  body: Record<string, unknown> | null;
}

export type StreamReply = { kind: "stream"; payloads: string[]; chunkSize?: number; hang?: boolean };
export type ScriptedReply = StreamReply | { kind: "error"; status: number; body: string };

export interface MockGatewayOptions {
  token?: string;
  models?: string[];
  modelsResponse?: { status: number; body: string };
  replies?: ScriptedReply[];
}

export interface MockGateway {
  fetch: typeof fetch;
  requests: RecordedRequest[];
  chatRequests: () => RecordedRequest[];
}

export const BASE_URL = "https://gateway.test/v1";

function abortError(): Error {
  const error = new Error("The operation was aborted.");
  error.name = "AbortError";
  return error;
}

/** Turns payload objects into SSE "data:" lines, ending with [DONE]. */
export function ssePayloads(chunks: unknown[], done = true): string[] {
  const payloads = chunks.map((chunk) => JSON.stringify(chunk));
  if (done) payloads.push("[DONE]");
  return payloads;
}

export function textReply(text: string, pieceSize = 4): StreamReply {
  const chunks: unknown[] = [];
  for (let i = 0; i < text.length; i += pieceSize) {
    chunks.push({ choices: [{ index: 0, delta: { content: text.slice(i, i + pieceSize) }, finish_reason: null }] });
  }
  chunks.push({ choices: [{ index: 0, delta: {}, finish_reason: "stop" }] });
  return { kind: "stream", payloads: ssePayloads(chunks), chunkSize: 7 };
}

export function toolCallReply(calls: Array<{ id: string; name: string; args: unknown }>): StreamReply {
  const chunks: unknown[] = [];
  calls.forEach((call, index) => {
    const args = JSON.stringify(call.args);
    const half = Math.ceil(args.length / 2);
    chunks.push({
      choices: [
        {
          index: 0,
          delta: { tool_calls: [{ index, id: call.id, type: "function", function: { name: call.name, arguments: "" } }] },
        },
      ],
    });
    chunks.push({ choices: [{ index: 0, delta: { tool_calls: [{ index, function: { arguments: args.slice(0, half) } }] } }] });
    chunks.push({ choices: [{ index: 0, delta: { tool_calls: [{ index, function: { arguments: args.slice(half) } }] } }] });
  });
  chunks.push({ choices: [{ index: 0, delta: {}, finish_reason: "tool_calls" }] });
  return { kind: "stream", payloads: ssePayloads(chunks), chunkSize: 11 };
}

function streamBody(reply: StreamReply, signal?: AbortSignal | null): ReadableStream<Uint8Array> {
  const text = reply.payloads.map((payload) => `data: ${payload}\n\n`).join("");
  const encoder = new TextEncoder();
  const size = reply.chunkSize ?? text.length;
  const pieces: string[] = [];
  for (let i = 0; i < text.length; i += size) pieces.push(text.slice(i, i + size));
  let index = 0;
  return new ReadableStream<Uint8Array>({
    pull(controller) {
      if (signal?.aborted) {
        controller.error(abortError());
        return undefined;
      }
      if (index < pieces.length) {
        controller.enqueue(encoder.encode(pieces[index++]));
        return undefined;
      }
      if (!reply.hang) {
        controller.close();
        return undefined;
      }
      // Keep the stream open until the request is aborted.
      return new Promise<void>((resolve) => {
        signal?.addEventListener("abort", () => {
          controller.error(abortError());
          resolve();
        });
      });
    },
  });
}

export function createMockGateway(options: MockGatewayOptions = {}): MockGateway {
  const requests: RecordedRequest[] = [];
  const replies = [...(options.replies ?? [])];

  const fetchImpl = async (input: RequestInfo | URL, init: RequestInit = {}): Promise<Response> => {
    const url = String(input);
    const headers = { ...(init.headers as Record<string, string> | undefined) };
    const body = typeof init.body === "string" ? (JSON.parse(init.body) as Record<string, unknown>) : null;
    requests.push({ url, method: init.method ?? "GET", headers, body });
    if (init.signal?.aborted) throw abortError();
    if (!url.startsWith(BASE_URL)) throw new TypeError("Failed to fetch");

    if (options.token && headers.Authorization !== `Bearer ${options.token}`) {
      return new Response(JSON.stringify({ error: { message: "Invalid API key" } }), { status: 401 });
    }
    const path = url.slice(BASE_URL.length);
    if (path === "/models" && (init.method ?? "GET") === "GET") {
      if (options.modelsResponse) {
        return new Response(options.modelsResponse.body, { status: options.modelsResponse.status });
      }
      const data = (options.models ?? []).map((id) => ({ id, object: "model" }));
      return new Response(JSON.stringify({ object: "list", data }), { status: 200 });
    }
    if (path === "/chat/completions" && init.method === "POST") {
      const reply = replies.shift();
      if (!reply) return new Response(JSON.stringify({ error: { message: "No scripted reply left" } }), { status: 500 });
      if (reply.kind === "error") return new Response(reply.body, { status: reply.status });
      return new Response(streamBody(reply, init.signal), {
        status: 200,
        headers: { "Content-Type": "text/event-stream" },
      });
    }
    return new Response(JSON.stringify({ error: { message: "Not found" } }), { status: 404 });
  };

  return {
    fetch: fetchImpl as typeof fetch,
    requests,
    chatRequests: () => requests.filter((request) => request.url.endsWith("/chat/completions")),
  };
}
