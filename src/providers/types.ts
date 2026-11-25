/* global AbortSignal */

/**
 * Provider-neutral chat types. They follow the OpenAI chat completions shape because that is
 * the wire format used today; a native adapter for another API can map to and from them.
 */

export interface ToolCall {
  id: string;
  type: "function";
  function: { name: string; arguments: string };
}

export type ChatMessage =
  | { role: "system"; content: string }
  | { role: "user"; content: string }
  | { role: "assistant"; content: string | null; tool_calls?: ToolCall[] }
  | { role: "tool"; tool_call_id: string; content: string };

export interface ToolDefinition {
  type: "function";
  function: {
    name: string;
    description: string;
    parameters: Record<string, unknown>;
  };
}

export interface ChatRequest {
  model: string;
  messages: ChatMessage[];
  tools?: ToolDefinition[];
  signal?: AbortSignal;
}

export interface ChatResult {
  content: string;
  toolCalls: ToolCall[];
  finishReason: string | null;
}

export interface StreamHandlers {
  /** Called for every text delta as it arrives. */
  onText?: (delta: string) => void;
}

export interface ChatProvider {
  listModels(signal?: AbortSignal): Promise<string[]>;
  streamChat(request: ChatRequest, handlers?: StreamHandlers): Promise<ChatResult>;
}
