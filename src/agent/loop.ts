/* global AbortSignal */

import { ProviderError, isAbortError } from "../providers/errors";
import type { ChatMessage, ChatProvider, ChatResult, ToolCall } from "../providers/types";
import { AnyToolSpec, ToolPreview, parseToolArguments, toToolDefinitions } from "../tools/common";

export const DEFAULT_MAX_STEPS = 8;

export interface ConfirmationRequest {
  call: ToolCall;
  tool: AnyToolSpec;
  preview: ToolPreview;
}

export type ToolOutcome = "ok" | "error" | "rejected";

export type AgentEvent =
  | { type: "text"; delta: string }
  | { type: "assistant"; message: ChatMessage }
  | { type: "tool_start"; call: ToolCall; tool?: AnyToolSpec }
  | { type: "tool_end"; call: ToolCall; outcome: ToolOutcome; result: unknown }
  | { type: "notice"; level: "info" | "warning"; text: string };

export interface AgentOptions {
  provider: ChatProvider;
  model: string;
  tools: AnyToolSpec[];
  /** False when the model is already known not to support tools. */
  useTools: boolean;
  maxSteps?: number;
  signal?: AbortSignal;
  /** Asks the user to accept a write action. Resolves false on rejection. */
  confirm: (request: ConfirmationRequest) => Promise<boolean>;
  onEvent?: (event: AgentEvent) => void;
}

export interface AgentResult {
  /** Messages produced during this run (assistant and tool messages), in order. */
  messages: ChatMessage[];
  /** True when the model refused tools and the run fell back to plain chat. */
  toolsUnsupported: boolean;
  stoppedByStepLimit: boolean;
  aborted: boolean;
}

export const TOOLS_FALLBACK_NOTICE =
  "This model does not accept tool calls through the gateway. Continuing as plain chat: the assistant cannot read or change the document directly.";

export function stepLimitNotice(maxSteps: number): string {
  return `Stopped after ${maxSteps} steps without a final answer. Send a new message to continue.`;
}

const REJECTED_RESULT = {
  status: "rejected",
  message:
    "The user rejected this action. Nothing was changed. Do not retry it unless the user asks.",
};

/**
 * Runs the model with the tools of the current host until it answers without a tool call or
 * reaches the step limit. Read tools run directly; write tools need user confirmation.
 */
export async function runAgent(
  history: ChatMessage[],
  options: AgentOptions
): Promise<AgentResult> {
  const maxSteps = options.maxSteps ?? DEFAULT_MAX_STEPS;
  const emit = options.onEvent ?? (() => undefined);
  const conversation = [...history];
  const produced: ChatMessage[] = [];
  let toolsEnabled = options.useTools && options.tools.length > 0;
  let toolsUnsupported = false;

  const push = (message: ChatMessage) => {
    conversation.push(message);
    produced.push(message);
  };
  const finish = (extra: Partial<AgentResult> = {}): AgentResult => ({
    messages: produced,
    toolsUnsupported,
    stoppedByStepLimit: false,
    aborted: false,
    ...extra,
  });

  let step = 0;
  while (step < maxSteps) {
    let result: ChatResult;
    try {
      result = await options.provider.streamChat(
        {
          model: options.model,
          messages: conversation,
          tools: toolsEnabled ? toToolDefinitions(options.tools) : undefined,
          signal: options.signal,
        },
        { onText: (delta) => emit({ type: "text", delta }) }
      );
    } catch (error) {
      if (toolsEnabled && error instanceof ProviderError && error.kind === "tools_unsupported") {
        toolsEnabled = false;
        toolsUnsupported = true;
        emit({ type: "notice", level: "warning", text: TOOLS_FALLBACK_NOTICE });
        continue; // retry the same step without tools
      }
      if (isAbortError(error)) {
        const partial = error instanceof ProviderError ? error.partialContent : undefined;
        if (partial) {
          const message: ChatMessage = { role: "assistant", content: partial };
          push(message);
          emit({ type: "assistant", message });
        }
        return finish({ aborted: true });
      }
      throw error;
    }
    step += 1;

    const message: ChatMessage = {
      role: "assistant",
      content: result.content === "" && result.toolCalls.length > 0 ? null : result.content,
      ...(result.toolCalls.length > 0 ? { tool_calls: result.toolCalls } : {}),
    };
    push(message);
    emit({ type: "assistant", message });

    if (result.toolCalls.length === 0) return finish();

    for (const [i, call] of result.toolCalls.entries()) {
      if (options.signal?.aborted) {
        // Keep the history valid: every tool call needs a tool result.
        for (const pending of result.toolCalls.slice(i)) {
          push({
            role: "tool",
            tool_call_id: pending.id,
            content: JSON.stringify({ status: "cancelled" }),
          });
        }
        return finish({ aborted: true });
      }
      const { outcome, value } = await runToolCall(call, options, emit);
      push({ role: "tool", tool_call_id: call.id, content: JSON.stringify(value) });
      emit({ type: "tool_end", call, outcome, result: value });
    }
  }

  emit({ type: "notice", level: "warning", text: stepLimitNotice(maxSteps) });
  return finish({ stoppedByStepLimit: true });
}

async function runToolCall(
  call: ToolCall,
  options: AgentOptions,
  emit: (event: AgentEvent) => void
): Promise<{ outcome: ToolOutcome; value: unknown }> {
  const tool = options.tools.find((candidate) => candidate.name === call.function.name);
  emit({ type: "tool_start", call, tool });
  if (!tool) {
    return { outcome: "error", value: { error: `Unknown tool "${call.function.name}".` } };
  }
  let args: unknown;
  try {
    args = tool.parse(parseToolArguments(call.function.arguments));
  } catch (error) {
    return { outcome: "error", value: { error: `Invalid arguments: ${errorText(error)}` } };
  }
  if (tool.kind === "write") {
    let accepted = false;
    try {
      const preview = await tool.preview!(args);
      accepted = await options.confirm({ call, tool, preview });
    } catch (error) {
      return {
        outcome: "error",
        value: { error: `Could not prepare the change: ${errorText(error)}` },
      };
    }
    if (!accepted) return { outcome: "rejected", value: REJECTED_RESULT };
  }
  try {
    const value = await tool.execute(args);
    return { outcome: "ok", value: value ?? { status: "ok" } };
  } catch (error) {
    return { outcome: "error", value: { error: errorText(error) } };
  }
}

function errorText(error: unknown): string {
  if (error instanceof Error) return error.message;
  return String(error);
}
