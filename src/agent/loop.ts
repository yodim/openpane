/* global AbortSignal */

import { ProviderError, isAbortError } from "../providers/errors";
import type { ChatMessage, ChatProvider, ChatResult, ToolCall } from "../providers/types";
import { AnyToolSpec, ToolPreview, parseToolArguments, toToolDefinitions } from "../tools/common";

export const DEFAULT_MAX_STEPS = 20;

export interface ConfirmationRequest {
  call: ToolCall;
  tool: AnyToolSpec;
  preview: ToolPreview;
}

export type ToolOutcome = "ok" | "error" | "rejected";

/**
 * How write actions are approved during a run (one user request):
 * - "manual": the first changes of the run are shown together for one decision; once accepted,
 *   later changes in the same run apply without asking. A rejection refuses that batch only.
 * - "auto": changes apply without asking.
 */
export type ApprovalMode = "manual" | "auto";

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
  /** Defaults to "manual". */
  approval?: ApprovalMode;
  /** Asks the user to accept a batch of write actions. Resolves false on rejection. */
  confirm: (requests: ConfirmationRequest[]) => Promise<boolean>;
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
 * reaches the step limit. Read tools run directly; write tools follow the approval mode.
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
  // In manual mode this turns true when the user accepts the first batch of changes of the run.
  let writesApproved = options.approval === "auto";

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

    const prepared = result.toolCalls.map((call) => prepareCall(call, options.tools));
    if (!writesApproved) {
      // One decision for every change in this reply that is not approved yet.
      const requests = await previewWrites(prepared);
      if (requests.length > 0) {
        let accepted = false;
        try {
          accepted = await options.confirm(requests);
        } catch {
          accepted = false;
        }
        if (accepted) writesApproved = true;
      }
    }

    for (const [i, item] of prepared.entries()) {
      if (options.signal?.aborted) {
        // Keep the history valid: every tool call needs a tool result.
        for (const pending of prepared.slice(i)) {
          push({
            role: "tool",
            tool_call_id: pending.call.id,
            content: JSON.stringify({ status: "cancelled" }),
          });
        }
        return finish({ aborted: true });
      }
      emit({ type: "tool_start", call: item.call, tool: item.tool });
      const { outcome, value } = await executeCall(item, writesApproved);
      push({ role: "tool", tool_call_id: item.call.id, content: JSON.stringify(value) });
      emit({ type: "tool_end", call: item.call, outcome, result: value });
    }
  }

  emit({ type: "notice", level: "warning", text: stepLimitNotice(maxSteps) });
  return finish({ stoppedByStepLimit: true });
}

interface PreparedCall {
  call: ToolCall;
  tool?: AnyToolSpec;
  args?: unknown;
  /** Set when the call cannot run: unknown tool, invalid arguments or a failed preview. */
  error?: string;
}

function prepareCall(call: ToolCall, tools: AnyToolSpec[]): PreparedCall {
  const tool = tools.find((candidate) => candidate.name === call.function.name);
  if (!tool) return { call, error: `Unknown tool "${call.function.name}".` };
  try {
    return { call, tool, args: tool.parse(parseToolArguments(call.function.arguments)) };
  } catch (error) {
    return { call, tool, error: `Invalid arguments: ${errorText(error)}` };
  }
}

/** Builds the confirmation requests for the valid write calls; marks calls whose preview fails. */
async function previewWrites(prepared: PreparedCall[]): Promise<ConfirmationRequest[]> {
  const requests: ConfirmationRequest[] = [];
  for (const item of prepared) {
    if (item.error !== undefined || !item.tool || item.tool.kind !== "write") continue;
    try {
      const preview = await item.tool.preview!(item.args);
      requests.push({ call: item.call, tool: item.tool, preview });
    } catch (error) {
      item.error = `Could not prepare the change: ${errorText(error)}`;
    }
  }
  return requests;
}

async function executeCall(
  item: PreparedCall,
  writesApproved: boolean
): Promise<{ outcome: ToolOutcome; value: unknown }> {
  if (item.error !== undefined || !item.tool) {
    return { outcome: "error", value: { error: item.error } };
  }
  if (item.tool.kind === "write" && !writesApproved) {
    return { outcome: "rejected", value: REJECTED_RESULT };
  }
  try {
    const value = await item.tool.execute(item.args);
    return { outcome: "ok", value: value ?? { status: "ok" } };
  } catch (error) {
    return { outcome: "error", value: { error: errorText(error) } };
  }
}

function errorText(error: unknown): string {
  if (error instanceof Error) return error.message;
  return String(error);
}
