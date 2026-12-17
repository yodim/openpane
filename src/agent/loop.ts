/* global AbortSignal */

import { ProviderError, isAbortError } from "../providers/errors";
import type { ChatMessage, ChatProvider, ChatResult, ToolCall } from "../providers/types";
import {
  AnyToolSpec,
  ToolPreview,
  parseToolArguments,
  samePreview,
  toToolDefinitions,
} from "../tools/common";

export const DEFAULT_MAX_STEPS = 20;

export interface ConfirmationRequest {
  call: ToolCall;
  tool: AnyToolSpec;
  preview: ToolPreview;
}

/** "outdated": an approved write that no longer matched its preview when its turn came. */
export type ToolOutcome = "ok" | "error" | "rejected" | "outdated";

/**
 * How write actions are approved during a run (one user request):
 * - "manual": the changes of each model reply are shown together for one decision, and nothing is
 *   written until the user accepts them. Every reply with changes asks again; a rejection refuses
 *   the changes on its card only. Just before each approved change runs, its preview is made
 *   again: if it no longer matches the card, the change is refused. A change that cannot be
 *   previewed before the reply's earlier changes run gets a card of its own when its turn comes.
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

function outdatedResult(reason?: string) {
  return {
    status: "not_applied",
    message:
      "Nothing was changed. When its turn came, this change no longer matched what the user approved: an earlier change of the same reply, or an edit by the user, moved or altered what it targets. Read the document again, then make the change in a new reply if it is still needed.",
    ...(reason ? { reason } : {}),
  };
}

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
    const manual = options.approval !== "auto";
    if (manual) {
      // One decision for every change in this reply; nothing is written before it.
      await askApproval(prepared.filter(isUndecidedWrite), options.confirm);
    }

    for (const [i, item] of prepared.entries()) {
      if (manual && isUndecidedWrite(item)) {
        // Its preview failed before the card, usually because it acts on something an earlier
        // change of this reply creates. Those changes have run now: preview it again and ask.
        await askApproval(prepared.slice(i).filter(isUndecidedWrite), options.confirm);
      }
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
      const { outcome, value } = await executeCall(item, manual);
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
  /** Set when the call cannot run: unknown tool or invalid arguments. */
  error?: string;
  /** Manual mode: the preview the user accepted. The write runs only if it still matches. */
  approved?: ToolPreview;
  /** Manual mode: the user rejected this write. */
  rejected?: boolean;
  /** Manual mode: why the latest attempt to preview this write failed. */
  previewError?: string;
}

/** A valid write the user has not accepted or rejected yet (manual mode). */
function isUndecidedWrite(item: PreparedCall): boolean {
  return (
    item.error === undefined &&
    item.tool?.kind === "write" &&
    item.approved === undefined &&
    !item.rejected
  );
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

/**
 * Previews `writes` and asks the user about those that could be previewed, in one card. The
 * decision applies to the writes on the card. A write whose preview fails stays undecided: it is
 * previewed again when its turn comes.
 */
async function askApproval(
  writes: PreparedCall[],
  confirm: AgentOptions["confirm"]
): Promise<void> {
  const requests: ConfirmationRequest[] = [];
  const shown: PreparedCall[] = [];
  for (const item of writes) {
    try {
      const preview = await item.tool!.preview!(item.args);
      requests.push({ call: item.call, tool: item.tool!, preview });
      shown.push(item);
    } catch (error) {
      item.previewError = `Could not prepare the change: ${errorText(error)}`;
    }
  }
  if (requests.length === 0) return;
  let accepted = false;
  try {
    accepted = await confirm(requests);
  } catch {
    accepted = false;
  }
  shown.forEach((item, index) => {
    if (accepted) item.approved = requests[index].preview;
    else item.rejected = true;
  });
}

async function executeCall(
  item: PreparedCall,
  manual: boolean
): Promise<{ outcome: ToolOutcome; value: unknown }> {
  if (item.error !== undefined || !item.tool) {
    return { outcome: "error", value: { error: item.error } };
  }
  if (item.tool.kind === "write" && manual) {
    if (item.rejected) return { outcome: "rejected", value: REJECTED_RESULT };
    if (item.approved === undefined) {
      return { outcome: "error", value: { error: item.previewError ?? "Not approved." } };
    }
    // The card showed the file before this reply's earlier changes ran, and the user can edit it
    // while the card is open: write only if the change still does what was approved.
    let now: ToolPreview;
    try {
      now = await item.tool.preview!(item.args);
    } catch (error) {
      return { outcome: "outdated", value: outdatedResult(errorText(error)) };
    }
    if (!samePreview(now, item.approved)) return { outcome: "outdated", value: outdatedResult() };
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
