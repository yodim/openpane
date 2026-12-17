import * as React from "react";
import {
  Button,
  Input,
  MessageBar,
  MessageBarBody,
  Select,
  Spinner,
  Switch,
  Text,
  Textarea,
  ToggleButton,
  Tooltip,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import { AddRegular, SendRegular, SettingsRegular, StopRegular } from "@fluentui/react-icons";
import { ApprovalMode, ConfirmationRequest, ToolOutcome, runAgent } from "../../agent/loop";
import { buildSystemPrompt, buildUserContent } from "../../agent/prompt";
import type { EffectiveSettings } from "../../config/settings";
import { createOpenAICompatibleProvider } from "../../providers/openai";
import type { ChatMessage } from "../../providers/types";
import type { HostToolset } from "../../tools/common";
import { ConfirmationCard } from "./ConfirmationCard";
import { MarkdownView } from "./MarkdownView";

const APPROVAL_MODES: Array<{ value: ApprovalMode; label: string; help: string }> = [
  {
    value: "manual",
    label: "Manual",
    help: "OpenPane shows the changes it wants to make and writes nothing until you accept them.",
  },
  {
    value: "auto",
    label: "Auto-accept",
    help: "OpenPane applies its changes without asking, until you close this pane. Use Undo in Office to revert them.",
  },
];

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", height: "100vh" },
  header: {
    display: "flex",
    alignItems: "center",
    gap: tokens.spacingHorizontalS,
    padding: tokens.spacingHorizontalS,
    borderBottom: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  model: { flexGrow: 1, minWidth: 0 },
  messages: {
    flexGrow: 1,
    overflowY: "auto",
    padding: tokens.spacingHorizontalM,
    display: "flex",
    flexDirection: "column",
    gap: tokens.spacingVerticalM,
    // Items keep their natural height and the list scrolls; without this, a card with
    // overflow: hidden (the confirmation card) shrinks to a sliver once the list is full.
    "& > *": { flexShrink: 0 },
  },
  user: {
    alignSelf: "flex-end",
    maxWidth: "85%",
    backgroundColor: tokens.colorBrandBackground2,
    padding: `${tokens.spacingVerticalS} ${tokens.spacingHorizontalM}`,
    borderRadius: tokens.borderRadiusLarge,
    whiteSpace: "pre-wrap",
    overflowWrap: "anywhere",
  },
  caption: {
    display: "block",
    color: tokens.colorNeutralForeground3,
    fontSize: tokens.fontSizeBase100,
  },
  tool: { color: tokens.colorNeutralForeground3, fontSize: tokens.fontSizeBase200 },
  footer: {
    display: "flex",
    flexDirection: "column",
    gap: tokens.spacingVerticalS,
    padding: tokens.spacingHorizontalS,
    borderTop: `1px solid ${tokens.colorNeutralStroke2}`,
  },
  approval: { display: "flex", gap: tokens.spacingHorizontalXS },
  footerRow: {
    display: "flex",
    alignItems: "center",
    justifyContent: "space-between",
    gap: tokens.spacingHorizontalS,
  },
  empty: {
    color: tokens.colorNeutralForeground3,
    textAlign: "center",
    marginTop: tokens.spacingVerticalXXL,
  },
});

type ChatItem =
  | { kind: "user"; id: number; text: string; selection: "attached" | "empty" | "none" }
  | { kind: "assistant"; id: number; text: string }
  | { kind: "tool"; id: number; callId: string; name: string; status: "running" | ToolOutcome }
  | { kind: "notice"; id: number; text: string }
  | { kind: "error"; id: number; text: string };

type NewChatItem = ChatItem extends infer T ? (T extends ChatItem ? Omit<T, "id"> : never) : never;

interface PendingConfirmation {
  requests: ConfirmationRequest[];
  resolve: (accepted: boolean) => void;
}

const TOOL_STATUS_LABEL: Record<"running" | ToolOutcome, string> = {
  running: "running…",
  ok: "done",
  error: "failed",
  rejected: "rejected by you",
  outdated: "not applied, the file changed after you approved it",
};

export interface ChatViewProps {
  settings: EffectiveSettings;
  models: string[];
  modelsError: string | null;
  toolset: HostToolset;
  approval: ApprovalMode;
  onApprovalChange: (mode: ApprovalMode) => void;
  /** Shown only when the toolset can record changes as tracked changes. */
  trackChanges: boolean;
  onTrackChangesChange: (enabled: boolean) => void;
  onModelChange: (model: string) => void;
  onOpenSettings: () => void;
}

export function ChatView(props: ChatViewProps) {
  const { settings, toolset } = props;
  const styles = useStyles();
  const [items, setItems] = React.useState<ChatItem[]>([]);
  const [input, setInput] = React.useState("");
  const [useSelection, setUseSelection] = React.useState(false);
  const [busy, setBusy] = React.useState(false);
  const [pending, setPending] = React.useState<PendingConfirmation | null>(null);
  const history = React.useRef<ChatMessage[]>([]);
  const controller = React.useRef<AbortController | null>(null);
  const nextId = React.useRef(1);
  const streamingId = React.useRef<number | null>(null);
  const noToolModels = React.useRef(new Set<string>());
  const endRef = React.useRef<HTMLDivElement>(null);

  React.useEffect(() => {
    endRef.current?.scrollIntoView?.({ block: "end" });
  }, [items, pending]);

  const add = React.useCallback((item: NewChatItem): number => {
    const id = nextId.current++;
    setItems((current) => [...current, { ...item, id } as ChatItem]);
    return id;
  }, []);

  const appendText = React.useCallback(
    (delta: string) => {
      if (streamingId.current === null) {
        streamingId.current = add({ kind: "assistant", text: delta });
        return;
      }
      const id = streamingId.current;
      setItems((current) =>
        current.map((item) =>
          item.id === id && item.kind === "assistant" ? { ...item, text: item.text + delta } : item
        )
      );
    },
    [add]
  );

  const confirm = React.useCallback(
    (requests: ConfirmationRequest[]) =>
      new Promise<boolean>((resolve) => {
        const signal = controller.current?.signal;
        if (signal?.aborted) {
          resolve(false);
          return;
        }
        const settle = (accepted: boolean) => {
          setPending(null);
          resolve(accepted);
        };
        signal?.addEventListener("abort", () => settle(false), { once: true });
        setPending({ requests, resolve: settle });
      }),
    []
  );

  async function send() {
    const text = input.trim();
    const model = settings.model;
    if (text === "" || busy || model === "") return;
    setInput("");
    setBusy(true);
    streamingId.current = null;
    const abort = new AbortController();
    controller.current = abort;

    let selection: string | null = null;
    let selectionState: "attached" | "empty" | "none" = "none";
    if (useSelection) {
      try {
        selection = await toolset.readSelection();
        selectionState = selection.trim() === "" ? "empty" : "attached";
      } catch (error) {
        add({ kind: "error", text: `Could not read the selection: ${errorMessage(error)}` });
        selectionState = "empty";
      }
    }
    add({ kind: "user", text, selection: selectionState });

    const userMessage: ChatMessage = { role: "user", content: buildUserContent(text, selection) };
    const useTools = !noToolModels.current.has(model) && toolset.tools.length > 0;
    const system: ChatMessage = {
      role: "system",
      content: buildSystemPrompt(
        toolset.hostName,
        useTools,
        toolset.tools.map((tool) => tool.name),
        props.approval
      ),
    };
    const provider = createOpenAICompatibleProvider({
      baseUrl: settings.baseUrl,
      token: settings.token,
    });

    try {
      const result = await runAgent([system, ...history.current, userMessage], {
        provider,
        model,
        tools: toolset.tools,
        useTools,
        signal: abort.signal,
        approval: props.approval,
        confirm,
        onEvent: (event) => {
          switch (event.type) {
            case "text":
              appendText(event.delta);
              break;
            case "assistant":
              if (
                streamingId.current === null &&
                typeof event.message.content === "string" &&
                event.message.content
              ) {
                add({ kind: "assistant", text: event.message.content });
              }
              streamingId.current = null;
              break;
            case "tool_start":
              add({
                kind: "tool",
                callId: event.call.id,
                name: event.call.function.name,
                status: "running",
              });
              break;
            case "tool_end":
              setItems((current) =>
                current.map((item) =>
                  item.kind === "tool" && item.callId === event.call.id
                    ? { ...item, status: event.outcome }
                    : item
                )
              );
              break;
            case "notice":
              add({ kind: "notice", text: event.text });
              break;
          }
        },
      });
      history.current = [...history.current, userMessage, ...result.messages];
      if (result.toolsUnsupported) noToolModels.current.add(model);
      if (result.aborted) add({ kind: "notice", text: "Stopped." });
    } catch (error) {
      add({ kind: "error", text: errorMessage(error) });
    } finally {
      streamingId.current = null;
      controller.current = null;
      setPending(null);
      setBusy(false);
    }
  }

  function stop() {
    controller.current?.abort();
  }

  function newChat() {
    history.current = [];
    setItems([]);
    setPending(null);
  }

  const modelOptions =
    settings.model && !props.models.includes(settings.model)
      ? [settings.model, ...props.models]
      : props.models;

  return (
    <div className={styles.root}>
      <div className={styles.header}>
        <div className={styles.model}>
          {modelOptions.length > 0 ? (
            <Select
              aria-label="Model"
              size="small"
              value={settings.model}
              onChange={(_, data) => props.onModelChange(data.value)}
            >
              {modelOptions.map((id) => (
                <option key={id} value={id}>
                  {id}
                </option>
              ))}
            </Select>
          ) : (
            <Input
              aria-label="Model"
              size="small"
              placeholder="Model name"
              value={settings.model}
              onChange={(_, data) => props.onModelChange(data.value)}
            />
          )}
        </div>
        <Tooltip content="New chat" relationship="label">
          <Button icon={<AddRegular />} appearance="subtle" onClick={newChat} disabled={busy} />
        </Tooltip>
        <Tooltip content="Settings" relationship="label">
          <Button
            icon={<SettingsRegular />}
            appearance="subtle"
            onClick={props.onOpenSettings}
            disabled={busy}
          />
        </Tooltip>
      </div>

      <div className={styles.messages} aria-live="polite">
        {props.modelsError ? (
          <MessageBar intent="warning">
            <MessageBarBody>Could not load the model list: {props.modelsError}</MessageBarBody>
          </MessageBar>
        ) : null}
        {items.length === 0 ? (
          <Text className={styles.empty}>Ask anything about your {toolset.hostName} file.</Text>
        ) : null}
        {items.map((item) => {
          switch (item.kind) {
            case "user":
              return (
                <div key={item.id} className={styles.user}>
                  {item.text}
                  {item.selection === "attached" ? (
                    <span className={styles.caption}>Selection attached</span>
                  ) : null}
                  {item.selection === "empty" ? (
                    <span className={styles.caption}>No selection to attach</span>
                  ) : null}
                </div>
              );
            case "assistant":
              return <MarkdownView key={item.id} text={item.text} />;
            case "tool":
              return (
                <Text key={item.id} className={styles.tool}>
                  Tool <code>{item.name}</code>: {TOOL_STATUS_LABEL[item.status]}
                </Text>
              );
            case "notice":
              return (
                <MessageBar key={item.id} intent="warning">
                  <MessageBarBody>{item.text}</MessageBarBody>
                </MessageBar>
              );
            case "error":
              return (
                <MessageBar key={item.id} intent="error">
                  <MessageBarBody>{item.text}</MessageBarBody>
                </MessageBar>
              );
          }
        })}
        {pending ? (
          <ConfirmationCard
            previews={pending.requests.map((request) => request.preview)}
            onAccept={() => pending.resolve(true)}
            onReject={() => pending.resolve(false)}
          />
        ) : null}
        {busy && !pending ? <Spinner size="tiny" /> : null}
        <div ref={endRef} />
      </div>

      <div className={styles.footer}>
        <Textarea
          aria-label="Message"
          placeholder={settings.model === "" ? "Choose a model first" : "Message"}
          value={input}
          resize="vertical"
          onChange={(_, data) => setInput(data.value)}
          onKeyDown={(event) => {
            if (event.key === "Enter" && !event.shiftKey) {
              event.preventDefault();
              void send();
            }
          }}
        />
        <div className={styles.footerRow}>
          <Switch
            checked={useSelection}
            onChange={(_, data) => setUseSelection(data.checked)}
            label="Use selection"
            disabled={toolset.tools.length === 0}
          />
          {busy ? (
            <Button icon={<StopRegular />} onClick={stop}>
              Stop
            </Button>
          ) : (
            <Button
              appearance="primary"
              icon={<SendRegular />}
              onClick={() => void send()}
              disabled={input.trim() === "" || settings.model === ""}
            >
              Send
            </Button>
          )}
        </div>
        {toolset.tools.length > 0 ? (
          <div className={styles.approval} role="group" aria-label="How changes are approved">
            {APPROVAL_MODES.map((mode) => (
              <Tooltip key={mode.value} content={mode.help} relationship="description">
                <ToggleButton
                  size="small"
                  checked={props.approval === mode.value}
                  disabled={busy}
                  onClick={() => props.onApprovalChange(mode.value)}
                >
                  {mode.label}
                </ToggleButton>
              </Tooltip>
            ))}
          </div>
        ) : null}
        {toolset.trackChanges && toolset.tools.length > 0 ? (
          <Tooltip
            content="Word records each change OpenPane makes as a tracked change, which you accept or reject in the Review tab. Your own Track Changes setting is left as it is."
            relationship="description"
          >
            <Switch
              checked={props.trackChanges}
              disabled={busy}
              onChange={(_, data) => props.onTrackChangesChange(data.checked)}
              label="Track OpenPane's changes"
            />
          </Tooltip>
        ) : null}
      </div>
    </div>
  );
}

function errorMessage(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}
