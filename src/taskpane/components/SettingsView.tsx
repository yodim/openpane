/* global globalThis */
import * as React from "react";
import {
  Button,
  Checkbox,
  Field,
  Input,
  Link,
  MessageBar,
  MessageBarBody,
  Select,
  Spinner,
  Text,
  Title3,
  makeStyles,
  tokens,
} from "@fluentui/react-components";
import { validateBaseUrl } from "../../config/baseUrl";
import { CUSTOM_PRESET_ID, PRESETS, presetById, presetForBaseUrl, setupAdvice } from "../../config/presets";
import type { RuntimeConfig } from "../../config/runtimeConfig";
import type { EffectiveSettings } from "../../config/settings";
import { createOpenAICompatibleProvider } from "../../providers/openai";

const useStyles = makeStyles({
  root: { display: "flex", flexDirection: "column", gap: tokens.spacingVerticalM, padding: tokens.spacingHorizontalM },
  row: { display: "flex", gap: tokens.spacingHorizontalS, flexWrap: "wrap" },
});

type TestState =
  | { status: "idle" }
  | { status: "testing" }
  | { status: "ok"; count: number }
  | { status: "error"; message: string };

export interface SettingsViewProps {
  settings: EffectiveSettings;
  runtime: RuntimeConfig;
  models: string[];
  /** First run: nothing is configured yet, so the view greets the user and explains the steps. */
  welcome: boolean;
  canCancel: boolean;
  onModelsLoaded: (models: string[]) => void;
  onSave: (settings: EffectiveSettings) => void;
  onCancel: () => void;
}

/** Origin the task pane is served from, named in CORS advice. */
function pageOrigin(): string | undefined {
  const origin = (globalThis as { location?: { origin?: string } }).location?.origin;
  return origin && origin !== "null" ? origin : undefined;
}

export function SettingsView(props: SettingsViewProps) {
  const { settings, runtime } = props;
  const styles = useStyles();
  const [baseUrl, setBaseUrl] = React.useState(settings.baseUrl);
  const [presetId, setPresetId] = React.useState(() => presetForBaseUrl(settings.baseUrl)?.id ?? "");
  const [token, setToken] = React.useState(settings.token);
  const [model, setModel] = React.useState(settings.model);
  const [remember, setRemember] = React.useState(settings.remember);
  const [models, setModels] = React.useState<string[]>(props.models);
  const [test, setTest] = React.useState<TestState>({ status: "idle" });
  const [saveError, setSaveError] = React.useState<string | null>(null);

  const preset = settings.baseUrlLocked ? undefined : presetById(presetId);
  const advice = preset ? setupAdvice(preset, pageOrigin()) : undefined;
  const validation = validateBaseUrl(baseUrl);
  const urlError = baseUrl.trim() !== "" && !validation.ok ? validation.error : undefined;

  function choosePreset(id: string) {
    const next = presetById(id);
    setPresetId(id);
    if (next && next.baseUrl !== "") setBaseUrl(next.baseUrl);
    else if (presetForBaseUrl(baseUrl)?.id !== CUSTOM_PRESET_ID) setBaseUrl("");
    // A model name from another service would not exist on this one.
    setModels([]);
    setModel("");
    setTest({ status: "idle" });
    setSaveError(null);
  }

  function changeBaseUrl(value: string) {
    setBaseUrl(value);
    if (value.trim() !== "") setPresetId(presetForBaseUrl(value)?.id ?? CUSTOM_PRESET_ID);
  }

  async function testConnection() {
    setSaveError(null);
    if (!validation.ok) {
      setTest({ status: "error", message: validation.error });
      return;
    }
    setTest({ status: "testing" });
    try {
      const provider = createOpenAICompatibleProvider({ baseUrl: validation.url, token });
      const list = await provider.listModels();
      setModels(list);
      props.onModelsLoaded(list);
      if (list.length > 0 && !list.includes(model)) setModel(list[0]);
      setTest({ status: "ok", count: list.length });
    } catch (error) {
      setTest({ status: "error", message: error instanceof Error ? error.message : String(error) });
    }
  }

  function save() {
    if (!validation.ok) {
      setSaveError(validation.error);
      return;
    }
    props.onSave({
      ...settings,
      baseUrl: validation.url,
      token: token.trim(),
      model: model.trim(),
      remember,
    });
  }

  const modelOptions = model && !models.includes(model) ? [model, ...models] : models;
  const keyOptional = preset !== undefined && !preset.needsKey;

  return (
    <div className={styles.root}>
      {props.welcome ? (
        <>
          <Title3>Connect OpenPane to a model</Title3>
          <Text>
            {settings.baseUrlLocked
              ? "Your administrator has set the endpoint. Enter your key, test the connection, then save."
              : "OpenPane works with any OpenAI-compatible service. Choose yours, enter your key, test the connection, then save."}
          </Text>
        </>
      ) : (
        <Title3>Settings</Title3>
      )}
      {runtime.warnings.map((warning) => (
        <MessageBar key={warning} intent="warning">
          <MessageBarBody>{warning}</MessageBarBody>
        </MessageBar>
      ))}
      {settings.baseUrlLocked ? null : (
        <Field label="Service">
          <Select value={presetId} onChange={(_, data) => choosePreset(data.value)}>
            <option value="" disabled>
              Choose a service
            </option>
            {PRESETS.map((item) => (
              <option key={item.id} value={item.id}>
                {item.label}
              </option>
            ))}
          </Select>
        </Field>
      )}
      <Field
        label="Base URL"
        hint={
          settings.baseUrlLocked
            ? `Set by your administrator${settings.profileName ? ` (${settings.profileName})` : ""}.`
            : "OpenAI-compatible endpoint, e.g. https://gateway.example.com/v1"
        }
        validationMessage={urlError}
        validationState={urlError ? "error" : "none"}
      >
        <Input
          value={baseUrl}
          readOnly={settings.baseUrlLocked}
          onChange={(_, data) => changeBaseUrl(data.value)}
          placeholder="https://…/v1"
          type="url"
        />
      </Field>
      {advice ? (
        <MessageBar intent="info">
          <MessageBarBody>{advice}</MessageBarBody>
        </MessageBar>
      ) : null}
      <Field
        label={keyOptional ? "API key (optional)" : "API key"}
        hint={
          <>
            Sent only to the base URL above.
            {preset?.keyUrl ? (
              <>
                {" "}
                <Link href={preset.keyUrl} target="_blank" rel="noopener noreferrer">
                  Get a key
                </Link>
              </>
            ) : null}
          </>
        }
      >
        <Input type="password" value={token} onChange={(_, data) => setToken(data.value)} autoComplete="off" />
      </Field>
      <Checkbox
        checked={remember}
        onChange={(_, data) => setRemember(Boolean(data.checked))}
        label="Remember the API key on this device"
      />
      <Field label="Model" hint={models.length === 0 ? "Test the connection to load the model list." : undefined}>
        {modelOptions.length > 0 ? (
          <Select value={model} onChange={(_, data) => setModel(data.value)}>
            {modelOptions.map((id) => (
              <option key={id} value={id}>
                {id}
              </option>
            ))}
          </Select>
        ) : (
          <Input value={model} onChange={(_, data) => setModel(data.value)} placeholder="Model name" />
        )}
      </Field>
      <div className={styles.row}>
        <Button onClick={testConnection} disabled={test.status === "testing"}>
          Test connection
        </Button>
        <Button appearance="primary" onClick={save}>
          {props.welcome ? "Save and start" : "Save"}
        </Button>
        {props.canCancel ? <Button onClick={props.onCancel}>Cancel</Button> : null}
      </div>
      {test.status === "testing" ? <Spinner size="tiny" label="Contacting the endpoint…" /> : null}
      {test.status === "ok" ? (
        <MessageBar intent="success">
          <MessageBarBody>
            Connected. {test.count} model{test.count === 1 ? "" : "s"} available.
          </MessageBarBody>
        </MessageBar>
      ) : null}
      {test.status === "error" ? (
        <MessageBar intent="error">
          <MessageBarBody>{test.message}</MessageBarBody>
        </MessageBar>
      ) : null}
      {saveError ? (
        <MessageBar intent="error">
          <MessageBarBody>{saveError}</MessageBarBody>
        </MessageBar>
      ) : null}
      <Text size={200}>
        Your conversations and document content are sent only to the configured endpoint. Conversations are not saved.
      </Text>
    </div>
  );
}
