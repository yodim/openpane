import * as React from "react";
import type { ApprovalMode } from "../../agent/loop";
import type { RuntimeConfig } from "../../config/runtimeConfig";
import { EffectiveSettings, isConfigured, resolveSettings } from "../../config/settings";
import type { SettingsStore } from "../../config/storage";
import { createOpenAICompatibleProvider } from "../../providers/openai";
import type { HostToolset } from "../../tools/common";
import { ChatView } from "./ChatView";
import { SettingsView } from "./SettingsView";

export interface AppProps {
  runtime: RuntimeConfig;
  store: SettingsStore;
  toolset: HostToolset;
}

export default function App({ runtime, store, toolset }: AppProps) {
  const [settings, setSettings] = React.useState<EffectiveSettings>(() =>
    resolveSettings(runtime, store.load())
  );
  const [view, setView] = React.useState<"chat" | "settings">(() =>
    isConfigured(settings) ? "chat" : "settings"
  );
  const [models, setModels] = React.useState<string[]>([]);
  const [modelsError, setModelsError] = React.useState<string | null>(null);
  const [approval, setApproval] = React.useState<ApprovalMode>(() => store.loadApproval());
  const [trackChanges, setTrackChanges] = React.useState<boolean>(() => store.loadTrackChanges());

  React.useEffect(() => {
    toolset.trackChanges?.setEnabled(trackChanges);
  }, [toolset, trackChanges]);

  // Fill the model picker from GET {baseUrl}/models whenever the connection changes.
  React.useEffect(() => {
    if (!isConfigured(settings)) return undefined;
    const abort = new AbortController();
    const provider = createOpenAICompatibleProvider({
      baseUrl: settings.baseUrl,
      token: settings.token,
    });
    provider
      .listModels(abort.signal)
      .then((list) => {
        setModels(list);
        setModelsError(null);
        // Pick the first model when none was chosen yet; a remembered model is kept as is.
        setSettings((current) =>
          current.model === "" && list.length > 0 ? { ...current, model: list[0] } : current
        );
      })
      .catch((error: unknown) => {
        if (!abort.signal.aborted)
          setModelsError(error instanceof Error ? error.message : String(error));
      });
    return () => abort.abort();
  }, [settings.baseUrl, settings.token]);

  function changeModel(model: string) {
    setSettings((current) => ({ ...current, model }));
    store.saveModel(model);
  }

  function changeApproval(mode: ApprovalMode) {
    setApproval(mode);
    store.saveApproval(mode);
  }

  function changeTrackChanges(enabled: boolean) {
    setTrackChanges(enabled);
    store.saveTrackChanges(enabled);
  }

  function save(next: EffectiveSettings) {
    store.save({
      baseUrl: next.baseUrlLocked ? undefined : next.baseUrl,
      token: next.token,
      model: next.model,
      remember: next.remember,
    });
    setSettings(next);
    setView("chat");
  }

  if (view === "settings") {
    return (
      <SettingsView
        settings={settings}
        runtime={runtime}
        models={models}
        welcome={!isConfigured(settings)}
        canCancel={isConfigured(settings)}
        onModelsLoaded={setModels}
        onSave={save}
        onCancel={() => setView("chat")}
      />
    );
  }
  return (
    <ChatView
      settings={settings}
      models={models}
      modelsError={modelsError}
      toolset={toolset}
      approval={approval}
      onApprovalChange={changeApproval}
      trackChanges={trackChanges}
      onTrackChangesChange={changeTrackChanges}
      onModelChange={changeModel}
      onOpenSettings={() => setView("settings")}
    />
  );
}
