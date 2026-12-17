import * as React from "react";
import { createRoot } from "react-dom/client";
import { FluentProvider, webLightTheme } from "@fluentui/react-components";
import App from "./components/App";
import { loadRuntimeConfig } from "../config/runtimeConfig";
import { SettingsStore, browserStorage } from "../config/storage";
import { detectHost, toolsetForHost } from "../host/host";

/* global document, fetch, Office, HTMLElement */

const rootElement: HTMLElement | null = document.getElementById("container");
const root = rootElement ? createRoot(rootElement) : undefined;

Office.onReady(async (info) => {
  const runtime = await loadRuntimeConfig((url, init) => fetch(url, init));
  const store = new SettingsStore(browserStorage());
  store.forgetApproval();
  const toolset = toolsetForHost(detectHost(info.host));
  root?.render(
    <FluentProvider theme={webLightTheme}>
      <App runtime={runtime} store={store} toolset={toolset} />
    </FluentProvider>
  );
});
