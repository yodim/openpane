import { createElement } from "react";
import { renderToString } from "react-dom/server";
import { describe, expect, it } from "vitest";
import { PRESETS } from "../src/config/presets";
import type { EffectiveSettings } from "../src/config/settings";
import { SettingsView, SettingsViewProps } from "../src/taskpane/components/SettingsView";

const empty: EffectiveSettings = { baseUrl: "", token: "", model: "", remember: false, baseUrlLocked: false };

function render(overrides: Partial<SettingsViewProps>): string {
  const props: SettingsViewProps = {
    settings: empty,
    runtime: { defaultProfile: null, warnings: [] },
    models: [],
    welcome: true,
    canCancel: false,
    onModelsLoaded: () => undefined,
    onSave: () => undefined,
    onCancel: () => undefined,
    ...overrides,
  };
  return renderToString(createElement(SettingsView, props));
}

describe("SettingsView", () => {
  it("greets a first-time user and offers every service", () => {
    const html = render({});
    expect(html).toContain("Connect OpenPane to a model");
    expect(html).toContain("Choose a service");
    for (const preset of PRESETS) expect(html).toContain(preset.label.replace(/&/g, "&amp;"));
    expect(html).toContain("Save and start");
    expect(html).not.toContain("Cancel");
  });

  it("shows the plain title, the matching service and a key link once configured", () => {
    const html = render({
      welcome: false,
      canCancel: true,
      settings: { ...empty, baseUrl: "https://api.openai.com/v1", token: "x" },
    });
    expect(html).toContain("Settings");
    expect(html).not.toContain("Connect OpenPane to a model");
    expect(html).toContain("https://platform.openai.com/api-keys");
    expect(html).toContain("Cancel");
  });

  it("hides the service list when the administrator locked the base URL", () => {
    const html = render({
      settings: { ...empty, baseUrl: "https://gateway.example.com/v1", baseUrlLocked: true, profileName: "Team" },
      runtime: {
        defaultProfile: { name: "Team", baseUrl: "https://gateway.example.com/v1", locked: true },
        warnings: [],
      },
    });
    expect(html).toContain("Your administrator has set the endpoint");
    expect(html).not.toContain("Choose a service");
    expect(html).toContain("Set by your administrator (Team).");
  });
});
