import { describe, expect, it } from "vitest";
import { validateBaseUrl } from "../src/config/baseUrl";
import { CUSTOM_PRESET_ID, PRESETS, presetById, presetForBaseUrl, setupAdvice } from "../src/config/presets";

describe("provider presets", () => {
  it("have unique ids and end with the custom entry", () => {
    const ids = PRESETS.map((preset) => preset.id);
    expect(new Set(ids).size).toBe(ids.length);
    expect(ids[ids.length - 1]).toBe(CUSTOM_PRESET_ID);
    expect(presetById(CUSTOM_PRESET_ID)?.baseUrl).toBe("");
  });

  it("only use base URLs that Settings accepts: https, or http on localhost", () => {
    for (const preset of PRESETS.filter((item) => item.baseUrl !== "")) {
      expect(validateBaseUrl(preset.baseUrl).ok, preset.id).toBe(true);
      const url = new URL(preset.baseUrl);
      if (url.protocol === "http:") expect(url.hostname, preset.id).toBe("localhost");
      if (preset.needsKey) expect(preset.keyUrl, preset.id).toMatch(/^https:\/\//);
    }
  });

  it("recognises a preset from its base URL, ignoring case and a trailing slash", () => {
    expect(presetForBaseUrl("https://api.openai.com/v1")?.id).toBe("openai");
    expect(presetForBaseUrl("HTTPS://API.OPENAI.COM/v1/")?.id).toBe("openai");
    expect(presetForBaseUrl("http://localhost:11434/v1")?.id).toBe("ollama");
  });

  it("maps any other URL to the custom entry and an empty URL to none", () => {
    expect(presetForBaseUrl("https://gateway.example.com/v1")?.id).toBe(CUSTOM_PRESET_ID);
    expect(presetForBaseUrl("")).toBeUndefined();
    expect(presetForBaseUrl("   ")).toBeUndefined();
  });

  it("fills the add-in origin into setup advice", () => {
    const ollama = presetById("ollama")!;
    const advice = setupAdvice(ollama, "https://addin.example.com");
    expect(advice).toContain("OLLAMA_ORIGINS");
    expect(advice).toContain("https://addin.example.com");
    expect(advice).not.toContain("{origin}");
    expect(setupAdvice(ollama, undefined)).not.toContain("{origin}");
    expect(setupAdvice(presetById("openai")!, "https://addin.example.com")).toBeUndefined();
  });
});
