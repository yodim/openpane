import { describe, expect, it } from "vitest";
import { HTTP_REFUSED_MESSAGE, validateBaseUrl } from "../src/config/baseUrl";
import { loadRuntimeConfig } from "../src/config/runtimeConfig";
import { isConfigured, resolveSettings } from "../src/config/settings";
import { KeyValueStorage, SettingsStore } from "../src/config/storage";

function fetchReturning(status: number, body: string) {
  return async () => new Response(body, { status });
}

class MemoryStorage implements KeyValueStorage {
  data = new Map<string, string>();
  getItem(key: string) {
    return this.data.get(key) ?? null;
  }
  setItem(key: string, value: string) {
    this.data.set(key, value);
  }
  removeItem(key: string) {
    this.data.delete(key);
  }
}

describe("loadRuntimeConfig", () => {
  it("treats a missing config.json as no default profile", async () => {
    const config = await loadRuntimeConfig(fetchReturning(404, "Not found"));
    expect(config).toEqual({ defaultProfile: null, warnings: [] });
    const settings = resolveSettings(config, { remember: false });
    expect(settings).toMatchObject({ baseUrl: "", model: "", token: "", baseUrlLocked: false });
    expect(isConfigured(settings)).toBe(false);
  });

  it("treats an unreachable config.json as no default profile", async () => {
    const config = await loadRuntimeConfig(async () => {
      throw new TypeError("Failed to fetch");
    });
    expect(config.defaultProfile).toBeNull();
  });

  it("accepts the shipped example (no profile)", async () => {
    const config = await loadRuntimeConfig(fetchReturning(200, '{ "defaultProfile": null }'));
    expect(config).toEqual({ defaultProfile: null, warnings: [] });
  });

  it("loads an unlocked profile that the user can override", async () => {
    const body = JSON.stringify({
      defaultProfile: {
        name: "Team",
        baseUrl: "https://gw.example.test/v1/",
        defaultModel: "alias-a",
        locked: false,
      },
    });
    const config = await loadRuntimeConfig(fetchReturning(200, body));
    expect(config.defaultProfile).toEqual({
      name: "Team",
      baseUrl: "https://gw.example.test/v1",
      defaultModel: "alias-a",
      locked: false,
    });

    expect(resolveSettings(config, { remember: false })).toMatchObject({
      baseUrl: "https://gw.example.test/v1",
      model: "alias-a",
      baseUrlLocked: false,
    });
    const overridden = resolveSettings(config, {
      baseUrl: "https://other.example.test/v1",
      model: "alias-b",
      token: "t",
      remember: true,
    });
    expect(overridden).toMatchObject({
      baseUrl: "https://other.example.test/v1",
      model: "alias-b",
      token: "t",
    });
  });

  it("forces the base URL of a locked profile", async () => {
    const body = JSON.stringify({
      defaultProfile: { name: "Locked", baseUrl: "https://gw.example.test/v1", locked: true },
    });
    const config = await loadRuntimeConfig(fetchReturning(200, body));
    expect(config.defaultProfile?.locked).toBe(true);
    const settings = resolveSettings(config, {
      baseUrl: "https://elsewhere.test/v1",
      remember: false,
    });
    expect(settings.baseUrl).toBe("https://gw.example.test/v1");
    expect(settings.baseUrlLocked).toBe(true);
    expect(settings.profileName).toBe("Locked");
  });

  it("ignores a profile that contains a token or an invalid URL, with a warning", async () => {
    const withToken = await loadRuntimeConfig(
      fetchReturning(
        200,
        JSON.stringify({ defaultProfile: { baseUrl: "https://gw.test/v1", token: "x" } })
      )
    );
    expect(withToken.defaultProfile).toBeNull();
    expect(withToken.warnings[0]).toMatch(/token/);

    const insecure = await loadRuntimeConfig(
      fetchReturning(
        200,
        JSON.stringify({ defaultProfile: { baseUrl: "http://10.0.0.1:4000/v1" } })
      )
    );
    expect(insecure.defaultProfile).toBeNull();
    expect(insecure.warnings[0]).toMatch(/http:\/\//);

    const broken = await loadRuntimeConfig(fetchReturning(200, "{not json"));
    expect(broken.defaultProfile).toBeNull();
    expect(broken.warnings[0]).toMatch(/not valid JSON/);
  });
});

describe("validateBaseUrl", () => {
  it("accepts https and normalises trailing slashes", () => {
    expect(validateBaseUrl(" https://gw.example.test/v1/ ")).toEqual({
      ok: true,
      url: "https://gw.example.test/v1",
    });
  });

  it("accepts http on localhost and loopback", () => {
    expect(validateBaseUrl("http://localhost:4000/v1").ok).toBe(true);
    expect(validateBaseUrl("http://127.0.0.1:11434/v1").ok).toBe(true);
    expect(validateBaseUrl("http://[::1]:8080/v1").ok).toBe(true);
  });

  it("refuses http on any other host with an explanation", () => {
    for (const url of [
      "http://10.0.0.5:4000/v1",
      "http://gateway.lan/v1",
      "http://localhost.evil.test/v1",
    ]) {
      expect(validateBaseUrl(url)).toEqual({ ok: false, error: HTTP_REFUSED_MESSAGE });
    }
    expect(HTTP_REFUSED_MESSAGE).toMatch(/mixed content/);
  });

  it("refuses empty, malformed and non-http(s) URLs and embedded credentials", () => {
    expect(validateBaseUrl("").ok).toBe(false);
    expect(validateBaseUrl("gateway/v1").ok).toBe(false);
    expect(validateBaseUrl("ftp://gw.test/v1").ok).toBe(false);
    expect(validateBaseUrl("https://user:pass@gw.test/v1").ok).toBe(false);
  });
});

describe("SettingsStore", () => {
  it("keeps the token in memory only when 'remember' is off", () => {
    const storage = new MemoryStorage();
    const store = new SettingsStore(storage);
    store.save({ baseUrl: "https://gw.test/v1", model: "m1", token: "secret", remember: false });
    expect([...storage.data.values()]).not.toContain("secret");
    expect(store.load()).toEqual({
      baseUrl: "https://gw.test/v1",
      model: "m1",
      token: "secret",
      remember: false,
    });
    expect(new SettingsStore(storage).load().token).toBeUndefined();
  });

  it("persists the token when 'remember' is on and removes it when turned off", () => {
    const storage = new MemoryStorage();
    new SettingsStore(storage).save({
      baseUrl: "https://gw.test/v1",
      token: "secret",
      remember: true,
    });
    expect(new SettingsStore(storage).load()).toMatchObject({ token: "secret", remember: true });
    new SettingsStore(storage).save({
      baseUrl: "https://gw.test/v1",
      token: "secret",
      remember: false,
    });
    expect([...storage.data.values()]).not.toContain("secret");
  });

  it("remembers the last chosen model and works without persistent storage", () => {
    const storage = new MemoryStorage();
    new SettingsStore(storage).saveModel("alias-c");
    expect(new SettingsStore(storage).load().model).toBe("alias-c");

    const memoryOnly = new SettingsStore(null);
    memoryOnly.save({ token: "t", remember: true });
    expect(memoryOnly.load().token).toBe("t");
  });

  it("removes the auto-accept choice that earlier versions kept on the device", () => {
    const storage = new MemoryStorage();
    storage.setItem("openpane:approval", "auto");
    storage.setItem("openpane:model", "alias-c");
    new SettingsStore(storage).forgetApproval();
    expect(storage.getItem("openpane:approval")).toBeNull();
    expect(storage.getItem("openpane:model")).toBe("alias-c");
    expect(() => new SettingsStore(null).forgetApproval()).not.toThrow();
  });

  it("keeps tracked changes off by default and remembers the choice", () => {
    const storage = new MemoryStorage();
    expect(new SettingsStore(storage).loadTrackChanges()).toBe(false);
    new SettingsStore(storage).saveTrackChanges(true);
    expect(new SettingsStore(storage).loadTrackChanges()).toBe(true);
    new SettingsStore(storage).saveTrackChanges(false);
    expect(new SettingsStore(storage).loadTrackChanges()).toBe(false);
  });
});
