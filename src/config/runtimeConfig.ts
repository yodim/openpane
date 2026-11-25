/* global RequestInit, Response */

import { validateBaseUrl } from "./baseUrl";

/** Default connection profile served by the host of the add-in in /config.json. Never holds a token. */
export interface DefaultProfile {
  name: string;
  baseUrl: string;
  defaultModel?: string;
  /** When true, the base URL is set by the administrator and cannot be changed in Settings. */
  locked: boolean;
}

export interface RuntimeConfig {
  defaultProfile: DefaultProfile | null;
  /** Problems found while reading config.json, shown in Settings. */
  warnings: string[];
}

export const EMPTY_RUNTIME_CONFIG: RuntimeConfig = { defaultProfile: null, warnings: [] };

type FetchLike = (input: string, init?: RequestInit) => Promise<Response>;

/** Reads the raw JSON of config.json into a RuntimeConfig, ignoring anything it does not understand. */
export function parseRuntimeConfig(raw: unknown): RuntimeConfig {
  if (!raw || typeof raw !== "object") {
    return {
      defaultProfile: null,
      warnings: ["config.json is not a JSON object; it was ignored."],
    };
  }
  const profile = (raw as { defaultProfile?: unknown }).defaultProfile;
  if (profile === undefined || profile === null) return { defaultProfile: null, warnings: [] };
  if (typeof profile !== "object") {
    return {
      defaultProfile: null,
      warnings: ["defaultProfile in config.json is not an object; it was ignored."],
    };
  }
  const p = profile as Record<string, unknown>;
  if ("token" in p || "apiKey" in p) {
    return {
      defaultProfile: null,
      warnings: ["config.json must not contain a token; the profile was ignored."],
    };
  }
  const validation = validateBaseUrl(typeof p.baseUrl === "string" ? p.baseUrl : "");
  if (!validation.ok) {
    return {
      defaultProfile: null,
      warnings: [`The base URL in config.json was ignored: ${validation.error}`],
    };
  }
  return {
    defaultProfile: {
      name: typeof p.name === "string" && p.name.trim() !== "" ? p.name.trim() : "Default",
      baseUrl: validation.url,
      defaultModel:
        typeof p.defaultModel === "string" && p.defaultModel.trim() !== ""
          ? p.defaultModel.trim()
          : undefined,
      locked: p.locked === true,
    },
    warnings: [],
  };
}

/**
 * Fetches config.json next to the app. A missing file means "no default profile": the user
 * configures everything, which is the behaviour of the public build.
 */
export async function loadRuntimeConfig(
  fetchFn: FetchLike,
  url = "config.json"
): Promise<RuntimeConfig> {
  let response: Response;
  try {
    response = await fetchFn(url, { cache: "no-store" });
  } catch {
    return EMPTY_RUNTIME_CONFIG;
  }
  if (response.status === 404) return EMPTY_RUNTIME_CONFIG;
  if (!response.ok) {
    return {
      defaultProfile: null,
      warnings: [`config.json could not be loaded (HTTP ${response.status}).`],
    };
  }
  let raw: unknown;
  try {
    raw = JSON.parse(await response.text());
  } catch {
    return { defaultProfile: null, warnings: ["config.json is not valid JSON; it was ignored."] };
  }
  return parseRuntimeConfig(raw);
}
