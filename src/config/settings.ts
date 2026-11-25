import type { RuntimeConfig } from "./runtimeConfig";
import type { StoredSettings } from "./storage";

/** The connection settings actually in use, after merging runtime defaults and user overrides. */
export interface EffectiveSettings {
  baseUrl: string;
  token: string;
  model: string;
  remember: boolean;
  /** True when the base URL comes from an admin-locked profile. */
  baseUrlLocked: boolean;
  profileName?: string;
}

export function resolveSettings(runtime: RuntimeConfig, stored: StoredSettings): EffectiveSettings {
  const profile = runtime.defaultProfile;
  const locked = Boolean(profile?.locked);
  return {
    baseUrl: locked && profile ? profile.baseUrl : (stored.baseUrl ?? profile?.baseUrl ?? ""),
    token: stored.token ?? "",
    model: stored.model ?? profile?.defaultModel ?? "",
    remember: stored.remember,
    baseUrlLocked: locked,
    profileName: profile?.name,
  };
}

export function isConfigured(settings: EffectiveSettings): boolean {
  // The token is optional: some local OpenAI-compatible servers do not require one.
  return settings.baseUrl !== "";
}
