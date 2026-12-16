/**
 * Public OpenAI-compatible services offered as shortcuts in Settings. Choosing one only fills in the
 * base URL; nothing is sent anywhere until the user tests the connection or chats.
 *
 * Only list services whose API accepts browser requests from any origin (CORS), since the task pane
 * calls the endpoint directly. Never add an organisation's private gateway here: that belongs in a
 * deployment's config.json.
 */
export interface ProviderPreset {
  id: string;
  label: string;
  /** Base URL filled in when the preset is chosen; empty for "Other". */
  baseUrl: string;
  /** False for local servers that work without a key. */
  needsKey: boolean;
  /** Page where the user creates a key. */
  keyUrl?: string;
  /** Setup advice shown under the base URL; "{origin}" is replaced with the add-in's origin. */
  setup?: string;
}

export const CUSTOM_PRESET_ID = "custom";

export const PRESETS: readonly ProviderPreset[] = [
  {
    id: "openai",
    label: "OpenAI",
    baseUrl: "https://api.openai.com/v1",
    needsKey: true,
    keyUrl: "https://platform.openai.com/api-keys",
  },
  {
    id: "openrouter",
    label: "OpenRouter (models from many providers with one key)",
    baseUrl: "https://openrouter.ai/api/v1",
    needsKey: true,
    keyUrl: "https://openrouter.ai/keys",
  },
  {
    id: "mistral",
    label: "Mistral AI",
    baseUrl: "https://api.mistral.ai/v1",
    needsKey: true,
    keyUrl: "https://console.mistral.ai/api-keys",
  },
  {
    id: "groq",
    label: "Groq",
    baseUrl: "https://api.groq.com/openai/v1",
    needsKey: true,
    keyUrl: "https://console.groq.com/keys",
  },
  {
    id: "deepseek",
    label: "DeepSeek",
    baseUrl: "https://api.deepseek.com/v1",
    needsKey: true,
    keyUrl: "https://platform.deepseek.com/api_keys",
  },
  {
    id: "ollama",
    label: "Ollama on this computer",
    baseUrl: "http://localhost:11434/v1",
    needsKey: false,
    setup:
      "Ollama must allow requests from {origin}: set the OLLAMA_ORIGINS environment variable to {origin}, then restart Ollama.",
  },
  {
    id: "lmstudio",
    label: "LM Studio on this computer",
    baseUrl: "http://localhost:1234/v1",
    needsKey: false,
    setup: "In LM Studio, start the local server and turn on CORS in the server settings.",
  },
  {
    id: CUSTOM_PRESET_ID,
    label: "Other: company gateway or any OpenAI-compatible endpoint",
    baseUrl: "",
    needsKey: true,
    setup:
      "Ask your administrator for the base URL and a key. The endpoint must use https:// and allow requests from {origin} (CORS).",
  },
];

function normalise(url: string): string {
  return url.trim().replace(/\/+$/, "").toLowerCase();
}

export function presetById(id: string): ProviderPreset | undefined {
  return PRESETS.find((preset) => preset.id === id);
}

/** The preset whose base URL matches, or "Other" for any other non-empty URL; undefined when empty. */
export function presetForBaseUrl(baseUrl: string): ProviderPreset | undefined {
  if (baseUrl.trim() === "") return undefined;
  const target = normalise(baseUrl);
  return (
    PRESETS.find((preset) => preset.baseUrl !== "" && normalise(preset.baseUrl) === target) ??
    presetById(CUSTOM_PRESET_ID)
  );
}

/** The preset's setup advice with the add-in's origin filled in. */
export function setupAdvice(
  preset: ProviderPreset,
  origin: string | undefined
): string | undefined {
  if (!preset.setup) return undefined;
  return preset.setup.replace(/\{origin\}/g, origin || "the origin this add-in is served from");
}
