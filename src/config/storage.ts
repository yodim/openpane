/* global globalThis */

/** Minimal key-value interface implemented by window.localStorage. */
export interface KeyValueStorage {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
  removeItem(key: string): void;
}

export interface StoredSettings {
  baseUrl?: string;
  model?: string;
  token?: string;
  remember: boolean;
}

const PREFIX = "openpane:";
const KEYS = {
  baseUrl: `${PREFIX}baseUrl`,
  model: `${PREFIX}model`,
  token: `${PREFIX}token`,
  remember: `${PREFIX}remember`,
  /** Where versions up to 1.2.0 kept the approval mode; now only removed. */
  approval: `${PREFIX}approval`,
  trackChanges: `${PREFIX}trackChanges`,
};

/** Returns window.localStorage when it is usable, otherwise null (private mode, blocked storage). */
export function browserStorage(): KeyValueStorage | null {
  try {
    const storage = (globalThis as { localStorage?: KeyValueStorage }).localStorage;
    if (!storage) return null;
    const probe = `${PREFIX}probe`;
    storage.setItem(probe, "1");
    storage.removeItem(probe);
    return storage;
  } catch {
    return null;
  }
}

/**
 * Persists user settings. Base URL and last model are kept on the device; the token is kept in
 * memory only, unless "remember on this device" is on, in which case it goes to persistent storage.
 */
export class SettingsStore {
  private memoryToken: string | undefined;

  constructor(private readonly persistent: KeyValueStorage | null) {}

  load(): StoredSettings {
    const remember = this.get(KEYS.remember) === "true";
    const token = remember ? (this.get(KEYS.token) ?? this.memoryToken) : this.memoryToken;
    return {
      baseUrl: this.get(KEYS.baseUrl) ?? undefined,
      model: this.get(KEYS.model) ?? undefined,
      token: token || undefined,
      remember,
    };
  }

  save(settings: StoredSettings): void {
    this.set(KEYS.baseUrl, settings.baseUrl);
    this.set(KEYS.model, settings.model);
    this.set(KEYS.remember, settings.remember ? "true" : undefined);
    this.memoryToken = settings.token || undefined;
    this.set(KEYS.token, settings.remember ? settings.token : undefined);
  }

  saveModel(model: string): void {
    this.set(KEYS.model, model);
  }

  /**
   * Removes the approval mode that versions up to 1.2.0 kept on the device. Auto-accept is no
   * longer stored: it lasts as long as the task pane where the user chose it, and every task pane
   * starts in Manual, so that a choice made for one document does not carry over to the next.
   */
  forgetApproval(): void {
    this.set(KEYS.approval, undefined);
  }

  /** Whether OpenPane's changes are recorded as tracked changes (Word); off by default. */
  loadTrackChanges(): boolean {
    return this.get(KEYS.trackChanges) === "true";
  }

  saveTrackChanges(enabled: boolean): void {
    this.set(KEYS.trackChanges, enabled ? "true" : undefined);
  }

  private get(key: string): string | null {
    try {
      return this.persistent?.getItem(key) ?? null;
    } catch {
      return null;
    }
  }

  private set(key: string, value: string | undefined): void {
    try {
      if (value === undefined || value === "") this.persistent?.removeItem(key);
      else this.persistent?.setItem(key, value);
    } catch {
      // storage full or blocked: settings stay in memory for this session
    }
  }
}
