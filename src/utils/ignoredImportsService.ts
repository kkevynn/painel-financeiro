/**
 * Ignored Imports Service
 *
 * Persists files/tabs explicitly removed by the user so they are permanently ignored
 * in future Google Drive syncs, cloud merges, and uploads — preventing unwanted files
 * from returning or affecting calculations.
 *
 * Uses timestamped tombstones (`ignored: true | false`) so multi-device cloud merges
 * resolve deterministically (last-write-wins) in both directions (ignore & un-ignore).
 */

export const IGNORED_IMPORTS_STORAGE_KEY = 'painel_fes_ignored_imports_v1';
export const IGNORED_IMPORTS_CHANGED_EVENT = 'finance_ignored_imports_changed';

export interface IgnoredImportEntry {
  key: string;
  fileName: string;
  stage?: string;
  ignored: boolean;
  updatedAt: number;
}

export interface IgnoredImportsStore {
  version: 1;
  entries: Record<string, IgnoredImportEntry>;
}

const SPREADSHEET_EXT_REGEX = /\.(xlsx|xls|xlsm|xlsb|csv|ods|tsv)$/i;

let memoryFallbackStore: IgnoredImportsStore | null = null;

function createEmptyStore(): IgnoredImportsStore {
  return { version: 1, entries: {} };
}

/**
 * Normalizes a spreadsheet/tab name into a stable comparison key:
 * - strips spreadsheet extensions (.xlsx, .xls, .csv, etc.) so Google Sheets names
 *   (without extension in Drive API) match downloaded .xlsx filenames
 * - strips accents/diacritics, lowercases, and normalizes whitespace
 */
export function normalizeImportFileKey(fileName?: string | null): string {
  if (!fileName || typeof fileName !== 'string') return '';
  return fileName
    .trim()
    .replace(SPREADSHEET_EXT_REGEX, '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
}

function hasLocalStorage(): boolean {
  try {
    return typeof localStorage !== 'undefined' && localStorage !== null;
  } catch {
    return false;
  }
}

function sanitizeStore(raw: unknown): IgnoredImportsStore {
  const store = createEmptyStore();
  if (!raw || typeof raw !== 'object') return store;

  // Backwards-compatible support if an array of filenames is ever encountered
  if (Array.isArray(raw)) {
    const now = Date.now();
    for (const item of raw) {
      if (typeof item === 'string') {
        const key = normalizeImportFileKey(item);
        if (key) {
          store.entries[key] = {
            key,
            fileName: item.trim(),
            ignored: true,
            updatedAt: now,
          };
        }
      }
    }
    return store;
  }

  const maybeEntries = (raw as any).entries;
  if (maybeEntries && typeof maybeEntries === 'object') {
    for (const [rawKey, rawVal] of Object.entries(maybeEntries)) {
      if (!rawVal || typeof rawVal !== 'object') continue;
      const val = rawVal as Partial<IgnoredImportEntry>;
      const fileName = typeof val.fileName === 'string' && val.fileName.trim() ? val.fileName.trim() : rawKey;
      const key = normalizeImportFileKey(val.key || fileName || rawKey);
      if (!key) continue;
      store.entries[key] = {
        key,
        fileName,
        stage: typeof val.stage === 'string' ? val.stage : undefined,
        ignored: val.ignored !== false,
        updatedAt: typeof val.updatedAt === 'number' && Number.isFinite(val.updatedAt) ? val.updatedAt : 0,
      };
    }
  }

  return store;
}

export function getIgnoredImportsStore(): IgnoredImportsStore {
  if (hasLocalStorage()) {
    try {
      const raw = localStorage.getItem(IGNORED_IMPORTS_STORAGE_KEY);
      if (raw) {
        const parsed = sanitizeStore(JSON.parse(raw));
        memoryFallbackStore = parsed;
        return parsed;
      }
    } catch {
      // Fall back to memory
    }
  }
  if (!memoryFallbackStore) {
    memoryFallbackStore = createEmptyStore();
  }
  return {
    version: 1,
    entries: { ...memoryFallbackStore.entries },
  };
}

function saveStore(store: IgnoredImportsStore, emitEvent: boolean = true): void {
  memoryFallbackStore = {
    version: 1,
    entries: { ...store.entries },
  };
  if (hasLocalStorage()) {
    try {
      localStorage.setItem(IGNORED_IMPORTS_STORAGE_KEY, JSON.stringify(memoryFallbackStore));
    } catch {
      // Ignore storage quota errors
    }
  }
  if (emitEvent && typeof window !== 'undefined') {
    window.dispatchEvent(new Event(IGNORED_IMPORTS_CHANGED_EVENT));
  }
}

/**
 * Returns active ignored imports (ignored === true), sorted most recently ignored first.
 */
export function getIgnoredImportsList(): IgnoredImportEntry[] {
  const store = getIgnoredImportsStore();
  return Object.values(store.entries)
    .filter((entry) => entry.ignored)
    .sort((a, b) => b.updatedAt - a.updatedAt);
}

/**
 * Checks whether a given filename or Drive document name is currently ignored.
 */
export function isImportIgnored(fileName?: string | null): boolean {
  const key = normalizeImportFileKey(fileName);
  if (!key) return false;
  const store = getIgnoredImportsStore();
  return Boolean(store.entries[key]?.ignored);
}

/**
 * Marks a removed import as ignored so future syncs/uploads skip it.
 */
export function ignoreImport(
  fileName: string,
  stage?: string,
  nowMs: number = Date.now()
): IgnoredImportEntry | null {
  const key = normalizeImportFileKey(fileName);
  if (!key) return null;

  const store = getIgnoredImportsStore();
  const existing = store.entries[key];
  const updatedAt = Math.max(nowMs, (existing?.updatedAt || 0) + 1);

  const entry: IgnoredImportEntry = {
    key,
    fileName: fileName.trim(),
    stage: stage || existing?.stage,
    ignored: true,
    updatedAt,
  };
  store.entries[key] = entry;
  saveStore(store, true);
  return entry;
}

/**
 * Removes an import from the active ignored list (writes a tombstone for cloud sync).
 */
export function unignoreImport(fileNameOrKey: string, nowMs: number = Date.now()): boolean {
  const key = normalizeImportFileKey(fileNameOrKey);
  if (!key) return false;

  const store = getIgnoredImportsStore();
  const existing = store.entries[key];
  if (!existing || !existing.ignored) return false;

  store.entries[key] = {
    ...existing,
    ignored: false,
    updatedAt: Math.max(nowMs, existing.updatedAt + 1),
  };
  saveStore(store, true);
  return true;
}

/**
 * Un-ignores all currently ignored imports (using tombstones so all devices sync cleanly).
 */
export function clearAllIgnoredImports(nowMs: number = Date.now()): number {
  const store = getIgnoredImportsStore();
  let changed = 0;
  for (const key of Object.keys(store.entries)) {
    const entry = store.entries[key];
    if (entry.ignored) {
      store.entries[key] = {
        ...entry,
        ignored: false,
        updatedAt: Math.max(nowMs, entry.updatedAt + 1),
      };
      changed++;
    }
  }
  if (changed > 0) {
    saveStore(store, true);
  }
  return changed;
}

/**
 * Splits a list of file-like objects into kept vs ignored items.
 */
export function filterOutIgnoredFiles<T extends { fileName?: string | null }>(
  files: T[]
): { kept: T[]; ignored: T[] } {
  if (!Array.isArray(files) || files.length === 0) {
    return { kept: [], ignored: [] };
  }
  const store = getIgnoredImportsStore();
  const kept: T[] = [];
  const ignored: T[] = [];
  for (const file of files) {
    const key = normalizeImportFileKey(file?.fileName);
    if (key && store.entries[key]?.ignored) {
      ignored.push(file);
    } else {
      kept.push(file);
    }
  }
  return { kept, ignored };
}

/**
 * Deterministic last-write-wins merge of ignored imports coming from cloud state.
 */
export function mergeIgnoredImportsFromCloud(
  rawCloud: string | IgnoredImportsStore | null | undefined
): { localHadNewer: boolean; store: IgnoredImportsStore } {
  const local = getIgnoredImportsStore();
  if (!rawCloud) {
    return {
      localHadNewer: Object.keys(local.entries).length > 0,
      store: local,
    };
  }

  let parsedCloud: IgnoredImportsStore;
  try {
    const obj = typeof rawCloud === 'string' ? JSON.parse(rawCloud) : rawCloud;
    parsedCloud = sanitizeStore(obj);
  } catch {
    return {
      localHadNewer: Object.keys(local.entries).length > 0,
      store: local,
    };
  }

  const merged: IgnoredImportsStore = createEmptyStore();
  const allKeys = new Set([...Object.keys(local.entries), ...Object.keys(parsedCloud.entries)]);
  let localHadNewer = false;
  let changedLocally = false;

  for (const key of allKeys) {
    const loc = local.entries[key];
    const rem = parsedCloud.entries[key];
    if (loc && !rem) {
      merged.entries[key] = loc;
      localHadNewer = true;
    } else if (!loc && rem) {
      merged.entries[key] = rem;
      changedLocally = true;
    } else if (loc && rem) {
      if (loc.updatedAt > rem.updatedAt) {
        merged.entries[key] = loc;
        localHadNewer = true;
      } else if (rem.updatedAt > loc.updatedAt) {
        merged.entries[key] = rem;
        changedLocally = true;
      } else {
        // Same timestamp: prefer ignored === true to avoid resurrecting removed files
        const winner = loc.ignored ? loc : rem;
        merged.entries[key] = winner;
        if (winner !== loc) changedLocally = true;
      }
    }
  }

  if (changedLocally) {
    saveStore(merged, true);
  }

  return { localHadNewer, store: merged };
}

export function subscribeIgnoredImports(
  callback: (entries: IgnoredImportEntry[]) => void
): () => void {
  if (typeof window === 'undefined') return () => {};
  const handler = () => callback(getIgnoredImportsList());
  window.addEventListener(IGNORED_IMPORTS_CHANGED_EVENT, handler);
  return () => window.removeEventListener(IGNORED_IMPORTS_CHANGED_EVENT, handler);
}

/**
 * Clears in-memory and localStorage state completely (intended for unit tests).
 */
export function resetIgnoredImportsForTests(): void {
  memoryFallbackStore = createEmptyStore();
  if (hasLocalStorage()) {
    try {
      localStorage.removeItem(IGNORED_IMPORTS_STORAGE_KEY);
    } catch {
      // Ignore
    }
  }
}
