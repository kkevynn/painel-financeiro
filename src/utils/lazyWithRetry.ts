import React, { ComponentType, LazyExoticComponent } from 'react';

const RELOAD_COOLDOWN_MS = 15_000;
const RELOAD_STORAGE_PREFIX = 'fes_lazy_reload_ts:';

export function isDynamicImportError(error: unknown): boolean {
  if (!error) return false;
  const message =
    error instanceof Error
      ? `${error.name} ${error.message}`
      : typeof error === 'string'
        ? error
        : String(error);

  return /Failed to fetch dynamically imported module|Importing a module script failed|error loading dynamically imported module|ChunkLoadError|Loading chunk \S+ failed|Unable to preload CSS/i.test(
    message
  );
}

export interface LazyRetryOptions {
  /** Identificador estável do módulo para controlar recarregamento único. */
  moduleKey: string;
  /** Quantidade de novas tentativas antes de recarregar a página (padrão: 2). */
  retries?: number;
  /** Atraso base em ms entre tentativas (padrão: 400ms). */
  retryDelayMs?: number;
  /** Função de reload injetável para testes. */
  onReload?: () => void;
  /** Storage injetável para testes. */
  storage?: Pick<Storage, 'getItem' | 'setItem' | 'removeItem'> | null;
  /** Relógio injetável para testes. */
  now?: () => number;
}

function getDefaultStorage(): Pick<Storage, 'getItem' | 'setItem' | 'removeItem'> | null {
  try {
    if (typeof window !== 'undefined' && window.sessionStorage) {
      return window.sessionStorage;
    }
  } catch {
    // sessionStorage pode estar bloqueado em iframes restritos
  }
  return null;
}

function sleep(ms: number): Promise<void> {
  if (ms <= 0) return Promise.resolve();
  return new Promise((resolve) => setTimeout(resolve, ms));
}

export function triggerGuardedPageReload(
  moduleKey: string,
  options?: Pick<LazyRetryOptions, 'onReload' | 'storage' | 'now'>
): boolean {
  const storage = options?.storage !== undefined ? options.storage : getDefaultStorage();
  const now = options?.now ?? (() => Date.now());
  const storageKey = `${RELOAD_STORAGE_PREFIX}${moduleKey}`;

  if (storage) {
    try {
      const lastRaw = storage.getItem(storageKey);
      const lastTs = lastRaw ? Number(lastRaw) : 0;
      if (Number.isFinite(lastTs) && lastTs > 0 && now() - lastTs < RELOAD_COOLDOWN_MS) {
        return false;
      }
      storage.setItem(storageKey, String(now()));
    } catch {
      // ignora erro de quota/acesso ao storage
    }
  }

  if (options?.onReload) {
    options.onReload();
    return true;
  }

  if (typeof window !== 'undefined' && typeof window.location?.reload === 'function') {
    window.location.reload();
    return true;
  }

  return false;
}

export async function loadWithRetry<T>(
  importer: () => Promise<T>,
  options: LazyRetryOptions
): Promise<T> {
  const retries = options.retries ?? 2;
  const retryDelayMs = options.retryDelayMs ?? 400;
  const storage = options.storage !== undefined ? options.storage : getDefaultStorage();
  const storageKey = `${RELOAD_STORAGE_PREFIX}${options.moduleKey}`;

  let lastError: unknown;

  for (let attempt = 0; attempt <= retries; attempt++) {
    try {
      const loaded = await importer();
      if (storage) {
        try {
          storage.removeItem(storageKey);
        } catch {
          // noop
        }
      }
      return loaded;
    } catch (err) {
      lastError = err;
      if (!isDynamicImportError(err)) {
        throw err;
      }
      if (attempt < retries) {
        await sleep(retryDelayMs * (attempt + 1));
      }
    }
  }

  const didReload = triggerGuardedPageReload(options.moduleKey, {
    onReload: options.onReload,
    storage,
    now: options.now,
  });

  if (didReload && !options.onReload) {
    // Aguarda o recarregamento do navegador sem disparar o ErrorBoundary antes da troca de página
    return new Promise<T>(() => {});
  }

  throw lastError;
}

export function lazyWithRetry<T extends ComponentType<any>>(
  importer: () => Promise<{ default: T }>,
  moduleKey: string
): LazyExoticComponent<T> {
  return React.lazy(() => loadWithRetry(importer, { moduleKey }));
}
