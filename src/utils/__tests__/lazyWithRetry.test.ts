import { describe, expect, it, vi } from 'vitest';
import {
  isDynamicImportError,
  loadWithRetry,
  triggerGuardedPageReload,
} from '../lazyWithRetry';

function createMemoryStorage() {
  const map = new Map<string, string>();
  return {
    getItem: (k: string) => (map.has(k) ? map.get(k)! : null),
    setItem: (k: string, v: string) => {
      map.set(k, v);
    },
    removeItem: (k: string) => {
      map.delete(k);
    },
  };
}

describe('lazyWithRetry', () => {
  it('identifica erros de importacao dinamica e ignora erros comuns', () => {
    expect(
      isDynamicImportError(
        new TypeError(
          'Failed to fetch dynamically imported module: https://example.com/src/components/views/ImportacoesView.tsx'
        )
      )
    ).toBe(true);
    expect(isDynamicImportError(new Error('Importing a module script failed.'))).toBe(true);
    expect(isDynamicImportError(new Error('ChunkLoadError: Loading chunk 12 failed'))).toBe(true);
    expect(isDynamicImportError(new Error('Cannot read properties of undefined'))).toBe(false);
    expect(isDynamicImportError(null)).toBe(false);
  });

  it('recupera automaticamente quando uma nova tentativa funciona', async () => {
    const storage = createMemoryStorage();
    let calls = 0;
    const importer = vi.fn(async () => {
      calls += 1;
      if (calls < 2) {
        throw new TypeError(
          'Failed to fetch dynamically imported module: /src/components/views/ImportacoesView.tsx'
        );
      }
      return { default: () => null };
    });

    const onReload = vi.fn();
    const mod = await loadWithRetry(importer, {
      moduleKey: 'ImportacoesView',
      retries: 2,
      retryDelayMs: 0,
      storage,
      onReload,
    });

    expect(mod.default).toBeTypeOf('function');
    expect(importer).toHaveBeenCalledTimes(2);
    expect(onReload).not.toHaveBeenCalled();
  });

  it('dispara reload unico com protecao contra loop quando todas as tentativas falham', async () => {
    const storage = createMemoryStorage();
    let nowValue = 1_000_000;
    const onReload = vi.fn();

    const failingImporter = vi.fn(async () => {
      throw new TypeError('Failed to fetch dynamically imported module: /ImportacoesView.tsx');
    });

    await expect(
      loadWithRetry(failingImporter, {
        moduleKey: 'ImportacoesView',
        retries: 1,
        retryDelayMs: 0,
        storage,
        onReload,
        now: () => nowValue,
      })
    ).rejects.toThrow(/Failed to fetch dynamically imported module/);

    expect(failingImporter).toHaveBeenCalledTimes(2);
    expect(onReload).toHaveBeenCalledTimes(1);

    // Segunda falha imediata (dentro da janela de cooldown) nao deve recarregar de novo
    nowValue += 3_000;
    const secondReload = triggerGuardedPageReload('ImportacoesView', {
      storage,
      onReload,
      now: () => nowValue,
    });
    expect(secondReload).toBe(false);
    expect(onReload).toHaveBeenCalledTimes(1);

    // Apos passar o cooldown, pode recarregar novamente
    nowValue += 20_000;
    const thirdReload = triggerGuardedPageReload('ImportacoesView', {
      storage,
      onReload,
      now: () => nowValue,
    });
    expect(thirdReload).toBe(true);
    expect(onReload).toHaveBeenCalledTimes(2);
  });

  it('nao tenta novamente nem recarrega para erros comuns de execucao', async () => {
    const onReload = vi.fn();
    const importer = vi.fn(async () => {
      throw new Error('Erro de sintaxe interno');
    });

    await expect(
      loadWithRetry(importer, {
        moduleKey: 'OutroModulo',
        retries: 2,
        retryDelayMs: 0,
        storage: createMemoryStorage(),
        onReload,
      })
    ).rejects.toThrow('Erro de sintaxe interno');

    expect(importer).toHaveBeenCalledTimes(1);
    expect(onReload).not.toHaveBeenCalled();
  });
});
