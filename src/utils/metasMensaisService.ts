/**
 * Serviço de Metas Mensais por Fornecedor
 *
 * Modelo de metas no próprio app:
 * - Chave por fornecedor: CNPJ (14 dígitos), CPF (11 dígitos, correspondência exata) ou nome normalizado.
 * - Origem da meta: "Definida" (salva pelo administrador ou importada via planilha) ou "Sugerida" (calculada pela média dos últimos 6 meses fechados).
 * - Importação secundária de planilha (.xlsx / .xls / .csv) aceita colunas livres: Empresa, CNPJ (ou CPF/CNPJ), Meta mensal e Categoria (opcional).
 * - Nunca soma duplicidades de mesmo CNPJ: preserva os candidatos em `duplicidades` para o administrador escolher qual vale.
 * - Sincronização (`mergeMetasFromCloud`) faz merge por fornecedor comparando `updatedAt` de cada registro.
 * - Mantém leitura retrocompatível de campos antigos (ex.: `grupoGerencial`) sem erro e sem perder metas editadas.
 */

import { loadXlsx } from './lazyLibs';
import { parseCurrencyValue } from './excelParser';
import {
  normalizeCpfCnpj,
  formatCpfCnpj,
  normalizeSupplierNameForMatching,
} from './documentNormalization';

export interface MetaCandidate {
  id: string;
  empresa: string;
  cnpjRaw: string;
  cnpj14: string; // 14 dígitos (CNPJ) ou 11 dígitos (CPF) ou '' quando ausente
  categoria: string;
  metaMensal: number | null; // null = Sem meta
  valorRaw: string;
  origemValor: string;
  sheetName?: string;
  rowIndex: number;
}

export interface MetaEntry {
  key: string; // 14 dígitos CNPJ, 11 dígitos CPF ou `NAME:${normalizedName}`
  empresa: string;
  cnpj14: string;
  cnpjFormatted: string;
  categoria: string;
  metaMensal: number | null;
  origemValor: string;
  /** Campo legado mantido apenas para leitura retrocompatível de backups anteriores */
  grupoGerencial?: string;
  vinculoPorNome: boolean;
  selectedCandidateId: string;
  hasDuplicate: boolean;
  duplicateCount: number;
  updatedAt?: number;
}

export interface MetaDuplicateGroup {
  cnpj14: string;
  cnpjFormatted: string;
  selectedCandidateId: string;
  candidates: MetaCandidate[];
  updatedAt?: number;
}

export interface ManualMetaOverride {
  key: string; // 14 dígitos CNPJ, 11 dígitos CPF ou `NAME:${normalizedName}`
  empresa: string;
  cnpj14: string;
  metaMensal: number | null;
  origemValor: string;
  /** Campo legado mantido apenas para leitura retrocompatível de backups anteriores */
  grupoGerencial?: string;
  categoria: string;
  updatedAt: number;
}

export interface MetasMensaisStore {
  version: number;
  updatedAt: number;
  importedFileName?: string;
  importedAt?: string;
  entries: MetaEntry[];
  duplicidades: MetaDuplicateGroup[];
  manualOverrides: Record<string, ManualMetaOverride>;
}

export interface MetaImportPreview {
  fileName: string;
  totalRawRows: number;
  entries: MetaEntry[];
  duplicidades: MetaDuplicateGroup[];
  withMetaCount: number;
  semMetaCount: number;
  semCnpjCount: number;
  duplicidadesCount: number;
  categoriasDetectadas: string[];
  previewRows: MetaCandidate[];
}

export interface ResolvedSupplierMeta {
  metaMensal: number | null;
  origemValor: string;
  categoria: string;
  vinculoPorNome: boolean;
  isManualOverride: boolean;
  isDefined: boolean;
  hasDuplicate: boolean;
  duplicateCount: number;
  sourceEmpresa: string;
  key: string;
}

const STORAGE_KEY = 'painel_fes_metas_mensais_v1';
const STORAGE_BACKUP_KEY = 'painel_fes_metas_mensais_backup_v1';

function createEmptyStore(): MetasMensaisStore {
  return {
    version: 2,
    updatedAt: 0,
    entries: [],
    duplicidades: [],
    manualOverrides: {},
  };
}

function normText(raw: any): string {
  return String(raw ?? '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
}

export function buildSupplierMetaKey(empresa: string, cpfCnpj?: string): {
  key: string;
  docDigits: string;
  docType: 'cnpj' | 'cpf' | 'ug' | '';
  docFormatted: string;
} {
  const doc = normalizeCpfCnpj(cpfCnpj || '');
  if (doc.digits) {
    return {
      key: doc.digits,
      docDigits: doc.digits,
      docType: doc.type,
      docFormatted: doc.formatted,
    };
  }
  const normName = normalizeSupplierNameForMatching(empresa);
  return {
    key: normName ? `NAME:${normName}` : '',
    docDigits: '',
    docType: '',
    docFormatted: '',
  };
}

function isSemMetaValue(valorRaw: any): boolean {
  const nv = normText(valorRaw);
  return (
    nv === '' ||
    nv === '-' ||
    nv === '—' ||
    nv === 'n/i' ||
    nv.includes('nao informado') ||
    nv.includes('sem referencia') ||
    nv.includes('sem meta')
  );
}

function pickDefaultCandidate(candidates: MetaCandidate[]): MetaCandidate {
  const sorted = [...candidates].sort((a, b) => {
    const aHasVal = a.metaMensal !== null && a.metaMensal > 0 ? 0 : 1;
    const bHasVal = b.metaMensal !== null && b.metaMensal > 0 ? 0 : 1;
    if (aHasVal !== bHasVal) return aHasVal - bHasVal;
    return a.rowIndex - b.rowIndex;
  });
  return sorted[0];
}

function candidateToEntry(
  candidate: MetaCandidate,
  hasDuplicate: boolean,
  duplicateCount: number,
  timestamp: number
): MetaEntry {
  const hasDoc = Boolean(candidate.cnpj14);
  const key = hasDoc
    ? candidate.cnpj14
    : `NAME:${normalizeSupplierNameForMatching(candidate.empresa)}`;
  return {
    key,
    empresa: candidate.empresa,
    cnpj14: candidate.cnpj14,
    cnpjFormatted: hasDoc ? formatCpfCnpj(candidate.cnpj14) : '',
    categoria: candidate.categoria,
    metaMensal: candidate.metaMensal,
    origemValor: candidate.metaMensal !== null && candidate.metaMensal > 0 ? 'Definida' : 'Sem meta',
    vinculoPorNome: !hasDoc,
    selectedCandidateId: candidate.id,
    hasDuplicate,
    duplicateCount,
    updatedAt: timestamp,
  };
}

/**
 * Converte matrizes de abas de planilha em prévia estruturada de metas mensais.
 * Aceita colunas livres: Empresa, CNPJ (ou CPF/CNPJ), Meta mensal e Categoria (opcional).
 */
export function parseMetasMatrices(
  sheets: Array<{ sheetName: string; matrix: any[][] }>,
  fileName: string
): MetaImportPreview {
  const allCandidates: MetaCandidate[] = [];
  let globalRowCounter = 0;
  const now = Date.now();

  for (const sheet of sheets) {
    const matrix = sheet.matrix || [];
    if (matrix.length === 0) continue;

    let headerRowIdx = -1;
    let empresaIdx = -1;
    let cnpjIdx = -1;
    let categoriaIdx = -1;
    let valorIdx = -1;

    for (let r = 0; r < Math.min(20, matrix.length); r++) {
      const row = matrix[r] || [];
      let foundEmp = -1;
      let foundCnpj = -1;
      let foundCat = -1;
      let foundVal = -1;

      row.forEach((cell, cIdx) => {
        const n = normText(cell);
        if (!n) return;
        if (
          foundEmp === -1 &&
          (n === 'empresa' ||
            n === 'fornecedor' ||
            n === 'favorecido' ||
            n === 'credor' ||
            n.includes('razao social') ||
            n.includes('nome da empresa') ||
            n.includes('nome do fornecedor'))
        ) {
          foundEmp = cIdx;
        } else if (
          foundCnpj === -1 &&
          (n === 'cnpj' || n === 'cpf' || n.includes('cnpj') || n.includes('cpf'))
        ) {
          foundCnpj = cIdx;
        } else if (
          foundCat === -1 &&
          (n === 'categoria' || n.includes('categor'))
        ) {
          foundCat = cIdx;
        } else if (
          foundVal === -1 &&
          (n.includes('meta mensal') ||
            n === 'meta' ||
            n.includes('valor mensal') ||
            n.includes('faturamento medio') ||
            n.includes('faturamento') ||
            n === 'valor')
        ) {
          foundVal = cIdx;
        }
      });

      const score =
        (foundEmp >= 0 ? 2 : 0) +
        (foundVal >= 0 ? 2 : 0) +
        (foundCnpj >= 0 ? 1 : 0) +
        (foundCat >= 0 ? 1 : 0);

      if (score >= 4) {
        headerRowIdx = r;
        empresaIdx = foundEmp;
        cnpjIdx = foundCnpj;
        categoriaIdx = foundCat;
        valorIdx = foundVal;
        break;
      }
    }

    if (headerRowIdx === -1 || empresaIdx === -1) continue;

    for (let r = headerRowIdx + 1; r < matrix.length; r++) {
      const row = matrix[r] || [];
      if (!row || row.every((cell) => String(cell ?? '').trim() === '')) continue;

      const rawEmpresa = String(row[empresaIdx] ?? '').trim();
      const rawCnpj = cnpjIdx >= 0 ? String(row[cnpjIdx] ?? '').trim() : '';
      const rawCategoria = categoriaIdx >= 0 ? String(row[categoriaIdx] ?? '').trim() : '';
      const rawValorCell = valorIdx >= 0 ? row[valorIdx] : '';
      const rawValorStr = String(rawValorCell ?? '').trim();

      const empNorm = normText(rawEmpresa);
      if (
        !rawEmpresa ||
        empNorm === 'empresa' ||
        empNorm === 'fornecedor' ||
        empNorm.startsWith('total') ||
        empNorm.startsWith('subtotal') ||
        empNorm.includes('total geral') ||
        empNorm.includes('resumo geral')
      ) {
        continue;
      }

      if (!rawCnpj && !rawValorStr) {
        continue;
      }

      const doc = normalizeCpfCnpj(rawCnpj);
      let metaMensal: number | null = null;
      if (!isSemMetaValue(rawValorCell)) {
        const parsed = parseCurrencyValue(rawValorCell);
        if (Number.isFinite(parsed) && parsed > 0) {
          metaMensal = Math.round(parsed * 100) / 100;
        }
      }

      globalRowCounter++;
      allCandidates.push({
        id: `cand_${globalRowCounter}_${doc.digits || 'nodoc'}`,
        empresa: rawEmpresa,
        cnpjRaw: rawCnpj,
        cnpj14: doc.digits,
        categoria: rawCategoria && rawCategoria !== '-' && rawCategoria !== '—' ? rawCategoria : '',
        metaMensal,
        valorRaw: rawValorStr,
        origemValor: metaMensal !== null ? 'Definida' : 'Sem meta',
        sheetName: sheet.sheetName,
        rowIndex: r + 1,
      });
    }
  }

  // Agrupar por documento (CNPJ 14 ou CPF 11) para detectar duplicidades SEM SOMAR.
  const byDoc = new Map<string, MetaCandidate[]>();
  const byNameOnly = new Map<string, MetaCandidate[]>();

  for (const cand of allCandidates) {
    if (cand.cnpj14) {
      const list = byDoc.get(cand.cnpj14) || [];
      list.push(cand);
      byDoc.set(cand.cnpj14, list);
    } else {
      const nameKey = normalizeSupplierNameForMatching(cand.empresa);
      if (!nameKey) continue;
      const list = byNameOnly.get(nameKey) || [];
      list.push(cand);
      byNameOnly.set(nameKey, list);
    }
  }

  const entries: MetaEntry[] = [];
  const duplicidades: MetaDuplicateGroup[] = [];

  for (const [docDigits, cands] of byDoc.entries()) {
    const distinctCands: MetaCandidate[] = [];
    const sigSet = new Set<string>();
    for (const c of cands) {
      const sig = `${normText(c.empresa)}|${c.metaMensal ?? 'NULL'}|${normText(c.categoria)}`;
      if (!sigSet.has(sig)) {
        sigSet.add(sig);
        distinctCands.push(c);
      }
    }

    const best = pickDefaultCandidate(distinctCands);
    const hasDup = distinctCands.length > 1;
    entries.push(candidateToEntry(best, hasDup, distinctCands.length, now));

    if (hasDup) {
      duplicidades.push({
        cnpj14: docDigits,
        cnpjFormatted: formatCpfCnpj(docDigits),
        selectedCandidateId: best.id,
        candidates: distinctCands,
        updatedAt: now,
      });
    }
  }

  for (const [, cands] of byNameOnly.entries()) {
    const best = pickDefaultCandidate(cands);
    entries.push(candidateToEntry(best, false, cands.length, now));
  }

  entries.sort((a, b) => a.empresa.localeCompare(b.empresa, 'pt-BR'));
  duplicidades.sort((a, b) =>
    (a.candidates[0]?.empresa || '').localeCompare(b.candidates[0]?.empresa || '', 'pt-BR')
  );

  const categoriasSet = new Set<string>();
  let withMetaCount = 0;
  let semMetaCount = 0;
  let semCnpjCount = 0;
  for (const e of entries) {
    if (e.categoria) categoriasSet.add(e.categoria);
    if (e.metaMensal !== null && e.metaMensal > 0) withMetaCount++;
    else semMetaCount++;
    if (!e.cnpj14) semCnpjCount++;
  }

  return {
    fileName,
    totalRawRows: allCandidates.length,
    entries,
    duplicidades,
    withMetaCount,
    semMetaCount,
    semCnpjCount,
    duplicidadesCount: duplicidades.length,
    categoriasDetectadas: Array.from(categoriasSet).sort((a, b) => a.localeCompare(b, 'pt-BR')),
    previewRows: allCandidates,
  };
}

/**
 * Lê um arquivo .xlsx / .xls / .csv no navegador e gera a prévia de importação de metas.
 */
export async function parseMetasSpreadsheetFile(file: File): Promise<MetaImportPreview> {
  const XLSX = await loadXlsx();
  const buffer = await file.arrayBuffer();
  const isCsv = /\.(csv|txt|tsv)$/i.test(file.name);
  const workbook = XLSX.read(buffer, {
    type: 'array',
    raw: true,
    ...(isCsv ? { codepage: 65001 } : {}),
  });

  const sheets: Array<{ sheetName: string; matrix: any[][] }> = [];
  for (const sheetName of workbook.SheetNames) {
    const ws = workbook.Sheets[sheetName];
    if (!ws) continue;
    const matrix = XLSX.utils.sheet_to_json<any[]>(ws, {
      header: 1,
      defval: '',
      blankrows: false,
    });
    if (matrix.length > 0) {
      sheets.push({ sheetName, matrix });
    }
  }

  const preview = parseMetasMatrices(sheets, file.name);
  if (preview.entries.length === 0) {
    throw new Error(
      'Nenhuma linha de meta válida foi encontrada. Verifique se a planilha contém as colunas Empresa, CNPJ (ou CPF/CNPJ) e Meta mensal.'
    );
  }
  return preview;
}

function dispatchMetasChanged(): void {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent('finance_metas_mensais_changed'));
  }
}

export function getMetasStore(): MetasMensaisStore {
  if (typeof localStorage === 'undefined') return createEmptyStore();
  try {
    const raw =
      localStorage.getItem(STORAGE_KEY) || localStorage.getItem(STORAGE_BACKUP_KEY);
    if (!raw) return createEmptyStore();
    const parsed = JSON.parse(raw);
    if (!parsed || typeof parsed !== 'object') return createEmptyStore();
    return {
      version: Number(parsed.version || 2),
      updatedAt: Number(parsed.updatedAt || 0),
      importedFileName: parsed.importedFileName || undefined,
      importedAt: parsed.importedAt || undefined,
      entries: Array.isArray(parsed.entries) ? parsed.entries : [],
      duplicidades: Array.isArray(parsed.duplicidades) ? parsed.duplicidades : [],
      manualOverrides:
        parsed.manualOverrides && typeof parsed.manualOverrides === 'object'
          ? parsed.manualOverrides
          : {},
    };
  } catch {
    return createEmptyStore();
  }
}

export function saveMetasStore(store: MetasMensaisStore, silent = false): void {
  if (typeof localStorage === 'undefined') return;
  try {
    const payload = JSON.stringify(store);
    localStorage.setItem(STORAGE_KEY, payload);
    localStorage.setItem(STORAGE_BACKUP_KEY, payload);
  } catch (e) {
    console.warn('Falha ao salvar metas mensais no localStorage:', e);
  }
  if (!silent) {
    dispatchMetasChanged();
  }
}

/**
 * Confirma uma importação de metas de planilha, aplicando as metas como "Definida"
 * e preservando edições manuais mais recentes quando desejado.
 */
export function applyImportedMetasPreview(
  preview: MetaImportPreview,
  options?: { clearManualOverrides?: boolean }
): MetasMensaisStore {
  const current = getMetasStore();
  const now = Date.now();
  const entriesWithTs = preview.entries.map((e) => ({
    ...e,
    origemValor: e.metaMensal !== null && e.metaMensal > 0 ? 'Definida' : 'Sem meta',
    updatedAt: now,
  }));
  const dupsWithTs = preview.duplicidades.map((d) => ({ ...d, updatedAt: now }));

  const next: MetasMensaisStore = {
    version: 2,
    updatedAt: now,
    importedFileName: preview.fileName,
    importedAt: new Date(now).toISOString(),
    entries: entriesWithTs,
    duplicidades: dupsWithTs,
    manualOverrides: options?.clearManualOverrides ? {} : current.manualOverrides || {},
  };
  saveMetasStore(next);
  return next;
}

/**
 * Permite ao Administrador escolher qual registro prevalece para um CNPJ duplicado na planilha importada.
 */
export function selectDuplicateMetaCandidate(
  cnpj14: string,
  candidateId: string
): MetasMensaisStore {
  const store = getMetasStore();
  const dupIdx = store.duplicidades.findIndex((d) => d.cnpj14 === cnpj14);
  if (dupIdx === -1) return store;

  const group = store.duplicidades[dupIdx];
  const chosen = group.candidates.find((c) => c.id === candidateId);
  if (!chosen) return store;

  const now = Date.now();
  const updatedDuplicidades = store.duplicidades.map((d, idx) =>
    idx === dupIdx ? { ...d, selectedCandidateId: chosen.id, updatedAt: now } : d
  );

  const nextEntry = candidateToEntry(chosen, true, group.candidates.length, now);
  const updatedEntries = store.entries.map((e) =>
    e.cnpj14 === cnpj14 ? nextEntry : e
  );

  const nextManual = { ...(store.manualOverrides || {}) };
  if (nextManual[cnpj14]) {
    delete nextManual[cnpj14];
  }

  const next: MetasMensaisStore = {
    ...store,
    updatedAt: now,
    entries: updatedEntries,
    duplicidades: updatedDuplicidades,
    manualOverrides: nextManual,
  };
  saveMetasStore(next);
  return next;
}

/**
 * Define ou remove ("Sem meta") a meta mensal de um fornecedor (somente Admin).
 */
export function upsertManualMetaForSupplier(params: {
  empresa: string;
  cnpj?: string;
  metaMensal: number | null;
  categoria?: string;
  updatedAt?: number;
}): MetasMensaisStore {
  const store = getMetasStore();
  const { key, docDigits } = buildSupplierMetaKey(params.empresa, params.cnpj);
  if (!key) return store;

  const now = typeof params.updatedAt === 'number' ? params.updatedAt : Date.now();
  const cleanMeta =
    params.metaMensal !== null && Number.isFinite(params.metaMensal) && params.metaMensal > 0
      ? Math.round(params.metaMensal * 100) / 100
      : null;

  const override: ManualMetaOverride = {
    key,
    empresa: params.empresa.trim(),
    cnpj14: docDigits,
    metaMensal: cleanMeta,
    origemValor: cleanMeta !== null ? 'Definida' : 'Sem meta',
    categoria: (params.categoria || '').trim(),
    updatedAt: now,
  };

  const next: MetasMensaisStore = {
    ...store,
    updatedAt: Math.max(store.updatedAt || 0, now),
    manualOverrides: {
      ...(store.manualOverrides || {}),
      [key]: override,
    },
  };
  saveMetasStore(next);
  return next;
}

/**
 * Aplica metas definidas em lote (ex.: "Aplicar sugestão aos fornecedores sem meta").
 */
export function batchUpsertManualMetas(
  items: Array<{
    empresa: string;
    cnpj?: string;
    metaMensal: number | null;
    categoria?: string;
  }>
): MetasMensaisStore {
  const store = getMetasStore();
  if (!items || items.length === 0) return store;

  const now = Date.now();
  const nextManual: Record<string, ManualMetaOverride> = {
    ...(store.manualOverrides || {}),
  };

  for (const item of items) {
    const { key, docDigits } = buildSupplierMetaKey(item.empresa, item.cnpj);
    if (!key) continue;
    const cleanMeta =
      item.metaMensal !== null && Number.isFinite(item.metaMensal) && item.metaMensal > 0
        ? Math.round(item.metaMensal * 100) / 100
        : null;
    nextManual[key] = {
      key,
      empresa: item.empresa.trim(),
      cnpj14: docDigits,
      metaMensal: cleanMeta,
      origemValor: cleanMeta !== null ? 'Definida' : 'Sem meta',
      categoria: (item.categoria || '').trim(),
      updatedAt: now,
    };
  }

  const next: MetasMensaisStore = {
    ...store,
    updatedAt: Math.max(store.updatedAt || 0, now),
    manualOverrides: nextManual,
  };
  saveMetasStore(next);
  return next;
}

export function clearManualMetaOverride(key: string): MetasMensaisStore {
  const store = getMetasStore();
  const nextManual = { ...(store.manualOverrides || {}) };
  delete nextManual[key];
  const next: MetasMensaisStore = {
    ...store,
    updatedAt: Date.now(),
    manualOverrides: nextManual,
  };
  saveMetasStore(next);
  return next;
}

/**
 * Mescla puramente dois stores de metas por fornecedor comparando o `updatedAt` de cada chave
 * (o registro mais recente vence por fornecedor, preservando alterações concorrentes em fornecedores distintos).
 */
export function mergeMetasStores(
  local: MetasMensaisStore,
  remote: MetasMensaisStore
): { store: MetasMensaisStore; localHadNewer: boolean } {
  const localStoreTs = Number(local.updatedAt || 0);
  const remoteStoreTs = Number(remote.updatedAt || 0);
  let localHadNewer = false;

  // 1. Merge manualOverrides por chave de fornecedor
  const localOverrides = local.manualOverrides || {};
  const remoteOverrides = remote.manualOverrides || {};
  const mergedOverrides: Record<string, ManualMetaOverride> = {};
  const allOverrideKeys = new Set([
    ...Object.keys(localOverrides),
    ...Object.keys(remoteOverrides),
  ]);

  for (const key of allOverrideKeys) {
    const lOv = localOverrides[key];
    const rOv = remoteOverrides[key];
    if (lOv && !rOv) {
      mergedOverrides[key] = lOv;
      localHadNewer = true;
    } else if (!lOv && rOv) {
      mergedOverrides[key] = rOv;
    } else if (lOv && rOv) {
      const lTs = Number(lOv.updatedAt || localStoreTs || 0);
      const rTs = Number(rOv.updatedAt || remoteStoreTs || 0);
      if (lTs > rTs) {
        mergedOverrides[key] = lOv;
        localHadNewer = true;
      } else {
        mergedOverrides[key] = rOv;
      }
    }
  }

  // 2. Merge entries importadas por chave de fornecedor
  const localEntryMap = new Map<string, MetaEntry>();
  for (const e of local.entries || []) {
    if (e && e.key) localEntryMap.set(e.key, e);
  }
  const remoteEntryMap = new Map<string, MetaEntry>();
  for (const e of remote.entries || []) {
    if (e && e.key) remoteEntryMap.set(e.key, e);
  }

  const mergedEntries: MetaEntry[] = [];
  const allEntryKeys = new Set([...localEntryMap.keys(), ...remoteEntryMap.keys()]);

  for (const key of allEntryKeys) {
    const lEnt = localEntryMap.get(key);
    const rEnt = remoteEntryMap.get(key);
    if (lEnt && !rEnt) {
      mergedEntries.push(lEnt);
      localHadNewer = true;
    } else if (!lEnt && rEnt) {
      mergedEntries.push(rEnt);
    } else if (lEnt && rEnt) {
      const lTs = Number(lEnt.updatedAt || localStoreTs || 0);
      const rTs = Number(rEnt.updatedAt || remoteStoreTs || 0);
      if (lTs > rTs) {
        mergedEntries.push(lEnt);
        localHadNewer = true;
      } else {
        mergedEntries.push(rEnt);
      }
    }
  }
  mergedEntries.sort((a, b) => a.empresa.localeCompare(b.empresa, 'pt-BR'));

  // 3. Merge duplicidades por documento
  const localDupMap = new Map<string, MetaDuplicateGroup>();
  for (const d of local.duplicidades || []) {
    if (d && d.cnpj14) localDupMap.set(d.cnpj14, d);
  }
  const remoteDupMap = new Map<string, MetaDuplicateGroup>();
  for (const d of remote.duplicidades || []) {
    if (d && d.cnpj14) remoteDupMap.set(d.cnpj14, d);
  }
  const mergedDups: MetaDuplicateGroup[] = [];
  const allDupKeys = new Set([...localDupMap.keys(), ...remoteDupMap.keys()]);
  for (const k of allDupKeys) {
    const lDup = localDupMap.get(k);
    const rDup = remoteDupMap.get(k);
    if (lDup && !rDup) {
      mergedDups.push(lDup);
    } else if (!lDup && rDup) {
      mergedDups.push(rDup);
    } else if (lDup && rDup) {
      const lTs = Number(lDup.updatedAt || localStoreTs || 0);
      const rTs = Number(rDup.updatedAt || remoteStoreTs || 0);
      mergedDups.push(lTs > rTs ? lDup : rDup);
    }
  }

  const newestImport =
    localStoreTs > remoteStoreTs && local.importedFileName
      ? { importedFileName: local.importedFileName, importedAt: local.importedAt }
      : {
          importedFileName: remote.importedFileName || local.importedFileName,
          importedAt: remote.importedAt || local.importedAt,
        };

  const maxTs = Math.max(
    localStoreTs,
    remoteStoreTs,
    ...Object.values(mergedOverrides).map((o) => Number(o.updatedAt || 0)),
    ...mergedEntries.map((e) => Number(e.updatedAt || 0))
  );

  return {
    store: {
      version: 2,
      updatedAt: maxTs,
      importedFileName: newestImport.importedFileName,
      importedAt: newestImport.importedAt,
      entries: mergedEntries,
      duplicidades: mergedDups,
      manualOverrides: mergedOverrides,
    },
    localHadNewer,
  };
}

/**
 * Mescla metas vindas da nuvem com as metas locais por fornecedor (usando `updatedAt` de cada registro).
 */
export function mergeMetasFromCloud(
  cloudRaw: string | MetasMensaisStore | null | undefined
): { store: MetasMensaisStore; localHadNewer: boolean } {
  const local = getMetasStore();
  if (!cloudRaw) {
    const hasLocalData =
      local.entries.length > 0 || Object.keys(local.manualOverrides || {}).length > 0;
    return { store: local, localHadNewer: hasLocalData && local.updatedAt > 0 };
  }

  let remote: MetasMensaisStore | null = null;
  try {
    remote = typeof cloudRaw === 'string' ? JSON.parse(cloudRaw) : cloudRaw;
  } catch {
    return { store: local, localHadNewer: local.updatedAt > 0 };
  }

  if (!remote || typeof remote !== 'object') {
    return { store: local, localHadNewer: local.updatedAt > 0 };
  }

  const normalizedRemote: MetasMensaisStore = {
    version: Number(remote.version || 1),
    updatedAt: Number(remote.updatedAt || 0),
    importedFileName: remote.importedFileName,
    importedAt: remote.importedAt,
    entries: Array.isArray(remote.entries) ? remote.entries : [],
    duplicidades: Array.isArray(remote.duplicidades) ? remote.duplicidades : [],
    manualOverrides:
      remote.manualOverrides && typeof remote.manualOverrides === 'object'
        ? remote.manualOverrides
        : {},
  };

  const result = mergeMetasStores(local, normalizedRemote);
  saveMetasStore(result.store, true);
  return result;
}

/**
 * Busca a meta mensal definida para um fornecedor:
 * - CNPJ (14 dígitos): correspondência exata ou raiz de 8 dígitos (quando única).
 * - CPF (11 dígitos): SOMENTE correspondência exata (nunca raiz de 8 dígitos).
 * - Nome normalizado: fallback para fornecedores sem CNPJ/CPF.
 */
export function findMetaForSupplier(
  supplierName: string,
  supplierCnpj?: string,
  providedStore?: MetasMensaisStore
): ResolvedSupplierMeta | null {
  const store = providedStore || getMetasStore();
  const doc = normalizeCpfCnpj(supplierCnpj || '');
  const normName = normalizeSupplierNameForMatching(supplierName);
  const nameKey = normName ? `NAME:${normName}` : '';

  const overrides = store.manualOverrides || {};

  // 1. Verificar overrides manuais (por documento exato ou por nome normalizado)
  if (doc.digits && overrides[doc.digits]) {
    const ov = overrides[doc.digits];
    const baseEntry = store.entries.find((e) => e.cnpj14 === doc.digits);
    return {
      metaMensal: ov.metaMensal,
      origemValor: ov.metaMensal !== null && ov.metaMensal > 0 ? 'Definida' : 'Sem meta',
      categoria: ov.categoria || baseEntry?.categoria || '',
      vinculoPorNome: false,
      isManualOverride: true,
      isDefined: true,
      hasDuplicate: Boolean(baseEntry?.hasDuplicate),
      duplicateCount: baseEntry?.duplicateCount || 1,
      sourceEmpresa: ov.empresa || supplierName,
      key: ov.key,
    };
  }
  if (nameKey && overrides[nameKey]) {
    const ov = overrides[nameKey];
    return {
      metaMensal: ov.metaMensal,
      origemValor: ov.metaMensal !== null && ov.metaMensal > 0 ? 'Definida' : 'Sem meta',
      categoria: ov.categoria || '',
      vinculoPorNome: !doc.digits,
      isManualOverride: true,
      isDefined: true,
      hasDuplicate: false,
      duplicateCount: 1,
      sourceEmpresa: ov.empresa || supplierName,
      key: ov.key,
    };
  }

  // 2. Correspondência nas entradas importadas por documento
  if (doc.digits) {
    const exact = store.entries.find((e) => e.cnpj14 === doc.digits);
    if (exact) {
      return {
        metaMensal: exact.metaMensal,
        origemValor: exact.metaMensal !== null && exact.metaMensal > 0 ? 'Definida' : 'Sem meta',
        categoria: exact.categoria || '',
        vinculoPorNome: false,
        isManualOverride: false,
        isDefined: exact.metaMensal !== null && exact.metaMensal > 0,
        hasDuplicate: exact.hasDuplicate,
        duplicateCount: exact.duplicateCount,
        sourceEmpresa: exact.empresa,
        key: exact.key,
      };
    }

    // 2b. Correspondência por raiz de 8 dígitos SOMENTE para CNPJ (nunca CPF) e se única
    if (doc.type === 'cnpj' && doc.root8) {
      const rootMatches = store.entries.filter(
        (e) => e.cnpj14 && e.cnpj14.length === 14 && e.cnpj14.slice(0, 8) === doc.root8
      );
      if (rootMatches.length === 1) {
        const m = rootMatches[0];
        return {
          metaMensal: m.metaMensal,
          origemValor: m.metaMensal !== null && m.metaMensal > 0 ? 'Definida' : 'Sem meta',
          categoria: m.categoria || '',
          vinculoPorNome: false,
          isManualOverride: false,
          isDefined: m.metaMensal !== null && m.metaMensal > 0,
          hasDuplicate: m.hasDuplicate,
          duplicateCount: m.duplicateCount,
          sourceEmpresa: m.empresa,
          key: m.key,
        };
      }
    }
  }

  // 3. Correspondência por nome normalizado
  if (normName.length >= 4) {
    const exactName = store.entries.find(
      (e) => normalizeSupplierNameForMatching(e.empresa) === normName
    );
    if (exactName) {
      return {
        metaMensal: exactName.metaMensal,
        origemValor:
          exactName.metaMensal !== null && exactName.metaMensal > 0 ? 'Definida' : 'Sem meta',
        categoria: exactName.categoria || '',
        vinculoPorNome: true,
        isManualOverride: false,
        isDefined: exactName.metaMensal !== null && exactName.metaMensal > 0,
        hasDuplicate: exactName.hasDuplicate,
        duplicateCount: exactName.duplicateCount,
        sourceEmpresa: exactName.empresa,
        key: exactName.key,
      };
    }

    const nameOnlyEntries = store.entries.filter((e) => !e.cnpj14);
    for (const e of nameOnlyEntries) {
      const en = normalizeSupplierNameForMatching(e.empresa);
      if (en.length >= 6 && (normName.includes(en) || en.includes(normName))) {
        return {
          metaMensal: e.metaMensal,
          origemValor: e.metaMensal !== null && e.metaMensal > 0 ? 'Definida' : 'Sem meta',
          categoria: e.categoria || '',
          vinculoPorNome: true,
          isManualOverride: false,
          isDefined: e.metaMensal !== null && e.metaMensal > 0,
          hasDuplicate: e.hasDuplicate,
          duplicateCount: e.duplicateCount,
          sourceEmpresa: e.empresa,
          key: e.key,
        };
      }
    }
  }

  return null;
}
