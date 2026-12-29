import {
  CategoryDefinition,
  CategoryMetrics,
  ConsolidatedSupplier,
  FileData,
} from '../types';
import {
  normalizeCpfCnpj,
  normalizeSupplierNameForMatching,
} from './documentNormalization';
import {
  resolveOfficialSupplierDisplayName,
} from './supplierAliasService';
import {
  findInstitutionalCategory,
  hasActiveInstitutionalCategory,
  INSTITUTIONAL_CATEGORY_DEFAULT,
  INSTITUTIONAL_CATEGORY_ID,
  isInstitutionalCategory,
  matchSeededInstitutionalAgency,
} from './institutionalTransfersService';

export {
  findInstitutionalCategory,
  hasActiveInstitutionalCategory,
  INSTITUTIONAL_CATEGORY_DEFAULT,
  INSTITUTIONAL_CATEGORY_ID,
  isInstitutionalCategory,
};

export const COLOR_OPTIONS = [
  { id: 'emerald', name: 'Verde Esmeralda', bg: 'bg-emerald-500' },
  { id: 'blue', name: 'Azul', bg: 'bg-blue-500' },
  { id: 'purple', name: 'Roxo', bg: 'bg-purple-500' },
  { id: 'amber', name: 'Âmbar / Laranja', bg: 'bg-amber-500' },
  { id: 'teal', name: 'Verde Água', bg: 'bg-teal-500' },
  { id: 'rose', name: 'Rosa / Vermelho', bg: 'bg-rose-500' },
  { id: 'indigo', name: 'Índigo', bg: 'bg-indigo-500' },
  { id: 'violet', name: 'Violeta', bg: 'bg-violet-500' },
  { id: 'slate', name: 'Cinza Neutro', bg: 'bg-slate-500' },
];

export const COLOR_MAP: Record<
  string,
  {
    badge: string;
    badgeText: string;
    bgLight: string;
    border: string;
    text: string;
    accent: string;
    borderLeft: string;
  }
> = {
  emerald: {
    badge: 'bg-emerald-500',
    badgeText: 'bg-emerald-100 text-emerald-800 border-emerald-200',
    bgLight: 'bg-emerald-50/50',
    border: 'border-emerald-200',
    text: 'text-emerald-950',
    accent: 'text-emerald-700',
    borderLeft: 'border-l-emerald-500',
  },
  blue: {
    badge: 'bg-blue-500',
    badgeText: 'bg-blue-100 text-blue-800 border-blue-200',
    bgLight: 'bg-blue-50/50',
    border: 'border-blue-200',
    text: 'text-blue-950',
    accent: 'text-blue-700',
    borderLeft: 'border-l-blue-500',
  },
  purple: {
    badge: 'bg-purple-500',
    badgeText: 'bg-purple-100 text-purple-800 border-purple-200',
    bgLight: 'bg-purple-50/50',
    border: 'border-purple-200',
    text: 'text-purple-950',
    accent: 'text-purple-700',
    borderLeft: 'border-l-purple-500',
  },
  amber: {
    badge: 'bg-amber-500',
    badgeText: 'bg-amber-100 text-amber-800 border-amber-200',
    bgLight: 'bg-amber-50/50',
    border: 'border-amber-200',
    text: 'text-amber-950',
    accent: 'text-amber-700',
    borderLeft: 'border-l-amber-500',
  },
  teal: {
    badge: 'bg-teal-500',
    badgeText: 'bg-teal-100 text-teal-800 border-teal-200',
    bgLight: 'bg-teal-50/50',
    border: 'border-teal-200',
    text: 'text-teal-950',
    accent: 'text-teal-700',
    borderLeft: 'border-l-teal-500',
  },
  rose: {
    badge: 'bg-rose-500',
    badgeText: 'bg-rose-100 text-rose-800 border-rose-200',
    bgLight: 'bg-rose-50/50',
    border: 'border-rose-200',
    text: 'text-rose-950',
    accent: 'text-rose-700',
    borderLeft: 'border-l-rose-500',
  },
  indigo: {
    badge: 'bg-indigo-500',
    badgeText: 'bg-indigo-100 text-indigo-800 border-indigo-200',
    bgLight: 'bg-indigo-50/50',
    border: 'border-indigo-200',
    text: 'text-indigo-950',
    accent: 'text-indigo-700',
    borderLeft: 'border-l-indigo-500',
  },
  violet: {
    badge: 'bg-violet-500',
    badgeText: 'bg-violet-100 text-violet-800 border-violet-200',
    bgLight: 'bg-violet-50/50',
    border: 'border-violet-200',
    text: 'text-violet-950',
    accent: 'text-violet-700',
    borderLeft: 'border-l-violet-500',
  },
  slate: {
    badge: 'bg-slate-500',
    badgeText: 'bg-slate-100 text-slate-800 border-slate-200',
    bgLight: 'bg-slate-50/50',
    border: 'border-slate-200',
    text: 'text-slate-900',
    accent: 'text-slate-700',
    borderLeft: 'border-l-slate-400',
  },
};

export const CATEGORY_SYNC_EVENT = 'sigecon_category_sync_event';

let isDispatchingCategorySync = false;

export function subscribeToCategories(callback: () => void): () => void {
  if (typeof window === 'undefined') return () => {};
  const invoke = () => {
    cachedCategories = null;
    cachedOverrides = null;
    cachedAutoCategories = null;
    callback();
  };
  const onSyncEvent = () => invoke();
  const onLegacyEvent = () => {
    if (isDispatchingCategorySync) return;
    invoke();
  };
  window.addEventListener(CATEGORY_SYNC_EVENT, onSyncEvent);
  window.addEventListener('sigecon_categories_changed', onLegacyEvent);
  return () => {
    window.removeEventListener(CATEGORY_SYNC_EVENT, onSyncEvent);
    window.removeEventListener('sigecon_categories_changed', onLegacyEvent);
  };
}

export function notifyCategoriesChanged() {
  if (typeof window !== 'undefined') {
    isDispatchingCategorySync = true;
    try {
      window.dispatchEvent(new CustomEvent(CATEGORY_SYNC_EVENT));
      window.dispatchEvent(new Event('sigecon_categories_changed'));
    } finally {
      isDispatchingCategorySync = false;
    }
  }
}

export const DEFAULT_CATEGORIES: CategoryDefinition[] = [
  {
    id: 'cat_med',
    name: 'Medicamentos, Farmacêuticos e Insumos Terapêuticos',
    color: 'emerald',
    description:
      'Medicamentos, vacinas, soros, soluções, gases medicinais, fórmulas terapêuticas e distribuição gratuita.',
    isDefault: true,
    keywords: [],
  },
  {
    id: 'cat_hosp',
    name: 'Materiais, Insumos e Equipamentos Médico-Hospitalares',
    color: 'blue',
    description:
      'Materiais médico-hospitalares, cirúrgicos, laboratoriais, odontológicos, reagentes, OPME, descartáveis e equipamentos permanentes ou locados.',
    isDefault: true,
    keywords: [],
  },
  {
    id: 'cat_saude',
    name: 'Serviços de Saúde, Assistência Médica e Diagnósticos',
    color: 'purple',
    description:
      'Serviços médicos e hospitalares, cooperativas, plantões, UTI, hemodiálise, exames laboratoriais e de imagem, clínicas, home care e remoção.',
    isDefault: true,
    keywords: [],
  },
  {
    id: 'cat_alim',
    name: 'Alimentação, Nutrição e Hotelaria Hospitalar',
    color: 'rose',
    description:
      'Gêneros alimentícios, refeições prontas, dietas enterais e parenterais, nutrição clínica, copa, cozinha, rouparia e lavanderia hospitalar.',
    isDefault: true,
    keywords: [],
  },
  {
    id: 'cat_eng',
    name: 'Obras, Engenharia, Manutenção e Utilidades',
    color: 'amber',
    description:
      'Obras, reformas, engenharia, manutenção predial e de equipamentos, climatização, energia elétrica, água, esgoto e locação de imóveis.',
    isDefault: true,
    keywords: [],
  },
  {
    id: 'cat_serv',
    name: 'Serviços Terceirizados, Logística, TI e Apoio Administrativo',
    color: 'teal',
    description:
      'Locação de mão de obra, limpeza, vigilância, coleta de resíduos, TI, softwares, telecomunicações, transportes, combustíveis, expediente e consultoria.',
    isDefault: true,
    keywords: [],
  },
  {
    id: 'cat_transf',
    name: 'Convênios, Transferências e Parcerias (Municípios, OS e Filantrópicos)',
    color: 'indigo',
    description:
      'Transferências a municípios, consórcios públicos, organizações sociais (OS), contratos de gestão, fundações e entidades filantrópicas.',
    isDefault: true,
    keywords: [],
  },
  {
    id: 'cat_jud',
    name: 'Demandas Judiciais, Indenizações e Obrigações Legais',
    color: 'violet',
    description:
      'Sentenças e decisões judiciais, bloqueios, indenizações, restituições, despesas de exercícios anteriores, tributos, diárias e encargos.',
    isDefault: true,
    keywords: [],
  },
  INSTITUTIONAL_CATEGORY_DEFAULT,
  {
    id: 'cat_outros',
    name: 'Não Classificados',
    color: 'slate',
    description: 'Fornecedores sem classificação automática por empenho ou pendentes de classificação manual.',
    isDefault: true,
    keywords: [],
  },
];

const CATEGORIES_STORAGE_KEY = 'sigecon_categories_config';
const CATEGORIES_SCHEMA_KEY = 'sigecon_categories_schema_v';
export const CURRENT_CATEGORIES_SCHEMA_VERSION = '3';
const OVERRIDES_STORAGE_KEY = 'sigecon_supplier_category_overrides';
export const OVERRIDES_META_STORAGE_KEY = 'sigecon_supplier_category_overrides_meta';
const AUTO_CATEGORIES_STORAGE_KEY = 'sigecon_supplier_auto_categories';

export interface AutoCategoryEntry {
  categoryId: string;
  reason: string;
  natureza?: string;
  sourceFile?: string;
}

export interface AutoCategorizeResult {
  classifiedKeysCount: number;
  matchedSuppliersCount: number;
  sourceFilesCount: number;
  byCategory: Record<string, number>;
}

export type CategoryResolutionOrigin = 'manual' | 'padrao_sistema' | 'automatica' | 'padrao';

export function normalizeText(text: string): string {
  if (!text) return '';
  return text
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase()
    .trim();
}

let cachedCategories: CategoryDefinition[] | null = null;
let lastCategoriesRaw: string | null = null;

function migrateStoredCategoriesToV2(storedList: CategoryDefinition[]): CategoryDefinition[] {
  const defaultById = new Map(DEFAULT_CATEGORIES.map((c) => [c.id, c]));
  const migrated: CategoryDefinition[] = [];
  const seenIds = new Set<string>();

  for (const cat of storedList) {
    if (!cat || !cat.id) continue;
    const def = defaultById.get(cat.id);
    if (def && cat.isDefault !== false) {
      migrated.push({
        ...cat,
        name: def.name,
        description: def.description,
        color: def.color,
        isDefault: true,
      });
    } else {
      migrated.push(cat);
    }
    seenIds.add(cat.id);
  }

  // Insere novas categorias padrão (cat_transf, cat_jud, etc.) antes de cat_outros
  const missingDefaults = DEFAULT_CATEGORIES.filter((def) => !seenIds.has(def.id));
  if (missingDefaults.length > 0) {
    const outrosIdx = migrated.findIndex((c) => c.id === 'cat_outros');
    if (outrosIdx >= 0) {
      migrated.splice(outrosIdx, 0, ...missingDefaults);
    } else {
      migrated.push(...missingDefaults);
    }
  }

  return migrated;
}

function migrateStoredCategoriesToV3(
  storedList: CategoryDefinition[],
  previousSchemaVersion: string | null
): CategoryDefinition[] {
  // Se vier de v1 ou sem versão, aplica primeiro o ajuste v2; se já estava em v2, preserva 100% as categorias salvas.
  const baseList =
    previousSchemaVersion === '2'
      ? storedList.filter((c) => Boolean(c && c.id)).map((c) => ({ ...c }))
      : migrateStoredCategoriesToV2(storedList);

  const hasInst = baseList.some((c) => isInstitutionalCategory(c));
  if (hasInst) {
    return baseList.map((c) =>
      c.id === INSTITUTIONAL_CATEGORY_ID ? { ...c, isInstitutional: true } : c
    );
  }

  const next = [...baseList];
  const outrosIdx = next.findIndex((c) => c.id === 'cat_outros');
  if (outrosIdx >= 0) {
    next.splice(outrosIdx, 0, { ...INSTITUTIONAL_CATEGORY_DEFAULT });
  } else {
    next.push({ ...INSTITUTIONAL_CATEGORY_DEFAULT });
  }
  return next;
}

/**
 * Migra categorias vindas de um snapshot do Google Drive respeitando exclusões intencionais quando
 * o snapshot remoto já está na versão de esquema atual (v3).
 */
export function migrateCategoriesFromCloudSnapshot(
  storedList: CategoryDefinition[],
  remoteSchemaVersion?: string | null
): CategoryDefinition[] {
  if (!Array.isArray(storedList) || storedList.length === 0) {
    return DEFAULT_CATEGORIES;
  }
  if (remoteSchemaVersion === CURRENT_CATEGORIES_SCHEMA_VERSION) {
    return storedList.map((c) =>
      c && c.id === INSTITUTIONAL_CATEGORY_ID ? { ...c, isInstitutional: true } : c
    );
  }
  return migrateStoredCategoriesToV3(storedList, remoteSchemaVersion || '2');
}

export function getCategoriesSchemaVersion(): string {
  if (typeof localStorage === 'undefined') return CURRENT_CATEGORIES_SCHEMA_VERSION;
  return localStorage.getItem(CATEGORIES_SCHEMA_KEY) || CURRENT_CATEGORIES_SCHEMA_VERSION;
}

export function getCategories(): CategoryDefinition[] {
  if (typeof localStorage === 'undefined') {
    return DEFAULT_CATEGORIES;
  }
  try {
    const stored =
      localStorage.getItem(CATEGORIES_STORAGE_KEY) || localStorage.getItem('sigecon_categories_v1');
    const schemaVersion = localStorage.getItem(CATEGORIES_SCHEMA_KEY);

    if (
      stored === lastCategoriesRaw &&
      cachedCategories !== null &&
      schemaVersion === CURRENT_CATEGORIES_SCHEMA_VERSION
    ) {
      return cachedCategories;
    }

    if (stored) {
      const parsed = JSON.parse(stored);
      if (Array.isArray(parsed) && parsed.length > 0) {
        if (schemaVersion !== CURRENT_CATEGORIES_SCHEMA_VERSION) {
          const migrated = migrateStoredCategoriesToV3(parsed, schemaVersion);
          const str = JSON.stringify(migrated);
          localStorage.setItem(CATEGORIES_STORAGE_KEY, str);
          localStorage.setItem(CATEGORIES_SCHEMA_KEY, CURRENT_CATEGORIES_SCHEMA_VERSION);
          lastCategoriesRaw = str;
          cachedCategories = migrated;
          return migrated;
        }
        const normalized = parsed.map((c: CategoryDefinition) =>
          c && c.id === INSTITUTIONAL_CATEGORY_ID ? { ...c, isInstitutional: true } : c
        );
        lastCategoriesRaw = stored;
        cachedCategories = normalized;
        return normalized;
      }
    }
    localStorage.setItem(CATEGORIES_SCHEMA_KEY, CURRENT_CATEGORIES_SCHEMA_VERSION);
  } catch (err) {
    console.error('Erro ao ler categorias do localStorage:', err);
  }
  cachedCategories = DEFAULT_CATEGORIES;
  return DEFAULT_CATEGORIES;
}

export function saveCategories(categories: CategoryDefinition[]): void {
  cachedCategories = categories;
  if (typeof localStorage === 'undefined') return;
  try {
    const str = JSON.stringify(categories);
    lastCategoriesRaw = str;
    localStorage.setItem(CATEGORIES_STORAGE_KEY, str);
    localStorage.setItem(CATEGORIES_SCHEMA_KEY, CURRENT_CATEGORIES_SCHEMA_VERSION);
    notifyCategoriesChanged();
  } catch (err) {
    console.error('Erro ao salvar categorias no localStorage:', err);
  }
}

let cachedOverrides: Record<string, string> | null = null;
let lastOverridesRaw: string | null = null;

export function getSupplierOverrides(): Record<string, string> {
  if (typeof localStorage === 'undefined') {
    return cachedOverrides || {};
  }
  try {
    const stored = localStorage.getItem(OVERRIDES_STORAGE_KEY);
    if (stored === lastOverridesRaw && cachedOverrides !== null) {
      return cachedOverrides;
    }
    lastOverridesRaw = stored;
    if (stored) {
      cachedOverrides = JSON.parse(stored);
      return cachedOverrides || {};
    }
  } catch (err) {
    console.error('Erro ao ler overrides de fornecedores:', err);
  }
  cachedOverrides = {};
  return {};
}

let cachedOverridesMeta: Record<string, string> | null = null;
let lastOverridesMetaRaw: string | null = null;

export function getSupplierOverridesMeta(): Record<string, string> {
  if (typeof localStorage === 'undefined') {
    return cachedOverridesMeta || {};
  }
  try {
    const stored = localStorage.getItem(OVERRIDES_META_STORAGE_KEY);
    if (stored === lastOverridesMetaRaw && cachedOverridesMeta !== null) {
      return cachedOverridesMeta;
    }
    lastOverridesMetaRaw = stored;
    if (stored) {
      const parsed = JSON.parse(stored);
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
        cachedOverridesMeta = parsed;
        return parsed;
      }
    }
  } catch {
    // ignore
  }
  cachedOverridesMeta = {};
  return {};
}

function persistOverridesWithMeta(
  updatedOverrides: Record<string, string>,
  touchedKeys: string[],
  removedKeys: string[] = []
): void {
  cachedOverrides = updatedOverrides;
  const nowIso = new Date().toISOString();
  const nextMeta = { ...getSupplierOverridesMeta() };
  for (const k of touchedKeys) {
    if (k) nextMeta[k] = nowIso;
  }
  for (const rk of removedKeys) {
    if (rk) nextMeta[rk] = nowIso;
  }
  cachedOverridesMeta = nextMeta;

  if (typeof localStorage !== 'undefined') {
    try {
      const str = JSON.stringify(updatedOverrides);
      const metaStr = JSON.stringify(nextMeta);
      lastOverridesRaw = str;
      lastOverridesMetaRaw = metaStr;
      localStorage.setItem(OVERRIDES_STORAGE_KEY, str);
      localStorage.setItem(OVERRIDES_META_STORAGE_KEY, metaStr);
      notifyCategoriesChanged();
    } catch (err) {
      console.error('Erro ao salvar overrides de fornecedores:', err);
    }
  }
}

/**
 * Mescla classificações manuais vindas do Google Drive por favorecido (chave a chave, prevalece a mais recente).
 */
export function mergeCategoryOverridesFromCloud(
  remoteOverridesInput: Record<string, string> | string | null | undefined,
  remoteMetaInput?: Record<string, string> | string | null
): { merged: Record<string, string>; mergedMeta: Record<string, string>; localHadNewer: boolean } {
  const local = getSupplierOverrides();
  const localMeta = getSupplierOverridesMeta();

  let remote: Record<string, string> = {};
  if (typeof remoteOverridesInput === 'string') {
    try {
      const p = JSON.parse(remoteOverridesInput);
      if (p && typeof p === 'object' && !Array.isArray(p)) remote = p;
    } catch {
      remote = {};
    }
  } else if (remoteOverridesInput && typeof remoteOverridesInput === 'object' && !Array.isArray(remoteOverridesInput)) {
    remote = remoteOverridesInput;
  }

  let remoteMeta: Record<string, string> = {};
  if (typeof remoteMetaInput === 'string') {
    try {
      const p = JSON.parse(remoteMetaInput);
      if (p && typeof p === 'object' && !Array.isArray(p)) remoteMeta = p;
    } catch {
      remoteMeta = {};
    }
  } else if (remoteMetaInput && typeof remoteMetaInput === 'object' && !Array.isArray(remoteMetaInput)) {
    remoteMeta = remoteMetaInput;
  }

  const allKeys = new Set<string>([
    ...Object.keys(remote),
    ...Object.keys(local),
    ...Object.keys(remoteMeta),
    ...Object.keys(localMeta),
  ]);

  const merged: Record<string, string> = {};
  const mergedMeta: Record<string, string> = {};
  let localHadNewer = false;

  for (const key of allKeys) {
    const hasLocalVal = Object.prototype.hasOwnProperty.call(local, key);
    const hasRemoteVal = Object.prototype.hasOwnProperty.call(remote, key);
    const lTime = localMeta[key] ? new Date(localMeta[key]).getTime() || 0 : 0;
    const rTime = remoteMeta[key] ? new Date(remoteMeta[key]).getTime() || 0 : 0;

    if (hasLocalVal && hasRemoteVal) {
      if (lTime > rTime) {
        merged[key] = local[key];
        if (localMeta[key]) mergedMeta[key] = localMeta[key];
        localHadNewer = true;
      } else {
        merged[key] = remote[key];
        if (remoteMeta[key]) mergedMeta[key] = remoteMeta[key];
        else if (localMeta[key]) mergedMeta[key] = localMeta[key];
      }
    } else if (hasLocalVal && !hasRemoteVal) {
      // Se o remoto tiver um timestamp de remoção mais novo que o local, respeita a remoção remota
      if (rTime > lTime && rTime > 0) {
        mergedMeta[key] = remoteMeta[key];
      } else {
        merged[key] = local[key];
        if (localMeta[key]) mergedMeta[key] = localMeta[key];
        localHadNewer = true;
      }
    } else if (!hasLocalVal && hasRemoteVal) {
      // Se o local tiver um timestamp de remoção mais novo que o remoto, respeita a remoção local
      if (lTime > rTime && lTime > 0) {
        mergedMeta[key] = localMeta[key];
        localHadNewer = true;
      } else {
        merged[key] = remote[key];
        if (remoteMeta[key]) mergedMeta[key] = remoteMeta[key];
      }
    } else {
      const latestIso = lTime >= rTime ? localMeta[key] : remoteMeta[key];
      if (latestIso) mergedMeta[key] = latestIso;
    }
  }

  cachedOverrides = merged;
  cachedOverridesMeta = mergedMeta;
  if (typeof localStorage !== 'undefined') {
    try {
      const str = JSON.stringify(merged);
      const metaStr = JSON.stringify(mergedMeta);
      lastOverridesRaw = str;
      lastOverridesMetaRaw = metaStr;
      localStorage.setItem(OVERRIDES_STORAGE_KEY, str);
      localStorage.setItem(OVERRIDES_META_STORAGE_KEY, metaStr);
      notifyCategoriesChanged();
    } catch {
      // ignore quota
    }
  }

  return { merged, mergedMeta, localHadNewer };
}

export function saveSupplierOverride(
  cnpjOrName: string,
  categoryId: string
): Record<string, string> {
  const current = getSupplierOverrides();
  const updated = { ...current, [cnpjOrName]: categoryId };
  persistOverridesWithMeta(updated, [cnpjOrName]);
  return updated;
}

export function saveMultipleSupplierOverrides(
  supplierKeys: string[],
  categoryId: string
): Record<string, string> {
  const current = getSupplierOverrides();
  const updated = { ...current };
  const touched: string[] = [];
  supplierKeys.forEach((key) => {
    if (key) {
      updated[key] = categoryId;
      touched.push(key);
    }
  });
  persistOverridesWithMeta(updated, touched);
  return updated;
}

export type OverrideScope = 'root8' | 'exact14';

/**
 * Salva classificação manual com escopo configurável:
 * - 'root8' (padrão para CNPJ de 14 dígitos): herda para todas as filiais da mesma raiz de 8 dígitos,
 *   exceto filiais que tenham exceção exata em 14 dígitos.
 * - 'exact14': aplica somente ao CNPJ exato de 14 dígitos.
 * - Códigos UG (6+5 dígitos) e CPF (11 dígitos) sempre usam correspondência exata.
 */
export function saveSupplierOverrideWithScope(
  cnpj: string,
  supplierName: string,
  categoryId: string,
  scope: OverrideScope = 'root8'
): Record<string, string> {
  const current = { ...getSupplierOverrides() };
  const touched: string[] = [];
  const removed: string[] = [];
  const doc = normalizeCpfCnpj(
    cnpj && cnpj !== 'N/I' && cnpj !== 'Sem CNPJ' && cnpj !== 'Sem documento' ? cnpj : ''
  );

  if (doc.type === 'cnpj' && doc.digits.length === 14) {
    if (scope === 'root8' && doc.root8) {
      const rootKey = `ROOT8:${doc.root8}`;
      current[rootKey] = categoryId;
      touched.push(rootKey);
      // Remove eventual override exato antigo do mesmo CNPJ para que a raiz prevaleça de forma limpa
      for (const oldKey of [`EXACT:${doc.digits}`, doc.digits, doc.formatted]) {
        if (oldKey && Object.prototype.hasOwnProperty.call(current, oldKey)) {
          delete current[oldKey];
          removed.push(oldKey);
        }
      }
    } else {
      current[`EXACT:${doc.digits}`] = categoryId;
      current[doc.digits] = categoryId;
      touched.push(`EXACT:${doc.digits}`, doc.digits);
    }
  } else if (doc.type === 'ug' && doc.digits) {
    current[`EXACT:${doc.digits}`] = categoryId;
    current[doc.digits] = categoryId;
    touched.push(`EXACT:${doc.digits}`, doc.digits);
  } else if (doc.digits) {
    current[doc.digits] = categoryId;
    touched.push(doc.digits);
  } else if (supplierName) {
    current[supplierName] = categoryId;
    touched.push(supplierName);
  }

  persistOverridesWithMeta(current, touched, removed);
  return current;
}

/**
 * Salva múltiplos overrides em uma única escrita/notificação (evita overhead em lotes grandes, ex.: todas as pessoas físicas).
 */
export function saveSupplierOverridesBatchWithScope(
  items: Array<{ cnpj: string; supplierName: string; categoryId: string; scope?: OverrideScope }>
): Record<string, string> {
  const current = { ...getSupplierOverrides() };
  const touched: string[] = [];
  const removed: string[] = [];

  for (const item of items) {
    const scope = item.scope || 'root8';
    const doc = normalizeCpfCnpj(
      item.cnpj && item.cnpj !== 'N/I' && item.cnpj !== 'Sem CNPJ' && item.cnpj !== 'Sem documento'
        ? item.cnpj
        : ''
    );

    if (doc.type === 'cnpj' && doc.digits.length === 14) {
      if (scope === 'root8' && doc.root8) {
        const rootKey = `ROOT8:${doc.root8}`;
        current[rootKey] = item.categoryId;
        touched.push(rootKey);
        for (const oldKey of [`EXACT:${doc.digits}`, doc.digits, doc.formatted]) {
          if (oldKey && Object.prototype.hasOwnProperty.call(current, oldKey)) {
            delete current[oldKey];
            removed.push(oldKey);
          }
        }
      } else {
        current[`EXACT:${doc.digits}`] = item.categoryId;
        current[doc.digits] = item.categoryId;
        touched.push(`EXACT:${doc.digits}`, doc.digits);
      }
    } else if (doc.type === 'ug' && doc.digits) {
      current[`EXACT:${doc.digits}`] = item.categoryId;
      current[doc.digits] = item.categoryId;
      touched.push(`EXACT:${doc.digits}`, doc.digits);
    } else if (doc.digits) {
      current[doc.digits] = item.categoryId;
      touched.push(doc.digits);
    } else if (item.supplierName) {
      current[item.supplierName] = item.categoryId;
      touched.push(item.supplierName);
    }
  }

  persistOverridesWithMeta(current, touched, removed);
  return current;
}

export function removeSupplierOverride(cnpjOrName: string): Record<string, string> {
  const current = { ...getSupplierOverrides() };
  const removed: string[] = [];
  const del = (k: string) => {
    if (k && Object.prototype.hasOwnProperty.call(current, k)) {
      delete current[k];
      removed.push(k);
    }
  };
  del(cnpjOrName);
  const doc = normalizeCpfCnpj(cnpjOrName);
  if (doc.digits) {
    del(doc.digits);
    del(`EXACT:${doc.digits}`);
    if (doc.formatted) del(doc.formatted);
    if (doc.type === 'cnpj' && doc.root8) {
      del(`ROOT8:${doc.root8}`);
    }
  }
  persistOverridesWithMeta(current, [], removed.length > 0 ? removed : [cnpjOrName]);
  return current;
}

let cachedAutoCategories: Record<string, AutoCategoryEntry> | null = null;
let lastAutoCategoriesRaw: string | null = null;

export function getAutoSupplierCategories(): Record<string, AutoCategoryEntry> {
  if (typeof localStorage === 'undefined') {
    return cachedAutoCategories || {};
  }
  try {
    const stored = localStorage.getItem(AUTO_CATEGORIES_STORAGE_KEY);
    if (stored === lastAutoCategoriesRaw && cachedAutoCategories !== null) {
      return cachedAutoCategories;
    }
    lastAutoCategoriesRaw = stored;
    if (stored) {
      const parsed = JSON.parse(stored);
      if (parsed && typeof parsed === 'object') {
        cachedAutoCategories = parsed;
        return parsed;
      }
    }
  } catch (err) {
    console.error('Erro ao ler classificações automáticas de fornecedores:', err);
  }
  cachedAutoCategories = {};
  return {};
}

export function saveAutoSupplierCategories(
  entries: Record<string, AutoCategoryEntry>,
  silent = false
): void {
  cachedAutoCategories = entries;
  if (typeof localStorage === 'undefined') return;
  try {
    const str = JSON.stringify(entries);
    if (str === lastAutoCategoriesRaw) return;
    lastAutoCategoriesRaw = str;
    localStorage.setItem(AUTO_CATEGORIES_STORAGE_KEY, str);
    if (!silent) {
      notifyCategoriesChanged();
    }
  } catch (err) {
    console.error('Erro ao salvar classificações automáticas de fornecedores:', err);
  }
}

// ============================================================================
// MOTOR DE CLASSIFICAÇÃO AUTOMÁTICA POR NATUREZA DA DESPESA / EMPENHO CÉLULA
// ============================================================================

function parseSimpleCurrency(raw: any): number {
  if (typeof raw === 'number') return Number.isFinite(raw) ? raw : 0;
  if (raw === null || raw === undefined) return 0;
  let str = String(raw).replace(/[R$\s]/g, '').trim();
  if (!str) return 0;
  if (str.includes(',') && str.includes('.')) {
    str =
      str.lastIndexOf(',') > str.lastIndexOf('.')
        ? str.replace(/\./g, '').replace(',', '.')
        : str.replace(/,/g, '');
  } else if (str.includes(',')) {
    str = str.replace(',', '.');
  }
  const n = parseFloat(str);
  return Number.isFinite(n) ? Math.abs(n) : 0;
}

/**
 * Extrai códigos MCASP/SIGEF de natureza da despesa (6 ou 8 dígitos) de um texto livre.
 * Exemplos aceitos: "3.3.90.30.09", "33903009", "3.3.90.39-50", "4.4.90.52",
 * ou dentro de uma célula orçamentária "24131.10.302.0100.238901.33903950.0500".
 */
export function extractNaturezaCodes(rawText: string): string[] {
  if (!rawText) return [];
  const text = String(rawText);
  const found = new Set<string>();

  // 1. Formato pontuado ou com hífen/espaço: 3.3.90.30.09, 3.3.90.39-50, 4.4.90.52
  const dottedRegex = /\b([34])\s*\.\s*([134])\s*\.\s*(\d{2})\s*\.\s*(\d{2})(?:[\s.\-/]+(\d{2}))?\b/g;
  let m: RegExpExecArray | null;
  while ((m = dottedRegex.exec(text)) !== null) {
    const code6 = `${m[1]}${m[2]}${m[3]}${m[4]}`;
    const code8 = m[5] ? `${code6}${m[5]}` : code6;
    found.add(code8);
    if (code8.length === 8) found.add(code6);
  }

  // 2. Formato compacto (6 ou 8 dígitos): 33903009, 33903950, 339030, 449051, 335043, 319011
  const compactRegex = /\b((?:31|33|44)(?:40|41|50|71|90|91)\d{2}(?:\d{2})?)\b/g;
  while ((m = compactRegex.exec(text)) !== null) {
    const code = m[1];
    found.add(code);
    if (code.length === 8) found.add(code.slice(0, 6));
  }

  return Array.from(found);
}

function classifyByKeywords(normalizedText: string): { categoryId: string; reason: string } | null {
  if (!normalizedText) return null;

  const hasAny = (terms: string[]) => terms.some((t) => normalizedText.includes(t));

  // 1. Demandas judiciais / indenizações / tributos
  if (
    hasAny([
      'SENTENCA JUDICIAL',
      'DECISAO JUDICIAL',
      'ORDEM JUDICIAL',
      'DEMANDA JUDICIAL',
      'BLOQUEIO JUDICIAL',
      'SEQUESTRO JUDICIAL',
      'PRECATORIO',
      'INDENIZAC',
      'RESTITUIC',
      'OBRIGACOES TRIBUTARIAS',
      'DIARIAS - CIVIL',
      'DIARIAS CIVIL',
    ])
  ) {
    return { categoryId: 'cat_jud', reason: 'Demanda judicial / obrigação legal' };
  }

  // 2. Convênios, transferências, municípios, OS, consórcios e entidades filantrópicas
  if (
    hasAny([
      'CONTRATO DE GESTAO',
      'ORGANIZACAO SOCIAL',
      'SUBVENCAO SOCIAL',
      'SUBVENCOES SOCIAIS',
      'TRANSFERENCIA A MUNICIPIO',
      'TRANSFERENCIAS A MUNICIPIOS',
      'FUNDO MUNICIPAL DE SAUDE',
      'CONSORCIO PUBLICO',
      'INSTITUICOES PRIVADAS SEM FINS LUCRATIVOS',
      'ENTIDADES SEM FINS LUCRATIVOS',
      'TERMO DE FOMENTO',
      'TERMO DE COLABORACAO',
      'CONVENIO',
      'SANTA CASA',
      'FILANTROPIC',
      'LIGA NORTE RIOGRANDENSE',
      'LIGA CONTRA O CANCER',
      'APAE',
      'PREFEITURA MUNICIPAL',
      'FUNDO A FUNDO',
    ])
  ) {
    return { categoryId: 'cat_transf', reason: 'Convênio / transferência / parceria' };
  }

  // 3. Alimentação, nutrição e hotelaria hospitalar (checar antes de hosp/med para dietas e fórmulas)
  if (
    hasAny([
      'GENEROS DE ALIMENTACAO',
      'GENEROS ALIMENTICIOS',
      'FORNECIMENTO DE ALIMENTACAO',
      'REFEICOES',
      'REFEICAO',
      'DIETA ENTERAL',
      'DIETA PARENTERAL',
      'DIETAS ENTERAIS',
      'FORMULA INFANTIL',
      'FORMULAS INFANTIS',
      'FORMULA NUTRICIONAL',
      'FORMULAS NUTRICIONAIS',
      'NUTRICAO ENTERAL',
      'NUTRICAO CLINICA',
      'NUTRICAO HOSPITALAR',
      'ALIMENTACAO HOSPITALAR',
      'HOTELARIA HOSPITALAR',
      'LAVANDERIA',
      'ROUPARIA',
      'ENXOVAL HOSPITALAR',
      'HORTIFRUTI',
      'PANIFICADORA',
      'RESTAURANTE',
      'SUPLEMENTO ALIMENTAR',
    ])
  ) {
    return { categoryId: 'cat_alim', reason: 'Alimentação / nutrição / hotelaria' };
  }

  // 4. Medicamentos, farmacêuticos e gases medicinais
  if (
    hasAny([
      'MATERIAL FARMACOLOGICO',
      'MEDICAMENT',
      'FARMACOLOGIC',
      'FARMACEUTIC',
      'VACINA',
      'INSULINA',
      'ANTIBIOTIC',
      'ONCOLOGIC',
      'QUIMIOTERAPIC',
      'HEMODERIVAD',
      'IMUNOGLOBULIN',
      'GASES MEDICINAIS',
      'GAS MEDICINAL',
      'OXIGENIO MEDICINAL',
      'OXIGENIO LIQUIDO',
      'AR COMPRIMIDO MEDICINAL',
      'ASSISTENCIA FARMACEUTICA',
      'DISTRIBUICAO GRATUITA',
      'DROGARIA',
      'FARMACIA',
      'SORO FISIOLOGICO',
      'ANESTESICO',
    ])
  ) {
    return { categoryId: 'cat_med', reason: 'Medicamentos / insumos terapêuticos' };
  }

  // 5. Serviços de saúde, assistência médica e diagnósticos
  if (
    hasAny([
      'SERVICOS MEDICO-HOSPITALAR',
      'SERVICOS MEDICO HOSPITALAR',
      'SERVICO MEDICO-HOSPITALAR',
      'SERVICOS MEDICOS',
      'SERVICO MEDICO',
      'SERVICOS HOSPITALARES',
      'PRESTACAO DE SERVICOS DE SAUDE',
      'PRESTACAO DE SERVICOS MEDICOS',
      'ASSISTENCIA MEDICA',
      'ASSISTENCIA A SAUDE',
      'ATENDIMENTO MEDICO',
      'COOPERATIVA MEDICA',
      'COOPERATIVA DOS MEDICOS',
      'COOPMED',
      'PLANTOES',
      'PLANTAO MEDICO',
      'LEITOS DE UTI',
      'TERAPIA INTENSIVA',
      'HEMODIALISE',
      'TERAPIA RENAL',
      'NEFROLOGIA',
      'ANESTESIOLOGIA',
      'EXAMES LABORATORIAIS',
      'ANALISES CLINICAS',
      'DIAGNOSTICO POR IMAGEM',
      'TOMOGRAFIA',
      'RESSONANCIA',
      'ULTRASSONOGRAFIA',
      'RADIOLOGIA',
      'HOME CARE',
      'ATENDIMENTO DOMICILIAR',
      'REMOCAO DE PACIENTES',
      'UTI MOVEL',
      'AMBULANCIA',
      'FISIOTERAPIA',
      'HEMOTERAPIA',
      'BANCO DE SANGUE',
      'OFTALMOLOGIA',
      'CARDIOLOGIA',
      'ORTOPEDIA',
      'CIRURGIA VASCULAR',
      'NEUROCIRURGIA',
      'CLINICA MEDICA',
      'POLICLINICA',
      'SAUDE MENTAL',
    ])
  ) {
    return { categoryId: 'cat_saude', reason: 'Serviços de saúde e assistência médica' };
  }

  // 6. Materiais, insumos e equipamentos médico-hospitalares
  if (
    hasAny([
      'MATERIAL HOSPITALAR',
      'MATERIAIS HOSPITALARES',
      'MEDICO-HOSPITALAR',
      'MEDICO HOSPITALAR',
      'PRODUTOS HOSPITALARES',
      'INSUMOS HOSPITALARES',
      'MATERIAL CIRURGICO',
      'MATERIAIS CIRURGICOS',
      'MATERIAL LABORATORIAL',
      'MATERIAIS LABORATORIAIS',
      'MATERIAL ODONTOLOGICO',
      'REAGENTES',
      'REAGENTE',
      'KIT DIAGNOSTICO',
      'OPME',
      'ORTESE',
      'PROTESE',
      'DESCARTAVEIS HOSPITALARES',
      'EQUIPAMENTO MEDICO',
      'EQUIPAMENTOS MEDICOS',
      'EQUIPAMENTO HOSPITALAR',
      'EQUIPAMENTOS HOSPITALARES',
      'EQUIPAMENTOS E MATERIAL PERMANENTE',
      'APARELHOS, EQUIPAMENTOS',
      'BIOMEDIC',
      'ESTERILIZACAO',
      'CURATIVOS',
      'SERINGA',
      'CATETER',
      'SONDA',
      'STENT',
      'MARCAPASSO',
      'CIRURGICA',
    ])
  ) {
    return { categoryId: 'cat_hosp', reason: 'Materiais e equipamentos médico-hospitalares' };
  }

  // 7. Obras, engenharia, manutenção e utilidades
  if (
    hasAny([
      'OBRAS E INSTALACOES',
      'ENGENHARIA',
      'CONSTRUTORA',
      'REFORMA',
      'MANUTENCAO PREDIAL',
      'MANUTENCAO E CONSERVACAO DE BENS IMOVEIS',
      'MANUTENCAO E CONSERVACAO DE MAQUINAS E EQUIPAMENTOS',
      'MANUTENCAO CORRETIVA',
      'MANUTENCAO PREVENTIVA',
      'MANUTENCAO DE EQUIPAMENTOS',
      'ENGENHARIA CLINICA',
      'CALIBRACAO',
      'AR CONDICIONADO',
      'AR-CONDICIONADO',
      'CLIMATIZACAO',
      'REFRIGERACAO',
      'ELEVADOR',
      'GERADOR',
      'ENERGIA ELETRICA',
      'COSERN',
      'NEOENERGIA',
      'AGUA E ESGOTO',
      'CAERN',
      'LOCACAO DE IMOVEIS',
      'LOCACAO DE IMOVEL',
      'ALUGUEL DE IMOVEL',
      'MATERIAL PARA MANUTENCAO DE BENS IMOVEIS',
      'MATERIAL ELETRICO E ELETRONICO',
      'CONSTRUCAO CIVIL',
    ])
  ) {
    return { categoryId: 'cat_eng', reason: 'Obras, engenharia, manutenção e utilidades' };
  }

  // 8. Serviços terceirizados, logística, TI e apoio administrativo
  if (
    hasAny([
      'LOCACAO DE MAO-DE-OBRA',
      'LOCACAO DE MAO DE OBRA',
      'TERCEIRIZAC',
      'LIMPEZA E CONSERVACAO',
      'HIGIENIZACAO',
      'VIGILANCIA',
      'SEGURANCA PATRIMONIAL',
      'COLETA DE RESIDUOS',
      'RESIDUOS DE SERVICOS DE SAUDE',
      'LIXO HOSPITALAR',
      'TECNOLOGIA DA INFORMACAO',
      'SERVICOS DE TIC',
      'INFORMATICA',
      'SOFTWARE',
      'TELECOMUNICAC',
      'TELEFONIA',
      'INTERNET',
      'LINK DE DADOS',
      'LOCACAO DE VEICULO',
      'LOCACAO DE VEICULOS',
      'COMBUSTIVEIS E LUBRIFICANTES',
      'COMBUSTIVEL',
      'ABASTECIMENTO',
      'TRANSPORTE',
      'LOGISTICA',
      'FRETE',
      'PASSAGENS',
      'MATERIAL DE EXPEDIENTE',
      'MATERIAL DE LIMPEZA',
      'MATERIAL DE COPA',
      'PAPELARIA',
      'SERVICOS GRAFICOS',
      'CORREIOS',
      'CONSULTORIA',
      'ASSESSORIA',
      'PORTARIA',
      'APOIO ADMINISTRATIVO',
      'SEGURO',
    ])
  ) {
    return { categoryId: 'cat_serv', reason: 'Serviços terceirizados, logística, TI e apoio' };
  }

  return null;
}

/**
 * Classifica um fornecedor diretamente pela razão social / nome do credor.
 * Prioriza termos específicos de cada segmento do FES/SESAP e evita falsos positivos
 * (ex.: distingue "Produtos Hospitalares" de "Serviços Hospitalares" e "Laboratório Farmacêutico" de "Laboratório de Análises").
 */
export function classifySupplierByName(
  supplierName: string
): { categoryId: string; reason: string } | null {
  const norm = normalizeText(supplierName || '');
  if (!norm || norm.length < 3) return null;

  // Normaliza separadores para busca segura de palavras e expressões
  const clean = norm.replace(/[^A-Z0-9]+/g, ' ').replace(/\s+/g, ' ').trim();
  const padded = ` ${clean} `;

  const hasPhrase = (terms: string[]) =>
    terms.some((t) => clean.includes(t));
  const hasWord = (words: string[]) =>
    words.some((w) => padded.includes(` ${w} `));
  const hasWordPrefix = (prefixes: string[]) =>
    prefixes.some((p) => padded.includes(` ${p}`));

  // 1. Demandas Judiciais, Indenizações e Obrigações Legais
  if (
    hasPhrase([
      'TRIBUNAL DE JUSTICA',
      'JUSTICA FEDERAL',
      'PODER JUDICIARIO',
      'CONTA JUDICIAL',
      'DEPOSITO JUDICIAL',
      'BLOQUEIO JUDICIAL',
      'ORDEM JUDICIAL',
      'SENTENCA JUDICIAL',
      'DEMANDA JUDICIAL',
      'PRECATORIO',
      'RECEITA FEDERAL',
      'MINISTERIO PUBLICO',
      'DEFENSORIA PUBLICA',
      'PROCURADORIA GERAL',
      'CONSELHO REGIONAL',
      'CONSELHO FEDERAL',
      'TABELIONATO',
      'OFICIO DE NOTAS',
      'CARTORIO',
    ]) ||
    hasWord(['TJRN', 'JFRN', 'INSS', 'FGTS', 'PASEP', 'CREMERN', 'COREN', 'CRFRN'])
  ) {
    return { categoryId: 'cat_jud', reason: 'Nome (Judicial / Obrigação legal)' };
  }

  // 2. Convênios, Transferências e Parcerias (Municípios, OS, Consórcios e Filantrópicos)
  if (
    hasPhrase([
      'FUNDO MUNICIPAL',
      'PREFEITURA MUNICIPAL',
      'PREFEITURA DE',
      'MUNICIPIO DE',
      'SECRETARIA MUNICIPAL',
      'CONSORCIO PUBLICO',
      'CONSORCIO INTERMUNICIPAL',
      'CONSORCIO DE SAUDE',
      'CONSORCIO REGIONAL',
      'FUNDO ESTADUAL',
      'FUNDO NACIONAL',
      'GOVERNO DO ESTADO',
      'UNIVERSIDADE FEDERAL',
      'UNIVERSIDADE DO ESTADO',
      'ORGANIZACAO SOCIAL',
      'SEM FINS LUCRATIVOS',
      'SANTA CASA',
      'LIGA NORTE RIOGRANDENSE',
      'LIGA CONTRA O CANCER',
      'VARELA SANTIAGO',
      'SOCIEDADE BENEFICENTE',
      'HOSPITAL BENEFICENTE',
      'OBRAS SOCIAIS',
      'CRUZ VERMELHA',
      'MATERNIDADE ESCOLA',
      'INSTITUTO DE GESTAO',
      'INSTITUTO SOCIAL',
      'INSTITUTO DE DESENVOLVIMENTO',
      'INSTITUTO FILANTROPICO',
      'ASSOCIACAO DE',
      'ASSOCIACAO DOS',
      'ASSOCIACAO DAS',
      'ASSOCIACAO BENEFICENTE',
      'ASSOCIACAO HOSPITALAR',
      'ASSOCIACAO POTIGUAR',
      'ASSOCIACAO NORTE',
      'FUNDACAO DE',
      'FUNDACAO HOSPITALAR',
      'FUNDACAO ESTADUAL',
      'FUNDACAO MUNICIPAL',
      'FUNDACAO NACIONAL',
      'FUNDACAO UNIVERSITARIA',
      'FUNDACAO DE APOIO',
      'FUNDACAO NORTE',
    ]) ||
    hasWord([
      'PREFEITURA',
      'APAE',
      'EBSERH',
      'UFRN',
      'UERN',
      'IFRN',
      'FIOCRUZ',
      'BUTANTAN',
      'FUNED',
      'LAFEPE',
      'FUNPEC',
      'FUNDACAO',
      'ASSOCIACAO',
      'CONSORCIO',
    ]) ||
    hasWordPrefix(['FILANTROPIC', 'BENEFICENT'])
  ) {
    return { categoryId: 'cat_transf', reason: 'Nome (Convênio / Transferência / Parceria)' };
  }

  // 3. Alimentação, Nutrição e Hotelaria Hospitalar (antes de med/hosp para capturar NutriMed, NutriHosp, Lavanderia Hospitalar)
  if (
    hasPhrase([
      'GENEROS ALIMENTICIOS',
      'FORNECIMENTO DE ALIMENTACAO',
      'ALIMENTACAO HOSPITALAR',
      'NUTRICAO ENTERAL',
      'NUTRICAO PARENTERAL',
      'NUTRICAO CLINICA',
      'NUTRICAO HOSPITALAR',
      'DIETA ENTERAL',
      'DIETAS ENTERAIS',
      'FORMULA INFANTIL',
      'FORMULAS INFANTIS',
      'HOTELARIA HOSPITALAR',
      'ENXOVAL HOSPITALAR',
      'ROUPARIA HOSPITALAR',
      'TEXTIL HOSPITALAR',
      'AGUA MINERAL',
      'SUPLEMENTO ALIMENTAR',
      'PRODUTOS ALIMENTICIOS',
      'COMERCIO DE ALIMENTOS',
      'DISTRIBUIDORA DE ALIMENTOS',
    ]) ||
    hasWord([
      'ALIMENTOS',
      'ALIMENTO',
      'ALIMENTACAO',
      'REFEICOES',
      'REFEICAO',
      'NUTRICAO',
      'NUTRICIONAL',
      'DIETAS',
      'DIETA',
      'RESTAURANTE',
      'PANIFICADORA',
      'PADARIA',
      'HORTIFRUTI',
      'FRIGORIFICO',
      'LATICINIOS',
      'SUPERMERCADO',
      'MERCADINHO',
      'ATACADAO',
      'ATACAREJO',
      'CATERING',
      'LAVANDERIA',
      'ROUPARIA',
      'HOTELARIA',
      'ENXOVAL',
      'COLCHOARIA',
      'GASTRONOMIA',
      'COZINHA',
    ]) ||
    hasWordPrefix([
      'ALIMENTIC',
      'NUTRI',
      'REFEIC',
      'LAVANDER',
      'GASTRONOM',
      'PANIFICAD',
      'HORTIFRUT',
    ])
  ) {
    return { categoryId: 'cat_alim', reason: 'Nome (Alimentação / Nutrição / Hotelaria)' };
  }

  // 4. Medicamentos, Farmacêuticos e Gases Medicinais
  // (inclui grandes laboratórios farmacêuticos, distribuidoras de medicamentos e fornecedores de gases medicinais)
  if (
    hasPhrase([
      'GASES MEDICINAIS',
      'GAS MEDICINAL',
      'OXIGENIO MEDICINAL',
      'WHITE MARTINS',
      'AIR LIQUIDE',
      'INDUSTRIA BRASILEIRA DE GASES',
      'FRESENIUS KABI',
      'HALEX ISTAR',
      'UNIAO QUIMICA',
      'PRATI DONADUZZI',
      'NEO QUIMICA',
      'LABORATORIO FARMACEUTICO',
      'LABORATORIOS FARMACEUTICOS',
      'LABORATORIO TEUTO',
      'QUIMICA FARMACEUTICA',
      'PRODUTOS FARMACEUTICOS',
      'INSUMOS FARMACEUTICOS',
      'DISTRIBUIDORA DE MEDICAMENTOS',
      'COMERCIO DE MEDICAMENTOS',
      'ATACADISTA DE MEDICAMENTOS',
      'ASSISTENCIA FARMACEUTICA',
      'SORO FISIOLOGICO',
      'SANTA CRUZ DISTRIBUIDORA',
      'EXPRESSA DISTRIBUIDORA',
    ]) ||
    hasWord([
      'MEDICAMENTOS',
      'MEDICAMENTO',
      'FARMACIA',
      'FARMACIAS',
      'DROGARIA',
      'DROGARIAS',
      'FARMA',
      'FARMACEUTICA',
      'FARMACEUTICO',
      'FARMACEUTICOS',
      'FARMACOLOGICO',
      'VACINAS',
      'VACINA',
      'OXIGENIO',
      'OXIMED',
      'CARBOGAS',
      'LINDE',
      'MESSER',
      'CRISTALIA',
      'EUROFARMA',
      'EMS',
      'NOVARTIS',
      'SANOFI',
      'PFIZER',
      'BAYER',
      'ASTRAZENECA',
      'GLAXOSMITHKLINE',
      'GSK',
      'HYPERA',
      'BLAU',
      'GEOLAB',
      'CIMED',
      'NATULAB',
      'HYPOFARMA',
      'FARMACE',
      'TEUTO',
      'NOVAFARMA',
      'DIMEBRAS',
      'PROFARMA',
      'PANPHARMA',
      'BIOLAB',
      'ACHE',
      'LIBBS',
      'MYLAN',
      'SANDOZ',
      'TAKEDA',
      'JANSSEN',
      'MERCK',
      'MSD',
      'ABBVIE',
      'AMGEN',
      'BOEHRINGER',
      'LILLY',
      'SERVIER',
      'ASTELLAS',
      'BRAINFARMA',
      'HIPOLABOR',
      'SAMTEC',
      'SANOBIOL',
    ]) ||
    // Radicais como BIOFARMA, MULTIFARMA, POTIGUARFARMA, MEDFARMA, DROGAMED, ONCOFARMA, etc.
    /(?:FARMA|DROGA|MEDICAMENT|FARMAC|HEMODERIVAD|IMUNOGLOBULIN|IMUNOBIOLOG|OXIGEN)/.test(clean)
  ) {
    return { categoryId: 'cat_med', reason: 'Nome (Medicamentos / Farmacêutico / Gases)' };
  }

  // 5. Materiais, Insumos e Equipamentos Médico-Hospitalares — checado antes de Serviços de Saúde
  // para nomes comerciais de suprimentos/equipamentos (ex.: "Comércio de Produtos Hospitalares", "Cirúrgica", "Equipamentos Médicos")
  const isSupplyOrEquipmentVendor =
    hasPhrase([
      'PRODUTOS HOSPITALARES',
      'MATERIAL HOSPITALAR',
      'MATERIAIS HOSPITALARES',
      'INSUMOS HOSPITALARES',
      'ARTIGOS HOSPITALARES',
      'PRODUTOS MEDICOS',
      'MATERIAL MEDICO',
      'MATERIAIS MEDICOS',
      'ARTIGOS MEDICOS',
      'PRODUTOS CIRURGICOS',
      'MATERIAL CIRURGICO',
      'MATERIAIS CIRURGICOS',
      'ARTIGOS CIRURGICOS',
      'PRODUTOS ODONTOLOGICOS',
      'MATERIAL ODONTOLOGICO',
      'MATERIAIS ODONTOLOGICOS',
      'PRODUTOS LABORATORIAIS',
      'MATERIAL LABORATORIAL',
      'MATERIAIS LABORATORIAIS',
      'PRODUTOS PARA SAUDE',
      'INSUMOS PARA SAUDE',
      'PRODUTOS DE SAUDE',
      'EQUIPAMENTOS MEDICOS',
      'EQUIPAMENTO MEDICO',
      'EQUIPAMENTOS HOSPITALARES',
      'EQUIPAMENTO HOSPITALAR',
      'EQUIPAMENTOS ODONTOLOGICOS',
      'EQUIPAMENTOS LABORATORIAIS',
      'APARELHOS MEDICOS',
      'APARELHOS HOSPITALARES',
      'MEDICO HOSPITALAR',
      'MEDICO HOSPITALARES',
      'ODONTO HOSPITALAR',
      'ODONTO MEDICO',
      'ORTESES E PROTESES',
      'MATERIAIS DESCARTAVEIS',
      'DESCARTAVEIS HOSPITALARES',
      'B BRAUN',
      'BECTON DICKINSON',
      'BOSTON SCIENTIFIC',
      'GE HEALTHCARE',
      'PHILIPS MEDICAL',
      'SIEMENS HEALTHCARE',
      'ROCHE DIAGNOSTICA',
      'ABBOTT DIAGNOSTICOS',
    ]) ||
    hasWord([
      'CIRURGICA',
      'CIRURGICO',
      'CIRURGICOS',
      'OPME',
      'ORTESE',
      'ORTESES',
      'PROTESE',
      'PROTESES',
      'IMPLANTES',
      'IMPLANTE',
      'REAGENTES',
      'REAGENTE',
      'DENTAL',
      'DENTARIA',
      'DENTARIO',
      'ORTOPEDICOS',
      'ORTOPEDICO',
      'DESCARTAVEIS',
      'CURATIVOS',
      'ESTERILIZACAO',
      'INSTRUMENTAL',
      'BIOSSEGURANCA',
      'MAGNAMED',
      'DRAGER',
      'MINDRAY',
      'MEDTRONIC',
      'STRYKER',
      'BAXTER',
      'NIPRO',
      'DESCARPACK',
      'CREMER',
      'MEDLINE',
      'BIOMERIEUX',
      'MEDHOSP',
      'HOSPMED',
      'BIOHOSP',
      'ODONTOMED',
      'BIOMEDICAL',
      'HEALTHCARE',
      'MEDICAL',
      'MEDTECH',
    ]) ||
    // Comércio/Distribuidora/Indústria/Importação associada a termos médicos/hospitalares/laboratoriais
    ((hasWord([
      'COMERCIO',
      'COMERCIAL',
      'DISTRIBUIDORA',
      'DISTRIBUICAO',
      'IMPORTACAO',
      'IMPORTADORA',
      'INDUSTRIA',
      'ATACADISTA',
      'REPRESENTACOES',
      'EQUIPAMENTOS',
      'EQUIPAMENTO',
      'MATERIAIS',
      'MATERIAL',
      'PRODUTOS',
      'INSUMOS',
      'ARTIGOS',
    ]) ||
      hasWordPrefix(['DISTRIBUID', 'IMPORTAD', 'EQUIPAMENT'])) &&
      (hasWord([
        'HOSPITALAR',
        'HOSPITALARES',
        'MEDICA',
        'MEDICO',
        'MEDICOS',
        'LABORATORIAL',
        'LABORATORIAIS',
        'ODONTOLOGICA',
        'ODONTOLOGICO',
        'ODONTOLOGICOS',
        'DIAGNOSTICO',
        'DIAGNOSTICOS',
        'SAUDE',
        'MED',
        'HOSP',
      ]) ||
        hasWordPrefix(['HOSPITALAR', 'BIOMEDIC', 'ODONTO', 'LABORATORI', 'DIAGNOSTIC'])));

  if (isSupplyOrEquipmentVendor) {
    return { categoryId: 'cat_hosp', reason: 'Nome (Materiais / Equipamentos Hospitalares)' };
  }

  // 6. Serviços de Saúde, Assistência Médica e Diagnósticos
  if (
    hasPhrase([
      'SERVICOS MEDICO',
      'SERVICO MEDICO',
      'SERVICOS HOSPITALAR',
      'SERVICO HOSPITALAR',
      'SERVICOS DE SAUDE',
      'SERVICO DE SAUDE',
      'ASSISTENCIA MEDICA',
      'ASSISTENCIA A SAUDE',
      'ATENDIMENTO MEDICO',
      'ATENDIMENTO DOMICILIAR',
      'COOPERATIVA MEDICA',
      'COOPERATIVA DOS MEDICOS',
      'COOPERATIVA DE MEDICOS',
      'COOPERATIVA DE ANESTESIOLOG',
      'COOPERATIVA DE ENFERMAGEM',
      'COOPERATIVA DE SAUDE',
      'COOPERATIVA DE TRABALHO MEDICO',
      'HOME CARE',
      'UTI MOVEL',
      'TERAPIA INTENSIVA',
      'TERAPIA RENAL',
      'ANALISES CLINICAS',
      'DIAGNOSTICO POR IMAGEM',
      'DIAGNOSTICOS POR IMAGEM',
      'CLINICA DE IMAGEM',
      'CENTRO DE IMAGEM',
      'CENTRO MEDICO',
      'CENTRO DE DIAGNOSTICO',
      'CENTRO DE HEMODIALISE',
      'CENTRO DE ONCOLOGIA',
      'CENTRO DE OFTALMOLOGIA',
      'BANCO DE SANGUE',
      'CASA DE SAUDE',
      'PRONTO SOCORRO',
      'SAUDE MENTAL',
      'REMOCAO DE PACIENTES',
      'TRANSPORTE DE PACIENTES',
      'MEDICOS ASSOCIADOS',
      'INSTITUTO DE RADIOLOGIA',
      'INSTITUTO DE OLHOS',
      'INSTITUTO DO CORACAO',
      'INSTITUTO DE HEMODIALISE',
      'INSTITUTO DE NEFROLOGIA',
      'INSTITUTO DE ORTOPEDIA',
      'INSTITUTO DE ONCOLOGIA',
      'INSTITUTO DE DIAGNOSTICO',
      'INSTITUTO DE MEDICINA',
      'DNA CENTER',
      'HOSPITAL DO CORACAO',
      'HOSPITAL SAO LUCAS',
      'HOSPITAL PROMATER',
      'HOSPITAL WILSON ROSADO',
      'HOSPITAL MEMORIAL',
      'HOSPITAL RIO GRANDE',
    ]) ||
    hasWord([
      'CLINICA',
      'CLINICAS',
      'POLICLINICA',
      'HOSPITAL',
      'MATERNIDADE',
      'LABORATORIO',
      'LABORATORIOS',
      'COOPMED',
      'COOPANEST',
      'COOPCLIN',
      'HEMODIALISE',
      'DIALISE',
      'NEFROLOGIA',
      'ANESTESIOLOGIA',
      'ANESTESIA',
      'RADIOLOGIA',
      'TOMOGRAFIA',
      'RESSONANCIA',
      'ULTRASSONOGRAFIA',
      'ULTRASSOM',
      'CARDIOLOGIA',
      'HEMODINAMICA',
      'OFTALMOLOGIA',
      'ORTOPEDIA',
      'TRAUMATOLOGIA',
      'NEUROCIRURGIA',
      'NEUROLOGIA',
      'ONCOLOGIA',
      'RADIOTERAPIA',
      'QUIMIOTERAPIA',
      'FISIOTERAPIA',
      'FONOAUDIOLOGIA',
      'PSICOLOGIA',
      'PSIQUIATRIA',
      'HEMOTERAPIA',
      'PATOLOGIA',
      'CITOLOGIA',
      'ENDOSCOPIA',
      'AMBULANCIA',
      'AMBULANCIAS',
      'MEDICINA',
      'ENFERMAGEM',
      'PEDIATRIA',
      'GINECOLOGIA',
      'OBSTETRICIA',
      'UROLOGIA',
      'DERMATOLOGIA',
      'OTORRINOLARINGOLOGIA',
      'GASTROENTEROLOGIA',
      'ANGIOLOGIA',
      'REABILITACAO',
      'UNIMED',
      'HAPVIDA',
      'DASA',
      'SABIN',
      'MEDICOS',
    ]) ||
    hasWordPrefix([
      'CLINIC',
      'POLICLIN',
      'ANESTESI',
      'HEMODIALIS',
      'NEFROLOG',
      'RADIOLOG',
      'CARDIOLOG',
      'OFTALMOL',
      'NEUROCIRURG',
      'FISIOTERAP',
      'HEMOTERAP',
      'PATOLOG',
      'ONCOLOG',
      'COOPMED',
      'LABCLIN',
    ])
  ) {
    return { categoryId: 'cat_saude', reason: 'Nome (Serviços de Saúde / Assistência Médica)' };
  }

  // Fallback hospitalar genérico (ex.: "POTIGUAR HOSPITALAR LTDA", "NORTE BIOMEDICA")
  if (
    hasWord(['HOSPITALAR', 'HOSPITALARES', 'HOSP', 'BIOMEDICA', 'BIOMEDICO']) ||
    /(?:HOSP|BIOMED|MEDTEC|SURGIC|ORTHO)/.test(clean)
  ) {
    return { categoryId: 'cat_hosp', reason: 'Nome (Materiais / Equipamentos Hospitalares)' };
  }

  // 7. Obras, Engenharia, Manutenção e Utilidades
  if (
    hasPhrase([
      'ENGENHARIA CLINICA',
      'CONSTRUCAO CIVIL',
      'OBRAS E INSTALACOES',
      'AR CONDICIONADO',
      'ENERGIA ELETRICA',
      'AGUA E ESGOTO',
      'MATERIAL DE CONSTRUCAO',
      'MATERIAIS DE CONSTRUCAO',
      'MATERIAL ELETRICO',
      'MATERIAIS ELETRICOS',
      'FERRO E ACO',
      'MANUTENCAO PREDIAL',
      'MANUTENCAO DE EQUIPAMENTOS',
      'LOCACAO DE IMOVEIS',
      'LOCACAO DE IMOVEL',
      'ATLAS SCHINDLER',
      'TK ELEVADORES',
      'ENERGIA SOLAR',
    ]) ||
    hasWord([
      'ENGENHARIA',
      'CONSTRUTORA',
      'CONSTRUCOES',
      'CONSTRUCAO',
      'EMPREENDIMENTOS',
      'ARQUITETURA',
      'INCORPORADORA',
      'INFRAESTRUTURA',
      'PAVIMENTACAO',
      'TERRAPLENAGEM',
      'OBRAS',
      'REFORMAS',
      'REFORMA',
      'MANUTENCAO',
      'CALIBRACAO',
      'METROLOGIA',
      'CLIMATIZACAO',
      'REFRIGERACAO',
      'ELEVADORES',
      'ELEVADOR',
      'OTIS',
      'THYSSENKRUPP',
      'GERADORES',
      'GERADOR',
      'ELETRICA',
      'ELETRICO',
      'ELETRICOS',
      'ELETROMECANICA',
      'ELETROTECNICA',
      'HIDRAULICA',
      'FERRAGENS',
      'MADEIREIRA',
      'TINTAS',
      'VIDRACARIA',
      'SERRALHARIA',
      'MARCENARIA',
      'IMOBILIARIA',
      'CONDOMINIO',
      'COSERN',
      'NEOENERGIA',
      'CAERN',
      'POTIGAS',
      'ENERGIA',
      'AUTOMACAO',
      'PREDIAL',
    ]) ||
    hasWordPrefix([
      'ENGENHAR',
      'CONSTRUT',
      'CLIMATIZ',
      'REFRIGER',
      'ELETROMEC',
      'ELETROTEC',
      'IMOBILIAR',
      'FOTOVOLT',
    ])
  ) {
    return { categoryId: 'cat_eng', reason: 'Nome (Obras / Engenharia / Manutenção / Utilidades)' };
  }

  // 8. Serviços Terceirizados, Logística, TI e Apoio Administrativo
  if (
    hasPhrase([
      'LIMPEZA E CONSERVACAO',
      'MAO DE OBRA',
      'RECURSOS HUMANOS',
      'SEGURANCA PATRIMONIAL',
      'SEGURANCA PRIVADA',
      'SEGURANCA ELETRONICA',
      'CONTROLE DE PRAGAS',
      'LOCACAO DE VEICULOS',
      'LOCACAO DE VEICULO',
      'RENT A CAR',
      'POSTO DE COMBUSTIVEL',
      'POSTO DE COMBUSTIVEIS',
      'POSTO DE GASOLINA',
      'POSTO DE ABASTECIMENTO',
      'AUTO POSTO',
      'DERIVADOS DE PETROLEO',
      'AUTO PECAS',
      'OFICINA MECANICA',
      'TICKET LOG',
      'PRIME BENEFICIOS',
      'LINK CARD',
      'TECNOLOGIA DA INFORMACAO',
      'PROCESSAMENTO DE DADOS',
      'CABO TELECOM',
      'CORREIOS E TELEGRAFOS',
      'COLETA DE RESIDUOS',
      'GESTAO DE RESIDUOS',
      'GESTAO AMBIENTAL',
      'SOLUCOES AMBIENTAIS',
      'MATERIAL DE EXPEDIENTE',
      'MATERIAL DE ESCRITORIO',
      'COMERCIO DE MOVEIS',
      'SERVICOS GERAIS',
      'SERVICOS ADMINISTRATIVOS',
      'SERVICOS TERCEIRIZADOS',
      'APOIO ADMINISTRATIVO',
      'CORRETORA DE SEGUROS',
      'PLANO FUNERARIO',
      'PASSAGENS AEREAS',
    ]) ||
    hasWord([
      'LIMPEZA',
      'CONSERVACAO',
      'HIGIENIZACAO',
      'ASSEIO',
      'DEDETIZACAO',
      'VIGILANCIA',
      'PORTARIA',
      'TERCEIRIZACAO',
      'TERCEIRIZADOS',
      'LOCADORA',
      'LOCALIZA',
      'MOVIDA',
      'UNIDAS',
      'VEICULOS',
      'AUTOMOVEIS',
      'AUTOPECAS',
      'AUTOPOSTO',
      'PNEUS',
      'COMBUSTIVEIS',
      'COMBUSTIVEL',
      'PETROLEO',
      'PETROBRAS',
      'VIBRA',
      'RAIZEN',
      'IPIRANGA',
      'TRIVALE',
      'TRANSPORTE',
      'TRANSPORTES',
      'TRANSPORTADORA',
      'LOGISTICA',
      'CARGAS',
      'FRETE',
      'MUDANCAS',
      'VIAGENS',
      'TURISMO',
      'RESIDUOS',
      'AMBIENTAL',
      'RECICLAGEM',
      'INFORMATICA',
      'TECNOLOGIA',
      'SISTEMAS',
      'SOFTWARE',
      'COMPUTACAO',
      'COMPUTADORES',
      'TELECOM',
      'TELECOMUNICACOES',
      'TELEFONIA',
      'CLARO',
      'VIVO',
      'TIM',
      'BRISANET',
      'ALARES',
      'INTERNET',
      'PROVEDOR',
      'OUTSOURCING',
      'COPIADORA',
      'REPROGRAFIA',
      'IMPRESSAO',
      'GRAFICA',
      'EDITORA',
      'PUBLICIDADE',
      'PROPAGANDA',
      'MARKETING',
      'EVENTOS',
      'PAPELARIA',
      'EXPEDIENTE',
      'MOVEIS',
      'MOBILIARIO',
      'CORREIOS',
      'CONSULTORIA',
      'ASSESSORIA',
      'AUDITORIA',
      'CONTABILIDADE',
      'ADVOCACIA',
      'SEGUROS',
      'SEGURADORA',
      'FUNERARIA',
      'ESTACIONAMENTO',
      'CHAVEIRO',
    ]) ||
    hasWordPrefix([
      'TERCEIRIZ',
      'VIGILANC',
      'HIGIENIZ',
      'DEDETIZ',
      'TRANSPORT',
      'LOGISTIC',
      'INFORMAT',
      'TELECOM',
      'TELEFON',
      'PAPELAR',
      'CONSULTOR',
      'ASSESSOR',
      'SEGURAD',
      'FUNERAR',
      'COMBUSTIV',
      'LOCADOR',
    ])
  ) {
    return { categoryId: 'cat_serv', reason: 'Nome (Terceirizados / Logística / TI / Apoio)' };
  }

  return null;
}

/**
 * Classifica um único registro/texto de empenho (código MCASP + descrição + histórico + nome do fornecedor).
 */
export function classifySingleEmpenhoSignal(params: {
  naturezaText?: string;
  historicoText?: string;
  supplierName?: string;
}): { categoryId: string; reason: string } | null {
  const natNorm = normalizeText(params.naturezaText || '');
  const histNorm = normalizeText(params.historicoText || '');
  const nameNorm = normalizeText(params.supplierName || '');
  const combinedEmpenho = `${natNorm} ${histNorm}`.trim();
  const codes = extractNaturezaCodes(combinedEmpenho);

  // 1. Códigos de subelemento (8 dígitos) com correspondência direta
  for (const code of codes) {
    if (code.length !== 8) continue;

    // 339030.xx (Material de Consumo)
    if (code === '33903009') {
      return { categoryId: 'cat_med', reason: 'Natureza 3.3.90.30.09 (Material Farmacológico)' };
    }
    if (code === '33903004') {
      // Gás e materiais engarrafados — se cozinha/GLP sem menção medicinal, alimentação/eng; se medicinal/oxigênio, cat_med
      if (combinedEmpenho.includes('COZINHA') || combinedEmpenho.includes('GLP')) {
        return { categoryId: 'cat_alim', reason: 'Natureza 3.3.90.30.04 (Gás de Cozinha/GLP)' };
      }
      return { categoryId: 'cat_med', reason: 'Natureza 3.3.90.30.04 (Gases Medicinais)' };
    }
    if (code === '33903007') {
      return { categoryId: 'cat_alim', reason: 'Natureza 3.3.90.30.07 (Gêneros de Alimentação)' };
    }
    if (code === '33903036' || code === '33903035' || code === '33903010' || code === '33903011') {
      return {
        categoryId: 'cat_hosp',
        reason: `Natureza ${code.slice(0, 1)}.${code.slice(1, 2)}.${code.slice(2, 4)}.${code.slice(4, 6)}.${code.slice(6, 8)} (Material Hospitalar/Laboratorial)`,
      };
    }
    if (code === '33903024' || code === '33903025' || code === '33903026' || code === '33903042') {
      return { categoryId: 'cat_eng', reason: `Natureza ${code} (Manutenção/Elétrica/Obras)` };
    }
    if (
      code === '33903001' ||
      code === '33903016' ||
      code === '33903017' ||
      code === '33903021' ||
      code === '33903022' ||
      code === '33903039'
    ) {
      return { categoryId: 'cat_serv', reason: `Natureza ${code} (Consumo/TI/Logística/Apoio)` };
    }

    // 339039.xx (Outros Serviços de Terceiros - PJ)
    if (code === '33903950' || code === '33903951') {
      return {
        categoryId: 'cat_saude',
        reason: 'Natureza 3.3.90.39.50 (Serviços Médico-Hospitalares e Laboratoriais)',
      };
    }
    if (code === '33903941' || code === '33903946') {
      return {
        categoryId: 'cat_alim',
        reason: `Natureza ${code} (Alimentação / Hotelaria / Lavanderia)`,
      };
    }
    if (
      code === '33903910' ||
      code === '33903916' ||
      code === '33903917' ||
      code === '33903943' ||
      code === '33903944'
    ) {
      return {
        categoryId: 'cat_eng',
        reason: `Natureza ${code} (Manutenção / Utilidades / Locação de Imóvel)`,
      };
    }
    if (
      code === '33903908' ||
      code === '33903911' ||
      code === '33903914' ||
      code === '33903919' ||
      code === '33903957' ||
      code === '33903958' ||
      code === '33903974' ||
      code === '33903977' ||
      code === '33903978' ||
      code === '33903997'
    ) {
      return {
        categoryId: 'cat_serv',
        reason: `Natureza ${code} (Terceirização / TI / Telecom / Logística)`,
      };
    }
    if (code === '33903912') {
      // Locação de máquinas e equipamentos: médico-hospitalar -> cat_hosp; caso contrário -> cat_serv
      const byKw = classifyByKeywords(`${combinedEmpenho} ${nameNorm}`);
      if (byKw) return byKw;
      return { categoryId: 'cat_hosp', reason: 'Natureza 3.3.90.39.12 (Locação de Equipamentos)' };
    }
  }

  // 2. Códigos de elemento (6 dígitos) inequívocos
  for (const code of codes) {
    const code6 = code.slice(0, 6);

    if (
      code6.startsWith('3340') ||
      code6.startsWith('3341') ||
      code6.startsWith('3350') ||
      code6.startsWith('3371') ||
      code6.startsWith('4440') ||
      code6.startsWith('4450') ||
      code6.startsWith('4471')
    ) {
      return {
        categoryId: 'cat_transf',
        reason: `Natureza ${code6} (Transferências / Convênios / Parcerias)`,
      };
    }
    if (code6 === '339091' || code6 === '339093' || code6 === '339047' || code6 === '339014' || code6.startsWith('3190')) {
      return {
        categoryId: 'cat_jud',
        reason: `Natureza ${code6} (Judicial / Indenização / Obrigações)`,
      };
    }
    if (code6 === '449051') {
      return { categoryId: 'cat_eng', reason: 'Natureza 4.4.90.51 (Obras e Instalações)' };
    }
    if (code6 === '339037' || code6 === '339040' || code6 === '339035') {
      return {
        categoryId: 'cat_serv',
        reason: `Natureza ${code6} (Mão de Obra / TIC / Consultoria)`,
      };
    }
    if (code6 === '339032') {
      // Distribuição gratuita: checa se é alimentação/dieta ou material hospitalar antes de assumir medicamento
      const byKw = classifyByKeywords(`${combinedEmpenho} ${nameNorm}`);
      if (byKw && (byKw.categoryId === 'cat_alim' || byKw.categoryId === 'cat_hosp')) {
        return byKw;
      }
      return { categoryId: 'cat_med', reason: 'Natureza 3.3.90.32 (Distribuição Gratuita / Insumos)' };
    }
  }

  // 3. Palavras-chave no texto da natureza e histórico do empenho
  const byEmpenhoKw = classifyByKeywords(combinedEmpenho);
  if (byEmpenhoKw) return byEmpenhoKw;

  // 4. Palavras-chave no nome do fornecedor combinadas com elemento genérico (339030 / 339039 / 339092 / 449052)
  const byNameKw = classifyByKeywords(nameNorm);
  if (byNameKw) return byNameKw;

  // 5. Fallback por elemento genérico (6 dígitos) quando o relatório não traz subelemento nem histórico
  for (const code of codes) {
    const code6 = code.slice(0, 6);
    if (code6 === '449052') {
      return { categoryId: 'cat_hosp', reason: 'Natureza 4.4.90.52 (Equipamentos e Material Permanente)' };
    }
    if (code6 === '339030') {
      return { categoryId: 'cat_hosp', reason: 'Natureza 3.3.90.30 (Material de Consumo)' };
    }
    if (code6 === '339039' || code6 === '339036') {
      return { categoryId: 'cat_serv', reason: `Natureza ${code6} (Serviços de Terceiros)` };
    }
    if (code6 === '339092') {
      return { categoryId: 'cat_jud', reason: 'Natureza 3.3.90.92 (Despesas de Exercícios Anteriores)' };
    }
  }

  return null;
}

/**
 * Classifica um fornecedor a partir de múltiplos sinais ponderados (valor empenhado ou frequência).
 */
export function inferCategoryFromWeightedSignals(
  signals: Array<{
    naturezaText?: string;
    historicoText?: string;
    supplierName?: string;
    valor?: number;
    sourceFile?: string;
  }>
): AutoCategoryEntry | null {
  if (!signals || signals.length === 0) return null;

  const scores = new Map<
    string,
    { weight: number; count: number; reason: string; natureza?: string; sourceFile?: string }
  >();

  for (const sig of signals) {
    const res = classifySingleEmpenhoSignal({
      naturezaText: sig.naturezaText,
      historicoText: sig.historicoText,
      supplierName: sig.supplierName,
    });
    if (!res) continue;

    const w = sig.valor && sig.valor > 0 ? sig.valor : 1;
    const prev = scores.get(res.categoryId);
    if (!prev) {
      scores.set(res.categoryId, {
        weight: w,
        count: 1,
        reason: res.reason,
        natureza: sig.naturezaText,
        sourceFile: sig.sourceFile,
      });
    } else {
      prev.weight += w;
      prev.count += 1;
      if (!prev.natureza && sig.naturezaText) prev.natureza = sig.naturezaText;
    }
  }

  if (scores.size === 0) return null;

  let winnerId = '';
  let winnerData: {
    weight: number;
    count: number;
    reason: string;
    natureza?: string;
    sourceFile?: string;
  } | null = null;

  for (const [catId, data] of scores.entries()) {
    if (
      !winnerData ||
      data.weight > winnerData.weight ||
      (data.weight === winnerData.weight && data.count > winnerData.count)
    ) {
      winnerId = catId;
      winnerData = data;
    }
  }

  if (!winnerId || !winnerData) return null;
  return {
    categoryId: winnerId,
    reason: winnerData.reason,
    natureza: winnerData.natureza,
    sourceFile: winnerData.sourceFile,
  };
}

function isNaturezaOrEmpenhoFile(file: FileData): boolean {
  if (file.stage === 'natureza_despesa') return true;
  const norm = normalizeText(file.fileName || '').toLowerCase();
  if (
    norm.includes('obedece') ||
    norm.includes('publicac') ||
    norm.includes('ordem bancaria') ||
    norm.includes('listar ob')
  ) {
    return false;
  }
  return (
    norm.includes('nota empenho') ||
    norm.includes('empenho celula') ||
    norm.includes('natureza') ||
    (norm.includes('empenho') && norm.includes('celula'))
  );
}

function extractNeCodeFromRow(row: Record<string, any>, neCol?: string): string {
  if (neCol && row[neCol]) {
    const m = String(row[neCol]).match(/\b\d{4}NE\d+\b/i);
    if (m) return m[0].toUpperCase();
  }
  for (const val of Object.values(row)) {
    if (typeof val !== 'string') continue;
    const m = val.match(/\b\d{4}NE\d+\b/i);
    if (m) return m[0].toUpperCase();
  }
  return '';
}

function extractDocAndNameFromEmpenhoRow(
  row: Record<string, any>,
  favCol?: string,
  cnpjCol?: string,
  favNeCol?: string
): { digits: string; docType: 'cnpj' | 'cpf' | 'ug' | ''; formatted: string; root8: string; name: string } {
  const rawCnpj = cnpjCol && row[cnpjCol] ? String(row[cnpjCol]).trim() : '';
  const rawFav =
    (favCol && row[favCol] ? String(row[favCol]).trim() : '') ||
    (favNeCol && row[favNeCol] ? String(row[favNeCol]).trim() : '');

  let doc = normalizeCpfCnpj(rawCnpj || rawFav);
  if (!doc.digits) {
    for (const val of Object.values(row)) {
      if (typeof val !== 'string' && typeof val !== 'number') continue;
      const str = String(val).trim();
      if (
        /\d{2}\.\d{3}\.\d{3}\/\d{4}-\d{2}/.test(str) ||
        /\d{3}\.\d{3}\.\d{3}-\d{2}/.test(str)
      ) {
        doc = normalizeCpfCnpj(str);
        if (doc.digits) break;
      }
    }
  }

  // Limpa prefixo CNPJ/CPF do nome do favorecido (ex: "15.229.287/0001-01 - VIVRE...")
  let cleanName = rawFav
    .replace(/\d{2}\.\d{3}\.\d{3}\/\d{4}-\d{2}/g, '')
    .replace(/\d{3}\.\d{3}\.\d{3}-\d{2}/g, '')
    .replace(/^\s*\d{11,14}\s*[-–—:]?\s*/g, '')
    .replace(/^[\s\-–—:|]+/, '')
    .trim();

  return {
    digits: doc.digits,
    docType: doc.type,
    formatted: doc.formatted,
    root8: doc.root8,
    name: cleanName,
  };
}

/**
 * Varre todas as planilhas de Nota de Empenho / Natureza da Despesa
 * (ex.: "Imprimir Nota Empenho Célula (2)") e os fornecedores consolidados,
 * classificando automaticamente cada fornecedor sem sobrescrever escolhas manuais.
 */
export function autoCategorizeSuppliersFromFiles(
  files: FileData[],
  suppliers?: ConsolidatedSupplier[],
  options?: { silent?: boolean }
): AutoCategorizeResult {
  const empenhoFiles = (files || []).filter(isNaturezaOrEmpenhoFile);

  type SignalItem = {
    naturezaText?: string;
    historicoText?: string;
    supplierName?: string;
    valor?: number;
    sourceFile?: string;
  };

  const signalsByDocDigits = new Map<string, SignalItem[]>();
  const signalsByRoot8 = new Map<string, SignalItem[]>();
  const signalsByNormName = new Map<string, SignalItem[]>();
  const signalsByNe = new Map<string, SignalItem[]>();

  const pushSignal = (map: Map<string, SignalItem[]>, key: string, sig: SignalItem) => {
    if (!key) return;
    let list = map.get(key);
    if (!list) {
      list = [];
      map.set(key, list);
    }
    list.push(sig);
  };

  for (const file of empenhoFiles) {
    const headers =
      file.headers && file.headers.length > 0
        ? file.headers
        : file.rows && file.rows.length > 0
        ? Object.keys(file.rows[0])
        : [];

    const natCols: string[] = [];
    const histCols: string[] = [];
    let fallbackFavCol = file.detectedFavorecidoCol || '';
    let fallbackCnpjCol = file.detectedCnpjCol || '';
    let fallbackValCol = file.detectedValorCol || '';
    let fallbackNeCol = file.detectedNotaEmpenhoCol || '';

    if (file.detectedNaturezaCol) natCols.push(file.detectedNaturezaCol);

    for (const h of headers) {
      const n = normalizeText(h).toLowerCase();
      if (
        h === '__celula_natureza__' ||
        n.includes('natureza') ||
        n.includes('subelemento') ||
        n.includes('elemento') ||
        n.includes('celula') ||
        n.includes('item de despesa') ||
        n.includes('item despesa') ||
        n === 'item' ||
        n.includes('classificacao')
      ) {
        if (!natCols.includes(h)) natCols.push(h);
      }
      if (
        n.includes('historico') ||
        n.includes('objeto') ||
        n.includes('especificac') ||
        n.includes('descricao') ||
        n.includes('observac')
      ) {
        if (!histCols.includes(h)) histCols.push(h);
      }
      if (
        !fallbackFavCol &&
        (n.includes('favorecido') || n.includes('credor') || n.includes('fornecedor') || n.includes('razao'))
      ) {
        fallbackFavCol = h;
      }
      if (!fallbackCnpjCol && (n.includes('cnpj') || n.includes('cpf'))) {
        fallbackCnpjCol = h;
      }
      if (!fallbackValCol && (n.includes('valor') || n.includes('vlr') || n.includes('empenhado'))) {
        fallbackValCol = h;
      }
      if (!fallbackNeCol && (n.includes('empenho') || n === 'ne' || n === 'numero')) {
        fallbackNeCol = h;
      }
    }

    for (const row of file.rows || []) {
      const natParts: string[] = [];
      for (const col of natCols) {
        const v = row[col];
        if (v !== null && v !== undefined && String(v).trim() !== '' && String(v).trim() !== '-') {
          natParts.push(String(v).trim());
        }
      }
      // Também varre células avulsas com código MCASP (ex: 3.3.90.30.09) caso o cabeçalho seja genérico
      if (natParts.length === 0) {
        for (const val of Object.values(row)) {
          if (typeof val !== 'string') continue;
          if (extractNaturezaCodes(val).length > 0) {
            natParts.push(val.trim());
          }
        }
      }

      const histParts: string[] = [];
      for (const col of histCols) {
        const v = row[col];
        if (v !== null && v !== undefined && String(v).trim() !== '' && String(v).trim() !== '-') {
          histParts.push(String(v).trim());
        }
      }

      const naturezaText = natParts.join(' | ');
      const historicoText = histParts.join(' | ');
      if (!naturezaText && !historicoText) continue;

      const entity = extractDocAndNameFromEmpenhoRow(
        row,
        fallbackFavCol,
        fallbackCnpjCol,
        file.detectedFavorecidoNECol
      );
      const neCode = extractNeCodeFromRow(row, fallbackNeCol);
      const valor = fallbackValCol ? parseSimpleCurrency(row[fallbackValCol]) : 0;

      const sig: SignalItem = {
        naturezaText,
        historicoText,
        supplierName: entity.name,
        valor,
        sourceFile: file.fileName,
      };

      if (entity.digits) {
        pushSignal(signalsByDocDigits, entity.digits, sig);
        if (entity.docType === 'cnpj' && entity.root8) {
          pushSignal(signalsByRoot8, entity.root8, sig);
        }
      }
      const normName = normalizeSupplierNameForMatching(entity.name);
      if (normName && normName.length >= 4) {
        pushSignal(signalsByNormName, normName, sig);
      }
      if (neCode) {
        pushSignal(signalsByNe, neCode, sig);
      }
    }
  }

  // Também inclui naturezas já anexadas em ConsolidatedSupplier
  for (const sup of suppliers || []) {
    if (!sup.naturezasDespesa || sup.naturezasDespesa.length === 0) continue;
    const doc = normalizeCpfCnpj(sup.cnpj || '');
    const normName = normalizeSupplierNameForMatching(sup.name || '');
    for (const nat of sup.naturezasDespesa) {
      const sig: SignalItem = {
        naturezaText: nat,
        supplierName: sup.name,
        valor: sup.totalValue || 1,
      };
      if (doc.digits) {
        pushSignal(signalsByDocDigits, doc.digits, sig);
        if (doc.type === 'cnpj' && doc.root8) {
          pushSignal(signalsByRoot8, doc.root8, sig);
        }
      }
      if (normName && normName.length >= 4) {
        pushSignal(signalsByNormName, normName, sig);
      }
    }
  }

  const nextAutoMap: Record<string, AutoCategoryEntry> = {};

  // 1. Grava resultados por documento exato (CNPJ 14 / CPF 11)
  for (const [digits, sigs] of signalsByDocDigits.entries()) {
    const inferred = inferCategoryFromWeightedSignals(sigs);
    if (inferred) {
      nextAutoMap[`DOC:${digits}`] = inferred;
    }
  }

  // 2. Grava resultados por raiz de 8 dígitos (APENAS CNPJ)
  for (const [root8, sigs] of signalsByRoot8.entries()) {
    const inferred = inferCategoryFromWeightedSignals(sigs);
    if (inferred) {
      nextAutoMap[`ROOT8:${root8}`] = inferred;
    }
  }

  // 3. Grava resultados por nome normalizado
  for (const [normName, sigs] of signalsByNormName.entries()) {
    const inferred = inferCategoryFromWeightedSignals(sigs);
    if (inferred) {
      nextAutoMap[`NAME:${normName}`] = inferred;
    }
  }

  // 4. Reconciliação direta com a lista de fornecedores consolidados (inclusive cruzando por Nota de Empenho!)
  const byCategory: Record<string, number> = {};
  let matchedSuppliersCount = 0;

  for (const sup of suppliers || []) {
    const doc = normalizeCpfCnpj(sup.cnpj || '');
    const normName = normalizeSupplierNameForMatching(sup.name || '');

    let entry: AutoCategoryEntry | undefined =
      (doc.digits ? nextAutoMap[`DOC:${doc.digits}`] : undefined) ||
      (doc.type === 'cnpj' && doc.root8 ? nextAutoMap[`ROOT8:${doc.root8}`] : undefined) ||
      (normName ? nextAutoMap[`NAME:${normName}`] : undefined);

    // Cruzamento por Nota de Empenho (NE) caso o nome/CNPJ estivesse divergente
    if (!entry && sup.notasEmpenho && sup.notasEmpenho.length > 0) {
      const neSigs: SignalItem[] = [];
      for (const ne of sup.notasEmpenho) {
        const cleanNe = String(ne || '').trim().toUpperCase();
        const found = signalsByNe.get(cleanNe);
        if (found) neSigs.push(...found);
      }
      if (neSigs.length > 0) {
        const inferredFromNe = inferCategoryFromWeightedSignals(neSigs);
        if (inferredFromNe) {
          entry = inferredFromNe;
          if (doc.digits) nextAutoMap[`DOC:${doc.digits}`] = inferredFromNe;
          if (normName) nextAutoMap[`NAME:${normName}`] = inferredFromNe;
        }
      }
    }

    if (entry) {
      matchedSuppliersCount++;
      byCategory[entry.categoryId] = (byCategory[entry.categoryId] || 0) + 1;
    }
  }

  // Só sobrescreve o mapa salvo se houver arquivos de empenho/naturezas presentes
  // (evita apagar classificações automáticas já salvas enquanto arquivos ainda carregam)
  if (empenhoFiles.length > 0 || Object.keys(nextAutoMap).length > 0) {
    saveAutoSupplierCategories(nextAutoMap, Boolean(options?.silent));
  }

  return {
    classifiedKeysCount: Object.keys(nextAutoMap).length,
    matchedSuppliersCount,
    sourceFilesCount: empenhoFiles.length,
    byCategory,
  };
}

function lookupManualOverride(
  supplierName: string,
  cnpj: string,
  overrides: Record<string, string>
): { categoryId: string; inheritedFromRoot8: boolean } | undefined {
  if (!overrides) return undefined;
  const validCnpj =
    cnpj && cnpj !== 'N/I' && cnpj !== 'Sem CNPJ' && cnpj !== 'Sem documento' ? cnpj : '';
  const doc = normalizeCpfCnpj(validCnpj);

  // 1. Exceção exata de 14 dígitos (sempre prevalece sobre raiz de 8 dígitos)
  if (doc.digits && overrides[`EXACT:${doc.digits}`]) {
    return { categoryId: overrides[`EXACT:${doc.digits}`], inheritedFromRoot8: false };
  }
  if (validCnpj && overrides[validCnpj]) {
    return { categoryId: overrides[validCnpj], inheritedFromRoot8: false };
  }
  if (doc.formatted && overrides[doc.formatted]) {
    return { categoryId: overrides[doc.formatted], inheritedFromRoot8: false };
  }
  if (doc.digits && overrides[doc.digits]) {
    return { categoryId: overrides[doc.digits], inheritedFromRoot8: false };
  }

  // 2. Herança pela raiz de 8 dígitos do CNPJ (filiais da mesma empresa)
  if (doc.type === 'cnpj' && doc.root8 && overrides[`ROOT8:${doc.root8}`]) {
    return { categoryId: overrides[`ROOT8:${doc.root8}`], inheritedFromRoot8: true };
  }

  // 3. Fallback por nome (fornecedores sem documento)
  if (supplierName && overrides[supplierName]) {
    return { categoryId: overrides[supplierName], inheritedFromRoot8: false };
  }
  return undefined;
}

function lookupAutoCategoryEntry(
  supplierName: string,
  cnpj: string,
  autoMap: Record<string, AutoCategoryEntry>,
  naturezasDespesa?: string[]
): AutoCategoryEntry | null {
  const doc = normalizeCpfCnpj(
    cnpj && cnpj !== 'N/I' && cnpj !== 'Sem CNPJ' && cnpj !== 'Sem documento' ? cnpj : ''
  );
  const normName = normalizeSupplierNameForMatching(supplierName || '');

  if (autoMap) {
    if (doc.digits && autoMap[`DOC:${doc.digits}`]) {
      return autoMap[`DOC:${doc.digits}`];
    }
    if (doc.type === 'cnpj' && doc.root8 && autoMap[`ROOT8:${doc.root8}`]) {
      return autoMap[`ROOT8:${doc.root8}`];
    }
    if (normName && autoMap[`NAME:${normName}`]) {
      return autoMap[`NAME:${normName}`];
    }
  }

  if (naturezasDespesa && naturezasDespesa.length > 0) {
    return inferCategoryFromWeightedSignals(
      naturezasDespesa.map((nat) => ({
        naturezaText: nat,
        supplierName,
        valor: 1,
      }))
    );
  }

  return null;
}

export function resolveSupplierCategoryWithOrigin(
  supplierName: string,
  cnpj: string,
  categories: CategoryDefinition[],
  overrides: Record<string, string>,
  naturezasDespesa?: string[]
): {
  category: CategoryDefinition;
  origin: CategoryResolutionOrigin;
  autoSubOrigin?: 'nome' | 'empenho';
  inheritedFromRoot8?: boolean;
  reason?: string;
} {
  const fallbackOutros =
    categories.find((c) => c.id === 'cat_outros') ||
    categories[categories.length - 1] ||
    DEFAULT_CATEGORIES[DEFAULT_CATEGORIES.length - 1];

  // Aplica nome oficial / dicionário automático antes da classificação
  const resolvedName = resolveOfficialSupplierDisplayName(supplierName, cnpj).displayName;

  // 1. Classificação manual explícita (sempre prevalece; suporta 14 dígitos exato, UG exata e raiz 8 dígitos para CNPJ)
  const overrideHit =
    lookupManualOverride(resolvedName, cnpj, overrides) ||
    (resolvedName !== supplierName ? lookupManualOverride(supplierName, cnpj, overrides) : undefined);
  if (overrideHit) {
    const found = categories.find((c) => c.id === overrideHit.categoryId);
    if (found) {
      return {
        category: found,
        origin: 'manual',
        inheritedFromRoot8: overrideHit.inheritedFromRoot8,
      };
    }
  }

  // 2. Grupo especial padrão: Repasses e obrigações institucionais (UG ou um dos 5 órgãos públicos semeados)
  // Só atua se a categoria institucional estiver ativa; nunca sobrescreve classificação manual existente.
  const institutionalCat = findInstitutionalCategory(categories);
  if (institutionalCat) {
    const validDocRaw =
      cnpj && cnpj !== 'N/I' && cnpj !== 'Sem CNPJ' && cnpj !== 'Sem documento' ? cnpj : '';
    const parsedDoc = normalizeCpfCnpj(validDocRaw);
    if (parsedDoc.type === 'ug') {
      return {
        category: institutionalCat,
        origin: 'padrao_sistema',
        reason: `Unidade Gestora (${parsedDoc.formatted}) — Repasse institucional`,
      };
    }
    const seededAgency = matchSeededInstitutionalAgency(validDocRaw);
    if (seededAgency) {
      return {
        category: institutionalCat,
        origin: 'padrao_sistema',
        reason: `Órgão público padrão (${seededAgency.docFormatted}) — Repasse institucional`,
      };
    }
  }

  // 3. Classificação automática prioritária pelo nome oficial / razão social do fornecedor
  const byName = classifySupplierByName(resolvedName) || (resolvedName !== supplierName ? classifySupplierByName(supplierName) : null);
  if (byName) {
    const found = categories.find((c) => c.id === byName.categoryId);
    if (found) {
      return {
        category: found,
        origin: 'automatica',
        autoSubOrigin: 'nome',
        reason: byName.reason,
      };
    }
  }

  // 4. Apoio / complemento pela planilha "Imprimir Nota Empenho Célula" / Natureza da Despesa
  const autoMap = getAutoSupplierCategories();
  const autoEntry = lookupAutoCategoryEntry(resolvedName, cnpj, autoMap, naturezasDespesa);
  if (autoEntry) {
    const found = categories.find((c) => c.id === autoEntry.categoryId);
    if (found) {
      return {
        category: found,
        origin: 'automatica',
        autoSubOrigin: 'empenho',
        reason: autoEntry.reason,
      };
    }
  }

  return { category: fallbackOutros, origin: 'padrao' };
}

export type InstitutionalCheckTarget =
  | Pick<ConsolidatedSupplier, 'name' | 'cnpj' | 'naturezasDespesa'>
  | {
      name?: string;
      supplierName?: string;
      favorecidoName?: string;
      fornecedor?: string;
      cnpj?: string;
      favorecidoCnpj?: string;
      naturezasDespesa?: string[];
    };

/**
 * Fonte única de verdade para verificar se um favorecido pertence a
 * "Repasses e obrigações institucionais" (considerando categoria ativa, overrides manuais, UG e órgãos padrão).
 * Se o administrador excluir a categoria institucional, retorna sempre false.
 */
export function isRepasseInstitucional(
  target: InstitutionalCheckTarget | null | undefined,
  categories?: CategoryDefinition[],
  overrides?: Record<string, string>
): boolean {
  if (!target) return false;
  const cats = categories || getCategories();
  const institutionalCat = findInstitutionalCategory(cats);
  if (!institutionalCat) return false;
  const ovs = overrides ?? getSupplierOverrides();
  const name =
    ('name' in target && target.name) ||
    ('supplierName' in target && target.supplierName) ||
    ('favorecidoName' in target && target.favorecidoName) ||
    ('fornecedor' in target && target.fornecedor) ||
    '';
  const cnpj =
    ('cnpj' in target && target.cnpj) ||
    ('favorecidoCnpj' in target && target.favorecidoCnpj) ||
    '';

  // 1. Classificação manual explícita (sempre prevalece)
  const resolvedName = resolveOfficialSupplierDisplayName(name, cnpj).displayName;
  const overrideHit =
    lookupManualOverride(resolvedName, cnpj, ovs) ||
    (resolvedName !== name ? lookupManualOverride(name, cnpj, ovs) : undefined);
  if (overrideHit) {
    const found = cats.find((c) => c.id === overrideHit.categoryId);
    if (found) {
      return isInstitutionalCategory(found);
    }
  }

  // 2. Grupo especial padrão: Unidade Gestora (UG) ou órgão público semeado
  const validDocRaw =
    cnpj && cnpj !== 'N/I' && cnpj !== 'Sem CNPJ' && cnpj !== 'Sem documento' ? cnpj : '';
  if (!validDocRaw) return false;
  const parsedDoc = normalizeCpfCnpj(validDocRaw);
  if (parsedDoc.type === 'ug') return true;
  if (matchSeededInstitutionalAgency(validDocRaw)) return true;

  return false;
}

export function categorizeSupplier(
  supplierName: string,
  cnpj: string,
  categories: CategoryDefinition[],
  overrides: Record<string, string>,
  naturezasDespesa?: string[]
): CategoryDefinition {
  return resolveSupplierCategoryWithOrigin(
    supplierName,
    cnpj,
    categories,
    overrides,
    naturezasDespesa
  ).category;
}

export function groupSuppliersByCategory(
  suppliers: ConsolidatedSupplier[],
  categories: CategoryDefinition[],
  overrides: Record<string, string>
): CategoryMetrics[] {
  const categoryMap = new Map<string, CategoryMetrics>();

  categories.forEach((cat) => {
    categoryMap.set(cat.id, {
      category: cat,
      totalValue: 0,
      totalCount: 0,
      suppliers: [],
    });
  });

  suppliers.forEach((supplier) => {
    const category = categorizeSupplier(
      supplier.name,
      supplier.cnpj,
      categories,
      overrides,
      supplier.naturezasDespesa
    );
    let metrics = categoryMap.get(category.id);

    if (!metrics) {
      const fallbackCat = categories.find((c) => c.id === 'cat_outros') || categories[0];
      metrics = categoryMap.get(fallbackCat.id)!;
    }

    metrics.totalValue += supplier.totalValue;
    metrics.totalCount += 1;
    metrics.suppliers.push(supplier);
  });

  const result = Array.from(categoryMap.values()).map((metrics) => ({
    ...metrics,
    suppliers: [...metrics.suppliers].sort((a, b) => b.totalValue - a.totalValue),
  }));

  return result.sort((a, b) => b.totalValue - a.totalValue);
}
