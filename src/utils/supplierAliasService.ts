/**
 * Dicionário de nomes oficiais por CNPJ (manual + automático multi-fonte),
 * detecção de nomes truncados, deduplicação por CNPJ de 14 dígitos,
 * placar de classificação (quantidade e valor por origem) e sugestões editáveis
 * de entes públicos.
 */

import { CategoryDefinition, ConsolidatedSupplier, FileData } from '../types';
import { OrdemBancariaItem } from './ordemBancariaParser';
import { MetasMensaisStore } from './metasMensaisService';
import {
  formatCpfCnpj,
  normalizeCpfCnpj,
  normalizeSupplierNameForMatching,
} from './documentNormalization';
import {
  parseFavorecidoField,
  resolveEffectiveFavorecidoCol,
} from './excelParser';
import {
  INSTITUTIONAL_CATEGORY_ID,
  isInstitutionalCategory,
} from './institutionalTransfersService';

export const SUPPLIER_ALIASES_STORAGE_KEY = 'painel_fes_supplier_aliases_v1';
export const PUBLIC_ENTITY_RULES_STORAGE_KEY = 'painel_fes_public_entity_rules_v1';
const PUBLIC_ENTITY_RULES_VERSION_KEY = 'painel_fes_public_entity_rules_v';
const CURRENT_PUBLIC_ENTITY_RULES_VERSION = '2';
export const SUPPLIER_ALIAS_CHANGED_EVENT = 'finance_supplier_aliases_changed';

export interface PublicEntitySuggestionRule {
  id: string;
  pattern: string;
  categoryId: 'cat_transf' | 'cat_jud' | 'cat_repasses_institucionais' | string;
  label: string;
}

export const DEFAULT_PUBLIC_ENTITY_SUGGESTION_RULES: PublicEntitySuggestionRule[] = [
  // Transferências a municípios e consórcios (mantidos em Convênios, Transferências e Parcerias)
  { id: 'pub_fms', pattern: 'FUNDO MUNICIPAL DE SAUDE', categoryId: 'cat_transf', label: 'Fundo Municipal de Saúde' },
  { id: 'pub_fm_trunc', pattern: 'FUNDO MUNICIP', categoryId: 'cat_transf', label: 'Fundo Municipal (truncado)' },
  { id: 'pub_sms', pattern: 'SECRETARIA MUNICIPAL DE SAUDE', categoryId: 'cat_transf', label: 'Secretaria Municipal de Saúde' },
  { id: 'pub_pref', pattern: 'PREFEITURA', categoryId: 'cat_transf', label: 'Prefeitura Municipal' },
  { id: 'pub_mun', pattern: 'MUNICIPIO', categoryId: 'cat_transf', label: 'Município' },
  { id: 'pub_cons', pattern: 'CONSORCIO', categoryId: 'cat_transf', label: 'Consórcio Público' },
  // Órgãos públicos e repasses institucionais (sugerem cat_repasses_institucionais — sempre com botão Aceitar)
  { id: 'pub_trib', pattern: 'TRIBUNAL', categoryId: INSTITUTIONAL_CATEGORY_ID, label: 'Tribunal' },
  { id: 'pub_jf', pattern: 'JUSTICA FEDERAL', categoryId: INSTITUTIONAL_CATEGORY_ID, label: 'Justiça Federal' },
  { id: 'pub_iprev', pattern: 'INSTITUTO DE PREVIDENCIA', categoryId: INSTITUTIONAL_CATEGORY_ID, label: 'Instituto de Previdência' },
  { id: 'pub_prev', pattern: 'PREVIDENCIA', categoryId: INSTITUTIONAL_CATEGORY_ID, label: 'Previdência' },
  { id: 'pub_sec_est', pattern: 'SECRETARIA DE ESTADO', categoryId: INSTITUTIONAL_CATEGORY_ID, label: 'Secretaria de Estado' },
  { id: 'pub_rn_sec', pattern: 'RN SEC', categoryId: INSTITUTIONAL_CATEGORY_ID, label: 'RN Secretaria' },
  { id: 'pub_ass', pattern: 'ASSEMBLEIA', categoryId: INSTITUTIONAL_CATEGORY_ID, label: 'Assembleia Legislativa' },
  { id: 'pub_mp', pattern: 'MINISTERIO PUBLICO', categoryId: INSTITUTIONAL_CATEGORY_ID, label: 'Ministério Público' },
  { id: 'pub_def', pattern: 'DEFENSORIA', categoryId: INSTITUTIONAL_CATEGORY_ID, label: 'Defensoria Pública' },
  { id: 'pub_proc', pattern: 'PROCURADORIA', categoryId: INSTITUTIONAL_CATEGORY_ID, label: 'Procuradoria' },
  { id: 'pub_tes', pattern: 'TESOURO', categoryId: INSTITUTIONAL_CATEGORY_ID, label: 'Tesouro / Gestão Financeira' },
  { id: 'pub_agu', pattern: 'ADVOCACIA GERAL', categoryId: INSTITUTIONAL_CATEGORY_ID, label: 'Advocacia Geral' },
  { id: 'pub_creg', pattern: 'CONSELHO REGIONAL', categoryId: INSTITUTIONAL_CATEGORY_ID, label: 'Conselho Regional' },
];

export interface AutoBestNameEntry {
  bestName: string;
  source: string;
  observedNames: string[];
}

export interface AutoBestNameDictionary {
  byCnpj14: Record<string, AutoBestNameEntry>;
  resolvedTruncatedCount: number;
}

export type SupplierDocType = 'pj' | 'pf' | 'ug' | 'sem_documento';

export interface DeduplicatedSupplierRow {
  key: string;
  docType: SupplierDocType;
  cnpj14: string;
  cpf11: string;
  ugCode?: string;
  cnpjFormatted: string;
  hasValidCnpj14: boolean;
  rawName: string;
  displayName: string;
  observedNames: string[];
  isTruncated: boolean;
  resolvedFromAutoDict: boolean;
  hasManualAlias: boolean;
  totalValue: number;
  basePpsValue: number;
  liqObedeceValue: number;
  liqNaoObedeceValue: number;
  valorPagoAno: number;
  totalCount: number;
  naturezasDespesa: string[];
  notasEmpenho: string[];
  sourceRowsCount: number;
}

export interface ClassificationOriginBucket {
  count: number;
  value: number;
}

export interface ClassificationScoreboard {
  /** Total de pessoas jurídicas fornecedoras (CNPJ 14 dígitos, excluindo Repasses institucionais) — base principal do placar */
  totalCount: number;
  /** Total geral de credores únicos (PJ + PF + UG + sem documento) */
  allSuppliersCount: number;
  uniqueCnpjCount: number;
  /** Quantidade de credores sem documento válido (nem CNPJ, nem CPF, nem UG) */
  withoutCnpjCount: number;
  semDocumentoCount: number;
  semDocumentoValue: number;
  semDocumentoClassifiedCount: number;
  /** Quantidade e valor informativos de pessoas físicas (CPF 11 dígitos) — fora da fila padrão de pendências */
  pfCount: number;
  pfValue: number;
  pfClassifiedCount: number;
  /** Quantidade e valor informativos de Repasses e obrigações institucionais — fora do placar PJ de fornecedores */
  repassesCount: number;
  repassesValue: number;
  ugCount: number;
  /** Métricas principais calculadas exclusivamente sobre Pessoas Jurídicas fornecedoras (PJ, exceto Repasses) */
  classifiedCount: number;
  unclassifiedCount: number;
  classifiedCountPct: number;
  totalValue: number;
  classifiedValue: number;
  unclassifiedValue: number;
  classifiedValuePct: number;
  byOrigin: {
    manual: ClassificationOriginBucket;
    nome: ClassificationOriginBucket;
    empenho: ClassificationOriginBucket;
    pendente: ClassificationOriginBucket;
  };
}

let runtimeAutoBestNameDict: AutoBestNameDictionary = {
  byCnpj14: {},
  resolvedTruncatedCount: 0,
};

export function setRuntimeAutoBestNameDict(dict: AutoBestNameDictionary): void {
  runtimeAutoBestNameDict = dict || { byCnpj14: {}, resolvedTruncatedCount: 0 };
}

export function getRuntimeAutoBestNameDict(): AutoBestNameDictionary {
  return runtimeAutoBestNameDict;
}

function normalizeUpperNoAccents(text: string): string {
  return String(text || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase()
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Detecta nomes truncados vindos do SIGEF (terminam com "..." ou "…", ou são curtos <= 16 caracteres).
 */
export function isTruncatedSupplierName(name?: string | null): boolean {
  const trimmed = String(name || '').trim();
  if (!trimmed) return false;
  if (trimmed.endsWith('...') || trimmed.endsWith('…')) return true;
  if (trimmed.length <= 16) return true;
  return false;
}

function isCleanerOrLongerName(candidate: string, current: string): boolean {
  const c = candidate.trim();
  const cur = current.trim();
  if (!c) return false;
  if (!cur) return true;

  const cEllipsis = c.endsWith('...') || c.endsWith('…');
  const curEllipsis = cur.endsWith('...') || cur.endsWith('…');
  if (!cEllipsis && curEllipsis) return true;
  if (cEllipsis && !curEllipsis) return false;

  const cTrunc = isTruncatedSupplierName(c);
  const curTrunc = isTruncatedSupplierName(cur);
  if (!cTrunc && curTrunc) return true;
  if (cTrunc && !curTrunc) return false;

  return c.length > cur.length;
}

// ---------------------------------------------------------------------------
// Armazenamento de nomes oficiais editados pelo admin (CNPJ -> Nome Oficial)
// ---------------------------------------------------------------------------

let inMemorySupplierAliases: Record<string, string> = {};

export function getSupplierAliases(): Record<string, string> {
  if (typeof localStorage === 'undefined') {
    return { ...inMemorySupplierAliases };
  }
  try {
    const raw = localStorage.getItem(SUPPLIER_ALIASES_STORAGE_KEY);
    if (!raw) return { ...inMemorySupplierAliases };
    const parsed = JSON.parse(raw);
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
      inMemorySupplierAliases = { ...parsed };
      return { ...parsed };
    }
    return {};
  } catch {
    return { ...inMemorySupplierAliases };
  }
}

export function clearSupplierAliases(): void {
  inMemorySupplierAliases = {};
  if (typeof localStorage !== 'undefined') {
    try {
      localStorage.removeItem(SUPPLIER_ALIASES_STORAGE_KEY);
    } catch {
      // ignore
    }
  }
}

function dispatchAliasChanged() {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent(SUPPLIER_ALIAS_CHANGED_EVENT));
  }
}

export function saveSupplierAlias(cnpj: string, officialName: string): Record<string, string> {
  const digits = normalizeCpfCnpj(cnpj).digits;
  const cleanName = String(officialName || '').trim();
  if (!digits || !cleanName) return getSupplierAliases();

  const current = getSupplierAliases();
  const next = { ...current, [digits]: cleanName };
  inMemorySupplierAliases = { ...next };
  if (typeof localStorage !== 'undefined') {
    try {
      localStorage.setItem(SUPPLIER_ALIASES_STORAGE_KEY, JSON.stringify(next));
    } catch {
      // ignore quota
    }
  }
  dispatchAliasChanged();
  return next;
}

export function removeSupplierAlias(cnpj: string): Record<string, string> {
  const digits = normalizeCpfCnpj(cnpj).digits;
  if (!digits) return getSupplierAliases();
  const current = { ...getSupplierAliases() };
  delete current[digits];
  inMemorySupplierAliases = { ...current };
  if (typeof localStorage !== 'undefined') {
    try {
      localStorage.setItem(SUPPLIER_ALIASES_STORAGE_KEY, JSON.stringify(current));
    } catch {
      // ignore
    }
  }
  dispatchAliasChanged();
  return current;
}

export function mergeSupplierAliasesFromCloud(
  remote: Record<string, string> | null | undefined
): Record<string, string> {
  if (!remote || typeof remote !== 'object' || Array.isArray(remote)) {
    return getSupplierAliases();
  }
  const local = getSupplierAliases();
  const merged: Record<string, string> = { ...remote, ...local };
  inMemorySupplierAliases = { ...merged };
  if (typeof localStorage !== 'undefined') {
    try {
      localStorage.setItem(SUPPLIER_ALIASES_STORAGE_KEY, JSON.stringify(merged));
    } catch {
      // ignore
    }
  }
  dispatchAliasChanged();
  return merged;
}

export function subscribeSupplierAliases(callback: () => void): () => void {
  if (typeof window === 'undefined') return () => {};
  window.addEventListener(SUPPLIER_ALIAS_CHANGED_EVENT, callback);
  return () => window.removeEventListener(SUPPLIER_ALIAS_CHANGED_EVENT, callback);
}

// ---------------------------------------------------------------------------
// Regras editáveis de sugestão para entes públicos
// ---------------------------------------------------------------------------

function migratePublicEntityRulesToV2(stored: PublicEntitySuggestionRule[]): PublicEntitySuggestionRule[] {
  const defaultById = new Map(DEFAULT_PUBLIC_ENTITY_SUGGESTION_RULES.map((r) => [r.id, r]));
  const legacyRemovedIds = new Set(['pub_sec', 'pub_hosp_est', 'pub_just']);
  const migrated: PublicEntitySuggestionRule[] = [];
  const seenIds = new Set<string>();

  for (const r of stored) {
    if (!r || !r.id || legacyRemovedIds.has(r.id)) continue;
    const def = defaultById.get(r.id);
    if (def) {
      migrated.push({ ...def });
    } else {
      migrated.push(r);
    }
    seenIds.add(r.id);
  }

  for (const def of DEFAULT_PUBLIC_ENTITY_SUGGESTION_RULES) {
    if (!seenIds.has(def.id)) {
      migrated.push({ ...def });
    }
  }
  return migrated;
}

export function getPublicEntitySuggestionRules(): PublicEntitySuggestionRule[] {
  if (typeof localStorage === 'undefined') return DEFAULT_PUBLIC_ENTITY_SUGGESTION_RULES;
  try {
    const raw = localStorage.getItem(PUBLIC_ENTITY_RULES_STORAGE_KEY);
    const ver = localStorage.getItem(PUBLIC_ENTITY_RULES_VERSION_KEY);
    if (!raw) {
      localStorage.setItem(PUBLIC_ENTITY_RULES_VERSION_KEY, CURRENT_PUBLIC_ENTITY_RULES_VERSION);
      return DEFAULT_PUBLIC_ENTITY_SUGGESTION_RULES;
    }
    const parsed = JSON.parse(raw);
    if (Array.isArray(parsed) && parsed.length > 0) {
      if (ver !== CURRENT_PUBLIC_ENTITY_RULES_VERSION) {
        const migrated = migratePublicEntityRulesToV2(parsed);
        localStorage.setItem(PUBLIC_ENTITY_RULES_STORAGE_KEY, JSON.stringify(migrated));
        localStorage.setItem(PUBLIC_ENTITY_RULES_VERSION_KEY, CURRENT_PUBLIC_ENTITY_RULES_VERSION);
        return migrated;
      }
      return parsed;
    }
  } catch {
    // ignore
  }
  return DEFAULT_PUBLIC_ENTITY_SUGGESTION_RULES;
}

export function savePublicEntitySuggestionRules(rules: PublicEntitySuggestionRule[]): void {
  if (typeof localStorage === 'undefined') return;
  try {
    localStorage.setItem(PUBLIC_ENTITY_RULES_STORAGE_KEY, JSON.stringify(rules));
    localStorage.setItem(PUBLIC_ENTITY_RULES_VERSION_KEY, CURRENT_PUBLIC_ENTITY_RULES_VERSION);
  } catch {
    // ignore
  }
  dispatchAliasChanged();
}

export function suggestPublicEntityCategory(
  supplierName: string,
  rules: PublicEntitySuggestionRule[] = getPublicEntitySuggestionRules()
): { categoryId: string; ruleLabel: string; pattern: string } | null {
  const norm = normalizeUpperNoAccents(supplierName);
  if (!norm || norm.length < 3) return null;
  for (const rule of rules) {
    const pat = normalizeUpperNoAccents(rule.pattern);
    if (!pat) continue;
    if (norm.includes(pat)) {
      return {
        categoryId: rule.categoryId,
        ruleLabel: rule.label || rule.pattern,
        pattern: rule.pattern,
      };
    }
  }
  return null;
}

// ---------------------------------------------------------------------------
// Dicionário automático CNPJ -> melhor nome (OBs, Publicação, Arquivos, Metas)
// ---------------------------------------------------------------------------

export function buildAutoBestNameDictionary(params: {
  files?: FileData[] | null;
  ordensBancariasList?: OrdemBancariaItem[] | null;
  metasStore?: MetasMensaisStore | null;
}): AutoBestNameDictionary {
  const byCnpj14: Record<string, AutoBestNameEntry> = {};
  const truncatedSeenByCnpj = new Set<string>();

  const registerCandidate = (rawCnpj: string, rawName: string, source: string) => {
    const doc = normalizeCpfCnpj(rawCnpj || '');
    if (doc.type !== 'cnpj' || doc.digits.length !== 14) return;
    const cleanName = String(rawName || '').replace(/\s+/g, ' ').trim();
    if (!cleanName || cleanName === 'N/I' || cleanName === 'NÃO INFORMADO') return;

    if (isTruncatedSupplierName(cleanName)) {
      truncatedSeenByCnpj.add(doc.digits);
    }

    const existing = byCnpj14[doc.digits];
    if (!existing) {
      byCnpj14[doc.digits] = {
        bestName: cleanName,
        source,
        observedNames: [cleanName],
      };
      return;
    }

    const normNew = normalizeUpperNoAccents(cleanName);
    const alreadyObserved = existing.observedNames.some(
      (n) => normalizeUpperNoAccents(n) === normNew
    );
    if (!alreadyObserved) {
      existing.observedNames.push(cleanName);
    }

    if (isCleanerOrLongerName(cleanName, existing.bestName)) {
      existing.bestName = cleanName;
      existing.source = source;
    }
  };

  // 1. Relatório de Ordens Bancárias
  for (const ob of params.ordensBancariasList || []) {
    if (!ob) continue;
    registerCandidate(ob.favorecidoCnpj || '', ob.favorecidoName || '', 'Relatório de OBs');
  }

  // 2. Planilhas importadas (Publicação "Interessado", Base de PPs, Obedece, Não obedece, Empenhos)
  for (const file of params.files || []) {
    if (!file || !Array.isArray(file.rows) || file.rows.length === 0) continue;
    const favCol = resolveEffectiveFavorecidoCol(file);
    const cnpjCol = file.detectedCnpjCol;
    const interessadoCol = (file.headers || []).find((h) =>
      /interessado|razao\s*social|credor|favorecido/i.test(
        String(h || '')
          .normalize('NFD')
          .replace(/[\u0300-\u036f]/g, '')
      )
    );
    const sourceLabel =
      file.stage === 'publicacao'
        ? 'Publicação'
        : file.stage === 'base_pps'
        ? 'Base de PPs'
        : file.stage === 'obedece'
        ? 'Obedece'
        : file.stage === 'nao_obedece'
        ? 'Não obedece'
        : file.fileName || 'Planilha';

    for (const row of file.rows) {
      const rawFav = favCol ? row[favCol] : interessadoCol ? row[interessadoCol] : '';
      const parsed = parseFavorecidoField(rawFav);
      const explicitCnpj = cnpjCol ? String(row[cnpjCol] || '').trim() : '';
      const finalCnpj = parsed.cnpj && parsed.cnpj !== 'N/I' ? parsed.cnpj : explicitCnpj;
      const finalName =
        parsed.name && parsed.name !== 'Não Informado'
          ? parsed.name
          : interessadoCol && row[interessadoCol]
          ? parseFavorecidoField(row[interessadoCol]).name
          : '';
      if (finalCnpj && finalName) {
        registerCandidate(finalCnpj, finalName, sourceLabel);
      }
      // Se houver coluna específica de Interessado distinta de favCol (ex.: Publicação)
      if (interessadoCol && interessadoCol !== favCol && row[interessadoCol]) {
        const parsedInt = parseFavorecidoField(row[interessadoCol]);
        if (finalCnpj && parsedInt.name && parsedInt.name !== 'Não Informado') {
          registerCandidate(finalCnpj, parsedInt.name, 'Publicação (Interessado)');
        }
      }
    }
  }

  // 3. Metas Mensais
  if (params.metasStore?.entries) {
    for (const meta of params.metasStore.entries) {
      if (!meta) continue;
      registerCandidate(meta.cnpj14 || '', meta.empresa || '', 'Metas');
    }
  }
  if (params.metasStore?.manualOverrides) {
    for (const ov of Object.values(params.metasStore.manualOverrides)) {
      if (!ov) continue;
      registerCandidate(ov.cnpj14 || '', ov.empresa || '', 'Metas');
    }
  }

  let resolvedTruncatedCount = 0;
  for (const cnpj14 of truncatedSeenByCnpj) {
    const entry = byCnpj14[cnpj14];
    if (entry && !isTruncatedSupplierName(entry.bestName)) {
      resolvedTruncatedCount++;
    }
  }

  return { byCnpj14, resolvedTruncatedCount };
}

/**
 * Resolve o melhor nome de exibição para um fornecedor:
 * 1. Nome oficial definido manualmente pelo admin para o CNPJ
 * 2. Melhor nome não-truncado encontrado no dicionário multi-fonte
 * 3. Nome original
 */
export function resolveOfficialSupplierDisplayName(
  rawName: string,
  cnpj?: string | null,
  autoDict: AutoBestNameDictionary = runtimeAutoBestNameDict,
  manualAliases: Record<string, string> = getSupplierAliases()
): {
  displayName: string;
  hasManualAlias: boolean;
  resolvedFromAutoDict: boolean;
} {
  const cleanRaw = String(rawName || '').trim();
  const doc = normalizeCpfCnpj(cnpj || '');

  if (doc.digits && manualAliases[doc.digits]) {
    return {
      displayName: manualAliases[doc.digits],
      hasManualAlias: true,
      resolvedFromAutoDict: false,
    };
  }

  if (doc.type === 'cnpj' && doc.digits.length === 14 && autoDict?.byCnpj14?.[doc.digits]) {
    const best = autoDict.byCnpj14[doc.digits].bestName;
    if (best && isCleanerOrLongerName(best, cleanRaw)) {
      return {
        displayName: best,
        hasManualAlias: false,
        resolvedFromAutoDict: true,
      };
    }
  }

  return {
    displayName: cleanRaw || 'Não Informado',
    hasManualAlias: false,
    resolvedFromAutoDict: false,
  };
}

// ---------------------------------------------------------------------------
// Deduplicação em 3 grupos: PJ (CNPJ 14), PF (CPF 11) e Sem documento
// ---------------------------------------------------------------------------

export function deduplicateSuppliersByCnpj(
  suppliers: ConsolidatedSupplier[],
  autoDict: AutoBestNameDictionary = runtimeAutoBestNameDict,
  manualAliases: Record<string, string> = getSupplierAliases()
): {
  uniqueCnpjSuppliers: DeduplicatedSupplierRow[];
  pessoaFisicaSuppliers: DeduplicatedSupplierRow[];
  ugSuppliers: DeduplicatedSupplierRow[];
  semDocumentoSuppliers: DeduplicatedSupplierRow[];
  /** Alias retrocompatível: contém exclusivamente credores sem documento (nunca CPF nem UG) */
  withoutCnpjSuppliers: DeduplicatedSupplierRow[];
  allUniqueSuppliers: DeduplicatedSupplierRow[];
  uniqueCnpjCount: number;
  pessoaFisicaCount: number;
  ugCount: number;
  semDocumentoCount: number;
  /** Alias retrocompatível: contagem exclusivamente de sem documento (nunca CPF nem UG) */
  withoutCnpjCount: number;
} {
  const byCnpjMap = new Map<string, DeduplicatedSupplierRow>();
  const byCpfMap = new Map<string, DeduplicatedSupplierRow>();
  const byUgMap = new Map<string, DeduplicatedSupplierRow>();
  const bySemDocMap = new Map<string, DeduplicatedSupplierRow>();

  for (const sup of suppliers || []) {
    if (!sup) continue;
    const rawDocStr =
      sup.cnpj && sup.cnpj !== 'N/I' && sup.cnpj !== 'Sem CNPJ' && sup.cnpj !== 'Sem documento'
        ? sup.cnpj
        : '';
    const doc = normalizeCpfCnpj(rawDocStr);
    const isValidCnpj14 = doc.type === 'cnpj' && doc.digits.length === 14;
    const isValidCpf11 = doc.type === 'cpf' && doc.digits.length === 11;
    const isValidUg = doc.type === 'ug' && Boolean(doc.digits);
    const rawName = String(sup.name || '').trim() || 'Não Informado';

    if (isValidCnpj14) {
      const existing = byCnpjMap.get(doc.digits);
      const resolvedName = resolveOfficialSupplierDisplayName(
        rawName,
        doc.digits,
        autoDict,
        manualAliases
      );
      if (!existing) {
        const observed = new Set<string>([rawName]);
        if (autoDict?.byCnpj14?.[doc.digits]) {
          for (const obs of autoDict.byCnpj14[doc.digits].observedNames) {
            observed.add(obs);
          }
        }
        byCnpjMap.set(doc.digits, {
          key: doc.digits,
          docType: 'pj',
          cnpj14: doc.digits,
          cpf11: '',
          ugCode: '',
          cnpjFormatted: formatCpfCnpj(doc.digits),
          hasValidCnpj14: true,
          rawName,
          displayName: resolvedName.displayName,
          observedNames: Array.from(observed),
          isTruncated: isTruncatedSupplierName(resolvedName.displayName),
          resolvedFromAutoDict: resolvedName.resolvedFromAutoDict,
          hasManualAlias: resolvedName.hasManualAlias,
          totalValue: sup.totalValue || 0,
          basePpsValue: sup.basePpsValue ?? sup.ppProntasValue ?? 0,
          liqObedeceValue: sup.liqObedeceValue || 0,
          liqNaoObedeceValue: sup.liqNaoObedeceValue || 0,
          valorPagoAno: sup.valorPagoAno || 0,
          totalCount: sup.totalCount || 0,
          naturezasDespesa: Array.from(new Set(sup.naturezasDespesa || [])),
          notasEmpenho: Array.from(new Set(sup.notasEmpenho || [])),
          sourceRowsCount: 1,
        });
      } else {
        existing.totalValue += sup.totalValue || 0;
        existing.basePpsValue += sup.basePpsValue ?? sup.ppProntasValue ?? 0;
        existing.liqObedeceValue += sup.liqObedeceValue || 0;
        existing.liqNaoObedeceValue += sup.liqNaoObedeceValue || 0;
        existing.valorPagoAno += sup.valorPagoAno || 0;
        existing.totalCount += sup.totalCount || 0;
        existing.sourceRowsCount += 1;
        if (!existing.observedNames.includes(rawName)) {
          existing.observedNames.push(rawName);
        }
        if (!existing.hasManualAlias && isCleanerOrLongerName(rawName, existing.displayName)) {
          existing.displayName = rawName;
          existing.isTruncated = isTruncatedSupplierName(existing.displayName);
        }
        for (const nat of sup.naturezasDespesa || []) {
          if (!existing.naturezasDespesa.includes(nat)) existing.naturezasDespesa.push(nat);
        }
        for (const ne of sup.notasEmpenho || []) {
          if (!existing.notasEmpenho.includes(ne)) existing.notasEmpenho.push(ne);
        }
      }
    } else if (isValidUg) {
      const existing = byUgMap.get(doc.digits);
      const resolvedName = resolveOfficialSupplierDisplayName(
        rawName,
        doc.digits,
        autoDict,
        manualAliases
      );
      if (!existing) {
        byUgMap.set(doc.digits, {
          key: `UG::${doc.digits}`,
          docType: 'ug',
          cnpj14: '',
          cpf11: '',
          ugCode: doc.digits,
          cnpjFormatted: doc.formatted,
          hasValidCnpj14: false,
          rawName,
          displayName: resolvedName.displayName,
          observedNames: [rawName],
          isTruncated: isTruncatedSupplierName(resolvedName.displayName),
          resolvedFromAutoDict: resolvedName.resolvedFromAutoDict,
          hasManualAlias: resolvedName.hasManualAlias,
          totalValue: sup.totalValue || 0,
          basePpsValue: sup.basePpsValue ?? sup.ppProntasValue ?? 0,
          liqObedeceValue: sup.liqObedeceValue || 0,
          liqNaoObedeceValue: sup.liqNaoObedeceValue || 0,
          valorPagoAno: sup.valorPagoAno || 0,
          totalCount: sup.totalCount || 0,
          naturezasDespesa: Array.from(new Set(sup.naturezasDespesa || [])),
          notasEmpenho: Array.from(new Set(sup.notasEmpenho || [])),
          sourceRowsCount: 1,
        });
      } else {
        existing.totalValue += sup.totalValue || 0;
        existing.basePpsValue += sup.basePpsValue ?? sup.ppProntasValue ?? 0;
        existing.liqObedeceValue += sup.liqObedeceValue || 0;
        existing.liqNaoObedeceValue += sup.liqNaoObedeceValue || 0;
        existing.valorPagoAno += sup.valorPagoAno || 0;
        existing.totalCount += sup.totalCount || 0;
        existing.sourceRowsCount += 1;
        if (!existing.observedNames.includes(rawName)) {
          existing.observedNames.push(rawName);
        }
        if (!existing.hasManualAlias && isCleanerOrLongerName(rawName, existing.displayName)) {
          existing.displayName = rawName;
          existing.isTruncated = isTruncatedSupplierName(existing.displayName);
        }
        for (const nat of sup.naturezasDespesa || []) {
          if (!existing.naturezasDespesa.includes(nat)) existing.naturezasDespesa.push(nat);
        }
        for (const ne of sup.notasEmpenho || []) {
          if (!existing.notasEmpenho.includes(ne)) existing.notasEmpenho.push(ne);
        }
      }
    } else if (isValidCpf11) {
      const existing = byCpfMap.get(doc.digits);
      const resolvedName = resolveOfficialSupplierDisplayName(
        rawName,
        doc.digits,
        autoDict,
        manualAliases
      );
      if (!existing) {
        byCpfMap.set(doc.digits, {
          key: `CPF::${doc.digits}`,
          docType: 'pf',
          cnpj14: '',
          cpf11: doc.digits,
          ugCode: '',
          cnpjFormatted: formatCpfCnpj(doc.digits),
          hasValidCnpj14: false,
          rawName,
          displayName: resolvedName.displayName,
          observedNames: [rawName],
          isTruncated: isTruncatedSupplierName(resolvedName.displayName),
          resolvedFromAutoDict: resolvedName.resolvedFromAutoDict,
          hasManualAlias: resolvedName.hasManualAlias,
          totalValue: sup.totalValue || 0,
          basePpsValue: sup.basePpsValue ?? sup.ppProntasValue ?? 0,
          liqObedeceValue: sup.liqObedeceValue || 0,
          liqNaoObedeceValue: sup.liqNaoObedeceValue || 0,
          valorPagoAno: sup.valorPagoAno || 0,
          totalCount: sup.totalCount || 0,
          naturezasDespesa: Array.from(new Set(sup.naturezasDespesa || [])),
          notasEmpenho: Array.from(new Set(sup.notasEmpenho || [])),
          sourceRowsCount: 1,
        });
      } else {
        existing.totalValue += sup.totalValue || 0;
        existing.basePpsValue += sup.basePpsValue ?? sup.ppProntasValue ?? 0;
        existing.liqObedeceValue += sup.liqObedeceValue || 0;
        existing.liqNaoObedeceValue += sup.liqNaoObedeceValue || 0;
        existing.valorPagoAno += sup.valorPagoAno || 0;
        existing.totalCount += sup.totalCount || 0;
        existing.sourceRowsCount += 1;
        if (!existing.observedNames.includes(rawName)) {
          existing.observedNames.push(rawName);
        }
        if (!existing.hasManualAlias && isCleanerOrLongerName(rawName, existing.displayName)) {
          existing.displayName = rawName;
          existing.isTruncated = isTruncatedSupplierName(existing.displayName);
        }
        for (const nat of sup.naturezasDespesa || []) {
          if (!existing.naturezasDespesa.includes(nat)) existing.naturezasDespesa.push(nat);
        }
        for (const ne of sup.notasEmpenho || []) {
          if (!existing.notasEmpenho.includes(ne)) existing.notasEmpenho.push(ne);
        }
      }
    } else {
      const nameKey = normalizeSupplierNameForMatching(rawName) || rawName.toUpperCase();
      const existing = bySemDocMap.get(nameKey);
      if (!existing) {
        bySemDocMap.set(nameKey, {
          key: `SEM_DOC::${nameKey}`,
          docType: 'sem_documento',
          cnpj14: '',
          cpf11: '',
          ugCode: '',
          cnpjFormatted: 'Sem documento',
          hasValidCnpj14: false,
          rawName,
          displayName: rawName,
          observedNames: [rawName],
          isTruncated: isTruncatedSupplierName(rawName),
          resolvedFromAutoDict: false,
          hasManualAlias: false,
          totalValue: sup.totalValue || 0,
          basePpsValue: sup.basePpsValue ?? sup.ppProntasValue ?? 0,
          liqObedeceValue: sup.liqObedeceValue || 0,
          liqNaoObedeceValue: sup.liqNaoObedeceValue || 0,
          valorPagoAno: sup.valorPagoAno || 0,
          totalCount: sup.totalCount || 0,
          naturezasDespesa: Array.from(new Set(sup.naturezasDespesa || [])),
          notasEmpenho: Array.from(new Set(sup.notasEmpenho || [])),
          sourceRowsCount: 1,
        });
      } else {
        existing.totalValue += sup.totalValue || 0;
        existing.basePpsValue += sup.basePpsValue ?? sup.ppProntasValue ?? 0;
        existing.liqObedeceValue += sup.liqObedeceValue || 0;
        existing.liqNaoObedeceValue += sup.liqNaoObedeceValue || 0;
        existing.valorPagoAno += sup.valorPagoAno || 0;
        existing.totalCount += sup.totalCount || 0;
        existing.sourceRowsCount += 1;
        for (const nat of sup.naturezasDespesa || []) {
          if (!existing.naturezasDespesa.includes(nat)) existing.naturezasDespesa.push(nat);
        }
        for (const ne of sup.notasEmpenho || []) {
          if (!existing.notasEmpenho.includes(ne)) existing.notasEmpenho.push(ne);
        }
      }
    }
  }

  const uniqueCnpjSuppliers = Array.from(byCnpjMap.values()).sort(
    (a, b) => b.totalValue - a.totalValue
  );
  const pessoaFisicaSuppliers = Array.from(byCpfMap.values()).sort(
    (a, b) => b.totalValue - a.totalValue
  );
  const ugSuppliers = Array.from(byUgMap.values()).sort(
    (a, b) => b.totalValue - a.totalValue
  );
  const semDocumentoSuppliers = Array.from(bySemDocMap.values()).sort(
    (a, b) => b.totalValue - a.totalValue
  );
  const allUniqueSuppliers = [
    ...uniqueCnpjSuppliers,
    ...ugSuppliers,
    ...pessoaFisicaSuppliers,
    ...semDocumentoSuppliers,
  ].sort((a, b) => b.totalValue - a.totalValue);

  return {
    uniqueCnpjSuppliers,
    pessoaFisicaSuppliers,
    ugSuppliers,
    semDocumentoSuppliers,
    withoutCnpjSuppliers: semDocumentoSuppliers,
    allUniqueSuppliers,
    uniqueCnpjCount: uniqueCnpjSuppliers.length,
    pessoaFisicaCount: pessoaFisicaSuppliers.length,
    ugCount: ugSuppliers.length,
    semDocumentoCount: semDocumentoSuppliers.length,
    withoutCnpjCount: semDocumentoSuppliers.length,
  };
}

// ---------------------------------------------------------------------------
// Placar de classificação: foco em Pessoas Jurídicas (PJ) + informativo Repasses/PF/Sem doc
// ---------------------------------------------------------------------------

export function computeClassificationScoreboard(
  uniqueSuppliers: DeduplicatedSupplierRow[],
  resolveFn: (sup: DeduplicatedSupplierRow) => {
    category: CategoryDefinition;
    origin: 'manual' | 'padrao_sistema' | 'automatica' | 'padrao';
    autoSubOrigin?: 'nome' | 'empenho';
    reason?: string;
  }
): ClassificationScoreboard {
  let uniqueCnpjCount = 0;
  let pfCount = 0;
  let pfValue = 0;
  let pfClassifiedCount = 0;
  let semDocumentoCount = 0;
  let semDocumentoValue = 0;
  let semDocumentoClassifiedCount = 0;
  let repassesCount = 0;
  let repassesValue = 0;
  let ugCount = 0;

  let pjTotalValue = 0;
  let pjClassifiedCount = 0;
  let pjClassifiedValue = 0;

  const byOrigin = {
    manual: { count: 0, value: 0 },
    nome: { count: 0, value: 0 },
    empenho: { count: 0, value: 0 },
    pendente: { count: 0, value: 0 },
  };

  for (const sup of uniqueSuppliers) {
    const val = Math.max(0, sup.totalValue || 0);
    const res = resolveFn(sup);
    const isClassified = res.category.id !== 'cat_outros';

    const docType: SupplierDocType =
      sup.docType ||
      (sup.hasValidCnpj14 ? 'pj' : sup.ugCode ? 'ug' : sup.cpf11 ? 'pf' : 'sem_documento');

    if (docType === 'ug') {
      ugCount++;
    }

    // Repasses e obrigações institucionais ficam separados do placar PJ de fornecedores
    if (isInstitutionalCategory(res.category)) {
      repassesCount++;
      repassesValue += val;
      continue;
    }

    if (docType === 'pf') {
      pfCount++;
      pfValue += val;
      if (isClassified) pfClassifiedCount++;
      continue;
    }

    if (docType === 'sem_documento') {
      semDocumentoCount++;
      semDocumentoValue += val;
      if (isClassified) semDocumentoClassifiedCount++;
      continue;
    }

    // Pessoa Jurídica fornecedora (CNPJ de 14 dígitos, ou UG caso categoria institucional tenha sido excluída)
    uniqueCnpjCount++;
    pjTotalValue += val;

    if (!isClassified) {
      byOrigin.pendente.count += 1;
      byOrigin.pendente.value += val;
      continue;
    }

    pjClassifiedCount += 1;
    pjClassifiedValue += val;

    if (res.origin === 'manual') {
      byOrigin.manual.count += 1;
      byOrigin.manual.value += val;
    } else if (res.origin === 'automatica') {
      const sub =
        res.autoSubOrigin ||
        (String(res.reason || '').toLowerCase().startsWith('nome') ? 'nome' : 'empenho');
      if (sub === 'nome') {
        byOrigin.nome.count += 1;
        byOrigin.nome.value += val;
      } else {
        byOrigin.empenho.count += 1;
        byOrigin.empenho.value += val;
      }
    }
  }

  const totalCount = uniqueCnpjCount;
  const unclassifiedCount = totalCount - pjClassifiedCount;
  const unclassifiedValue = Math.max(0, pjTotalValue - pjClassifiedValue);

  return {
    totalCount,
    allSuppliersCount: uniqueSuppliers.length,
    uniqueCnpjCount,
    withoutCnpjCount: semDocumentoCount,
    semDocumentoCount,
    semDocumentoValue: Math.round(semDocumentoValue * 100) / 100,
    semDocumentoClassifiedCount,
    pfCount,
    pfValue: Math.round(pfValue * 100) / 100,
    pfClassifiedCount,
    repassesCount,
    repassesValue: Math.round(repassesValue * 100) / 100,
    ugCount,
    classifiedCount: pjClassifiedCount,
    unclassifiedCount,
    classifiedCountPct: totalCount > 0 ? (pjClassifiedCount / totalCount) * 100 : 0,
    totalValue: Math.round(pjTotalValue * 100) / 100,
    classifiedValue: Math.round(pjClassifiedValue * 100) / 100,
    unclassifiedValue: Math.round(unclassifiedValue * 100) / 100,
    classifiedValuePct: pjTotalValue > 0 ? (pjClassifiedValue / pjTotalValue) * 100 : 0,
    byOrigin: {
      manual: {
        count: byOrigin.manual.count,
        value: Math.round(byOrigin.manual.value * 100) / 100,
      },
      nome: {
        count: byOrigin.nome.count,
        value: Math.round(byOrigin.nome.value * 100) / 100,
      },
      empenho: {
        count: byOrigin.empenho.count,
        value: Math.round(byOrigin.empenho.value * 100) / 100,
      },
      pendente: {
        count: byOrigin.pendente.count,
        value: Math.round(byOrigin.pendente.value * 100) / 100,
      },
    },
  };
}
