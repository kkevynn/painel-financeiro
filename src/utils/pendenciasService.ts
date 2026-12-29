/**
 * Serviço de Pendências (calculadas sempre a partir dos dados atuais — determinístico em qualquer navegador)
 * e Agrupamento/Migração de Eventos (rotina).
 *
 * Regras:
 * - Pendências NÃO dependem de comparar importações; somem sozinhas quando a condição deixa de existir.
 * - O contador do cabeçalho exibe apenas pendências abertas (`status === 'aberta'`).
 * - Eventos de rotina (confirmação de pagamento, alteração de situação) são agrupados por dia + tipo.
 * - Rejeições/cancelamentos permanecem individuais.
 */

import { CategoryDefinition, FileData, ToastAlert } from '../types';
import {
  getCategories,
  getSupplierOverrides,
  hasActiveInstitutionalCategory,
  isRepasseInstitucional,
} from './categoryService';
import { InstitutionalGroupFilter } from './institutionalTransfersService';
import { normalizeCpfCnpj } from './documentNormalization';
import {
  formatBRL,
  parseCurrencyValue,
  parseFavorecidoField,
  resolveEffectiveFavorecidoCol,
} from './excelParser';
import { OrdemBancariaItem } from './ordemBancariaParser';
import {
  classifySituacaoSigef,
  contaComoPago,
  PPNC_CONTA_COMO_PAGO,
} from './situacoesSigef';
import {
  computeObAgeDays,
  linkOrdensBancariasToBasePps,
  normalizePpLookupKey,
  parseObDateToUtcMs,
} from './obPpStatus';
import {
  buildSourcesFreshnessSummary,
  selectAuthoritativeBasePps,
} from './sourceDateUtils';
import {
  buildGeneratedPpNlIndex,
  checkNlAlreadyConvertedToPp,
  normalizeNlKey,
} from './nlQueueDedupe';
import {
  EventoCategoria,
  GRAVIDADE_WEIGHT,
  GroupedAlertEvent,
  PENDENCIAS_CONFIG,
  PENDENCIA_TIPOS_META,
  PendenciaGravidade,
  PendenciaGroupSummary,
  PendenciaItem,
  PendenciaStateRecord,
  PendenciaTipo,
  PendenciaWorkflowStatus,
} from './pendenciasConfig';

const PENDENCIA_STATES_STORAGE_KEY = 'painel_fes_pendencias_states_v1';
export const PENDENCIAS_STATE_CHANGED_EVENT = 'finance_pendencias_state_changed';

const PP_REGEX = /\b(20\d{2}PP\d{4,})\b/i;
const OB_REGEX = /\b(20\d{2}OB\d{4,})\b/i;
const NL_REGEX = /\b(20\d{2})NL\d{4,}\b/i;

// ---------------------------------------------------------------------------
// Estado persistido das pendências (em_analise / resolvida)
// ---------------------------------------------------------------------------

let pendenciaStatesMemoryCache: Record<string, PendenciaStateRecord> | null = null;
const pendenciaListeners = new Set<() => void>();

export function getPendenciaStates(): Record<string, PendenciaStateRecord> {
  if (pendenciaStatesMemoryCache) return { ...pendenciaStatesMemoryCache };
  try {
    const raw = typeof localStorage !== 'undefined' ? localStorage.getItem(PENDENCIA_STATES_STORAGE_KEY) : null;
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
        pendenciaStatesMemoryCache = parsed;
        return { ...parsed };
      }
    }
  } catch {
    // ignore storage errors
  }
  pendenciaStatesMemoryCache = {};
  return {};
}

function persistPendenciaStates(next: Record<string, PendenciaStateRecord>, silent = false) {
  pendenciaStatesMemoryCache = { ...next };
  try {
    if (typeof localStorage !== 'undefined') {
      localStorage.setItem(PENDENCIA_STATES_STORAGE_KEY, JSON.stringify(next));
    }
  } catch {
    // ignore quota errors
  }
  if (!silent) {
    pendenciaListeners.forEach((fn) => {
      try {
        fn();
      } catch {
        // ignore
      }
    });
    if (typeof window !== 'undefined') {
      window.dispatchEvent(new Event(PENDENCIAS_STATE_CHANGED_EVENT));
    }
  }
}

export function setPendenciaWorkflowState(params: {
  id: string;
  status: PendenciaWorkflowStatus;
  userName: string;
  observacao?: string;
}): Record<string, PendenciaStateRecord> {
  const current = getPendenciaStates();
  const next = { ...current };
  if (params.status === 'aberta' && !params.observacao?.trim()) {
    delete next[params.id];
  } else {
    next[params.id] = {
      id: params.id,
      status: params.status,
      updatedBy: params.userName || 'Administrador',
      updatedAtIso: new Date().toISOString(),
      observacao: params.observacao?.trim() || current[params.id]?.observacao || undefined,
    };
  }
  persistPendenciaStates(next, false);
  return next;
}

export function setPendenciaState(
  id: string,
  params: {
    status: PendenciaWorkflowStatus;
    updatedBy?: string;
    observacao?: string;
  }
): Record<string, PendenciaStateRecord> {
  return setPendenciaWorkflowState({
    id,
    status: params.status,
    userName: params.updatedBy || 'Administrador',
    observacao: params.observacao,
  });
}

export function mergePendenciaStatesFromCloud(
  remoteStates: Record<string, PendenciaStateRecord> | string | null | undefined
): { merged: Record<string, PendenciaStateRecord>; localHadNewer: boolean } {
  const local = getPendenciaStates();
  let remote: Record<string, PendenciaStateRecord> = {};
  if (typeof remoteStates === 'string') {
    try {
      const p = JSON.parse(remoteStates);
      if (p && typeof p === 'object' && !Array.isArray(p)) remote = p;
    } catch {
      remote = {};
    }
  } else if (remoteStates && typeof remoteStates === 'object' && !Array.isArray(remoteStates)) {
    remote = remoteStates;
  }

  const merged: Record<string, PendenciaStateRecord> = { ...remote };
  let localHadNewer = false;

  for (const [id, lRec] of Object.entries(local)) {
    const rRec = merged[id];
    if (!rRec) {
      merged[id] = lRec;
      localHadNewer = true;
    } else {
      const lTime = new Date(lRec.updatedAtIso || 0).getTime() || 0;
      const rTime = new Date(rRec.updatedAtIso || 0).getTime() || 0;
      if (lTime > rTime) {
        merged[id] = lRec;
        localHadNewer = true;
      }
    }
  }

  persistPendenciaStates(merged, false);
  return { merged, localHadNewer };
}

export function clearPendenciaStates(silent = false): void {
  persistPendenciaStates({}, silent);
}

export function subscribePendenciaStates(listener: () => void): () => void {
  pendenciaListeners.add(listener);
  return () => {
    pendenciaListeners.delete(listener);
  };
}

// ---------------------------------------------------------------------------
// Reconciliação compartilhada Pagamentos por Fonte × Painel Geral
// ---------------------------------------------------------------------------

export interface PaidPpMissingObRecord {
  pp: string;
  ob: string;
  situacao: string;
  fornecedor: string;
  cnpj: string;
  valor: number;
  dataReferencia?: string;
}

export interface PagamentosPainelReconciliation {
  paidPpsWithoutObReport: PaidPpMissingObRecord[];
  paidPpsWithoutObCount: number;
  paidPpsWithoutObValue: number;
  obsWithoutBasePpCount: number;
  obsWithoutBasePpValue: number;
  obsWithoutBasePpItems: Array<{
    ob: string;
    pp: string;
    fornecedor: string;
    cnpj: string;
    valor: number;
    dataReferencia: string;
  }>;
  painelPagoAnoTotal: number;
  obReportPagoTotal: number;
  diferencaPainelMenosOb: number;
  totalPaidBasePpsCount: number;
  matchedPaidBasePpsCount: number;
  matchedPaidCoverageRatio: number;
  isObReportMissingOrIncomplete: boolean;
}

function readCell(row: Record<string, any>, col?: string): string {
  if (!col) return '';
  const v = row[col];
  return v !== undefined && v !== null ? String(v).trim() : '';
}

function readPpFromRow(row: Record<string, any>, file: FileData): string {
  const candidates = [file.detectedPpCol, file.detectedNumeroCol].filter(Boolean) as string[];
  for (const c of candidates) {
    const k = normalizePpLookupKey(row[c]);
    if (k) return k;
  }
  for (const key in row) {
    const v = row[key];
    if (typeof v !== 'string' || v.length < 10) continue;
    if (v.indexOf('PP') === -1 && v.indexOf('pp') === -1) continue;
    const m = v.match(PP_REGEX);
    if (m) return m[1].toUpperCase();
  }
  return '';
}

function readObFromRow(row: Record<string, any>, file: FileData): string {
  if (file.detectedObCol) {
    const cell = row[file.detectedObCol];
    if (cell) {
      const raw = String(cell).trim().toUpperCase();
      const m = raw.match(OB_REGEX);
      if (m) return m[1];
      if (raw && raw !== '-' && raw !== '0' && raw !== 'N/I') return raw;
    }
  }
  for (const key in row) {
    const v = row[key];
    if (typeof v !== 'string' || v.length < 10) continue;
    if (v.indexOf('OB') === -1 && v.indexOf('ob') === -1) continue;
    const m = v.match(OB_REGEX);
    if (m) return m[1].toUpperCase();
  }
  return '';
}

function readSupplierFromRow(
  row: Record<string, any>,
  file: FileData,
  resolvedFavCol?: string
): { name: string; cnpj: string } {
  const favCol = resolvedFavCol !== undefined ? resolvedFavCol : resolveEffectiveFavorecidoCol(file);
  const rawFav = favCol ? readCell(row, favCol) : '';
  const parsed = parseFavorecidoField(rawFav);
  const rawCnpjCol = file.detectedCnpjCol ? readCell(row, file.detectedCnpjCol) : '';
  const cnpj = rawCnpjCol || parsed.cnpj || 'N/I';
  const name = parsed.name || rawFav || 'Não informado';
  return { name, cnpj };
}

function readRowValor(row: Record<string, any>, file: FileData): number {
  if (file.detectedValorCol && row[file.detectedValorCol] !== undefined) {
    const v = parseCurrencyValue(row[file.detectedValorCol]);
    if (Number.isFinite(v) && v > 0) return v;
    if (v === 0) return 0;
  }
  for (const key in row) {
    if (/valor|vlr|liquido|total/i.test(key)) {
      const v = parseCurrencyValue(row[key]);
      if (Number.isFinite(v) && v > 0) return v;
    }
  }
  return 0;
}

export interface PagamentosReconciliationOptions {
  groupFilter?: InstitutionalGroupFilter;
  categories?: CategoryDefinition[];
  overrides?: Record<string, string>;
}

/**
 * Calcula a conciliação exata entre a Base de PPs autorizada e o relatório de Ordens Bancárias:
 * - PPs pagas (PPCB/CB/CM/PPNC/CBNC) na Base de PPs que não aparecem no relatório de OB (ou sem data de OB)
 * - OBs no relatório de OB cuja PP não consta na Base de PPs mais recente
 */
export function computePagamentosPainelReconciliation(
  files: FileData[],
  ordensBancariasList?: OrdemBancariaItem[] | null,
  referenceDate: Date = new Date(),
  options?: PagamentosReconciliationOptions
): PagamentosPainelReconciliation {
  const safeFiles = Array.isArray(files) ? files : [];
  const safeObs = Array.isArray(ordensBancariasList) ? ordensBancariasList : [];
  const baseSel = selectAuthoritativeBasePps(safeFiles);
  const latestBase = baseSel.latestFile;

  const groupFilter: InstitutionalGroupFilter = options?.groupFilter || 'all';
  const categories = options?.categories ?? getCategories();
  const overrides = options?.overrides ?? getSupplierOverrides();
  const applyGroupFilter = groupFilter !== 'all' && hasActiveInstitutionalCategory(categories);
  const instCheckCache = new Map<string, boolean>();
  const matchesSelectedGroup = (name: string, cnpj: string): boolean => {
    if (!applyGroupFilter) return true;
    const cacheKey = `${cnpj}|${name}`;
    let isInst = instCheckCache.get(cacheKey);
    if (isInst === undefined) {
      isInst = isRepasseInstitucional({ name, cnpj }, categories, overrides);
      instCheckCache.set(cacheKey, isInst);
    }
    return groupFilter === 'repasses' ? isInst : !isInst;
  };

  const obByPp = new Map<string, OrdemBancariaItem>();
  const obByObCode = new Map<string, OrdemBancariaItem>();
  for (const ob of safeObs) {
    const ppKey = normalizePpLookupKey(ob.pp);
    if (ppKey && !obByPp.has(ppKey)) {
      obByPp.set(ppKey, ob);
    }
    const obClean = (ob.ob || '').trim().toUpperCase();
    if (obClean && !obByObCode.has(obClean)) {
      obByObCode.set(obClean, ob);
    }
  }

  const paidPpsWithoutObReport: PaidPpMissingObRecord[] = [];
  let paidPpsWithoutObValue = 0;
  let painelPagoAnoTotal = 0;
  let totalPaidBasePpsCount = 0;

  if (latestBase && Array.isArray(latestBase.rows)) {
    const seenPp = new Set<string>();
    const latestBaseFavCol = resolveEffectiveFavorecidoCol(latestBase);
    for (const row of latestBase.rows) {
      const ppKey = readPpFromRow(row, latestBase);
      if (!ppKey || seenPp.has(ppKey)) continue;
      seenPp.add(ppKey);

      const sitRaw = readCell(row, latestBase.detectedSituacaoCol);
      const cls = classifySituacaoSigef(sitRaw, 'PP');
      if (!contaComoPago(cls, PPNC_CONTA_COMO_PAGO)) continue;

      const valor = readRowValor(row, latestBase);
      if (valor <= 0) continue;

      const sup = readSupplierFromRow(row, latestBase, latestBaseFavCol);
      if (!matchesSelectedGroup(sup.name, sup.cnpj)) continue;

      totalPaidBasePpsCount += 1;
      painelPagoAnoTotal += valor;

      const obCode = readObFromRow(row, latestBase);
      const matchedOb = obByPp.get(ppKey) || (obCode ? obByObCode.get(obCode) : undefined);
      const hasObDate = Boolean(
        matchedOb && parseObDateToUtcMs(matchedOb.dataReferencia, matchedOb.dataIso) !== null
      );

      if (!matchedOb || !hasObDate) {
        paidPpsWithoutObReport.push({
          pp: ppKey,
          ob: obCode || matchedOb?.ob || '',
          situacao: cls.sigla || sitRaw,
          fornecedor: sup.name,
          cnpj: sup.cnpj,
          valor,
          dataReferencia: matchedOb?.dataReferencia || '',
        });
        paidPpsWithoutObValue += valor;
      }
    }
  }

  paidPpsWithoutObReport.sort((a, b) => b.valor - a.valor);

  const matchedPaidBasePpsCount = Math.max(0, totalPaidBasePpsCount - paidPpsWithoutObReport.length);
  const matchedPaidCoverageRatio =
    totalPaidBasePpsCount > 0 ? matchedPaidBasePpsCount / totalPaidBasePpsCount : 1;
  const isObReportMissingOrIncomplete =
    totalPaidBasePpsCount > 0 &&
    (safeObs.length === 0 || matchedPaidCoverageRatio < PENDENCIAS_CONFIG.OB_REPORT_MIN_COVERAGE_RATIO);

  const linked = linkOrdensBancariasToBasePps(safeObs, safeFiles, referenceDate);
  let obReportPagoTotal = 0;
  const obsWithoutBasePpItems: PagamentosPainelReconciliation['obsWithoutBasePpItems'] = [];
  let obsWithoutBasePpValue = 0;

  for (const it of linked.items) {
    if (!matchesSelectedGroup(it.favorecidoName || '', it.favorecidoCnpj || '')) continue;
    if (contaComoPago(it.grupoSituacaoPp, PPNC_CONTA_COMO_PAGO)) {
      obReportPagoTotal += it.valor;
    } else if (it.grupoSituacaoPp === 'sem_vinculo') {
      obsWithoutBasePpItems.push({
        ob: it.ob,
        pp: it.pp || '',
        fornecedor: it.favorecidoName || 'Não informado',
        cnpj: it.favorecidoCnpj || 'N/I',
        valor: it.valor,
        dataReferencia: it.dataReferencia || '',
      });
      obsWithoutBasePpValue += it.valor;
    }
  }
  obsWithoutBasePpItems.sort((a, b) => b.valor - a.valor);

  return {
    paidPpsWithoutObReport,
    paidPpsWithoutObCount: paidPpsWithoutObReport.length,
    paidPpsWithoutObValue: Math.round(paidPpsWithoutObValue * 100) / 100,
    obsWithoutBasePpCount: obsWithoutBasePpItems.length,
    obsWithoutBasePpValue: Math.round(obsWithoutBasePpValue * 100) / 100,
    obsWithoutBasePpItems,
    painelPagoAnoTotal: Math.round(painelPagoAnoTotal * 100) / 100,
    obReportPagoTotal: Math.round(obReportPagoTotal * 100) / 100,
    diferencaPainelMenosOb: Math.round((painelPagoAnoTotal - obReportPagoTotal) * 100) / 100,
    totalPaidBasePpsCount,
    matchedPaidBasePpsCount,
    matchedPaidCoverageRatio,
    isObReportMissingOrIncomplete,
  };
}

// ---------------------------------------------------------------------------
// Cálculo determinístico de Pendências (tipos a..f)
// ---------------------------------------------------------------------------

export interface ComputePendenciasOptions {
  referenceDate?: Date;
  ordensBancariasFileName?: string;
  states?: Record<string, PendenciaStateRecord>;
  ppncDiasLimite?: number;
  aoDiasLimite?: number;
  fonteDesatualizadaHoras?: number;
  excluirRepassesDaLista?: boolean;
  categories?: CategoryDefinition[];
  overrides?: Record<string, string>;
}

export function computePendencias(
  files: FileData[],
  ordensBancariasList?: OrdemBancariaItem[] | null,
  options?: ComputePendenciasOptions
): PendenciaItem[] {
  const safeFiles = Array.isArray(files) ? files : [];
  const safeObs = Array.isArray(ordensBancariasList) ? ordensBancariasList : [];
  const refDate = options?.referenceDate ? new Date(options.referenceDate.getTime()) : new Date();
  const currentYear = refDate.getFullYear();
  const states = options?.states ?? getPendenciaStates();
  const ppncLimit = options?.ppncDiasLimite ?? PENDENCIAS_CONFIG.PPNC_DIAS_LIMITE;
  const aoLimit = options?.aoDiasLimite ?? PENDENCIAS_CONFIG.AO_EM_ANDAMENTO_DIAS_LIMITE;
  const staleHours = options?.fonteDesatualizadaHoras ?? PENDENCIAS_CONFIG.FONTE_DESATUALIZADA_HORAS;

  const categories = options?.categories ?? getCategories();
  const overrides = options?.overrides ?? getSupplierOverrides();
  const excluirRepasses =
    (options?.excluirRepassesDaLista ?? PENDENCIAS_CONFIG.EXCLUIR_REPASSES_DA_LISTA) &&
    hasActiveInstitutionalCategory(categories);

  const instSupplierCache = new Map<string, boolean>();
  const isSupplierInstitutional = (sup: { name: string; cnpj: string }): boolean => {
    if (!excluirRepasses) return false;
    const cacheKey = `${sup.cnpj}|${sup.name}`;
    let hit = instSupplierCache.get(cacheKey);
    if (hit === undefined) {
      hit = isRepasseInstitucional(sup, categories, overrides);
      instSupplierCache.set(cacheKey, hit);
    }
    return hit;
  };

  const buildAgencyBucketKey = (sup: { name: string; cnpj: string }): string => {
    const doc = normalizeCpfCnpj(sup.cnpj);
    if (doc.type === 'ug' && doc.digits) return `UG::${doc.digits}`;
    if ((doc.type === 'cnpj' || doc.type === 'cpf') && doc.digits) return doc.digits;
    return sup.name.trim().toUpperCase() || 'ORGAO';
  };

  const items: PendenciaItem[] = [];

  const attachState = (raw: Omit<PendenciaItem, 'status' | 'updatedBy' | 'updatedAtIso' | 'observacao'>): PendenciaItem => {
    const st = states[raw.id];
    return {
      ...raw,
      status: st?.status || 'aberta',
      updatedBy: st?.updatedBy,
      updatedAtIso: st?.updatedAtIso,
      observacao: st?.observacao,
    };
  };

  // Índice rápido de OB por PP e por OB para obter data da OB
  const obByPp = new Map<string, OrdemBancariaItem>();
  const obByCode = new Map<string, OrdemBancariaItem>();
  for (const ob of safeObs) {
    const ppKey = normalizePpLookupKey(ob.pp);
    if (ppKey && !obByPp.has(ppKey)) obByPp.set(ppKey, ob);
    const obCode = (ob.ob || '').trim().toUpperCase();
    if (obCode && !obByCode.has(obCode)) obByCode.set(obCode, ob);
  }

  const baseSel = selectAuthoritativeBasePps(safeFiles);
  const latestBase = baseSel.latestFile;

  interface RepassePpncBucket {
    key: string;
    fornecedor: string;
    cnpj: string;
    count: number;
    valor: number;
    oldestAgeDays: number | null;
    oldestDataReferencia: string;
  }
  const repassesPpncBuckets = new Map<string, RepassePpncBucket>();

  // (a) PPNC/CBNC > 15 dias, (b) AO/em_andamento > 5 dias, (c) Rejeitadas (RJ)
  if (latestBase && Array.isArray(latestBase.rows)) {
    const seenPp = new Set<string>();
    const latestBaseFavCol = resolveEffectiveFavorecidoCol(latestBase);
    for (const row of latestBase.rows) {
      const ppKey = readPpFromRow(row, latestBase);
      if (!ppKey || seenPp.has(ppKey)) continue;
      seenPp.add(ppKey);

      const sitRaw = readCell(row, latestBase.detectedSituacaoCol);
      const cls = classifySituacaoSigef(sitRaw, 'PP');
      // Ignora rapidamente PPs pagas confirmadas (PPCB/CB/CM) e encerradas (C/REPP/RENE) que nunca geram pendência individual
      if (
        cls.grupo !== 'pago_aguardando_pp' &&
        cls.grupo !== 'em_andamento' &&
        cls.grupo !== 'problema_banco'
      ) {
        continue;
      }

      const valor = readRowValor(row, latestBase);
      const obCode = readObFromRow(row, latestBase);
      const sup = readSupplierFromRow(row, latestBase, latestBaseFavCol);

      const matchedOb = obByPp.get(ppKey) || (obCode ? obByCode.get(obCode) : undefined);
      const rowDataColVal = latestBase.detectedDataCol ? readCell(row, latestBase.detectedDataCol) : '';
      const obAgeDays = matchedOb
        ? computeObAgeDays(matchedOb.dataReferencia, matchedOb.dataIso, refDate)
        : null;
      const fallbackRowAgeDays =
        obAgeDays !== null
          ? obAgeDays
          : rowDataColVal
          ? computeObAgeDays(rowDataColVal, undefined, refDate)
          : null;

      // (a) PPNC / CBNC há mais de 15 dias (idade pela data da OB)
      if (cls.grupo === 'pago_aguardando_pp') {
        if (isSupplierInstitutional(sup)) {
          const bKey = buildAgencyBucketKey(sup);
          let b = repassesPpncBuckets.get(bKey);
          if (!b) {
            b = {
              key: bKey,
              fornecedor: sup.name,
              cnpj: sup.cnpj,
              count: 0,
              valor: 0,
              oldestAgeDays: null,
              oldestDataReferencia: '',
            };
            repassesPpncBuckets.set(bKey, b);
          }
          b.count += 1;
          b.valor += valor;
          if (obAgeDays !== null && (b.oldestAgeDays === null || obAgeDays > b.oldestAgeDays)) {
            b.oldestAgeDays = obAgeDays;
            b.oldestDataReferencia = matchedOb?.dataReferencia || '';
          }
          continue;
        }

        if (obAgeDays !== null && obAgeDays > ppncLimit) {
          const gravidade: PendenciaGravidade =
            obAgeDays > 60 || valor >= 100000 ? 'alta' : 'media';
          items.push(
            attachState({
              id: `ppnc_antiga::${ppKey}`,
              tipo: 'ppnc_antiga',
              gravidade,
              titulo: `${ppKey} (${cls.sigla}) aguardando confirmação há ${obAgeDays} dias`,
              descricao: `OB ${obCode || matchedOb?.ob || '—'} emitida em ${matchedOb?.dataReferencia || '—'}. Dinheiro já saiu, PP pendente de confirmação no SIGEF.`,
              fornecedor: sup.name,
              cnpj: sup.cnpj,
              valor,
              idadeDias: obAgeDays,
              pp: ppKey,
              ob: obCode || matchedOb?.ob || '',
              situacao: cls.sigla,
              dataReferencia: matchedOb?.dataReferencia || '',
              extratoFiltroInicial: 'ppnc_antigas',
            })
          );
        }
        continue;
      }

      // (b) AO ou em_andamento há mais de 5 dias (idade pela data da OB quando houver)
      if (cls.grupo === 'em_andamento') {
        if (isSupplierInstitutional(sup)) continue;
        if (fallbackRowAgeDays !== null && fallbackRowAgeDays > aoLimit) {
          const gravidade: PendenciaGravidade =
            fallbackRowAgeDays > 15 || valor >= 200000 ? 'alta' : 'media';
          items.push(
            attachState({
              id: `pp_em_andamento::${ppKey}`,
              tipo: 'pp_em_andamento_parada',
              gravidade,
              titulo: `${ppKey} (${cls.sigla}) em andamento há ${fallbackRowAgeDays} dias`,
              descricao: `${cls.descricao}${obCode ? ` · OB ${obCode}` : ''}${matchedOb?.dataReferencia ? ` · Data OB ${matchedOb.dataReferencia}` : rowDataColVal ? ` · Data ${rowDataColVal}` : ''}.`,
              fornecedor: sup.name,
              cnpj: sup.cnpj,
              valor,
              idadeDias: fallbackRowAgeDays,
              pp: ppKey,
              ob: obCode || matchedOb?.ob || '',
              situacao: cls.sigla,
              dataReferencia: matchedOb?.dataReferencia || rowDataColVal || '',
              extratoFiltroInicial: 'all',
            })
          );
        }
        continue;
      }

      // (c) Rejeitadas pelo banco (RJ) — SEMPRE alerta, inclusive para repasses institucionais
      if (cls.grupo === 'problema_banco') {
        items.push(
          attachState({
            id: `pp_rejeitada::${ppKey}`,
            tipo: 'pp_rejeitada',
            gravidade: 'alta',
            titulo: `${ppKey} rejeitada pelo banco (${cls.sigla || 'RJ'})`,
            descricao: `${cls.descricao}${obCode ? ` · OB ${obCode}` : ''}${matchedOb?.dataReferencia ? ` · Data OB ${matchedOb.dataReferencia}` : ''}.`,
            fornecedor: sup.name,
            cnpj: sup.cnpj,
            valor,
            idadeDias: fallbackRowAgeDays,
            pp: ppKey,
            ob: obCode || matchedOb?.ob || '',
            situacao: cls.sigla || 'RJ',
            dataReferencia: matchedOb?.dataReferencia || rowDataColVal || '',
            extratoFiltroInicial: 'problema_banco',
          })
        );
      }
    }
  }

  // Resumo por órgão (1 linha de gravidade baixa por órgão) para PPNC/CBNC de Repasses institucionais
  for (const b of repassesPpncBuckets.values()) {
    const valorRounded = Math.round(b.valor * 100) / 100;
    const agePart =
      b.oldestAgeDays !== null
        ? ` · mais antiga há ${b.oldestAgeDays} ${b.oldestAgeDays === 1 ? 'dia' : 'dias'}${
            b.oldestDataReferencia ? ` (${b.oldestDataReferencia})` : ''
          }`
        : '';
    items.push(
      attachState({
        id: `repasses_aguardando_pp::${b.key}`,
        tipo: 'repasses_aguardando_pp',
        gravidade: 'baixa',
        titulo: `${b.fornecedor}: ${b.count.toLocaleString('pt-BR')} ${
          b.count === 1 ? 'PP aguardando confirmação' : 'PPs aguardando confirmação'
        }`,
        descricao: `Repasse institucional com ${b.count.toLocaleString('pt-BR')} ${
          b.count === 1 ? 'PP' : 'PPs'
        } em PPNC/CBNC (${formatBRL(valorRounded)})${agePart}.`,
        fornecedor: b.fornecedor,
        cnpj: b.cnpj,
        valor: valorRounded,
        idadeDias: b.oldestAgeDays,
        quantidadeDocs: b.count,
        dataReferencia: b.oldestDataReferencia || '',
        extratoFiltroInicial: 'aguardando_pp',
      })
    );
  }

  // (d) NLs de exercícios anteriores ainda nas filas Obedece e Não obedece (agrupadas por fornecedor)
  const nlIndex = buildGeneratedPpNlIndex(safeFiles, safeObs);
  interface PriorYearSupplierBucket {
    key: string;
    fornecedor: string;
    cnpj: string;
    valorTotal: number;
    count: number;
    oldestYear: number;
    oldestNl: string;
    oldestAgeDays: number | null;
    stages: Set<string>;
  }
  const priorYearBuckets = new Map<string, PriorYearSupplierBucket>();
  const seenQueueNls = new Set<string>();

  for (const file of safeFiles) {
    if (file.stage !== 'obedece' && file.stage !== 'nao_obedece') continue;
    if (!Array.isArray(file.rows)) continue;
    const stageLabel = file.stage === 'obedece' ? 'Obedece' : 'Não obedece';
    const queueFavCol = resolveEffectiveFavorecidoCol(file);

    for (const row of file.rows) {
      let nlRaw = file.detectedNumeroCol ? readCell(row, file.detectedNumeroCol) : '';
      if (!nlRaw) {
        for (const key in row) {
          const v = row[key];
          if (typeof v === 'string' && v.length >= 10 && (v.indexOf('NL') !== -1 || v.indexOf('nl') !== -1) && NL_REGEX.test(v)) {
            nlRaw = v;
            break;
          }
        }
      }
      const nlKey = normalizeNlKey(nlRaw);
      if (!nlKey) continue;
      if (seenQueueNls.has(`${file.stage}::${nlKey}`)) continue;
      seenQueueNls.add(`${file.stage}::${nlKey}`);

      if (checkNlAlreadyConvertedToPp(nlKey, nlIndex)) continue;

      const yearMatch = nlKey.match(/^(20\d{2})NL/);
      if (!yearMatch) continue;
      const nlYear = Number(yearMatch[1]);
      if (!Number.isFinite(nlYear) || nlYear >= currentYear) continue;

      const valor = readRowValor(row, file);
      if (valor <= 0) continue;

      const sup = readSupplierFromRow(row, file, queueFavCol);
      if (isSupplierInstitutional(sup)) continue;
      const parsedDoc = normalizeCpfCnpj(sup.cnpj);
      const bucketKey =
        parsedDoc.type === 'ug' && parsedDoc.digits
          ? `UG::${parsedDoc.digits}`
          : (parsedDoc.type === 'cnpj' || parsedDoc.type === 'cpf') && parsedDoc.digits
          ? parsedDoc.digits
          : sup.name.trim().toUpperCase();

      const aceiteRaw = file.detectedDataAceiteCol
        ? readCell(row, file.detectedDataAceiteCol)
        : file.detectedDataCol
        ? readCell(row, file.detectedDataCol)
        : '';
      let ageDays = aceiteRaw ? computeObAgeDays(aceiteRaw, undefined, refDate) : null;
      if (ageDays === null) {
        ageDays = computeObAgeDays(`01/07/${nlYear}`, `${nlYear}-07-01`, refDate);
      }

      let bucket = priorYearBuckets.get(bucketKey);
      if (!bucket) {
        bucket = {
          key: bucketKey,
          fornecedor: sup.name,
          cnpj: sup.cnpj,
          valorTotal: 0,
          count: 0,
          oldestYear: nlYear,
          oldestNl: nlKey,
          oldestAgeDays: ageDays,
          stages: new Set<string>(),
        };
        priorYearBuckets.set(bucketKey, bucket);
      }
      bucket.valorTotal += valor;
      bucket.count += 1;
      bucket.stages.add(stageLabel);
      if (nlYear < bucket.oldestYear || (nlYear === bucket.oldestYear && nlKey < bucket.oldestNl)) {
        bucket.oldestYear = nlYear;
        bucket.oldestNl = nlKey;
      }
      if (ageDays !== null && (bucket.oldestAgeDays === null || ageDays > bucket.oldestAgeDays)) {
        bucket.oldestAgeDays = ageDays;
      }
    }
  }

  for (const b of priorYearBuckets.values()) {
    const yearsOld = currentYear - b.oldestYear;
    const gravidade: PendenciaGravidade =
      yearsOld >= 3 || b.valorTotal >= 250000 ? 'alta' : 'media';
    const filasText = Array.from(b.stages).join(' e ');
    items.push(
      attachState({
        id: `nl_exercicio_anterior::${b.key}`,
        tipo: 'nl_exercicio_anterior',
        gravidade,
        titulo: `${b.count} ${b.count === 1 ? 'NL' : 'NLs'} de exercício anterior na fila (${filasText})`,
        descricao: `NL mais antiga: ${b.oldestNl} (exercício ${b.oldestYear}). Total na fila: ${formatBRL(b.valorTotal)}.`,
        fornecedor: b.fornecedor,
        cnpj: b.cnpj,
        valor: Math.round(b.valorTotal * 100) / 100,
        idadeDias: b.oldestAgeDays,
        quantidadeDocs: b.count,
        nlMaisAntiga: b.oldestNl,
        extratoFiltroInicial: 'all',
      })
    );
  }

  // (e) PPs pagas sem data/OB e OBs sem PP na Base de PPs
  const recon = computePagamentosPainelReconciliation(safeFiles, safeObs, refDate, {
    groupFilter: excluirRepasses ? 'fornecedores' : 'all',
    categories,
    overrides,
  });
  if (recon.isObReportMissingOrIncomplete) {
    const pctCoverage = Math.round(recon.matchedPaidCoverageRatio * 100);
    items.push(
      attachState({
        id: 'reconciliacao::ob_relatorio_incompleto',
        tipo: 'reconciliacao_ob_pp',
        gravidade: 'media',
        titulo: 'Relatório de OB não carregado ou incompleto: reimporte',
        descricao:
          safeObs.length === 0
            ? `Nenhuma Ordem Bancária carregada para conciliar com as ${recon.totalPaidBasePpsCount.toLocaleString('pt-BR')} PPs pagas da Base de PPs. Reimporte o relatório completo de OBs.`
            : `Apenas ${recon.matchedPaidBasePpsCount.toLocaleString('pt-BR')} de ${recon.totalPaidBasePpsCount.toLocaleString('pt-BR')} PPs pagas (${pctCoverage}%) foram encontradas no relatório de OB. Reimporte a planilha completa de OBs.`,
        fornecedor: 'Conciliação Base de PPs × OBs',
        cnpj: '',
        valor: 0,
        idadeDias: null,
        quantidadeDocs: recon.totalPaidBasePpsCount,
      })
    );
  } else {
    if (recon.paidPpsWithoutObCount > 0) {
      const missingValue = Math.round(recon.paidPpsWithoutObValue * 100) / 100;
      const missingLabel =
        recon.paidPpsWithoutObCount === 1
          ? 'PP paga não encontrada no relatório de OB'
          : 'PPs pagas não encontradas no relatório de OB';
      items.push(
        attachState({
          id: 'reconciliacao::pps_pagas_sem_ob',
          tipo: 'reconciliacao_ob_pp',
          gravidade: missingValue >= 500000 ? 'media' : 'baixa',
          titulo: `${recon.paidPpsWithoutObCount.toLocaleString('pt-BR')} ${missingLabel} (${formatBRL(missingValue)})`,
          descricao: `Diferença para o painel: ${formatBRL(recon.diferencaPainelMenosOb)}. Valor refere-se somente às PPs pagas da Base de PPs ausentes no relatório de OB.`,
          fornecedor: 'Conciliação Base de PPs × OBs',
          cnpj: '',
          valor: missingValue,
          idadeDias: null,
          quantidadeDocs: recon.paidPpsWithoutObCount,
        })
      );
    }
    if (recon.obsWithoutBasePpCount > 0) {
      items.push(
        attachState({
          id: 'reconciliacao::obs_sem_pp_na_base',
          tipo: 'reconciliacao_ob_pp',
          gravidade: 'baixa',
          titulo: `${recon.obsWithoutBasePpCount.toLocaleString('pt-BR')} ${recon.obsWithoutBasePpCount === 1 ? 'OB sem PP' : 'OBs sem PP'} na Base de PPs`,
          descricao: `Ordens presentes no relatório de OB sem correspondência na Base de PPs mais recente (${formatBRL(recon.obsWithoutBasePpValue)}).`,
          fornecedor: 'Conciliação Relatório de OBs × Base de PPs',
          cnpj: '',
          valor: Math.round(recon.obsWithoutBasePpValue * 100) / 100,
          idadeDias: null,
          quantidadeDocs: recon.obsWithoutBasePpCount,
        })
      );
    }
  }

  // (f) Fonte de dados desatualizada (> 24h)
  const freshness = buildSourcesFreshnessSummary(safeFiles, refDate.getTime(), {
    ordensBancariasList: safeObs,
    ordensBancariasFileName: options?.ordensBancariasFileName,
    staleThresholdHours: staleHours,
  });

  for (const entry of freshness.entries) {
    if (!entry.isStale || entry.timestampMs === null) continue;
    const ageHours = Math.max(1, Math.floor((refDate.getTime() - entry.timestampMs) / (60 * 60 * 1000)));
    const ageDays = Math.floor(ageHours / 24);
    items.push(
      attachState({
        id: `fonte_desatualizada::${entry.stage}`,
        tipo: 'fonte_desatualizada',
        gravidade: ageDays >= 3 ? 'media' : 'baixa',
        titulo: `Fonte "${entry.label}" desatualizada (${entry.displayShort})`,
        descricao: `Arquivo "${entry.fileName}" está há cerca de ${ageHours >= 48 ? `${ageDays} dias` : `${ageHours} horas`} sem atualização (limite: ${staleHours}h).`,
        fornecedor: entry.label,
        cnpj: '',
        valor: 0,
        idadeDias: ageDays,
        dataReferencia: entry.displayShort,
      })
    );
  }

  // Ordenação: gravidade (alta > media > baixa), depois maior valor, depois maior idade
  items.sort((a, b) => {
    const gw = GRAVIDADE_WEIGHT[b.gravidade] - GRAVIDADE_WEIGHT[a.gravidade];
    if (gw !== 0) return gw;
    if (b.valor !== a.valor) return b.valor - a.valor;
    return (b.idadeDias ?? -1) - (a.idadeDias ?? -1);
  });

  return items;
}

export function countOpenPendencias(pendencias: PendenciaItem[]): number {
  return pendencias.filter((p) => p.status === 'aberta').length;
}

export interface HeaderAlertBadgeTypeBreakdown {
  tipo: PendenciaTipo;
  titulo: string;
  openCount: number;
  highMediumOpenCount: number;
  maxGravidade: PendenciaGravidade;
}

export interface HeaderAlertBadgeSummary {
  /** Quantidade de grupos (tipos) com pelo menos 1 pendência aberta de gravidade alta ou média */
  highMediumGroupCount: number;
  /** Total de itens individuais abertos (todas as gravidades) */
  totalOpenItems: number;
  /** Total de itens abertos de gravidade alta ou média */
  totalHighMediumOpenItems: number;
  /** Detalhamento por tipo para tooltip e barra de resumo na central */
  breakdownByType: HeaderAlertBadgeTypeBreakdown[];
  /** Texto pronto para o tooltip do botão Alertas no cabeçalho */
  tooltipText: string;
}

/**
 * Resume as pendências abertas para o selo do cabeçalho:
 * - Selo mostra a quantidade de grupos abertos de gravidade alta ou média (ex.: 4).
 * - Tooltip informa o total de itens abertos e a divisão por tipo.
 */
export function summarizeHeaderAlertBadge(pendencias: PendenciaItem[]): HeaderAlertBadgeSummary {
  const openItems = (pendencias || []).filter((p) => p.status === 'aberta');
  const byType = new Map<
    PendenciaTipo,
    { openCount: number; highMediumOpenCount: number; maxGravidade: PendenciaGravidade }
  >();

  let totalHighMediumOpenItems = 0;

  for (const item of openItems) {
    const isHighOrMed = item.gravidade === 'alta' || item.gravidade === 'media';
    if (isHighOrMed) totalHighMediumOpenItems += 1;

    const cur = byType.get(item.tipo) || {
      openCount: 0,
      highMediumOpenCount: 0,
      maxGravidade: 'baixa' as PendenciaGravidade,
    };
    cur.openCount += 1;
    if (isHighOrMed) cur.highMediumOpenCount += 1;
    if (GRAVIDADE_WEIGHT[item.gravidade] > GRAVIDADE_WEIGHT[cur.maxGravidade]) {
      cur.maxGravidade = item.gravidade;
    }
    byType.set(item.tipo, cur);
  }

  const breakdownByType: HeaderAlertBadgeTypeBreakdown[] = Array.from(byType.entries())
    .map(([tipo, stats]) => ({
      tipo,
      titulo: PENDENCIA_TIPOS_META[tipo]?.titulo || tipo,
      openCount: stats.openCount,
      highMediumOpenCount: stats.highMediumOpenCount,
      maxGravidade: stats.maxGravidade,
    }))
    .sort((a, b) => {
      const gw = GRAVIDADE_WEIGHT[b.maxGravidade] - GRAVIDADE_WEIGHT[a.maxGravidade];
      if (gw !== 0) return gw;
      return b.openCount - a.openCount;
    });

  const highMediumGroupCount = breakdownByType.filter((g) => g.highMediumOpenCount > 0).length;
  const totalOpenItems = openItems.length;

  let tooltipText = 'Nenhuma pendência aberta no momento.';
  if (totalOpenItems > 0) {
    const parts = breakdownByType.map(
      (b) => `${b.titulo}: ${b.openCount.toLocaleString('pt-BR')}`
    );
    const groupLead =
      highMediumGroupCount > 0
        ? `${highMediumGroupCount} ${
            highMediumGroupCount === 1 ? 'grupo prioritário' : 'grupos prioritários'
          } (alta/média) · `
        : 'Somente pendências de baixa gravidade · ';
    tooltipText = `${groupLead}${totalOpenItems.toLocaleString('pt-BR')} ${
      totalOpenItems === 1 ? 'item aberto' : 'itens abertos'
    } no total — ${parts.join('; ')}`;
  }

  return {
    highMediumGroupCount,
    totalOpenItems,
    totalHighMediumOpenItems,
    breakdownByType,
    tooltipText,
  };
}

export function groupPendenciasByType(pendencias: PendenciaItem[]): PendenciaGroupSummary[] {
  const byType = new Map<PendenciaTipo, PendenciaItem[]>();
  for (const p of pendencias) {
    const arr = byType.get(p.tipo) || [];
    arr.push(p);
    byType.set(p.tipo, arr);
  }

  const groups: PendenciaGroupSummary[] = [];
  for (const [tipo, list] of byType.entries()) {
    const meta = PENDENCIA_TIPOS_META[tipo];
    let maxGrav: PendenciaGravidade = 'baixa';
    let totalValor = 0;
    let openCount = 0;
    for (const it of list) {
      if (GRAVIDADE_WEIGHT[it.gravidade] > GRAVIDADE_WEIGHT[maxGrav]) {
        maxGrav = it.gravidade;
      }
      totalValor += it.valor || 0;
      if (it.status === 'aberta') openCount += 1;
    }
    groups.push({
      tipo,
      titulo: meta.titulo,
      descricaoCurta: meta.descricaoCurta,
      gravidadeMaxima: maxGrav,
      totalCount: list.length,
      openCount,
      totalValor: Math.round(totalValor * 100) / 100,
      items: list,
    });
  }

  groups.sort((a, b) => {
    const gw = GRAVIDADE_WEIGHT[b.gravidadeMaxima] - GRAVIDADE_WEIGHT[a.gravidadeMaxima];
    if (gw !== 0) return gw;
    return b.totalValor - a.totalValor;
  });

  return groups;
}

// ---------------------------------------------------------------------------
// Eventos (rotina): migração, retenção de 90 dias e agrupamento diário
// ---------------------------------------------------------------------------

export function isNoiseSystemAlert(alert: Partial<ToastAlert> | null | undefined): boolean {
  if (!alert) return true;
  const title = String(alert.titulo || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .trim();
  if (
    title.includes('sincronizacao concluida') ||
    title.includes('virou ob') ||
    title.includes('ordem bancaria gerada')
  ) {
    return true;
  }
  if (alert.situacaoNova === 'Virou OB') return true;
  return false;
}

export function pruneEventsToRetentionWindow(
  alerts: ToastAlert[],
  retentionDays: number = PENDENCIAS_CONFIG.EVENTOS_RETENCAO_DIAS,
  nowMs: number = Date.now()
): ToastAlert[] {
  const cutoffMs = nowMs - retentionDays * 24 * 60 * 60 * 1000;
  return (alerts || []).filter((a) => {
    if (isNoiseSystemAlert(a)) return false;
    const d = a.dataHora instanceof Date ? a.dataHora : new Date(a.dataHora);
    const ms = d.getTime();
    if (isNaN(ms)) return true;
    return ms >= cutoffMs;
  });
}

/**
 * Migra alertas antigos preservando `resolvido`, `observacao` e `read`,
 * removendo ruídos como "Sincronização Concluída" e aplicando retenção de 90 dias quando solicitado.
 */
export function migrateLegacyAlerts(
  rawAlerts: any[],
  options?: { pruneTo90Days?: boolean; nowMs?: number }
): ToastAlert[] {
  if (!Array.isArray(rawAlerts)) return [];
  const nowMs = options?.nowMs ?? Date.now();
  const migrated: ToastAlert[] = [];

  for (const item of rawAlerts) {
    if (!item || typeof item !== 'object') continue;
    if (isNoiseSystemAlert(item)) continue;

    const d = item.dataHora ? new Date(item.dataHora) : new Date(nowMs);
    const validDate = isNaN(d.getTime()) ? new Date(nowMs) : d;

    const resolvido = Boolean(item.resolvido);
    // Se já veio com read explícito, respeita; caso contrário, alertas legados resolvidos são considerados vistos
    const read = typeof item.read === 'boolean' ? item.read : resolvido;

    migrated.push({
      ...item,
      id: item.id || `evt_${validDate.getTime()}_${Math.random().toString(36).slice(2, 8)}`,
      dataHora: validDate,
      resolvido,
      read,
      observacao: typeof item.observacao === 'string' ? item.observacao : undefined,
    });
  }

  const finalList = options?.pruneTo90Days
    ? pruneEventsToRetentionWindow(migrated, PENDENCIAS_CONFIG.EVENTOS_RETENCAO_DIAS, nowMs)
    : migrated;

  finalList.sort((a, b) => new Date(b.dataHora).getTime() - new Date(a.dataHora).getTime());
  return finalList;
}

export function classifyEventCategoria(alert: ToastAlert): EventoCategoria {
  if (alert.tipo === 'critico') return 'rejeicao';
  if (alert.tipo === 'sucesso') return 'confirmacao';
  return 'alteracao_situacao';
}

function toLocalDateKey(d: Date): { dateKey: string; dateLabel: string } {
  const yyyy = d.getFullYear();
  const mm = String(d.getMonth() + 1).padStart(2, '0');
  const dd = String(d.getDate()).padStart(2, '0');
  return {
    dateKey: `${yyyy}-${mm}-${dd}`,
    dateLabel: `${dd}/${mm}/${yyyy}`,
  };
}

/**
 * Agrupa eventos de rotina ("Pagamento Confirmado" e "Alteração de Situação") por dia + tipo.
 * Rejeições / cancelamentos (`critico`) permanecem sempre individuais.
 */
export function groupEventsByDayAndType(alerts: ToastAlert[]): GroupedAlertEvent[] {
  const clean = (alerts || []).filter((a) => !isNoiseSystemAlert(a));
  const groupedMap = new Map<string, GroupedAlertEvent>();
  const individuals: GroupedAlertEvent[] = [];

  for (const item of clean) {
    const d = item.dataHora instanceof Date ? item.dataHora : new Date(item.dataHora);
    const validDate = isNaN(d.getTime()) ? new Date() : d;
    const { dateKey, dateLabel } = toLocalDateKey(validDate);
    const categoria = classifyEventCategoria(item);
    const valor = typeof item.valor === 'number' && Number.isFinite(item.valor) && item.valor > 0 ? item.valor : 0;

    if (categoria === 'rejeicao') {
      individuals.push({
        groupId: `ind::${item.id}`,
        categoria: 'rejeicao',
        dateKey,
        dateLabel,
        isGrouped: false,
        titulo: item.titulo || 'Pagamento Rejeitado / Cancelado',
        count: 1,
        totalValor: valor,
        unreadCount: item.read ? 0 : 1,
        unresolvedCount: item.resolvido ? 0 : 1,
        latestTimestampMs: validDate.getTime(),
        items: [item],
      });
      continue;
    }

    const key = `${dateKey}::${categoria}`;
    let group = groupedMap.get(key);
    if (!group) {
      group = {
        groupId: `grp::${key}`,
        categoria,
        dateKey,
        dateLabel,
        isGrouped: true,
        titulo: '',
        count: 0,
        totalValor: 0,
        unreadCount: 0,
        unresolvedCount: 0,
        latestTimestampMs: validDate.getTime(),
        items: [],
      };
      groupedMap.set(key, group);
    }
    group.count += 1;
    group.totalValor += valor;
    if (!item.read) group.unreadCount += 1;
    if (!item.resolvido) group.unresolvedCount += 1;
    if (validDate.getTime() > group.latestTimestampMs) {
      group.latestTimestampMs = validDate.getTime();
    }
    group.items.push(item);
  }

  for (const group of groupedMap.values()) {
    group.totalValor = Math.round(group.totalValor * 100) / 100;
    const shortDay = group.dateLabel.slice(0, 5); // DD/MM
    const valPart = group.totalValor > 0 ? `, ${formatBRL(group.totalValor)}` : '';
    if (group.categoria === 'confirmacao') {
      group.titulo = `${group.count} ${group.count === 1 ? 'PP confirmada' : 'PPs confirmadas'} em ${shortDay}${valPart}`;
    } else {
      group.titulo = `${group.count} ${group.count === 1 ? 'alteração de situação' : 'alterações de situação'} em ${shortDay}${valPart}`;
    }
    group.items.sort((a, b) => (b.valor || 0) - (a.valor || 0));
  }

  const all = [...Array.from(groupedMap.values()), ...individuals];
  all.sort((a, b) => b.latestTimestampMs - a.latestTimestampMs);
  return all;
}
