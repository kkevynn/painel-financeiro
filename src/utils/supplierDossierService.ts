/**
 * Serviço central de:
 * 1. Ficha Completa do Fornecedor (Dossiê unificado cruzando Liquidações, Publicação, Base de PPs, OBs, Para Publicar e Conciliação NL/PP)
 * 2. Histórico dos Últimos 6 Meses + Meta Mensal (por fornecedor e visão geral consolidada por Grupo Gerencial)
 * 3. Exportação para Excel (.xlsx) do Dossiê e da Visão Geral de 6 Meses & Metas
 */

import * as XLSX from 'xlsx';
import { ConsolidatedSupplier, DashboardMetrics, FileData } from '../types';
import {
  parseCurrencyValue,
  parseFavorecidoField,
  isTotalizadorRow,
  isSituacaoConclusivaPagamento,
  formatBRL,
} from './excelParser';
import {
  OrdemBancariaItem,
  loadOrdensBancariasFromStorage,
  parseDateToMonthInfo,
} from './ordemBancariaParser';
import { paraPublicarService } from './paraPublicarService';
import { conciliacaoNlPpService } from './conciliacaoNlPpService';
import { extractRealNlFromRow } from './appKnowledgeDirectory';
import {
  getCurrentMonthKey,
  formatMonthShort,
  formatMonthFull,
} from './atendimentoMensalService';
import {
  normalizeCompetencia,
  formatCompetenciaLabel,
  parseNfList,
  normalizeProcessoSei,
  normalizeCeCode,
  normalizeNlCode,
  normalizeIdJustificativa,
  normalizeCnpj14,
  formatCnpj14,
  normalizeSupplierNameForMatching,
  formatSpreadsheetDate,
} from './documentNormalization';
import {
  MetasMensaisStore,
  ResolvedSupplierMeta,
  getMetasStore,
  findMetaForSupplier,
  GRUPOS_GERENCIAIS,
} from './metasMensaisService';

// ============================================================================
// TIPOS — HISTÓRICO 6 MESES + META MENSAL
// ============================================================================

/**
 * 'pago_confirmado' (padrão): OBs confirmadas nos meses em questão (PPCB, CB, CM, LI, LD, PAGA, etc.),
 *   priorizando as confirmações mais atualizadas da Base de PPs e complementando com a planilha de OBs.
 * 'enviado': todas as OBs emitidas/enviadas (confirmadas + AO).
 */
export type PaymentBasis = 'pago_confirmado' | 'enviado';

/**
 * 'pagamento' (padrão): agrupa pelo mês de pagamento/confirmação da OB.
 * 'competencia': agrupa pela competência (YYYY-MM) obtida das Liquidações/Publicação vinculadas.
 */
export type DateBasis = 'pagamento' | 'competencia';

export type MetaProgressStatus = 'green' | 'yellow' | 'red' | 'none';

export interface MonthColumnMeta {
  key: string; // YYYY-MM
  shortLabel: string; // ex.: "nov/25"
  fullLabel: string; // ex.: "Novembro / 2025"
  isCurrentMonth: boolean;
}

export interface SupplierSixMonthRow {
  supplierName: string;
  cnpj: string;
  cnpj14: string;
  grupoGerencial: string;
  categoriaMeta: string;
  metaMensal: number | null;
  origemValor: string;
  isAutoCalculatedMeta: boolean;
  mediaBaseMesesCount: number;
  vinculoPorNome: boolean;
  isManualOverride: boolean;
  hasDuplicateMeta: boolean;
  duplicateMetaCount: number;
  valoresPorMes: Record<string, number>; // chave YYYY-MM -> sempre >= 0 (nunca vazio)
  media6Meses: number;
  total6Meses: number;
  valorMesAtual: number;
  faltaMeta: number | null; // Math.max(0, meta - valorMesAtual) ou null se Sem meta
  percentualAtingido: number | null; // (valorMesAtual / meta) * 100 ou null se Sem meta
  statusMeta: MetaProgressStatus;
  unmappedCompetenciaValue: number;
  unmappedCompetenciaCount: number;
  supplierRef?: ConsolidatedSupplier;
}

export interface GroupGoalSummary {
  grupoGerencial: string;
  fornecedoresCount: number;
  fornecedoresComMetaCount: number;
  somaMetas: number;
  somaEnviadoMesAtual: number;
  somaFalta: number;
  percentualMedio: number | null;
}

export interface SixMonthOverviewResult {
  months: MonthColumnMeta[];
  availableReferenceMonths: MonthColumnMeta[];
  currentMonthKey: string;
  paymentBasis: PaymentBasis;
  dateBasis: DateBasis;
  rows: SupplierSixMonthRow[];
  groupTotals: GroupGoalSummary[];
  grandTotalMetas: number;
  grandTotalEnviadoMesAtual: number;
  grandTotalFalta: number;
  totalComMetaCount: number;
  totalSemMetaCount: number;
}

// ============================================================================
// TIPOS — FICHA COMPLETA (DOSSIÊ UNIFICADO DO FORNECEDOR)
// ============================================================================

export interface DossierRawSource {
  origem: string;
  fileName: string;
  stage: string;
  rawData: Record<string, any>;
}

export interface SupplierDossierItem {
  id: string;
  documentoPrincipal: string; // NL / PP / OB
  nlNumero: string;
  ppNumero: string;
  obNumero: string;
  valor: number;
  dataAceite: string;
  dataVencimento: string;
  dataPagamento: string;
  competencia: string; // YYYY-MM
  competenciaLabel: string; // ex.: "set./26"
  processoSei: string;
  idJustificativa: string;
  despesaCertificada: string; // CE (nunca chave única!)
  nfs: string[];
  notaEmpenho: string;
  fonteRecurso: string;
  categorizacao: string;
  status: string;
  origens: string[];
  semNl: boolean;
  vinculoPorNome: boolean;
  rawSources: DossierRawSource[];
}

export interface SupplierDossierGroup {
  groupKey: string;
  groupLabel: string;
  totalValue: number;
  itemsCount: number;
  items: SupplierDossierItem[];
}

export interface SupplierDossierSummary {
  supplierName: string;
  cnpj: string;
  cnpj14: string;
  items: SupplierDossierItem[];
  totalRegistros: number;
  valorTotal: number;
  processosDistintosCount: number;
  processosDistintos: string[];
  competenciasEnvolvidas: string[];
  comCeCount: number;
  semCeCount: number;
  semNlCount: number;
  vinculoPorNomeCount: number;
}

// ============================================================================
// UTILITÁRIOS DE MESES E STATUS
// ============================================================================

/**
 * Retorna os últimos 6 meses cronológicos terminando no mês atual (inclusive).
 */
export function getLast6MonthKeys(referenceMonthKey?: string): MonthColumnMeta[] {
  const currentKey = referenceMonthKey || getCurrentMonthKey();
  const [yStr, mStr] = currentKey.split('-');
  const baseYear = parseInt(yStr, 10) || new Date().getFullYear();
  const baseMonth = parseInt(mStr, 10) || new Date().getMonth() + 1;

  const list: MonthColumnMeta[] = [];
  for (let offset = 5; offset >= 0; offset--) {
    const d = new Date(baseYear, baseMonth - 1 - offset, 1);
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const key = `${y}-${m}`;
    list.push({
      key,
      shortLabel: formatMonthShort(key),
      fullLabel: formatMonthFull(key),
      isCurrentMonth: offset === 0,
    });
  }
  return list;
}

function normKey(s?: any): string {
  return String(s ?? '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function isConfirmedPaidStatus(rawSituacao?: string): boolean {
  const s = String(rawSituacao || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim()
    .toUpperCase();
  if (!s) return false;
  if (
    s === 'AO' ||
    s.startsWith('AO ') ||
    s.startsWith('AO-') ||
    s === 'PPNC' ||
    s.startsWith('PPNC') ||
    s === 'CBNC' ||
    s.startsWith('CBNC') ||
    s.includes('NAO CONFIRM') ||
    s.includes('AGUARDANDO') ||
    s.includes('PENDENTE') ||
    s.includes('CANCELAD') ||
    s.includes('ESTORN') ||
    s.includes('REJEITAD') ||
    s.includes('DEVOLVID') ||
    s.includes('ANULAD')
  ) {
    return false;
  }
  return isSituacaoConclusivaPagamento(s);
}

function isCanceledStatus(rawSituacao?: string): boolean {
  const s = String(rawSituacao || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim()
    .toUpperCase();
  return (
    s === 'RJ' ||
    s.startsWith('RJ ') ||
    s.startsWith('RJ-') ||
    s === 'PPRJ' ||
    s.startsWith('PPRJ') ||
    s.includes('CANCEL') ||
    s.includes('ESTORN') ||
    s.includes('ANULAD') ||
    s.includes('REJEITAD') ||
    s.includes('DEVOLVID')
  );
}

const PT_MONTH_NAME_MAP: Record<string, string> = {
  jan: '01',
  janeiro: '01',
  fev: '02',
  fevereiro: '02',
  mar: '03',
  marco: '03',
  abr: '04',
  abril: '04',
  mai: '05',
  maio: '05',
  jun: '06',
  junho: '06',
  jul: '07',
  julho: '07',
  ago: '08',
  agosto: '08',
  set: '09',
  setembro: '09',
  out: '10',
  outubro: '10',
  nov: '11',
  novembro: '11',
  dez: '12',
  dezembro: '12',
};

function isValidMonthKey(mk: string): boolean {
  return /^20\d{2}-(0[1-9]|1[0-2])$/.test(mk);
}

function extractDocYearHint(...candidates: Array<string | undefined>): string {
  for (const c of candidates) {
    const s = String(c || '').trim();
    if (!s) continue;
    const docMatch = s.match(/\b(20\d{2})(?:OB|PP|NL|NE)\b/i) || s.match(/^(20\d{2})(?:OB|PP|NL|NE)/i);
    if (docMatch) return docMatch[1];
  }
  for (const c of candidates) {
    const s = String(c || '').trim();
    if (!s) continue;
    const anyYear = s.match(/(?:^|\D)(20(?:1\d|2\d|3\d))(?:\D|$)/);
    if (anyYear) return anyYear[1];
  }
  return '';
}

function extractMonthKeyFromDate(rawDate: any, fallbackIso?: string, docYearHint?: string): string {
  if (fallbackIso && /^20\d{2}-(0[1-9]|1[0-2])/.test(fallbackIso)) {
    return fallbackIso.slice(0, 7);
  }
  const parsed = parseDateToMonthInfo(rawDate);
  if (parsed.mesAnoKey && isValidMonthKey(parsed.mesAnoKey)) {
    return parsed.mesAnoKey;
  }
  const formatted = formatSpreadsheetDate(rawDate);
  if (!formatted) return '';
  const m = formatted.match(/^(\d{2})\/(\d{2})\/(20\d{2})$/);
  if (m) {
    const mm = parseInt(m[2], 10);
    if (mm >= 1 && mm <= 12) return `${m[3]}-${m[2]}`;
  }
  const mIso = formatted.match(/^(20\d{2})-(0[1-9]|1[0-2])/);
  if (mIso) return `${mIso[1]}-${mIso[2]}`;
  const mDayMonth = formatted.match(/^(\d{2})\/(\d{2})$/);
  if (mDayMonth && docYearHint && /^20\d{2}$/.test(docYearHint)) {
    const dd = parseInt(mDayMonth[1], 10);
    const mm = parseInt(mDayMonth[2], 10);
    if (dd >= 1 && dd <= 31 && mm >= 1 && mm <= 12) {
      return `${docYearHint}-${mDayMonth[2]}`;
    }
  }
  return '';
}

function extractMonthKeyFromFileName(fileName?: string, docYearHint?: string): string {
  if (!fileName) return '';
  const str = String(fileName).trim();

  // SIGEF padrão: Relatorio_DDMMYYYYHHMMSS.xls
  const relatorioMatch = str.match(/relatorio[_\-\s]*(\d{2})(\d{2})(20\d{2})/i);
  if (relatorioMatch) {
    const dd = parseInt(relatorioMatch[1], 10);
    const mm = parseInt(relatorioMatch[2], 10);
    if (dd >= 1 && dd <= 31 && mm >= 1 && mm <= 12) {
      return `${relatorioMatch[3]}-${relatorioMatch[2]}`;
    }
  }

  // DD/MM/YYYY ou DD-MM-YYYY ou DD.MM.YYYY ou DD_MM_YYYY
  const dmy = str.match(/(?:^|\D)(\d{2})[\/\-\._](\d{2})[\/\-\._](20\d{2})(?:\D|$)/);
  if (dmy) {
    const dd = parseInt(dmy[1], 10);
    const mm = parseInt(dmy[2], 10);
    if (dd >= 1 && dd <= 31 && mm >= 1 && mm <= 12) return `${dmy[3]}-${dmy[2]}`;
  }
  // YYYY-MM ou YYYY_MM
  const ym = str.match(/(?:^|\D)(20\d{2})[\/\-\._](0[1-9]|1[0-2])(?:\D|$)/);
  if (ym) return `${ym[1]}-${ym[2]}`;
  // MM-YYYY ou MM_YYYY
  const my = str.match(/(?:^|\D)(0[1-9]|1[0-2])[\/\-\._](20\d{2})(?:\D|$)/);
  if (my) return `${my[2]}-${my[1]}`;

  // Nomes de meses em português (ex.: Marco_2026, Abril 2026, fev-26, 2026-Abr)
  const norm = str
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase();
  const ptMonthYear = norm.match(
    /(?:^|[^a-z])(janeiro|fevereiro|marco|abril|maio|junho|julho|agosto|setembro|outubro|novembro|dezembro|jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez)[\s\/\-\._]*(20\d{2}|\d{2})(?:\D|$)/
  );
  if (ptMonthYear) {
    const mm = PT_MONTH_NAME_MAP[ptMonthYear[1]];
    const rawYear = ptMonthYear[2];
    const yyyy = rawYear.length === 2 ? `20${rawYear}` : rawYear;
    if (mm && /^20\d{2}$/.test(yyyy)) return `${yyyy}-${mm}`;
  }
  const yearPtMonth = norm.match(
    /(?:^|\D)(20\d{2})[\s\/\-\._]*(janeiro|fevereiro|marco|abril|maio|junho|julho|agosto|setembro|outubro|novembro|dezembro|jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez)(?:[^a-z]|$)/
  );
  if (yearPtMonth) {
    const mm = PT_MONTH_NAME_MAP[yearPtMonth[2]];
    if (mm) return `${yearPtMonth[1]}-${mm}`;
  }
  if (docYearHint && /^20\d{2}$/.test(docYearHint)) {
    const ptMonthOnly = norm.match(
      /(?:^|[^a-z])(janeiro|fevereiro|marco|abril|maio|junho|julho|agosto|setembro|outubro|novembro|dezembro|jan|fev|mar|abr|mai|jun|jul|ago|set|out|nov|dez)(?:[^a-z]|$)/
    );
    if (ptMonthOnly) {
      const mm = PT_MONTH_NAME_MAP[ptMonthOnly[1]];
      if (mm) return `${docYearHint}-${mm}`;
    }
    const dm = str.match(/(?:^|\D)(\d{2})[\/\-](\d{2})(?:\D|$)/);
    if (dm) {
      const dd = parseInt(dm[1], 10);
      const mm = parseInt(dm[2], 10);
      if (dd >= 1 && dd <= 31 && mm >= 1 && mm <= 12) return `${docYearHint}-${dm[2]}`;
    }
  }
  return '';
}

/**
 * Extrai o mês de pagamento exclusivamente a partir das colunas de data da própria linha.
 * NÃO aplica fallback pelo nome do arquivo aqui para não sobrescrever datas reais de OB
 * que serão enriquecidas na etapa seguinte (Passo 2 / Passo 3).
 */
function extractRowPaymentMonthKey(
  row: Record<string, any>,
  headers: string[],
  detectedDataCol?: string,
  docYearHint?: string
): string {
  // 1. Priorizar colunas explícitas de data de confirmação / pagamento / OB
  for (const h of headers) {
    const n = normKey(h);
    if (
      n.includes('data confirm') ||
      n.includes('dt confirm') ||
      n.includes('data pag') ||
      n.includes('dt pag') ||
      n.includes('data ob') ||
      n.includes('dt ob') ||
      n.includes('data efetiv')
    ) {
      const mk = extractMonthKeyFromDate(row[h], undefined, docYearHint);
      if (mk) return mk;
    }
  }
  // 2. Coluna detectada do arquivo
  if (detectedDataCol) {
    const mk = extractMonthKeyFromDate(row[detectedDataCol], undefined, docYearHint);
    if (mk) return mk;
  }
  // 3. Outras colunas de data/emissão (exceto aceite e vencimento)
  for (const h of headers) {
    const n = normKey(h);
    if (n.includes('aceite') || n.includes('venc')) continue;
    if (n.includes('data') || n.startsWith('dt ') || n.includes('emiss')) {
      const mk = extractMonthKeyFromDate(row[h], undefined, docYearHint);
      if (mk) return mk;
    }
  }
  return '';
}

function extractObCodeFromRow(row: Record<string, any>, obCol?: string): string {
  if (obCol && row[obCol]) {
    const direct = cleanDocCode(row[obCol]);
    if (direct && direct !== '0' && direct !== 'NA') return direct;
  }
  for (const [k, v] of Object.entries(row)) {
    if (v === null || v === undefined) continue;
    const s = String(v).trim();
    if (!s) continue;
    const m = s.match(/\b(\d{4}OB\d+)\b/i);
    if (m) return cleanDocCode(m[1]);
    const nk = normKey(k);
    if ((nk === 'ob' || nk.includes('ordem bancaria') || nk.includes('numero ob')) && s !== '-' && s !== '0') {
      const c = cleanDocCode(s);
      if (c.length >= 4) return c;
    }
  }
  return '';
}

function extractSituacaoFromRow(row: Record<string, any>, sitCol?: string, fallbackSitCol?: string): string {
  const candidates = [sitCol, fallbackSitCol].filter(Boolean) as string[];
  for (const col of candidates) {
    const val = String(row[col] ?? '').trim().toUpperCase();
    if (val && val !== '-' && val !== '0') return val;
  }
  for (const [k, v] of Object.entries(row)) {
    const nk = normKey(k);
    if (nk.includes('situa') || nk === 'status' || nk.includes('sigla')) {
      const val = String(v ?? '').trim().toUpperCase();
      if (val && val !== '-' && val !== '0') return val;
    }
  }
  return '';
}

function cleanDocCode(raw: any): string {
  return String(raw ?? '').trim().toUpperCase().replace(/[^A-Z0-9]/g, '');
}

function findHeaderByPredicate(
  headers: string[],
  predicate: (norm: string) => boolean
): string | undefined {
  for (const h of headers) {
    const n = normKey(h);
    if (predicate(n)) return h;
  }
  return undefined;
}

function stageDisplayLabel(stage: string): string {
  switch (stage) {
    case 'obedece':
      return 'Liquidado - Obedece';
    case 'nao_obedece':
      return 'Liquidado - Não Obedece';
    case 'publicacao':
      return 'Publicação';
    case 'base_pps':
      return 'Base de PPs';
    case 'pp_prontas':
      return 'PP Pronta';
    case 'ordem_bancaria':
      return 'Ordens Bancárias (OB)';
    case 'para_publicar':
      return 'Para Publicar';
    default:
      return 'Outros';
  }
}

function getFileHeaders(file: FileData): string[] {
  if (Array.isArray(file.headers) && file.headers.length > 0) return file.headers;
  if (Array.isArray(file.rows) && file.rows.length > 0) {
    return Object.keys(file.rows[0] || {});
  }
  return [];
}

/**
 * Constrói mapa global nome normalizado -> CNPJ 14 dígitos cruzando todas as planilhas e metas.
 */
function buildGlobalNameToCnpjMap(
  files: FileData[],
  ordensBancariasList?: OrdemBancariaItem[] | null,
  metasStore?: MetasMensaisStore
): Map<string, string> {
  const map = new Map<string, string>();
  const register = (name: string, cnpj: string) => {
    const n = normalizeSupplierNameForMatching(name);
    const c = normalizeCnpj14(cnpj);
    if (n.length >= 3 && c && !map.has(n)) {
      map.set(n, c);
    }
  };

  for (const file of files || []) {
    if (file.stage === 'publicacao') continue;
    const favCol = file.detectedFavorecidoCol;
    const cnpjCol = file.detectedCnpjCol;
    if (!favCol) continue;
    for (const row of file.rows || []) {
      const parsed = parseFavorecidoField(row[favCol]);
      const cnpjCand = (cnpjCol && row[cnpjCol] ? String(row[cnpjCol]) : '') || parsed.cnpj;
      register(parsed.name, cnpjCand);
    }
  }

  for (const ob of ordensBancariasList || []) {
    register(ob.favorecidoName || '', ob.favorecidoCnpj || '');
  }

  if (metasStore?.entries) {
    for (const entry of metasStore.entries) {
      if (entry.cnpj14) {
        register(entry.empresa, entry.cnpj14);
      }
    }
  }

  return map;
}

/**
 * Constrói mapas NL -> Competência e PP/OB -> NL para suportar a visão por Competência.
 */
function buildCompetenciaBridgeIndexes(files: FileData[]): {
  nlToComp: Map<string, string>;
  ppOrObToNl: Map<string, string>;
} {
  const nlToComp = new Map<string, string>();
  const ppOrObToNl = new Map<string, string>();

  // 1. Vínculos manuais/salvos de conciliação NL <-> PP
  try {
    const vinculos = conciliacaoNlPpService.getVinculosExatosNl() || {};
    for (const [nlRaw, ppOrObj] of Object.entries(vinculos)) {
      const nlNorm = normalizeNlCode(nlRaw);
      if (!nlNorm) continue;
      if (typeof ppOrObj === 'string') {
        const ppCode = cleanDocCode(ppOrObj);
        if (ppCode) ppOrObToNl.set(ppCode, nlNorm);
      } else if (ppOrObj && typeof ppOrObj === 'object') {
        const anyObj = ppOrObj as any;
        if (anyObj.ppNumero) ppOrObToNl.set(cleanDocCode(anyObj.ppNumero), nlNorm);
        if (anyObj.obNumero) ppOrObToNl.set(cleanDocCode(anyObj.obNumero), nlNorm);
      }
    }
  } catch {
    // ignore
  }

  for (const file of files || []) {
    const headers = getFileHeaders(file);
    const compCol =
      file.detectedCompetenciaCol ||
      findHeaderByPredicate(headers, (n) => n.includes('competenc') || n === 'compet' || n === 'comp');
    const numCol = file.detectedNumeroCol || file.detectedPpCol;
    const obCol = file.detectedObCol;

    if (file.stage === 'obedece' || file.stage === 'nao_obedece' || file.stage === 'publicacao') {
      if (!compCol) continue;
      for (const row of file.rows || []) {
        const comp = normalizeCompetencia(row[compCol]);
        if (!comp) continue;
        const nlRaw = extractRealNlFromRow(row, numCol) || (numCol ? row[numCol] : '');
        const nlNorm = normalizeNlCode(nlRaw);
        if (nlNorm && !nlToComp.has(nlNorm)) {
          nlToComp.set(nlNorm, comp);
        }
      }
    } else if (file.stage === 'base_pps' || file.stage === 'pp_prontas' || file.stage === 'ordem_bancaria') {
      for (const row of file.rows || []) {
        const nlRaw = extractRealNlFromRow(row);
        const nlNorm = normalizeNlCode(nlRaw);
        if (!nlNorm) continue;
        const ppCode = numCol ? cleanDocCode(row[numCol]) : '';
        const obCode = obCol ? cleanDocCode(row[obCol]) : '';
        if (ppCode && !ppOrObToNl.has(ppCode)) ppOrObToNl.set(ppCode, nlNorm);
        if (obCode && !ppOrObToNl.has(obCode)) ppOrObToNl.set(obCode, nlNorm);
      }
    }
  }

  return { nlToComp, ppOrObToNl };
}

interface NormalizedPaymentEvent {
  obKey: string;
  ppKey: string;
  nlKey: string;
  cnpj14: string;
  normName: string;
  valor: number;
  situacao: string;
  isPaidConfirmed: boolean;
  paymentMonthKey: string;
  fallbackFileMonthKey?: string;
  competenciaMonthKey: string;
}

/**
 * Coleta eventos de pagamento/confirmação deduplicados por número da OB (ou PP quando sem OB).
 *
 * REGRA DE PRECEDÊNCIA:
 * 1. Base de PPs (base_pps / pp_prontas) PRIMEIRO — contém as confirmações bancárias mais atualizadas.
 * 2. Planilha de OBs (ordensBancariasList e arquivos ordem_bancaria) DEPOIS — complementa meses/OBs
 *    que não constam na Base de PPs atual e enriquece datas/CNPJ/NL faltantes sem nunca rebaixar
 *    a confirmação mais recente registrada na Base de PPs.
 */
function collectDeduplicatedPaymentEvents(
  files: FileData[],
  ordensBancariasList: OrdemBancariaItem[] | null | undefined,
  nlToComp: Map<string, string>,
  ppOrObToNl: Map<string, string>
): NormalizedPaymentEvent[] {
  const events: NormalizedPaymentEvent[] = [];
  const eventByObKey = new Map<string, NormalizedPaymentEvent>();
  const eventByPpKey = new Map<string, NormalizedPaymentEvent>();
  const canceledObKeys = new Set<string>();
  const detailedSupplierMonths = new Set<string>();

  const registerDetailedKey = (ev: NormalizedPaymentEvent) => {
    if (!ev.paymentMonthKey) return;
    if (ev.cnpj14) detailedSupplierMonths.add(`${ev.cnpj14}_${ev.paymentMonthKey}`);
    if (ev.normName) detailedSupplierMonths.add(`N:${ev.normName}_${ev.paymentMonthKey}`);
  };

  // Helper para mesclar 2 arquivos da própria Base de PPs (sempre priorizando confirmação)
  const upsertFromBasePps = (ev: NormalizedPaymentEvent) => {
    if (ev.obKey && eventByObKey.has(ev.obKey)) {
      const existing = eventByObKey.get(ev.obKey)!;
      if (ev.isPaidConfirmed && !existing.isPaidConfirmed) {
        existing.isPaidConfirmed = true;
        existing.situacao = ev.situacao;
      }
      if (!existing.paymentMonthKey && ev.paymentMonthKey) existing.paymentMonthKey = ev.paymentMonthKey;
      if (!existing.fallbackFileMonthKey && ev.fallbackFileMonthKey) {
        existing.fallbackFileMonthKey = ev.fallbackFileMonthKey;
      }
      if (!existing.cnpj14 && ev.cnpj14) existing.cnpj14 = ev.cnpj14;
      if (!existing.normName && ev.normName) existing.normName = ev.normName;
      if (!existing.nlKey && ev.nlKey) existing.nlKey = ev.nlKey;
      if (!existing.competenciaMonthKey && ev.competenciaMonthKey) {
        existing.competenciaMonthKey = ev.competenciaMonthKey;
      }
      if (!existing.ppKey && ev.ppKey) existing.ppKey = ev.ppKey;
      registerDetailedKey(existing);
      return;
    }

    if (!ev.obKey && ev.ppKey && eventByPpKey.has(ev.ppKey)) {
      const existing = eventByPpKey.get(ev.ppKey)!;
      if (ev.isPaidConfirmed && !existing.isPaidConfirmed) {
        existing.isPaidConfirmed = true;
        existing.situacao = ev.situacao;
      }
      if (!existing.paymentMonthKey && ev.paymentMonthKey) existing.paymentMonthKey = ev.paymentMonthKey;
      if (!existing.fallbackFileMonthKey && ev.fallbackFileMonthKey) {
        existing.fallbackFileMonthKey = ev.fallbackFileMonthKey;
      }
      registerDetailedKey(existing);
      return;
    }

    events.push(ev);
    if (ev.obKey) eventByObKey.set(ev.obKey, ev);
    if (ev.ppKey && !eventByPpKey.has(ev.ppKey)) eventByPpKey.set(ev.ppKey, ev);
    registerDetailedKey(ev);
  };

  // Helper para complementar com registros vindos das planilhas de OBs (nunca rebaixa Base de PPs)
  const mergeFromObSource = (ev: NormalizedPaymentEvent, isCompact = false) => {
    if (ev.obKey && canceledObKeys.has(ev.obKey)) return;

    // Caso 1: OB já existe vinda da Base de PPs -> mantém status da Base de PPs e apenas enriquece campos ausentes
    if (!isCompact && ev.obKey && eventByObKey.has(ev.obKey)) {
      const existing = eventByObKey.get(ev.obKey)!;
      if (!existing.paymentMonthKey && ev.paymentMonthKey) {
        existing.paymentMonthKey = ev.paymentMonthKey;
      }
      if (!existing.fallbackFileMonthKey && ev.fallbackFileMonthKey) {
        existing.fallbackFileMonthKey = ev.fallbackFileMonthKey;
      }
      if (!existing.cnpj14 && ev.cnpj14) existing.cnpj14 = ev.cnpj14;
      if (!existing.normName && ev.normName) existing.normName = ev.normName;
      if (!existing.nlKey && ev.nlKey) existing.nlKey = ev.nlKey;
      if (!existing.competenciaMonthKey && ev.competenciaMonthKey) {
        existing.competenciaMonthKey = ev.competenciaMonthKey;
      }
      if (!existing.ppKey && ev.ppKey) existing.ppKey = ev.ppKey;
      // Nota: NÃO altera existing.isPaidConfirmed nem existing.situacao (Base de PPs é a mais atualizada)
      registerDetailedKey(existing);
      return;
    }

    // Caso 2: PP já existe na Base de PPs sem OB preenchida -> vincula a OB e data sem rebaixar status
    if (!isCompact && ev.ppKey && eventByPpKey.has(ev.ppKey)) {
      const existing = eventByPpKey.get(ev.ppKey)!;
      if (!existing.obKey && ev.obKey) {
        existing.obKey = ev.obKey;
        eventByObKey.set(ev.obKey, existing);
      }
      if (!existing.paymentMonthKey && ev.paymentMonthKey) {
        existing.paymentMonthKey = ev.paymentMonthKey;
      }
      if (!existing.fallbackFileMonthKey && ev.fallbackFileMonthKey) {
        existing.fallbackFileMonthKey = ev.fallbackFileMonthKey;
      }
      if (!existing.cnpj14 && ev.cnpj14) existing.cnpj14 = ev.cnpj14;
      if (!existing.nlKey && ev.nlKey) existing.nlKey = ev.nlKey;
      if (!existing.competenciaMonthKey && ev.competenciaMonthKey) {
        existing.competenciaMonthKey = ev.competenciaMonthKey;
      }
      registerDetailedKey(existing);
      return;
    }

    // Caso 3: Registro compacto legado -> só adiciona se não houver registros detalhados no mesmo fornecedor+mês
    if (isCompact && ev.paymentMonthKey) {
      if (
        (ev.cnpj14 && detailedSupplierMonths.has(`${ev.cnpj14}_${ev.paymentMonthKey}`)) ||
        (ev.normName && detailedSupplierMonths.has(`N:${ev.normName}_${ev.paymentMonthKey}`))
      ) {
        return;
      }
    }

    // Caso 4: OB presente apenas na planilha de OBs (ex.: meses anteriores) -> adiciona normalmente
    events.push(ev);
    if (!isCompact && ev.obKey) eventByObKey.set(ev.obKey, ev);
    if (!isCompact && ev.ppKey && !eventByPpKey.has(ev.ppKey)) eventByPpKey.set(ev.ppKey, ev);
    if (!isCompact) registerDetailedKey(ev);
  };

  // ============================================================================
  // PASSO 1 (PRIORITÁRIO): Planilhas Base de PPs / PP Prontas (confirmações mais atualizadas)
  // ============================================================================
  for (const file of files || []) {
    if (file.stage !== 'base_pps' && file.stage !== 'pp_prontas') continue;

    const headers = getFileHeaders(file);
    const favCol = file.detectedFavorecidoCol;
    const cnpjCol = file.detectedCnpjCol;
    const valCol = file.detectedValorCol;
    const obCol = file.detectedObCol;
    const ppCol = file.detectedPpCol || file.detectedNumeroCol;
    const sitCol = file.detectedSituacaoObCol || file.detectedSituacaoCol;
    const fallbackSitCol = file.detectedSituacaoCol;
    const dataCol = file.detectedDataCol;
    const compCol =
      file.detectedCompetenciaCol ||
      findHeaderByPredicate(headers, (n) => n.includes('competenc') || n === 'compet' || n === 'comp');

    if (!valCol) continue;

    for (const row of file.rows || []) {
      const rawFav = favCol ? row[favCol] : '';
      const rawPp = ppCol ? String(row[ppCol] || '').trim() : '';
      if (isTotalizadorRow(row, rawFav, rawPp)) continue;

      const obCode = extractObCodeFromRow(row, obCol);
      const ppCode = cleanDocCode(rawPp);
      const rawSit = extractSituacaoFromRow(row, sitCol, fallbackSitCol);

      if (isCanceledStatus(rawSit)) {
        if (obCode) canceledObKeys.add(obCode);
        continue;
      }

      const isConfirmed = isConfirmedPaidStatus(rawSit);
      const isAo = rawSit === 'AO' || rawSit.startsWith('AO ') || rawSit.startsWith('AO-');
      const hasObOrSentStatus = Boolean(obCode) || isAo || isConfirmed;
      if (!hasObOrSentStatus) continue;

      const valor = parseCurrencyValue(row[valCol]);
      if (valor <= 0) continue;

      const parsed = parseFavorecidoField(rawFav);
      const cnpj14 = normalizeCnpj14((cnpjCol && row[cnpjCol] ? String(row[cnpjCol]) : '') || parsed.cnpj);
      const normName = normalizeSupplierNameForMatching(parsed.name);

      const rowNl = normalizeNlCode(extractRealNlFromRow(row));
      const nlKey =
        rowNl ||
        (obCode ? ppOrObToNl.get(obCode) || '' : '') ||
        (ppCode ? ppOrObToNl.get(ppCode) || '' : '');
      const docYearHint = extractDocYearHint(obCode, ppCode, nlKey, file.fileName);
      const payMonth = extractRowPaymentMonthKey(row, headers, dataCol, docYearHint);
      const fallbackFileMonthKey = extractMonthKeyFromFileName(file.fileName, docYearHint);
      const compMonth =
        (compCol ? normalizeCompetencia(row[compCol]) : '') ||
        (nlKey ? nlToComp.get(nlKey) || '' : '');

      upsertFromBasePps({
        obKey: obCode,
        ppKey: ppCode,
        nlKey,
        cnpj14,
        normName,
        valor,
        situacao: rawSit || (obCode ? 'AO' : ''),
        isPaidConfirmed: isConfirmed,
        paymentMonthKey: payMonth,
        fallbackFileMonthKey,
        competenciaMonthKey: compMonth,
      });
    }
  }

  // ============================================================================
  // PASSO 2 (COMPLEMENTAR): ordensBancariasList (OBs - SIGEF - Principal / storage)
  // ============================================================================
  const effectiveObList: OrdemBancariaItem[] =
    Array.isArray(ordensBancariasList) && ordensBancariasList.length > 0
      ? ordensBancariasList
      : (() => {
          try {
            return loadOrdensBancariasFromStorage()?.items || [];
          } catch {
            return [];
          }
        })();

  if (effectiveObList.length > 0) {
    for (const item of effectiveObList) {
      if (isCanceledStatus(item.situacao)) continue;
      const valor = Number(item.valor || 0);
      if (valor <= 0) continue;

      const obCode = cleanDocCode(item.ob);
      const ppCode = cleanDocCode(item.pp);
      const isCompact = String(item.id || '').startsWith('compact_');

      const cnpj14 = normalizeCnpj14(item.favorecidoCnpj || item.favorecidoRaw || '');
      const normName = normalizeSupplierNameForMatching(item.favorecidoName || item.favorecidoRaw || '');
      let nlKey = '';
      if (obCode && ppOrObToNl.has(obCode)) nlKey = ppOrObToNl.get(obCode)!;
      else if (ppCode && ppOrObToNl.has(ppCode)) nlKey = ppOrObToNl.get(ppCode)!;
      else {
        const anyItem = item as any;
        const fromText =
          normalizeNlCode(anyItem.documento) ||
          normalizeNlCode(anyItem.processo) ||
          normalizeNlCode(anyItem.historico);
        if (fromText) nlKey = fromText;
      }

      const docYearHint = extractDocYearHint(obCode, ppCode, nlKey);
      const payMonth =
        item.mesAnoKey && isValidMonthKey(item.mesAnoKey)
          ? item.mesAnoKey
          : extractMonthKeyFromDate(item.dataReferencia, item.dataIso, docYearHint);

      const compMonth = nlKey ? nlToComp.get(nlKey) || '' : '';

      mergeFromObSource(
        {
          obKey: obCode,
          ppKey: ppCode,
          nlKey,
          cnpj14,
          normName,
          valor,
          situacao: String(item.situacao || '').trim().toUpperCase() || 'AO',
          isPaidConfirmed: isConfirmedPaidStatus(item.situacao),
          paymentMonthKey: payMonth,
          competenciaMonthKey: compMonth,
        },
        isCompact
      );
    }
  }

  // ============================================================================
  // PASSO 3 (COMPLEMENTAR): Planilhas com stage === 'ordem_bancaria' em files
  // ============================================================================
  for (const file of files || []) {
    if (file.stage !== 'ordem_bancaria') continue;

    const headers = getFileHeaders(file);
    const favCol = file.detectedFavorecidoCol;
    const cnpjCol = file.detectedCnpjCol;
    const valCol = file.detectedValorCol;
    const obCol = file.detectedObCol;
    const ppCol = file.detectedPpCol || file.detectedNumeroCol;
    const sitCol = file.detectedSituacaoObCol || file.detectedSituacaoCol;
    const fallbackSitCol = file.detectedSituacaoCol;
    const dataCol = file.detectedDataCol;
    const compCol =
      file.detectedCompetenciaCol ||
      findHeaderByPredicate(headers, (n) => n.includes('competenc') || n === 'compet' || n === 'comp');

    if (!valCol) continue;

    for (const row of file.rows || []) {
      const rawFav = favCol ? row[favCol] : '';
      const rawPp = ppCol ? String(row[ppCol] || '').trim() : '';
      if (isTotalizadorRow(row, rawFav, rawPp)) continue;

      const obCode = extractObCodeFromRow(row, obCol);
      const ppCode = cleanDocCode(rawPp);
      const rawSit = extractSituacaoFromRow(row, sitCol, fallbackSitCol);
      if (isCanceledStatus(rawSit)) continue;

      const isConfirmed = isConfirmedPaidStatus(rawSit);
      const isAo = rawSit === 'AO' || rawSit.startsWith('AO ') || rawSit.startsWith('AO-');
      const hasObOrSentStatus = Boolean(obCode) || isAo || isConfirmed;
      if (!hasObOrSentStatus) continue;

      const valor = parseCurrencyValue(row[valCol]);
      if (valor <= 0) continue;

      const parsed = parseFavorecidoField(rawFav);
      const cnpj14 = normalizeCnpj14((cnpjCol && row[cnpjCol] ? String(row[cnpjCol]) : '') || parsed.cnpj);
      const normName = normalizeSupplierNameForMatching(parsed.name);

      const rowNl = normalizeNlCode(extractRealNlFromRow(row));
      const nlKey =
        rowNl ||
        (obCode ? ppOrObToNl.get(obCode) || '' : '') ||
        (ppCode ? ppOrObToNl.get(ppCode) || '' : '');
      const docYearHint = extractDocYearHint(obCode, ppCode, nlKey, file.fileName);
      const payMonth = extractRowPaymentMonthKey(row, headers, dataCol, docYearHint);
      const fallbackFileMonthKey = extractMonthKeyFromFileName(file.fileName, docYearHint);
      const compMonth =
        (compCol ? normalizeCompetencia(row[compCol]) : '') ||
        (nlKey ? nlToComp.get(nlKey) || '' : '');

      mergeFromObSource({
        obKey: obCode,
        ppKey: ppCode,
        nlKey,
        cnpj14,
        normName,
        valor,
        situacao: rawSit || (obCode ? 'AO' : ''),
        isPaidConfirmed: isConfirmed,
        paymentMonthKey: payMonth,
        fallbackFileMonthKey,
        competenciaMonthKey: compMonth,
      });
    }
  }

  // ============================================================================
  // PASSO 4 (FINAL): Aplicar mês do nome do arquivo APENAS para eventos que ainda
  // ficaram sem data própria após o cruzamento entre Base de PPs e planilhas de OBs.
  // ============================================================================
  for (const ev of events) {
    if (!ev.paymentMonthKey && ev.fallbackFileMonthKey && isValidMonthKey(ev.fallbackFileMonthKey)) {
      ev.paymentMonthKey = ev.fallbackFileMonthKey;
    }
  }

  return events;
}

/**
 * Define a janela de 6 meses e a lista de meses de referência disponíveis nos dados:
 * - Usa o mês atual do sistema por padrão, ou o mês escolhido explicitamente pelo usuário.
 * - Se não houver nenhum evento na janela atual e existirem meses importados em outro período,
 *   ancora automaticamente no mês mais recente válido (ignorando datas futuras atípicas por erro de digitação).
 */
function resolveEffective6MonthWindow(
  events: NormalizedPaymentEvent[],
  paymentBasis: PaymentBasis,
  dateBasis: DateBasis,
  explicitReferenceMonthKey?: string
): {
  months: MonthColumnMeta[];
  availableReferenceMonths: MonthColumnMeta[];
} {
  const systemCurrentKey = getCurrentMonthKey();
  const systemCurrentYear = parseInt(systemCurrentKey.slice(0, 4), 10) || new Date().getFullYear();
  const maxReasonableYear = systemCurrentYear + 1;
  const defaultMonths = getLast6MonthKeys(systemCurrentKey);
  const defaultSet = new Set(defaultMonths.map((m) => m.key));

  const validMonthKeysSet = new Set<string>([systemCurrentKey]);
  let latestValidUpToCurrent = '';
  let latestReasonableMonth = '';
  let hasAnyInDefaultWindow = false;

  for (const ev of events) {
    if (paymentBasis === 'pago_confirmado' && !ev.isPaidConfirmed) continue;
    const mk = dateBasis === 'pagamento' ? ev.paymentMonthKey : ev.competenciaMonthKey;
    if (!mk || !isValidMonthKey(mk)) continue;

    const year = parseInt(mk.slice(0, 4), 10);
    if (year > maxReasonableYear) continue; // ignora datas com erro de digitação (ex.: 2099-05)

    validMonthKeysSet.add(mk);
    if (defaultSet.has(mk)) {
      hasAnyInDefaultWindow = true;
    }
    if (mk <= systemCurrentKey && (!latestValidUpToCurrent || mk > latestValidUpToCurrent)) {
      latestValidUpToCurrent = mk;
    }
    if (!latestReasonableMonth || mk > latestReasonableMonth) {
      latestReasonableMonth = mk;
    }
  }

  let effectiveMonths: MonthColumnMeta[];
  if (explicitReferenceMonthKey && isValidMonthKey(explicitReferenceMonthKey)) {
    validMonthKeysSet.add(explicitReferenceMonthKey);
    effectiveMonths = getLast6MonthKeys(explicitReferenceMonthKey);
  } else if (hasAnyInDefaultWindow || (!latestValidUpToCurrent && !latestReasonableMonth)) {
    effectiveMonths = defaultMonths;
  } else {
    effectiveMonths = getLast6MonthKeys(latestValidUpToCurrent || latestReasonableMonth);
  }

  const activeRefKey = effectiveMonths[effectiveMonths.length - 1].key;
  validMonthKeysSet.add(activeRefKey);

  const availableReferenceMonths: MonthColumnMeta[] = Array.from(validMonthKeysSet)
    .sort((a, b) => b.localeCompare(a))
    .map((key) => ({
      key,
      shortLabel: formatMonthShort(key),
      fullLabel: formatMonthFull(key),
      isCurrentMonth: key === systemCurrentKey,
    }));

  return {
    months: effectiveMonths,
    availableReferenceMonths,
  };
}

/**
 * Calcula a média mensal de pagamento a partir das OBs confirmadas nos meses em questão
 * e define a meta mensal efetiva (priorizando edição manual / planilha importada quando existir,
 * e usando automaticamente a média calculada das OBs confirmadas como padrão).
 */
function computeAverageAndEffectiveMeta(params: {
  months: MonthColumnMeta[];
  valoresPorMes: Record<string, number>;
  currentMonthKey: string;
  paymentBasis: PaymentBasis;
  resolvedMeta: ResolvedSupplierMeta | null;
}): {
  media6Meses: number;
  mediaBaseMesesCount: number;
  metaMensal: number | null;
  origemValor: string;
  isAutoCalculatedMeta: boolean;
} {
  const { months, valoresPorMes, currentMonthKey, paymentBasis, resolvedMeta } = params;

  // Prioriza os meses anteriores (fechados) com pagamento na janela para que a meta do mês atual
  // não oscile enquanto o mês atual ainda está em andamento.
  const prevMonthsWithPayment = months.filter(
    (m) => m.key !== currentMonthKey && (valoresPorMes[m.key] || 0) > 0
  );
  const allMonthsWithPayment = months.filter((m) => (valoresPorMes[m.key] || 0) > 0);
  const baseMonths =
    prevMonthsWithPayment.length > 0 ? prevMonthsWithPayment : allMonthsWithPayment;

  const mediaBaseMesesCount = baseMonths.length;
  const baseSum = baseMonths.reduce((acc, m) => acc + (valoresPorMes[m.key] || 0), 0);
  const media6Meses =
    mediaBaseMesesCount > 0 ? Math.round((baseSum / mediaBaseMesesCount) * 100) / 100 : 0;

  // Se houver edição manual (inclusive marcação explícita de "Sem meta") ou meta explícita importada, respeita
  if (
    resolvedMeta &&
    (resolvedMeta.isManualOverride || (resolvedMeta.metaMensal !== null && resolvedMeta.metaMensal > 0))
  ) {
    return {
      media6Meses,
      mediaBaseMesesCount,
      metaMensal: resolvedMeta.metaMensal,
      origemValor: resolvedMeta.origemValor || 'Meta definida',
      isAutoCalculatedMeta: false,
    };
  }

  // Sem arquivo oficial ou edição manual: usa a média calculada automaticamente a partir das OBs confirmadas
  if (media6Meses > 0) {
    const basisTag = paymentBasis === 'pago_confirmado' ? 'OBs conf.' : 'OBs emit.';
    const mesLabel = mediaBaseMesesCount === 1 ? '1 mês' : `${mediaBaseMesesCount} meses`;
    return {
      media6Meses,
      mediaBaseMesesCount,
      metaMensal: media6Meses,
      origemValor: `Média calculada (${basisTag} · ${mesLabel})`,
      isAutoCalculatedMeta: true,
    };
  }

  return {
    media6Meses: 0,
    mediaBaseMesesCount: 0,
    metaMensal: null,
    origemValor: 'Sem OBs confirmadas no período',
    isAutoCalculatedMeta: false,
  };
}

function eventMatchesSupplier(
  ev: NormalizedPaymentEvent,
  targetCnpj14: string,
  targetCnpjRoot: string,
  targetNormName: string
): boolean {
  if (targetCnpj14 && ev.cnpj14) {
    if (ev.cnpj14 === targetCnpj14) return true;
    if (targetCnpjRoot && ev.cnpj14.slice(0, 8) === targetCnpjRoot) return true;
    return false;
  }
  if (targetNormName && ev.normName) {
    return (
      ev.normName === targetNormName ||
      (targetNormName.length >= 8 && ev.normName.includes(targetNormName)) ||
      (ev.normName.length >= 8 && targetNormName.includes(ev.normName))
    );
  }
  return false;
}

function computeMetaStatus(
  metaMensal: number | null,
  valorMesAtual: number
): { faltaMeta: number | null; percentualAtingido: number | null; statusMeta: MetaProgressStatus } {
  if (metaMensal === null || metaMensal <= 0) {
    return { faltaMeta: null, percentualAtingido: null, statusMeta: 'none' };
  }
  const faltaMeta = Math.max(0, Math.round((metaMensal - valorMesAtual) * 100) / 100);
  const percentualAtingido = (valorMesAtual / metaMensal) * 100;
  let statusMeta: MetaProgressStatus = 'red';
  if (percentualAtingido >= 100) statusMeta = 'green';
  else if (percentualAtingido >= 50) statusMeta = 'yellow';
  return { faltaMeta, percentualAtingido, statusMeta };
}

/**
 * Calcula o histórico dos últimos 6 meses e meta mensal para UM fornecedor específico.
 */
export function buildSupplierSixMonthHistory(params: {
  supplierName: string;
  supplierCnpj?: string;
  supplierRef?: ConsolidatedSupplier;
  files: FileData[];
  ordensBancariasList?: OrdemBancariaItem[] | null;
  paymentBasis?: PaymentBasis;
  dateBasis?: DateBasis;
  metasStore?: MetasMensaisStore;
  referenceMonthKey?: string;
}): {
  months: MonthColumnMeta[];
  availableReferenceMonths: MonthColumnMeta[];
  row: SupplierSixMonthRow;
} {
  const paymentBasis = params.paymentBasis || 'pago_confirmado';
  const dateBasis = params.dateBasis || 'pagamento';
  const metasStore = params.metasStore || getMetasStore();

  const { nlToComp, ppOrObToNl } = buildCompetenciaBridgeIndexes(params.files || []);
  const events = collectDeduplicatedPaymentEvents(
    params.files || [],
    params.ordensBancariasList,
    nlToComp,
    ppOrObToNl
  );

  const { months, availableReferenceMonths } = resolveEffective6MonthWindow(
    events,
    paymentBasis,
    dateBasis,
    params.referenceMonthKey
  );
  const monthSet = new Set(months.map((m) => m.key));
  const currentMonthKey = months[months.length - 1].key;

  const cnpj14 = normalizeCnpj14(params.supplierCnpj || params.supplierRef?.cnpj || '');
  const cnpjRoot = cnpj14 ? cnpj14.slice(0, 8) : '';
  const normName = normalizeSupplierNameForMatching(params.supplierName);

  const valoresPorMes: Record<string, number> = {};
  months.forEach((m) => {
    valoresPorMes[m.key] = 0;
  });

  let matchedEventsCount = 0;
  let unmappedCompetenciaValue = 0;
  let unmappedCompetenciaCount = 0;

  for (const ev of events) {
    if (paymentBasis === 'pago_confirmado' && !ev.isPaidConfirmed) continue;
    if (!eventMatchesSupplier(ev, cnpj14, cnpjRoot, normName)) continue;
    matchedEventsCount++;

    if (dateBasis === 'pagamento') {
      if (ev.paymentMonthKey && monthSet.has(ev.paymentMonthKey)) {
        valoresPorMes[ev.paymentMonthKey] += ev.valor;
      }
    } else {
      if (ev.competenciaMonthKey) {
        if (monthSet.has(ev.competenciaMonthKey)) {
          valoresPorMes[ev.competenciaMonthKey] += ev.valor;
        }
      } else {
        unmappedCompetenciaValue += ev.valor;
        unmappedCompetenciaCount++;
      }
    }
  }

  // Fallback para pagamentosPorMes já consolidado quando não houver eventos brutos carregados
  if (
    dateBasis === 'pagamento' &&
    matchedEventsCount === 0 &&
    params.supplierRef?.pagamentosPorMes
  ) {
    for (const m of months) {
      const entry = params.supplierRef.pagamentosPorMes[m.key];
      const val = typeof entry === 'number' ? entry : Number(entry?.total || 0);
      if (val > 0) valoresPorMes[m.key] = val;
    }
  }

  // Arredonda valores para 2 casas decimais
  let total6Meses = 0;
  for (const m of months) {
    valoresPorMes[m.key] = Math.round((valoresPorMes[m.key] || 0) * 100) / 100;
    total6Meses += valoresPorMes[m.key];
  }
  total6Meses = Math.round(total6Meses * 100) / 100;
  const valorMesAtual = valoresPorMes[currentMonthKey] || 0;

  const resolvedMeta: ResolvedSupplierMeta | null = findMetaForSupplier(
    params.supplierName,
    cnpj14 || params.supplierCnpj,
    metasStore
  );

  const {
    media6Meses,
    mediaBaseMesesCount,
    metaMensal,
    origemValor,
    isAutoCalculatedMeta,
  } = computeAverageAndEffectiveMeta({
    months,
    valoresPorMes,
    currentMonthKey,
    paymentBasis,
    resolvedMeta,
  });

  const { faltaMeta, percentualAtingido, statusMeta } = computeMetaStatus(
    metaMensal,
    valorMesAtual
  );

  const row: SupplierSixMonthRow = {
    supplierName: params.supplierName,
    cnpj: cnpj14 ? formatCnpj14(cnpj14) : params.supplierCnpj || 'N/I',
    cnpj14,
    grupoGerencial: resolvedMeta?.grupoGerencial || 'Sem grupo definido',
    categoriaMeta: resolvedMeta?.categoria || '',
    metaMensal,
    origemValor,
    isAutoCalculatedMeta,
    mediaBaseMesesCount,
    vinculoPorNome: Boolean(resolvedMeta?.vinculoPorNome),
    isManualOverride: Boolean(resolvedMeta?.isManualOverride),
    hasDuplicateMeta: Boolean(resolvedMeta?.hasDuplicate),
    duplicateMetaCount: resolvedMeta?.duplicateCount || 1,
    valoresPorMes,
    media6Meses,
    total6Meses,
    valorMesAtual,
    faltaMeta,
    percentualAtingido,
    statusMeta,
    unmappedCompetenciaValue: Math.round(unmappedCompetenciaValue * 100) / 100,
    unmappedCompetenciaCount,
    supplierRef: params.supplierRef,
  };

  return { months, availableReferenceMonths, row };
}

/**
 * Calcula a visão geral de 6 meses + metas mensais + totais por Grupo Gerencial para TODOS os fornecedores.
 */
export function buildAllSuppliersSixMonthOverview(params: {
  metrics: DashboardMetrics;
  files: FileData[];
  ordensBancariasList?: OrdemBancariaItem[] | null;
  paymentBasis?: PaymentBasis;
  dateBasis?: DateBasis;
  metasStore?: MetasMensaisStore;
  referenceMonthKey?: string;
}): SixMonthOverviewResult {
  const paymentBasis = params.paymentBasis || 'pago_confirmado';
  const dateBasis = params.dateBasis || 'pagamento';
  const metasStore = params.metasStore || getMetasStore();

  const { nlToComp, ppOrObToNl } = buildCompetenciaBridgeIndexes(params.files || []);
  const events = collectDeduplicatedPaymentEvents(
    params.files || [],
    params.ordensBancariasList,
    nlToComp,
    ppOrObToNl
  );

  const { months, availableReferenceMonths } = resolveEffective6MonthWindow(
    events,
    paymentBasis,
    dateBasis,
    params.referenceMonthKey
  );
  const monthSet = new Set(months.map((m) => m.key));
  const currentMonthKey = months[months.length - 1].key;

  // Indexar eventos por CNPJ 14, raiz 8 e nome normalizado para performance O(N)
  const eventsByCnpj14 = new Map<string, NormalizedPaymentEvent[]>();
  const eventsByRoot8 = new Map<string, NormalizedPaymentEvent[]>();
  const eventsByName = new Map<string, NormalizedPaymentEvent[]>();

  for (const ev of events) {
    if (paymentBasis === 'pago_confirmado' && !ev.isPaidConfirmed) continue;
    if (ev.cnpj14) {
      const list = eventsByCnpj14.get(ev.cnpj14) || [];
      list.push(ev);
      eventsByCnpj14.set(ev.cnpj14, list);

      const r8 = ev.cnpj14.slice(0, 8);
      const rList = eventsByRoot8.get(r8) || [];
      rList.push(ev);
      eventsByRoot8.set(r8, rList);
    }
    if (ev.normName) {
      const nList = eventsByName.get(ev.normName) || [];
      nList.push(ev);
      eventsByName.set(ev.normName, nList);
    }
  }

  // Universo de fornecedores: união de consolidatedSuppliers + entradas de metas que ainda não tiveram movimentação
  const supplierMap = new Map<
    string,
    { name: string; cnpjRaw: string; cnpj14: string; supplierRef?: ConsolidatedSupplier }
  >();

  for (const s of params.metrics?.consolidatedSuppliers || []) {
    const c14 = normalizeCnpj14(s.cnpj || '');
    const key = c14 || `NAME:${normalizeSupplierNameForMatching(s.name)}`;
    if (!key || key === 'NAME:') continue;
    if (!supplierMap.has(key)) {
      supplierMap.set(key, {
        name: s.name,
        cnpjRaw: s.cnpj || '',
        cnpj14: c14,
        supplierRef: s,
      });
    }
  }

  // Incluir fornecedores da planilha de metas que ainda não apareceram em consolidatedSuppliers
  for (const entry of metasStore.entries || []) {
    const c14 = entry.cnpj14 || '';
    const normN = normalizeSupplierNameForMatching(entry.empresa);
    const key = c14 || `NAME:${normN}`;
    if (!key || key === 'NAME:') continue;

    let alreadyPresent = supplierMap.has(key);
    if (!alreadyPresent && c14) {
      // Verifica se algum fornecedor existente tem o mesmo nome normalizado (caso sem CNPJ)
      alreadyPresent = supplierMap.has(`NAME:${normN}`);
    } else if (!alreadyPresent && !c14 && normN) {
      for (const existing of supplierMap.values()) {
        if (normalizeSupplierNameForMatching(existing.name) === normN) {
          alreadyPresent = true;
          break;
        }
      }
    }

    if (!alreadyPresent) {
      supplierMap.set(key, {
        name: entry.empresa,
        cnpjRaw: entry.cnpjFormatted || 'Sem CNPJ',
        cnpj14: c14,
      });
    }
  }

  const rows: SupplierSixMonthRow[] = [];

  for (const item of supplierMap.values()) {
    const cnpj14 = item.cnpj14;
    const normName = normalizeSupplierNameForMatching(item.name);

    const valoresPorMes: Record<string, number> = {};
    months.forEach((m) => {
      valoresPorMes[m.key] = 0;
    });

    let matchedEvents: NormalizedPaymentEvent[] = [];
    if (cnpj14) {
      matchedEvents = eventsByCnpj14.get(cnpj14) || [];
      if (matchedEvents.length === 0) {
        matchedEvents = eventsByRoot8.get(cnpj14.slice(0, 8)) || [];
      }
    } else if (normName) {
      matchedEvents = eventsByName.get(normName) || [];
    }

    let unmappedCompetenciaValue = 0;
    let unmappedCompetenciaCount = 0;

    for (const ev of matchedEvents) {
      if (dateBasis === 'pagamento') {
        if (ev.paymentMonthKey && monthSet.has(ev.paymentMonthKey)) {
          valoresPorMes[ev.paymentMonthKey] += ev.valor;
        }
      } else {
        if (ev.competenciaMonthKey) {
          if (monthSet.has(ev.competenciaMonthKey)) {
            valoresPorMes[ev.competenciaMonthKey] += ev.valor;
          }
        } else {
          unmappedCompetenciaValue += ev.valor;
          unmappedCompetenciaCount++;
        }
      }
    }

    if (
      dateBasis === 'pagamento' &&
      matchedEvents.length === 0 &&
      item.supplierRef?.pagamentosPorMes
    ) {
      for (const m of months) {
        const entry = item.supplierRef.pagamentosPorMes[m.key];
        const val = typeof entry === 'number' ? entry : Number(entry?.total || 0);
        if (val > 0) valoresPorMes[m.key] = val;
      }
    }

    let total6Meses = 0;
    for (const m of months) {
      valoresPorMes[m.key] = Math.round((valoresPorMes[m.key] || 0) * 100) / 100;
      total6Meses += valoresPorMes[m.key];
    }
    total6Meses = Math.round(total6Meses * 100) / 100;
    const valorMesAtual = valoresPorMes[currentMonthKey] || 0;

    const resolvedMeta = findMetaForSupplier(item.name, cnpj14 || item.cnpjRaw, metasStore);
    const {
      media6Meses,
      mediaBaseMesesCount,
      metaMensal,
      origemValor,
      isAutoCalculatedMeta,
    } = computeAverageAndEffectiveMeta({
      months,
      valoresPorMes,
      currentMonthKey,
      paymentBasis,
      resolvedMeta,
    });
    const { faltaMeta, percentualAtingido, statusMeta } = computeMetaStatus(
      metaMensal,
      valorMesAtual
    );

    rows.push({
      supplierName: item.name,
      cnpj: cnpj14 ? formatCnpj14(cnpj14) : item.cnpjRaw || 'Sem CNPJ',
      cnpj14,
      grupoGerencial: resolvedMeta?.grupoGerencial || 'Sem grupo definido',
      categoriaMeta: resolvedMeta?.categoria || '',
      metaMensal,
      origemValor,
      isAutoCalculatedMeta,
      mediaBaseMesesCount,
      vinculoPorNome: Boolean(resolvedMeta?.vinculoPorNome),
      isManualOverride: Boolean(resolvedMeta?.isManualOverride),
      hasDuplicateMeta: Boolean(resolvedMeta?.hasDuplicate),
      duplicateMetaCount: resolvedMeta?.duplicateCount || 1,
      valoresPorMes,
      media6Meses,
      total6Meses,
      valorMesAtual,
      faltaMeta,
      percentualAtingido,
      statusMeta,
      unmappedCompetenciaValue: Math.round(unmappedCompetenciaValue * 100) / 100,
      unmappedCompetenciaCount,
      supplierRef: item.supplierRef,
    });
  }

  // Ordenação padrão: maior falta para a meta primeiro, depois maior meta, depois maior média
  rows.sort((a, b) => {
    const aFalta = a.faltaMeta ?? -1;
    const bFalta = b.faltaMeta ?? -1;
    if (aFalta !== bFalta) return bFalta - aFalta;
    const aMeta = a.metaMensal ?? -1;
    const bMeta = b.metaMensal ?? -1;
    if (aMeta !== bMeta) return bMeta - aMeta;
    return b.media6Meses - a.media6Meses;
  });

  // Calcular totais por Grupo Gerencial (excluindo "Sem meta" dos totais de meta/falta)
  const groupMap = new Map<string, GroupGoalSummary>();
  for (const g of GRUPOS_GERENCIAIS) {
    groupMap.set(g, {
      grupoGerencial: g,
      fornecedoresCount: 0,
      fornecedoresComMetaCount: 0,
      somaMetas: 0,
      somaEnviadoMesAtual: 0,
      somaFalta: 0,
      percentualMedio: null,
    });
  }

  let grandTotalMetas = 0;
  let grandTotalEnviadoMesAtual = 0;
  let grandTotalFalta = 0;
  let totalComMetaCount = 0;
  let totalSemMetaCount = 0;

  for (const r of rows) {
    const gName = r.grupoGerencial || 'Sem grupo definido';
    let grp = groupMap.get(gName);
    if (!grp) {
      grp = {
        grupoGerencial: gName,
        fornecedoresCount: 0,
        fornecedoresComMetaCount: 0,
        somaMetas: 0,
        somaEnviadoMesAtual: 0,
        somaFalta: 0,
        percentualMedio: null,
      };
      groupMap.set(gName, grp);
    }

    grp.fornecedoresCount++;
    grp.somaEnviadoMesAtual += r.valorMesAtual;
    grandTotalEnviadoMesAtual += r.valorMesAtual;

    if (r.metaMensal !== null && r.metaMensal > 0) {
      grp.fornecedoresComMetaCount++;
      grp.somaMetas += r.metaMensal;
      grp.somaFalta += r.faltaMeta || 0;
      grandTotalMetas += r.metaMensal;
      grandTotalFalta += r.faltaMeta || 0;
      totalComMetaCount++;
    } else {
      totalSemMetaCount++;
    }
  }

  const groupTotals = Array.from(groupMap.values())
    .filter((g) => g.fornecedoresCount > 0)
    .map((g) => ({
      ...g,
      somaMetas: Math.round(g.somaMetas * 100) / 100,
      somaEnviadoMesAtual: Math.round(g.somaEnviadoMesAtual * 100) / 100,
      somaFalta: Math.round(g.somaFalta * 100) / 100,
      percentualMedio:
        g.somaMetas > 0 ? Math.min(999, (g.somaEnviadoMesAtual / g.somaMetas) * 100) : null,
    }));

  return {
    months,
    availableReferenceMonths,
    currentMonthKey,
    paymentBasis,
    dateBasis,
    rows,
    groupTotals,
    grandTotalMetas: Math.round(grandTotalMetas * 100) / 100,
    grandTotalEnviadoMesAtual: Math.round(grandTotalEnviadoMesAtual * 100) / 100,
    grandTotalFalta: Math.round(grandTotalFalta * 100) / 100,
    totalComMetaCount,
    totalSemMetaCount,
  };
}

// ============================================================================
// FUNÇÃO CENTRAL — FICHA COMPLETA (DOSSIÊ UNIFICADO DO FORNECEDOR)
// ============================================================================

/**
 * Dado CNPJ (normalizado) + nome do fornecedor, retorna TODAS as despesas unificadas
 * cruzando Liquidações (Obedece / Não Obedece), Publicação, Base de PPs, Ordens Bancárias,
 * fila Para Publicar e vínculos de Conciliação NL/PP.
 *
 * Regras:
 * - Ponte principal: NL (mescla Publicação + Liquidação + PP/OB em uma única linha).
 * - Publicação sem NL: vinculada por nome normalizado (flag `vinculoPorNome` + `semNl`), sem descartar.
 * - CE (Despesa Certificada) NUNCA é chave única: várias NLs com mesma CE permanecem linhas separadas.
 * - Mesmo documento em arquivos diferentes: mesclado em uma única linha com `origens: string[]`.
 * - Preserva `rawSources` com todas as colunas brutas originais para consulta via "Ver dados brutos".
 */
export function buildSupplierCompleteDossier(params: {
  supplierName: string;
  supplierCnpj?: string;
  files: FileData[];
  ordensBancariasList?: OrdemBancariaItem[] | null;
  metasStore?: MetasMensaisStore;
}): SupplierDossierSummary {
  const targetCnpj14 = normalizeCnpj14(params.supplierCnpj || '');
  const targetCnpjRoot = targetCnpj14 ? targetCnpj14.slice(0, 8) : '';
  const targetNormName = normalizeSupplierNameForMatching(params.supplierName);
  const metasStore = params.metasStore || getMetasStore();

  const nameToCnpj = buildGlobalNameToCnpjMap(
    params.files || [],
    params.ordensBancariasList,
    metasStore
  );
  const { ppOrObToNl } = buildCompetenciaBridgeIndexes(params.files || []);

  const matchSupplier = (
    rawName: string,
    rawCnpj: string
  ): { matched: boolean; byName: boolean } => {
    const rowCnpj14 = normalizeCnpj14(rawCnpj);
    const rowNormName = normalizeSupplierNameForMatching(rawName);

    if (targetCnpj14 && rowCnpj14) {
      if (rowCnpj14 === targetCnpj14) return { matched: true, byName: false };
      if (targetCnpjRoot && rowCnpj14.slice(0, 8) === targetCnpjRoot) {
        return { matched: true, byName: false };
      }
      return { matched: false, byName: false };
    }

    // Se a linha não tem CNPJ, tenta resolver via mapa global de nomes
    if (!rowCnpj14 && rowNormName && targetCnpj14) {
      const resolvedCnpj = nameToCnpj.get(rowNormName);
      if (resolvedCnpj && (resolvedCnpj === targetCnpj14 || resolvedCnpj.slice(0, 8) === targetCnpjRoot)) {
        return { matched: true, byName: true };
      }
    }

    // Correspondência direta por nome normalizado
    if (targetNormName && rowNormName) {
      if (rowNormName === targetNormName) {
        return { matched: true, byName: !rowCnpj14 };
      }
      if (
        rowNormName.length >= 8 &&
        targetNormName.length >= 8 &&
        (rowNormName.includes(targetNormName) || targetNormName.includes(rowNormName))
      ) {
        return { matched: true, byName: !rowCnpj14 };
      }
    }

    return { matched: false, byName: false };
  };

  // Mapa unificado por chave de documento (NL é chave primária; nunca usar CE como chave!)
  const itemsByKey = new Map<string, SupplierDossierItem>();
  const ppToItemKey = new Map<string, string>();
  const obToItemKey = new Map<string, string>();

  const upsertItem = (
    key: string,
    patch: Partial<SupplierDossierItem> & { rawSource?: DossierRawSource; origemLabel: string }
  ) => {
    let existing = itemsByKey.get(key);
    if (!existing) {
      existing = {
        id: key,
        documentoPrincipal:
          patch.nlNumero || patch.obNumero || patch.ppNumero || (patch.semNl ? 'Sem NL' : 'S/N'),
        nlNumero: patch.nlNumero || '',
        ppNumero: patch.ppNumero || '',
        obNumero: patch.obNumero || '',
        valor: patch.valor || 0,
        dataAceite: patch.dataAceite || '',
        dataVencimento: patch.dataVencimento || '',
        dataPagamento: patch.dataPagamento || '',
        competencia: patch.competencia || '',
        competenciaLabel: patch.competenciaLabel || '',
        processoSei: patch.processoSei || '',
        idJustificativa: patch.idJustificativa || '',
        despesaCertificada: patch.despesaCertificada || '',
        nfs: patch.nfs ? [...patch.nfs] : [],
        notaEmpenho: patch.notaEmpenho || '',
        fonteRecurso: patch.fonteRecurso || '',
        categorizacao: patch.categorizacao || '',
        status: patch.status || '',
        origens: patch.origemLabel ? [patch.origemLabel] : [],
        semNl: Boolean(patch.semNl),
        vinculoPorNome: Boolean(patch.vinculoPorNome),
        rawSources: patch.rawSource ? [patch.rawSource] : [],
      };
      itemsByKey.set(key, existing);
    } else {
      if (patch.nlNumero && !existing.nlNumero) existing.nlNumero = patch.nlNumero;
      if (patch.ppNumero && !existing.ppNumero) existing.ppNumero = patch.ppNumero;
      if (patch.obNumero && !existing.obNumero) existing.obNumero = patch.obNumero;
      if (!existing.valor && patch.valor) existing.valor = patch.valor;
      if (patch.dataAceite && !existing.dataAceite) existing.dataAceite = patch.dataAceite;
      if (patch.dataVencimento && !existing.dataVencimento) existing.dataVencimento = patch.dataVencimento;
      if (patch.dataPagamento && !existing.dataPagamento) existing.dataPagamento = patch.dataPagamento;
      if (patch.competencia && !existing.competencia) existing.competencia = patch.competencia;
      if (patch.competenciaLabel && !existing.competenciaLabel) existing.competenciaLabel = patch.competenciaLabel;
      if (patch.processoSei && !existing.processoSei) existing.processoSei = patch.processoSei;
      if (patch.idJustificativa && !existing.idJustificativa) existing.idJustificativa = patch.idJustificativa;
      if (patch.despesaCertificada && !existing.despesaCertificada) existing.despesaCertificada = patch.despesaCertificada;
      if (patch.notaEmpenho && !existing.notaEmpenho) existing.notaEmpenho = patch.notaEmpenho;
      if (patch.fonteRecurso && !existing.fonteRecurso) existing.fonteRecurso = patch.fonteRecurso;
      if (patch.categorizacao && !existing.categorizacao) existing.categorizacao = patch.categorizacao;

      // Mesclar lista de NFs sem duplicatas
      if (patch.nfs && patch.nfs.length > 0) {
        const nfSet = new Set(existing.nfs);
        for (const nf of patch.nfs) {
          if (!nfSet.has(nf)) {
            nfSet.add(nf);
            existing.nfs.push(nf);
          }
        }
      }

      // Status mais avançado prevalece (Pago > AO > Publicação > Liquidação)
      if (patch.status) {
        const curPaid = isConfirmedPaidStatus(existing.status);
        const nextPaid = isConfirmedPaidStatus(patch.status);
        if (!existing.status || (!curPaid && nextPaid) || (existing.status === 'Publicação' && patch.status !== 'Publicação')) {
          existing.status = patch.status;
        }
      }

      if (patch.origemLabel && !existing.origens.includes(patch.origemLabel)) {
        existing.origens.push(patch.origemLabel);
      }
      if (patch.rawSource) {
        existing.rawSources.push(patch.rawSource);
      }
      if (existing.nlNumero) {
        existing.semNl = false;
      }
      if (!patch.vinculoPorNome) {
        // Se alguma origem confirmou por CNPJ, remove flag de apenas vínculo por nome
        existing.vinculoPorNome = false;
      }

      // Atualiza documentoPrincipal priorizando NL / PP / OB combinados
      const parts = [existing.nlNumero, existing.ppNumero, existing.obNumero].filter(Boolean);
      existing.documentoPrincipal = parts.length > 0 ? parts.join(' / ') : existing.semNl ? 'Sem NL' : 'S/N';
    }

    // Indexar pontes PP e OB -> key deste item
    if (existing.ppNumero) ppToItemKey.set(cleanDocCode(existing.ppNumero), key);
    if (existing.obNumero) obToItemKey.set(cleanDocCode(existing.obNumero), key);
  };

  // Passo 1: Processar Liquidações (Obedece e Não Obedece) — trazem NL, CE, Fonte, Categorização, Data Aceite, Data Vencimento, Competência, CNPJ
  for (const file of params.files || []) {
    if (file.stage !== 'obedece' && file.stage !== 'nao_obedece') continue;
    const headers = getFileHeaders(file);
    const favCol = file.detectedFavorecidoCol;
    const cnpjCol = file.detectedCnpjCol;
    const valCol = file.detectedValorCol;
    const numCol = file.detectedNumeroCol || file.detectedPpCol;
    const neCol = file.detectedNotaEmpenhoCol;
    const fonteCol = file.detectedFonteCol;
    const procCol =
      file.detectedProcessoCol ||
      findHeaderByPredicate(headers, (n) => n.includes('processo sei') || n === 'sei' || n.includes('processo'));
    const compCol =
      file.detectedCompetenciaCol ||
      findHeaderByPredicate(headers, (n) => n.includes('competenc') || n === 'compet' || n === 'comp');
    const ceCol =
      file.detectedCeCol ||
      findHeaderByPredicate(headers, (n) => n.includes('despesa certificada') || n.includes('certificad') || n === 'ce');
    const catCol =
      file.detectedCategorizacaoCol ||
      findHeaderByPredicate(headers, (n) => n.includes('categoriz') || n === 'categoria');
    const aceiteCol =
      file.detectedDataAceiteCol ||
      findHeaderByPredicate(headers, (n) => n.includes('data aceite') || n.includes('data de aceite') || n === 'aceite');
    const vencCol =
      file.detectedDataVencimentoCol ||
      findHeaderByPredicate(headers, (n) => n.includes('vencimento') || n.includes('vencto'));
    const nfCol =
      file.detectedNfCol ||
      findHeaderByPredicate(headers, (n) => !n.includes('cnpj') && (n === 'nf' || n === 'nfs' || n.includes('nota fiscal')));
    const sitCol = file.detectedSituacaoCol;

    const origemLabel = `${stageDisplayLabel(file.stage)} (${file.fileName})`;

    (file.rows || []).forEach((row, idx) => {
      const rawFav = favCol ? row[favCol] : '';
      const rawNum = numCol ? row[numCol] : '';
      if (isTotalizadorRow(row, rawFav, rawNum)) return;

      const parsed = parseFavorecidoField(rawFav);
      const rawCnpj = (cnpjCol && row[cnpjCol] ? String(row[cnpjCol]) : '') || parsed.cnpj;
      const m = matchSupplier(parsed.name, rawCnpj);
      if (!m.matched) return;

      const valor = valCol ? parseCurrencyValue(row[valCol]) : 0;
      const nlNorm = normalizeNlCode(extractRealNlFromRow(row, numCol) || rawNum);
      const ceCode = normalizeCeCode(ceCol ? row[ceCol] : '');
      const compNorm = normalizeCompetencia(compCol ? row[compCol] : '');
      const compLabel = formatCompetenciaLabel(compNorm, compCol ? row[compCol] : '');
      const processoSei = normalizeProcessoSei(procCol ? row[procCol] : '');
      const nfs = parseNfList(nfCol ? row[nfCol] : '');

      const key = nlNorm
        ? `NL:${nlNorm}`
        : `LIQ:${file.id}:${idx}:${Math.round(valor * 100)}`;

      upsertItem(key, {
        nlNumero: nlNorm,
        valor,
        dataAceite: formatSpreadsheetDate(aceiteCol ? row[aceiteCol] : ''),
        dataVencimento: formatSpreadsheetDate(vencCol ? row[vencCol] : ''),
        competencia: compNorm,
        competenciaLabel: compLabel,
        processoSei,
        despesaCertificada: ceCode,
        nfs,
        notaEmpenho: neCol ? String(row[neCol] || '').trim() : '',
        fonteRecurso: fonteCol ? String(row[fonteCol] || '').trim() : '',
        categorizacao: catCol ? String(row[catCol] || '').trim() : '',
        status:
          (sitCol && row[sitCol] ? String(row[sitCol]).trim() : '') ||
          (file.stage === 'obedece' ? 'Liquidado - Obedece' : 'Liquidado - Não Obedece'),
        semNl: !nlNorm,
        vinculoPorNome: m.byName,
        origemLabel,
        rawSource: {
          origem: stageDisplayLabel(file.stage),
          fileName: file.fileName,
          stage: file.stage,
          rawData: { ...row },
        },
      });
    });
  }

  // Passo 2: Processar Publicação (mescla pela NL com Liquidação; linhas SEM NL vinculadas por nome)
  for (const file of params.files || []) {
    const isPub =
      file.stage === 'publicacao' ||
      (file.stage === 'outros' && /publicac|publicar|publicado|diario oficial|\bdoe\b/i.test(file.fileName || ''));
    if (!isPub) continue;

    const headers = getFileHeaders(file);
    const favCol =
      file.detectedFavorecidoCol ||
      findHeaderByPredicate(headers, (n) => n === 'interessado' || n.includes('interessado') || n.includes('favorecido'));
    const cnpjCol = file.detectedCnpjCol;
    const valCol = file.detectedValorCol;
    const numCol = file.detectedNumeroCol || file.detectedPpCol;
    const procCol =
      file.detectedProcessoCol ||
      findHeaderByPredicate(headers, (n) => n.includes('processo sei') || n === 'sei' || n.includes('processo'));
    const compCol =
      file.detectedCompetenciaCol ||
      findHeaderByPredicate(headers, (n) => n.includes('competenc') || n === 'compet' || n === 'comp');
    const idJustCol =
      file.detectedIdJustificativaCol ||
      findHeaderByPredicate(headers, (n) => n.includes('justificativa'));
    const nfCol =
      file.detectedNfCol ||
      findHeaderByPredicate(
        headers,
        (n) => !n.includes('cnpj') && !n.includes('cpf') && (n === 'nf' || n === 'nfs' || n.includes('nota fiscal'))
      );

    const origemLabel = `Publicação (${file.fileName})`;

    (file.rows || []).forEach((row, idx) => {
      const rawFav = favCol ? row[favCol] : '';
      const rawNum = numCol ? row[numCol] : '';
      if (isTotalizadorRow(row, rawFav, rawNum)) return;

      const parsed = parseFavorecidoField(rawFav);
      const rawCnpj = (cnpjCol && row[cnpjCol] ? String(row[cnpjCol]) : '') || parsed.cnpj;
      const m = matchSupplier(parsed.name, rawCnpj);
      if (!m.matched) return;

      const valor = valCol ? parseCurrencyValue(row[valCol]) : 0;
      const nlNorm = normalizeNlCode(extractRealNlFromRow(row, numCol) || rawNum);
      const processoSei = normalizeProcessoSei(procCol ? row[procCol] : '');
      const idJustificativa = normalizeIdJustificativa(idJustCol ? row[idJustCol] : '');
      const nfs = parseNfList(nfCol ? row[nfCol] : '');
      const compNorm = normalizeCompetencia(compCol ? row[compCol] : '');
      const compLabel = formatCompetenciaLabel(compNorm, compCol ? row[compCol] : '');

      if (valor <= 0 && !nlNorm && !processoSei && !idJustificativa && nfs.length === 0) {
        return;
      }

      const key = nlNorm
        ? `NL:${nlNorm}`
        : `PUB_SEMNL:${processoSei || idJustificativa || nfs.join(',') || `${file.id}_${idx}`}:${Math.round(valor * 100)}`;

      upsertItem(key, {
        nlNumero: nlNorm,
        valor,
        competencia: compNorm,
        competenciaLabel: compLabel,
        processoSei,
        idJustificativa,
        nfs,
        status: nlNorm ? 'Publicação' : 'Publicação (sem NL)',
        semNl: !nlNorm,
        vinculoPorNome: m.byName,
        origemLabel,
        rawSource: {
          origem: 'Publicação',
          fileName: file.fileName,
          stage: 'publicacao',
          rawData: { ...row },
        },
      });
    });
  }

  // Passo 3: Processar fila "Para Publicar" (paraPublicarService)
  try {
    const paraPubItems = paraPublicarService.getItems() || [];
    for (const item of paraPubItems) {
      const m = matchSupplier(item.fornecedor || '', item.cnpj || '');
      if (!m.matched) continue;
      const nlNorm = normalizeNlCode(item.nlNumero || item.documentNumber);
      const key = nlNorm ? `NL:${nlNorm}` : `PARAPUB:${item.id}`;
      upsertItem(key, {
        nlNumero: nlNorm,
        valor: Number(item.valor ?? item.value ?? 0),
        processoSei: normalizeProcessoSei(item.observacao),
        fonteRecurso: item.fonteRecurso || '',
        status: item.status === 'publicado' ? 'Publicado' : 'Para Publicar',
        semNl: !nlNorm,
        vinculoPorNome: m.byName,
        origemLabel: 'Fila Para Publicar',
        rawSource: {
          origem: 'Para Publicar',
          fileName: item.sourceLabel || 'Para Publicar',
          stage: 'para_publicar',
          rawData: { ...item },
        },
      });
    }
  } catch {
    // ignore
  }

  // Passo 4: Processar Base de PPs / PP Prontas / Planilhas de Ordem Bancária
  for (const file of params.files || []) {
    if (
      file.stage !== 'base_pps' &&
      file.stage !== 'pp_prontas' &&
      file.stage !== 'ordem_bancaria'
    ) {
      continue;
    }
    const headers = getFileHeaders(file);
    const favCol = file.detectedFavorecidoCol;
    const cnpjCol = file.detectedCnpjCol;
    const valCol = file.detectedValorCol;
    const ppCol = file.detectedPpCol || file.detectedNumeroCol;
    const obCol = file.detectedObCol;
    const sitCol = file.detectedSituacaoObCol || file.detectedSituacaoCol;
    const neCol = file.detectedNotaEmpenhoCol;
    const fonteCol = file.detectedFonteCol;
    const dataCol = file.detectedDataCol;
    const procCol = file.detectedProcessoCol;
    const compCol =
      file.detectedCompetenciaCol ||
      findHeaderByPredicate(headers, (n) => n.includes('competenc') || n === 'compet' || n === 'comp');

    const origemLabel = `${stageDisplayLabel(file.stage)} (${file.fileName})`;

    (file.rows || []).forEach((row, idx) => {
      const rawFav = favCol ? row[favCol] : '';
      const rawPp = ppCol ? String(row[ppCol] || '').trim() : '';
      if (isTotalizadorRow(row, rawFav, rawPp)) return;

      const parsed = parseFavorecidoField(rawFav);
      const rawCnpj = (cnpjCol && row[cnpjCol] ? String(row[cnpjCol]) : '') || parsed.cnpj;
      const m = matchSupplier(parsed.name, rawCnpj);
      if (!m.matched) return;

      const valor = valCol ? parseCurrencyValue(row[valCol]) : 0;
      const rawOb = obCol ? String(row[obCol] || '').trim() : '';
      const ppCode = cleanDocCode(rawPp);
      const obCode = cleanDocCode(rawOb);
      const rawSit = sitCol ? String(row[sitCol] || '').trim().toUpperCase() : '';
      if (isCanceledStatus(rawSit)) return;

      const nlFromRow = normalizeNlCode(extractRealNlFromRow(row));
      const nlBridged =
        nlFromRow ||
        (obCode ? ppOrObToNl.get(obCode) || '' : '') ||
        (ppCode ? ppOrObToNl.get(ppCode) || '' : '');

      let key = '';
      if (nlBridged && itemsByKey.has(`NL:${nlBridged}`)) {
        key = `NL:${nlBridged}`;
      } else if (obCode && obToItemKey.has(obCode)) {
        key = obToItemKey.get(obCode)!;
      } else if (ppCode && ppToItemKey.has(ppCode)) {
        key = ppToItemKey.get(ppCode)!;
      } else if (nlBridged) {
        key = `NL:${nlBridged}`;
      } else if (obCode) {
        key = `OB:${obCode}`;
      } else if (ppCode) {
        key = `PP:${ppCode}`;
      } else {
        key = `PAY:${file.id}:${idx}`;
      }

      const compNorm = normalizeCompetencia(compCol ? row[compCol] : '');
      const compLabel = formatCompetenciaLabel(compNorm, compCol ? row[compCol] : '');

      upsertItem(key, {
        nlNumero: nlBridged,
        ppNumero: rawPp,
        obNumero: rawOb,
        valor,
        dataPagamento: formatSpreadsheetDate(dataCol ? row[dataCol] : ''),
        competencia: compNorm,
        competenciaLabel: compLabel,
        processoSei: normalizeProcessoSei(procCol ? row[procCol] : ''),
        notaEmpenho: neCol ? String(row[neCol] || '').trim() : '',
        fonteRecurso: fonteCol ? String(row[fonteCol] || '').trim() : '',
        status: rawSit || (rawOb ? 'AO' : stageDisplayLabel(file.stage)),
        semNl: !nlBridged,
        vinculoPorNome: m.byName,
        origemLabel,
        rawSource: {
          origem: stageDisplayLabel(file.stage),
          fileName: file.fileName,
          stage: file.stage,
          rawData: { ...row },
        },
      });
    });
  }

  // Passo 5: Processar ordensBancariasList (OBs - sigef - Principal)
  if (Array.isArray(params.ordensBancariasList) && params.ordensBancariasList.length > 0) {
    params.ordensBancariasList.forEach((ob, idx) => {
      if (isCanceledStatus(ob.situacao)) return;
      const m = matchSupplier(ob.favorecidoName || ob.favorecidoRaw || '', ob.favorecidoCnpj || '');
      if (!m.matched) return;

      const obCode = cleanDocCode(ob.ob);
      const ppCode = cleanDocCode(ob.pp);
      const anyOb = ob as any;
      const nlBridged =
        normalizeNlCode(anyOb.documento) ||
        normalizeNlCode(anyOb.processo) ||
        (obCode ? ppOrObToNl.get(obCode) || '' : '') ||
        (ppCode ? ppOrObToNl.get(ppCode) || '' : '');

      let key = '';
      if (nlBridged && itemsByKey.has(`NL:${nlBridged}`)) {
        key = `NL:${nlBridged}`;
      } else if (obCode && obToItemKey.has(obCode)) {
        key = obToItemKey.get(obCode)!;
      } else if (ppCode && ppToItemKey.has(ppCode)) {
        key = ppToItemKey.get(ppCode)!;
      } else if (obCode) {
        key = `OB:${obCode}`;
      } else if (ppCode) {
        key = `PP:${ppCode}`;
      } else {
        key = `OBLIST:${ob.id || idx}`;
      }

      upsertItem(key, {
        nlNumero: nlBridged,
        ppNumero: ob.pp || '',
        obNumero: ob.ob || '',
        valor: Number(ob.valor || 0),
        dataPagamento: formatSpreadsheetDate(ob.dataReferencia || ob.dataIso),
        fonteRecurso: ob.fonteRecurso || '',
        status: String(ob.situacao || '').trim().toUpperCase() || 'OB Emitida',
        semNl: !nlBridged,
        vinculoPorNome: m.byName,
        origemLabel: 'Ordens Bancárias (OBs - SIGEF)',
        rawSource: {
          origem: 'Ordens Bancárias (OBs - SIGEF)',
          fileName: 'OBs - sigef - Principal',
          stage: 'ordem_bancaria',
          rawData: { ...ob },
        },
      });
    });
  }

  const items = Array.from(itemsByKey.values()).sort((a, b) => {
    // Competência mais recente primeiro, depois maior valor
    if (a.competencia !== b.competencia) {
      return (b.competencia || '').localeCompare(a.competencia || '');
    }
    return b.valor - a.valor;
  });

  // Estatísticas de resumo do topo
  const processosSet = new Set<string>();
  const competenciasSet = new Set<string>();
  let valorTotal = 0;
  let comCeCount = 0;
  let semCeCount = 0;
  let semNlCount = 0;
  let vinculoPorNomeCount = 0;

  for (const it of items) {
    valorTotal += it.valor || 0;
    if (it.processoSei) processosSet.add(it.processoSei);
    if (it.competenciaLabel) competenciasSet.add(it.competenciaLabel);
    if (it.despesaCertificada) comCeCount++;
    else semCeCount++;
    if (it.semNl) semNlCount++;
    if (it.vinculoPorNome) vinculoPorNomeCount++;
  }

  return {
    supplierName: params.supplierName,
    cnpj: targetCnpj14 ? formatCnpj14(targetCnpj14) : params.supplierCnpj || 'N/I',
    cnpj14: targetCnpj14,
    items,
    totalRegistros: items.length,
    valorTotal: Math.round(valorTotal * 100) / 100,
    processosDistintosCount: processosSet.size,
    processosDistintos: Array.from(processosSet).sort(),
    competenciasEnvolvidas: Array.from(competenciasSet),
    comCeCount,
    semCeCount,
    semNlCount,
    vinculoPorNomeCount,
  };
}

/**
 * Agrupa itens do dossiê por CE (Despesa Certificada) ou Processo SEI, somando sem duplicar.
 */
export function groupDossierItems(
  items: SupplierDossierItem[],
  groupBy: 'ce' | 'processo'
): SupplierDossierGroup[] {
  const map = new Map<string, SupplierDossierGroup>();

  for (const item of items) {
    const rawKey =
      groupBy === 'ce'
        ? item.despesaCertificada || '__SEM_CE__'
        : item.processoSei || '__SEM_PROCESSO__';
    const label =
      groupBy === 'ce'
        ? item.despesaCertificada || 'Sem Despesa Certificada (CE)'
        : item.processoSei || 'Sem Processo SEI';

    let grp = map.get(rawKey);
    if (!grp) {
      grp = {
        groupKey: rawKey,
        groupLabel: label,
        totalValue: 0,
        itemsCount: 0,
        items: [],
      };
      map.set(rawKey, grp);
    }
    grp.items.push(item);
    grp.itemsCount++;
    grp.totalValue = Math.round((grp.totalValue + (item.valor || 0)) * 100) / 100;
  }

  return Array.from(map.values()).sort((a, b) => {
    const aEmpty = a.groupKey.startsWith('__SEM_');
    const bEmpty = b.groupKey.startsWith('__SEM_');
    if (aEmpty !== bEmpty) return aEmpty ? 1 : -1;
    return b.totalValue - a.totalValue;
  });
}

// ============================================================================
// EXPORTAÇÃO PARA EXCEL (.xlsx)
// ============================================================================

export function exportSixMonthOverviewToExcel(
  overview: SixMonthOverviewResult,
  filteredRows?: SupplierSixMonthRow[]
): void {
  const rowsToExport = filteredRows || overview.rows;
  const wb = XLSX.utils.book_new();

  // Aba 1: Fornecedores (6 meses + meta)
  const mainData = rowsToExport.map((r) => {
    const obj: Record<string, any> = {
      Fornecedor: r.supplierName,
      CNPJ: r.cnpj,
      'Grupo Gerencial': r.grupoGerencial,
      'Meta Mensal (R$)': r.metaMensal !== null ? r.metaMensal : 'Sem meta',
      'Origem do Valor': r.origemValor,
    };
    for (const m of overview.months) {
      obj[m.shortLabel] = r.valoresPorMes[m.key] ?? 0;
    }
    obj['Média 6 Meses (R$)'] = r.media6Meses;
    obj['Falta p/ Meta Mês Atual (R$)'] = r.faltaMeta !== null ? r.faltaMeta : 'Sem meta';
    obj['% Atingido'] =
      r.percentualAtingido !== null ? `${r.percentualAtingido.toFixed(1).replace('.', ',')}%` : 'Sem meta';
    if (r.vinculoPorNome) obj['Observação'] = 'Vínculo por nome';
    return obj;
  });

  const wsMain = XLSX.utils.json_to_sheet(mainData);
  XLSX.utils.book_append_sheet(wb, wsMain, 'Historico 6 Meses');

  // Aba 2: Totais por Grupo Gerencial
  const currentColLabel =
    overview.paymentBasis === 'pago_confirmado'
      ? 'OBs Confirmadas Mês Atual (R$)'
      : 'OBs Emitidas Mês Atual (R$)';
  const groupData = overview.groupTotals.map((g) => ({
    'Grupo Gerencial': g.grupoGerencial,
    'Fornecedores': g.fornecedoresCount,
    'Com Meta': g.fornecedoresComMetaCount,
    'Soma das Metas (R$)': g.somaMetas,
    [currentColLabel]: g.somaEnviadoMesAtual,
    'Falta p/ Meta (R$)': g.somaFalta,
    '% Atingido':
      g.percentualMedio !== null ? `${g.percentualMedio.toFixed(1).replace('.', ',')}%` : 'Sem meta',
  }));
  const wsGroups = XLSX.utils.json_to_sheet(groupData);
  XLSX.utils.book_append_sheet(wb, wsGroups, 'Totais por Grupo');

  const today = new Date().toISOString().slice(0, 10);
  const basisSlug = overview.paymentBasis === 'pago_confirmado' ? 'obs_confirmadas' : 'todas_emitidas';
  XLSX.writeFile(wb, `historico_6_meses_metas_${basisSlug}_${today}.xlsx`);
}

export function exportDossierToExcel(
  dossier: SupplierDossierSummary,
  filteredItems?: SupplierDossierItem[]
): void {
  const itemsToExport = filteredItems || dossier.items;
  const wb = XLSX.utils.book_new();

  const rows = itemsToExport.map((it) => ({
    'Documento (NL/PP/OB)': it.documentoPrincipal,
    'NL': it.nlNumero || (it.semNl ? 'Sem NL' : ''),
    'PP': it.ppNumero,
    'OB': it.obNumero,
    'Valor (R$)': it.valor,
    'Data Aceite': it.dataAceite,
    'Data Vencimento': it.dataVencimento,
    'Data Pagamento': it.dataPagamento,
    'Competência': it.competenciaLabel || it.competencia,
    'Processo SEI': it.processoSei,
    'id. Justificativa': it.idJustificativa,
    'Despesa Certificada (CE)': it.despesaCertificada,
    'NF': it.nfs.join(', '),
    'Nota de Empenho': it.notaEmpenho,
    'Fonte de Recurso': it.fonteRecurso,
    'Categorização': it.categorizacao,
    'Status': it.status,
    'Origem dos Dados': it.origens.join(' | '),
    'Vínculo por Nome': it.vinculoPorNome ? 'Sim' : 'Não',
  }));

  const ws = XLSX.utils.json_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws, 'Ficha Completa');

  const safeName = dossier.supplierName
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-zA-Z0-9]+/g, '_')
    .slice(0, 40);
  const today = new Date().toISOString().slice(0, 10);
  XLSX.writeFile(wb, `ficha_completa_${safeName}_${today}.xlsx`);
}

export { formatBRL };
