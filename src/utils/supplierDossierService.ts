/**
 * Serviço central de:
 * 1. Documentos do fornecedor (cruzando Liquidações, Publicação, Base de PPs, OBs, Para Publicar e Conciliação NL/PP)
 * 2. Histórico dos últimos 6 meses e metas mensais (por fornecedor e visão geral por Categoria)
 * 3. Exportação para Excel (.xlsx)
 */

import { CategoryDefinition, ConsolidatedSupplier, DashboardMetrics, FileData } from '../types';
import {
  parseCurrencyValue,
  parseFavorecidoField,
  isTotalizadorRow,
  resolveEffectiveFavorecidoCol,
  formatBRL,
} from './excelParser';
import {
  classifySituacaoSigef,
  contaComoPago,
  evaluatePPInProgress,
  PPNC_ALERTA_DIAS,
  SituacaoSigefGrupo as SituacaoGrupo,
} from './situacoesSigef';
import {
  buildBasePpsStatusIndex,
  computeObAgeDays,
} from './obPpStatus';
import {
  selectAuthoritativeBasePps,
  isManualPpsXlsx,
} from './sourceDateUtils';
import {
  buildGeneratedPpNlIndex,
  checkNlAlreadyConvertedToPp,
} from './nlQueueDedupe';
import { loadXlsx } from './lazyLibs';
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
  normalizeCpfCnpj,
  formatCpfCnpj,
  normalizeSupplierNameForMatching,
  formatSpreadsheetDate,
} from './documentNormalization';
import {
  buildObDetalheLookup,
  getObDetalheStore,
  lookupObDetalheForDocument,
} from './obDetalheSigefService';
import { buildObNlCrossRefIndex, findObForNl } from './obNlCrossRefService';
import {
  MetasMensaisStore,
  ResolvedSupplierMeta,
  getMetasStore,
  findMetaForSupplier,
} from './metasMensaisService';
import {
  computeSuggestedMeta,
  computeProportionalMetaStatus,
  ProportionalMetaStatus,
} from './metaCalculation';
import {
  getCategories,
  getSupplierOverrides,
  categorizeSupplier,
  isInstitutionalCategory,
} from './categoryService';

// ============================================================================
// TIPOS — HISTÓRICO 6 MESES + META MENSAL
// ============================================================================

export type PaymentBasis = 'pago_confirmado' | 'enviado';
export type DateBasis = 'pagamento' | 'competencia';
export type MetaOriginType = 'definida' | 'sugerida' | 'sem_meta';
export type MetaProgressStatus = ProportionalMetaStatus;

export interface MonthColumnMeta {
  key: string; // YYYY-MM
  shortLabel: string; // ex.: "nov/25"
  fullLabel: string; // ex.: "Novembro / 2025"
  isCurrentMonth: boolean;
}

export interface SupplierSixMonthRow {
  supplierName: string;
  cnpj: string;
  cnpj14: string; // 14 dígitos CNPJ, 11 dígitos CPF, código UG ou ''
  docType: 'cnpj' | 'cpf' | 'ug' | '';
  categoryId: string;
  categoryName: string;
  categoryColor: string;
  isInstitutional?: boolean;
  hasManualMeta?: boolean;
  metaMensal: number | null;
  metaOrigin: MetaOriginType;
  origemValor: string;
  suggestedMeta: number | null;
  suggestedBaseMonthsCount: number;
  isAutoCalculatedMeta: boolean;
  mediaBaseMesesCount: number;
  vinculoPorNome: boolean;
  isManualOverride: boolean;
  hasDuplicateMeta: boolean;
  duplicateMetaCount: number;
  valoresPorMes: Record<string, number>;
  media6Meses: number;
  total6Meses: number;
  valorMesAtual: number;
  esperadoAteHoje: number | null;
  faltaMeta: number | null;
  percentualAtingido: number | null;
  statusMeta: MetaProgressStatus;
  statusMetaLabel: string;
  isCurrentMonthRef: boolean;
  matchedFiliais: string[];
  unmappedCompetenciaValue: number;
  unmappedCompetenciaCount: number;
  semDataCount: number;
  semDataTotal: number;
  supplierRef?: ConsolidatedSupplier;
}

export interface CategoryGoalSummary {
  categoryId: string;
  categoryName: string;
  categoryColor: string;
  fornecedoresCount: number;
  pjCount: number;
  pfCount: number;
  semDocumentoCount: number;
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
  countZeroMonths: boolean;
  rows: SupplierSixMonthRow[];
  institutionalRows: SupplierSixMonthRow[];
  institutionalTotalMesAtual: number;
  institutionalTotal6Meses: number;
  categoryTotals: CategoryGoalSummary[];
  grandTotalMetas: number;
  grandTotalEnviadoMesAtual: number;
  grandTotalFalta: number;
  totalComMetaCount: number;
  totalSemMetaCount: number;
  semDataCount: number;
  semDataTotal: number;
}

// ============================================================================
// TIPOS — DOCUMENTOS DO FORNECEDOR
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
  dateDisplay: string;
  periodYear: string;
  periodMonthKey: string;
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
  situacaoSigla?: string;
  situacaoDescricao?: string;
  situacaoGrupo?: SituacaoGrupo;
  warnings?: string[];
  isEncerrada?: boolean;
  isProblemaBanco?: boolean;
  isPagoAguardandoPp?: boolean;
  ppncIdadeDias?: number | null;
  isPpncAntiga?: boolean;
  isPpncSemData?: boolean;
  isStaleQueueNl?: boolean;
  staleQueueLinkedPp?: string;
  sourceStage: string;
  canMarkParaPublicar: boolean;
  isIncompleteAO: boolean;
  incompleteAOReason: string;
  origens: string[];
  semNl: boolean;
  vinculoPorNome: boolean;
  contrato?: string;
  arp?: string;
  vigenciaAte?: string;
  descricaoOb?: string;
  recursosFederais?: 'Sim' | 'Não' | '';
  situacaoObSigla?: string;
  situacaoObTexto?: string;
  dataLancamentoOb?: string;
  dataSituacaoOb?: string;
  motivoCancelamentoOb?: string;
  qtdPpsOb?: number;
  unidadeGestoraOb?: string;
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
  incompleteAOCount: number;
  encerradasCount: number;
  problemaBancoCount: number;
  pagoAguardandoPpCount: number;
  pagoAguardandoPpValue: number;
  ppncAntigasCount: number;
  ppncAntigasValue: number;
  ppncSemDataCount: number;
  ppncSemDataValue: number;
  staleQueueNlCount: number;
  matchedFiliais: string[];
  needsReimportForCeOrComp: boolean;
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
  const systemCurrentKey = getCurrentMonthKey();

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
      isCurrentMonth: key === systemCurrentKey,
    });
  }
  return list;
}

/**
 * Retorna os 6 meses fechados imediatamente anteriores ao mês de referência (sem incluir o mês atual).
 */
export function getPrevious6ClosedMonthKeys(referenceMonthKey: string): string[] {
  const [yStr, mStr] = referenceMonthKey.split('-');
  const baseYear = parseInt(yStr, 10) || new Date().getFullYear();
  const baseMonth = parseInt(mStr, 10) || new Date().getMonth() + 1;
  const keys: string[] = [];
  for (let offset = 6; offset >= 1; offset--) {
    const d = new Date(baseYear, baseMonth - 1 - offset, 1);
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    keys.push(`${y}-${m}`);
  }
  return keys;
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

function isConfirmedPaidStatus(rawSituacao?: string, tipo: 'PP' | 'OB' = 'PP'): boolean {
  if (!rawSituacao) return false;
  return contaComoPago(classifySituacaoSigef(rawSituacao, tipo));
}

function isCanceledOrBankProblemStatus(rawSituacao?: string, tipo: 'PP' | 'OB' = 'PP'): boolean {
  if (!rawSituacao) return false;
  const info = classifySituacaoSigef(rawSituacao, tipo);
  return info.grupo === 'encerrada' || info.grupo === 'problema_banco' || info.grupo === 'desconhecida';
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
  const register = (name: string, docRaw: string) => {
    const n = normalizeSupplierNameForMatching(name);
    const doc = normalizeCpfCnpj(docRaw);
    if (n.length >= 3 && doc.digits && !map.has(n)) {
      map.set(n, doc.digits);
    }
  };

  for (const file of files || []) {
    if (file.stage === 'publicacao') continue;
    const favCol = resolveEffectiveFavorecidoCol(file);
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

  // 1. Vínculos previamente salvos de conciliação NL <-> PP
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

  // 1.5. Ponte silenciosa PP/OB -> NL a partir do Detalhamento de OBs/PPs do SIGEF
  try {
    const obDetalheStore = getObDetalheStore();
    if (obDetalheStore && obDetalheStore.pps.length > 0) {
      const crossRef = buildObNlCrossRefIndex(obDetalheStore);
      for (const [ppOrObCode, nlCode] of crossRef.ppOrObToNl.entries()) {
        if (ppOrObCode && nlCode && !ppOrObToNl.has(ppOrObCode)) {
          ppOrObToNl.set(ppOrObCode, nlCode);
        }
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
  cnpj14: string; // 14 dígitos CNPJ ou 11 dígitos CPF ou ''
  docType: 'cnpj' | 'cpf' | 'ug' | '';
  normName: string;
  valor: number;
  situacao: string;
  isPaidConfirmed: boolean;
  paymentMonthKey: string;
  fallbackFileMonthKey?: string;
  competenciaMonthKey: string;
}

/**
 * Coleta eventos de pagamento/confirmação usando a PP como unidade de valor
 * (uma OB pode pagar várias PPs de fornecedores iguais ou diferentes).
 *
 * REGRA DE PRECEDÊNCIA:
 * 1. APENAS a Base de PPs mais recente (base_pps) — fonte oficial de situação das PPs.
 * 2. Planilha de OBs (ordensBancariasList e ordem_bancaria) — enriquece data real e campos faltantes
 *    nas PPs existentes sem alterar situação nem somar valor duplicado; adiciona OBs históricas que não
 *    estejam na Base de PPs atual.
 * 3. NUNCA inventa data a partir do nome do arquivo da Base de PPs (itens sem data ficam em "Sem data").
 */
function collectDeduplicatedPaymentEvents(
  files: FileData[],
  ordensBancariasList: OrdemBancariaItem[] | null | undefined,
  nlToComp: Map<string, string>,
  ppOrObToNl: Map<string, string>
): NormalizedPaymentEvent[] {
  const events: NormalizedPaymentEvent[] = [];
  const eventsByObKey = new Map<string, NormalizedPaymentEvent[]>();
  const eventByPpKey = new Map<string, NormalizedPaymentEvent>();
  const excludedPpKeys = new Set<string>();
  const canceledObKeys = new Set<string>();
  const detailedSupplierMonths = new Set<string>();

  const addObIndex = (obKey: string, ev: NormalizedPaymentEvent) => {
    if (!obKey) return;
    const list = eventsByObKey.get(obKey) || [];
    if (!list.includes(ev)) {
      list.push(ev);
      eventsByObKey.set(obKey, list);
    }
  };

  const registerDetailedKey = (ev: NormalizedPaymentEvent) => {
    if (!ev.paymentMonthKey) return;
    if (ev.cnpj14) detailedSupplierMonths.add(`${ev.cnpj14}_${ev.paymentMonthKey}`);
    if (ev.normName) detailedSupplierMonths.add(`N:${ev.normName}_${ev.paymentMonthKey}`);
  };

  // Helper para inserir PPs da Base de PPs mais recente (chave primária = PP!)
  const upsertFromBasePps = (ev: NormalizedPaymentEvent) => {
    if (ev.ppKey && eventByPpKey.has(ev.ppKey)) {
      const existing = eventByPpKey.get(ev.ppKey)!;
      if (ev.isPaidConfirmed && !existing.isPaidConfirmed) {
        existing.isPaidConfirmed = true;
        existing.situacao = ev.situacao;
      }
      if (!existing.obKey && ev.obKey) {
        existing.obKey = ev.obKey;
        addObIndex(ev.obKey, existing);
      }
      if (!existing.paymentMonthKey && ev.paymentMonthKey) existing.paymentMonthKey = ev.paymentMonthKey;
      if (!existing.cnpj14 && ev.cnpj14) existing.cnpj14 = ev.cnpj14;
      if (!existing.normName && ev.normName) existing.normName = ev.normName;
      if (!existing.nlKey && ev.nlKey) existing.nlKey = ev.nlKey;
      if (!existing.competenciaMonthKey && ev.competenciaMonthKey) {
        existing.competenciaMonthKey = ev.competenciaMonthKey;
      }
      registerDetailedKey(existing);
      return;
    }

    events.push(ev);
    if (ev.ppKey) eventByPpKey.set(ev.ppKey, ev);
    if (ev.obKey) addObIndex(ev.obKey, ev);
    registerDetailedKey(ev);
  };

  // Helper para complementar com registros vindos das planilhas de OBs (nunca rebaixa Base de PPs nem descarta múltiplas PPs de 1 OB)
  const mergeFromObSource = (ev: NormalizedPaymentEvent, isCompact = false) => {
    if (ev.ppKey && excludedPpKeys.has(ev.ppKey)) return;
    if (!ev.ppKey && ev.obKey && canceledObKeys.has(ev.obKey)) return;

    // Caso 1: PP já existe na Base de PPs -> mantém situação e valor da Base de PPs; enriquece apenas data/metadados
    if (!isCompact && ev.ppKey && eventByPpKey.has(ev.ppKey)) {
      const existing = eventByPpKey.get(ev.ppKey)!;
      if (!existing.obKey && ev.obKey) {
        existing.obKey = ev.obKey;
        addObIndex(ev.obKey, existing);
      }
      if (!existing.paymentMonthKey && ev.paymentMonthKey) {
        existing.paymentMonthKey = ev.paymentMonthKey;
      }
      if (!existing.cnpj14 && ev.cnpj14) existing.cnpj14 = ev.cnpj14;
      if (!existing.normName && ev.normName) existing.normName = ev.normName;
      if (!existing.nlKey && ev.nlKey) existing.nlKey = ev.nlKey;
      if (!existing.competenciaMonthKey && ev.competenciaMonthKey) {
        existing.competenciaMonthKey = ev.competenciaMonthKey;
      }
      registerDetailedKey(existing);
      return;
    }

    // Caso 2: OB existe na Base de PPs (1 OB pode pagar várias PPs!)
    if (!isCompact && ev.obKey && eventsByObKey.has(ev.obKey)) {
      const linkedPps = eventsByObKey.get(ev.obKey)!;
      // Enriquecer data real da OB em TODAS as PPs vinculadas a esta OB que estejam sem data
      if (ev.paymentMonthKey) {
        for (const p of linkedPps) {
          if (!p.paymentMonthKey) {
            p.paymentMonthKey = ev.paymentMonthKey;
            registerDetailedKey(p);
          }
        }
      }
      // Se a linha de OB não traz um número de PP distinto, NÃO adiciona valor duplicado sobre as PPs já lidas da Base de PPs
      if (!ev.ppKey) {
        return;
      }
      // Se traz PP distinta mas o mesmo fornecedor+valor já existe nessa OB sem PP preenchida, evita duplicar
      const sameSupplierVal = linkedPps.find(
        (p) =>
          !p.ppKey &&
          Math.abs(p.valor - ev.valor) < 0.01 &&
          ((p.cnpj14 && ev.cnpj14 && p.cnpj14 === ev.cnpj14) ||
            (p.normName && ev.normName && p.normName === ev.normName))
      );
      if (sameSupplierVal) {
        sameSupplierVal.ppKey = ev.ppKey;
        eventByPpKey.set(ev.ppKey, sameSupplierVal);
        if (!sameSupplierVal.paymentMonthKey && ev.paymentMonthKey) {
          sameSupplierVal.paymentMonthKey = ev.paymentMonthKey;
          registerDetailedKey(sameSupplierVal);
        }
        return;
      }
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

    // Caso 4: OB/PP histórica presente apenas na planilha de OBs -> adiciona normalmente
    events.push(ev);
    if (!isCompact && ev.ppKey && !eventByPpKey.has(ev.ppKey)) eventByPpKey.set(ev.ppKey, ev);
    if (!isCompact && ev.obKey) addObIndex(ev.obKey, ev);
    if (!isCompact) registerDetailedKey(ev);
  };

  // ============================================================================
  // PASSO 1 (PRIORITÁRIO): Somente a Base de PPs mais recente (ignora antigas e PPs.xlsx)
  // ============================================================================
  const basePpsSel = selectAuthoritativeBasePps(files || []);
  const hasAuthoritativeBasePps = Boolean(basePpsSel.latestFile);
  const authoritativeBasePpsFiles = basePpsSel.latestFile ? [basePpsSel.latestFile] : [];

  for (const file of authoritativeBasePpsFiles) {
    if (file.isIgnoredManualFile || isManualPpsXlsx(file.fileName)) continue;

    const headers = getFileHeaders(file);
    const favCol = resolveEffectiveFavorecidoCol(file);
    const cnpjCol = file.detectedCnpjCol;
    const valCol = file.detectedValorCol;
    const obCol = file.detectedObCol;
    const ppCol = file.detectedPpCol || file.detectedNumeroCol;
    const sitCol = file.detectedSituacaoCol || file.detectedSituacaoObCol;
    const fallbackSitCol = file.detectedSituacaoObCol || file.detectedSituacaoCol;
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
      const sitInfo = classifySituacaoSigef(rawSit, 'PP');

      // Encerradas, problema no banco (RJ) e desconhecidas ficam fora de todos os históricos
      if (
        sitInfo.grupo === 'encerrada' ||
        sitInfo.grupo === 'problema_banco' ||
        sitInfo.grupo === 'desconhecida'
      ) {
        if (ppCode) excludedPpKeys.add(ppCode);
        if (!ppCode && obCode) canceledObKeys.add(obCode);
        continue;
      }

      // AP (A pagar sem OB) não é pagamento enviado nem pago
      if (sitInfo.grupo === 'a_pagar') {
        if (ppCode) excludedPpKeys.add(ppCode);
        continue;
      }

      const isConfirmed = contaComoPago(sitInfo);
      const isInProgress = sitInfo.grupo === 'em_andamento';
      if (!isConfirmed && !isInProgress) {
        if (ppCode) excludedPpKeys.add(ppCode);
        continue;
      }

      const valor = parseCurrencyValue(row[valCol]);
      if (valor <= 0) continue;

      const parsed = parseFavorecidoField(rawFav);
      const parsedDoc = normalizeCpfCnpj((cnpjCol && row[cnpjCol] ? String(row[cnpjCol]) : '') || parsed.cnpj);
      const cnpj14 = parsedDoc.digits;
      const normName = normalizeSupplierNameForMatching(parsed.name);

      const rowNl = normalizeNlCode(extractRealNlFromRow(row));
      const nlKey =
        rowNl ||
        (ppCode ? ppOrObToNl.get(ppCode) || '' : '') ||
        (obCode ? ppOrObToNl.get(obCode) || '' : '');
      const docYearHint = extractDocYearHint(obCode, ppCode, nlKey);
      // Nunca fabrica data a partir do nome do arquivo da Base de PPs
      const payMonth = extractRowPaymentMonthKey(row, headers, dataCol, docYearHint);
      const compMonth =
        (compCol ? normalizeCompetencia(row[compCol]) : '') ||
        (nlKey ? nlToComp.get(nlKey) || '' : '');

      upsertFromBasePps({
        obKey: obCode,
        ppKey: ppCode,
        nlKey,
        cnpj14,
        docType: parsedDoc.type,
        normName,
        valor,
        situacao: sitInfo.sigla || rawSit,
        isPaidConfirmed: isConfirmed,
        paymentMonthKey: payMonth,
        competenciaMonthKey: compMonth,
      });
    }
  }

  // ============================================================================
  // PASSO 2 (COMPLEMENTAR): ordensBancariasList (OBs - SIGEF - Principal / compactObIndex)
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
      const valor = Number(item.valor || 0);
      if (valor <= 0) continue;

      const obCode = cleanDocCode(item.ob);
      const ppCode = cleanDocCode(item.pp);
      const isCompact = String(item.id || '').startsWith('compact_');

      const parsedDoc = normalizeCpfCnpj(item.favorecidoCnpj || item.favorecidoRaw || '');
      const cnpj14 = parsedDoc.digits;
      const normName = normalizeSupplierNameForMatching(item.favorecidoName || item.favorecidoRaw || '');
      let nlKey = '';
      if (ppCode && ppOrObToNl.has(ppCode)) nlKey = ppOrObToNl.get(ppCode)!;
      else if (obCode && ppOrObToNl.has(obCode)) nlKey = ppOrObToNl.get(obCode)!;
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

      // Quando existe Base de PPs carregada, a coluna "Situação" da planilha de OBs NUNCA decide nada:
      // a OB apenas enriquece data/metadados das PPs existentes na Base de PPs; OBs sem vínculo não somam.
      if (hasAuthoritativeBasePps) {
        if (ppCode && excludedPpKeys.has(ppCode)) continue;
        if (!isCompact && ((ppCode && eventByPpKey.has(ppCode)) || (obCode && eventsByObKey.has(obCode)))) {
          mergeFromObSource(
            {
              obKey: obCode,
              ppKey: ppCode,
              nlKey,
              cnpj14,
              docType: parsedDoc.type,
              normName,
              valor,
              situacao: '',
              isPaidConfirmed: false,
              paymentMonthKey: payMonth,
              competenciaMonthKey: compMonth,
            },
            false
          );
        }
        continue;
      }

      const sitInfo = classifySituacaoSigef(item.situacao, 'OB');
      if (
        sitInfo.grupo === 'encerrada' ||
        sitInfo.grupo === 'problema_banco' ||
        sitInfo.grupo === 'desconhecida'
      ) {
        continue;
      }

      mergeFromObSource(
        {
          obKey: obCode,
          ppKey: ppCode,
          nlKey,
          cnpj14,
          docType: parsedDoc.type,
          normName,
          valor,
          situacao: sitInfo.sigla || String(item.situacao || '').trim().toUpperCase(),
          isPaidConfirmed: contaComoPago(sitInfo),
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
    const favCol = resolveEffectiveFavorecidoCol(file);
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
      const valor = parseCurrencyValue(row[valCol]);
      if (valor <= 0) continue;

      const parsed = parseFavorecidoField(rawFav);
      const parsedDoc = normalizeCpfCnpj((cnpjCol && row[cnpjCol] ? String(row[cnpjCol]) : '') || parsed.cnpj);
      const cnpj14 = parsedDoc.digits;
      const normName = normalizeSupplierNameForMatching(parsed.name);

      const rowNl = normalizeNlCode(extractRealNlFromRow(row));
      const nlKey =
        rowNl ||
        (ppCode ? ppOrObToNl.get(ppCode) || '' : '') ||
        (obCode ? ppOrObToNl.get(obCode) || '' : '');
      const docYearHint = extractDocYearHint(obCode, ppCode, nlKey);
      const payMonth = extractRowPaymentMonthKey(row, headers, dataCol, docYearHint);
      const compMonth =
        (compCol ? normalizeCompetencia(row[compCol]) : '') ||
        (nlKey ? nlToComp.get(nlKey) || '' : '');

      if (hasAuthoritativeBasePps) {
        if (ppCode && excludedPpKeys.has(ppCode)) continue;
        if ((ppCode && eventByPpKey.has(ppCode)) || (obCode && eventsByObKey.has(obCode))) {
          mergeFromObSource({
            obKey: obCode,
            ppKey: ppCode,
            nlKey,
            cnpj14,
            docType: parsedDoc.type,
            normName,
            valor,
            situacao: '',
            isPaidConfirmed: false,
            paymentMonthKey: payMonth,
            competenciaMonthKey: compMonth,
          });
        }
        continue;
      }

      const rawSit = extractSituacaoFromRow(row, sitCol, fallbackSitCol);
      const sitInfo = classifySituacaoSigef(rawSit, 'OB');
      if (
        sitInfo.grupo === 'encerrada' ||
        sitInfo.grupo === 'problema_banco' ||
        sitInfo.grupo === 'desconhecida'
      ) {
        continue;
      }

      const isConfirmed = contaComoPago(sitInfo);
      const isInProgress = sitInfo.grupo === 'em_andamento';
      if (!isConfirmed && !isInProgress) continue;

      mergeFromObSource({
        obKey: obCode,
        ppKey: ppCode,
        nlKey,
        cnpj14,
        docType: parsedDoc.type,
        normName,
        valor,
        situacao: sitInfo.sigla || rawSit,
        isPaidConfirmed: isConfirmed,
        paymentMonthKey: payMonth,
        competenciaMonthKey: compMonth,
      });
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
 * Calcula a meta sugerida (últimos 6 meses fechados) e resolve a meta efetiva (Definida vs Sugerida vs Sem meta).
 */
function resolveEffectiveGoalAndAverage(params: {
  closedMonthValues: number[];
  countZeroMonths: boolean;
  resolvedMeta: ResolvedSupplierMeta | null;
}): {
  media6Meses: number;
  mediaBaseMesesCount: number;
  suggestedMeta: number | null;
  suggestedBaseMonthsCount: number;
  metaMensal: number | null;
  metaOrigin: MetaOriginType;
  origemValor: string;
  isAutoCalculatedMeta: boolean;
} {
  const { closedMonthValues, countZeroMonths, resolvedMeta } = params;

  const suggestion = computeSuggestedMeta({
    closedMonthValues,
    countZeroMonths,
  });

  const media6Meses = suggestion.suggestedMeta ?? 0;
  const mediaBaseMesesCount = suggestion.baseMonthsCount;

  // 1. Se o administrador definiu manualmente (inclusive "Sem meta") ou importou valor definido
  if (resolvedMeta && (resolvedMeta.isManualOverride || resolvedMeta.isDefined)) {
    if (resolvedMeta.metaMensal !== null && resolvedMeta.metaMensal > 0) {
      return {
        media6Meses,
        mediaBaseMesesCount,
        suggestedMeta: suggestion.suggestedMeta,
        suggestedBaseMonthsCount: suggestion.baseMonthsCount,
        metaMensal: resolvedMeta.metaMensal,
        metaOrigin: 'definida',
        origemValor: 'Definida',
        isAutoCalculatedMeta: false,
      };
    }
    return {
      media6Meses,
      mediaBaseMesesCount,
      suggestedMeta: suggestion.suggestedMeta,
      suggestedBaseMonthsCount: suggestion.baseMonthsCount,
      metaMensal: null,
      metaOrigin: 'sem_meta',
      origemValor: 'Sem meta',
      isAutoCalculatedMeta: false,
    };
  }

  // 2. Sem meta definida -> usa a sugestão calculada dos últimos 6 meses fechados
  if (suggestion.suggestedMeta !== null && suggestion.suggestedMeta > 0) {
    const mesLabel =
      suggestion.baseMonthsCount === 1
        ? 'último mês'
        : `últimos ${suggestion.baseMonthsCount} meses`;
    return {
      media6Meses,
      mediaBaseMesesCount,
      suggestedMeta: suggestion.suggestedMeta,
      suggestedBaseMonthsCount: suggestion.baseMonthsCount,
      metaMensal: suggestion.suggestedMeta,
      metaOrigin: 'sugerida',
      origemValor: `Sugerida: média dos ${mesLabel}`,
      isAutoCalculatedMeta: true,
    };
  }

  return {
    media6Meses: 0,
    mediaBaseMesesCount: 0,
    suggestedMeta: null,
    suggestedBaseMonthsCount: 0,
    metaMensal: null,
    metaOrigin: 'sem_meta',
    origemValor: 'Sem meta',
    isAutoCalculatedMeta: false,
  };
}

function eventMatchesSupplier(
  ev: NormalizedPaymentEvent,
  targetDoc: ReturnType<typeof normalizeCpfCnpj>,
  targetNormName: string
): boolean {
  if (targetDoc.digits && ev.cnpj14) {
    if (ev.cnpj14 === targetDoc.digits) return true;
    // Raiz de 8 dígitos SOMENTE para CNPJ (14 dígitos). CPF (11 dígitos) exige correspondência exata.
    if (
      targetDoc.type === 'cnpj' &&
      ev.docType === 'cnpj' &&
      targetDoc.root8 &&
      ev.cnpj14.slice(0, 8) === targetDoc.root8
    ) {
      return true;
    }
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
  countZeroMonths?: boolean;
  referenceDate?: Date;
}): {
  months: MonthColumnMeta[];
  availableReferenceMonths: MonthColumnMeta[];
  row: SupplierSixMonthRow;
} {
  const paymentBasis = params.paymentBasis || 'pago_confirmado';
  const dateBasis = params.dateBasis || 'pagamento';
  const countZeroMonths = params.countZeroMonths ?? true;
  const metasStore = params.metasStore || getMetasStore();
  const categories = getCategories();
  const categoryOverrides = getSupplierOverrides();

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
  const currentMonthKey = months[months.length - 1].key;
  const closed6Keys = getPrevious6ClosedMonthKeys(currentMonthKey);
  const allRelevantMonthsSet = new Set<string>([...months.map((m) => m.key), ...closed6Keys]);

  const targetDoc = normalizeCpfCnpj(params.supplierCnpj || params.supplierRef?.cnpj || '');
  const normName = normalizeSupplierNameForMatching(params.supplierName);

  const valoresAllMonths: Record<string, number> = {};
  allRelevantMonthsSet.forEach((k) => {
    valoresAllMonths[k] = 0;
  });

  const matchedCnpj14Set = new Set<string>();
  if (targetDoc.type === 'cnpj' && targetDoc.digits) {
    matchedCnpj14Set.add(targetDoc.digits);
  }

  let matchedEventsCount = 0;
  let unmappedCompetenciaValue = 0;
  let unmappedCompetenciaCount = 0;
  let semDataCount = 0;
  let semDataTotal = 0;

  for (const ev of events) {
    if (paymentBasis === 'pago_confirmado' && !ev.isPaidConfirmed) continue;
    if (!eventMatchesSupplier(ev, targetDoc, normName)) continue;
    matchedEventsCount++;
    if (ev.docType === 'cnpj' && ev.cnpj14) {
      matchedCnpj14Set.add(ev.cnpj14);
    }

    if (dateBasis === 'pagamento') {
      if (!ev.paymentMonthKey) {
        semDataCount++;
        semDataTotal += ev.valor;
      } else if (allRelevantMonthsSet.has(ev.paymentMonthKey)) {
        valoresAllMonths[ev.paymentMonthKey] += ev.valor;
      }
    } else {
      if (ev.competenciaMonthKey) {
        if (allRelevantMonthsSet.has(ev.competenciaMonthKey)) {
          valoresAllMonths[ev.competenciaMonthKey] += ev.valor;
        }
      } else {
        unmappedCompetenciaValue += ev.valor;
        unmappedCompetenciaCount++;
      }
    }
  }

  if (
    dateBasis === 'pagamento' &&
    matchedEventsCount === 0 &&
    params.supplierRef?.pagamentosPorMes
  ) {
    for (const k of allRelevantMonthsSet) {
      const entry = params.supplierRef.pagamentosPorMes[k];
      const val = typeof entry === 'number' ? entry : Number(entry?.total || 0);
      if (val > 0) valoresAllMonths[k] = val;
    }
  }

  const valoresPorMes: Record<string, number> = {};
  let total6Meses = 0;
  for (const m of months) {
    const rounded = Math.round((valoresAllMonths[m.key] || 0) * 100) / 100;
    valoresPorMes[m.key] = rounded;
    total6Meses += rounded;
  }
  total6Meses = Math.round(total6Meses * 100) / 100;
  const valorMesAtual = valoresPorMes[currentMonthKey] || 0;

  const closedMonthValues = closed6Keys.map(
    (k) => Math.round((valoresAllMonths[k] || 0) * 100) / 100
  );

  const resolvedMeta: ResolvedSupplierMeta | null = findMetaForSupplier(
    params.supplierName,
    targetDoc.digits || params.supplierCnpj,
    metasStore
  );

  const goalInfo = resolveEffectiveGoalAndAverage({
    closedMonthValues,
    countZeroMonths,
    resolvedMeta,
  });

  const propStatus = computeProportionalMetaStatus({
    metaMensal: goalInfo.metaMensal,
    valorPagoMes: valorMesAtual,
    monthKey: currentMonthKey,
    referenceDate: params.referenceDate,
  });

  const displayDoc = targetDoc.formatted || params.supplierCnpj || 'Sem CNPJ';
  const matchedCat = categorizeSupplier(
    params.supplierName,
    displayDoc,
    categories,
    categoryOverrides
  );
  const isInst = isInstitutionalCategory(matchedCat);
  const hasManualMeta = Boolean(
    resolvedMeta &&
      (resolvedMeta.isManualOverride || resolvedMeta.isDefined) &&
      resolvedMeta.metaMensal !== null &&
      resolvedMeta.metaMensal > 0
  );
  const suppressMetaForInstitutional = isInst && !hasManualMeta;

  const matchedFiliais =
    matchedCnpj14Set.size > 1
      ? Array.from(matchedCnpj14Set)
          .sort()
          .map((d) => formatCpfCnpj(d))
      : [];

  const row: SupplierSixMonthRow = {
    supplierName: params.supplierName,
    cnpj: displayDoc,
    cnpj14: targetDoc.digits,
    docType: targetDoc.type,
    categoryId: matchedCat.id,
    categoryName: matchedCat.name,
    categoryColor: matchedCat.color,
    isInstitutional: isInst,
    hasManualMeta,
    metaMensal: suppressMetaForInstitutional ? null : goalInfo.metaMensal,
    metaOrigin: suppressMetaForInstitutional ? 'sem_meta' : goalInfo.metaOrigin,
    origemValor: suppressMetaForInstitutional
      ? 'Sem meta (repasse institucional)'
      : goalInfo.origemValor,
    suggestedMeta: suppressMetaForInstitutional ? null : goalInfo.suggestedMeta,
    suggestedBaseMonthsCount: suppressMetaForInstitutional ? 0 : goalInfo.suggestedBaseMonthsCount,
    isAutoCalculatedMeta: suppressMetaForInstitutional ? false : goalInfo.isAutoCalculatedMeta,
    mediaBaseMesesCount: goalInfo.mediaBaseMesesCount,
    vinculoPorNome: Boolean(resolvedMeta?.vinculoPorNome),
    isManualOverride: Boolean(resolvedMeta?.isManualOverride),
    hasDuplicateMeta: Boolean(resolvedMeta?.hasDuplicate),
    duplicateMetaCount: resolvedMeta?.duplicateCount || 1,
    valoresPorMes,
    media6Meses: goalInfo.media6Meses,
    total6Meses,
    valorMesAtual,
    esperadoAteHoje: suppressMetaForInstitutional ? null : propStatus.esperadoAteHoje,
    faltaMeta: suppressMetaForInstitutional ? null : propStatus.faltaMeta,
    percentualAtingido: suppressMetaForInstitutional ? null : propStatus.percentualAtingido,
    statusMeta: suppressMetaForInstitutional ? 'sem_meta' : propStatus.status,
    statusMetaLabel: suppressMetaForInstitutional
      ? 'Sem meta (repasse institucional)'
      : propStatus.statusLabel,
    isCurrentMonthRef: propStatus.isCurrentMonth,
    matchedFiliais,
    unmappedCompetenciaValue: Math.round(unmappedCompetenciaValue * 100) / 100,
    unmappedCompetenciaCount,
    semDataCount,
    semDataTotal: Math.round(semDataTotal * 100) / 100,
    supplierRef: params.supplierRef,
  };

  return { months, availableReferenceMonths, row };
}

/**
 * Calcula a visão geral de 6 meses + metas mensais + totais por Categoria para TODOS os fornecedores.
 */
export function buildAllSuppliersSixMonthOverview(params: {
  metrics: DashboardMetrics;
  files: FileData[];
  ordensBancariasList?: OrdemBancariaItem[] | null;
  paymentBasis?: PaymentBasis;
  dateBasis?: DateBasis;
  metasStore?: MetasMensaisStore;
  referenceMonthKey?: string;
  countZeroMonths?: boolean;
  referenceDate?: Date;
  categories?: CategoryDefinition[];
  categoryOverrides?: Record<string, string>;
}): SixMonthOverviewResult {
  const paymentBasis = params.paymentBasis || 'pago_confirmado';
  const dateBasis = params.dateBasis || 'pagamento';
  const countZeroMonths = params.countZeroMonths ?? true;
  const metasStore = params.metasStore || getMetasStore();
  const categories = params.categories ?? getCategories();
  const categoryOverrides = params.categoryOverrides ?? getSupplierOverrides();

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
  const currentMonthKey = months[months.length - 1].key;
  const closed6Keys = getPrevious6ClosedMonthKeys(currentMonthKey);
  const allRelevantMonthsSet = new Set<string>([...months.map((m) => m.key), ...closed6Keys]);

  // Indexar eventos por documento exato, raiz 8 (SOMENTE CNPJ!) e nome normalizado
  const eventsByDoc = new Map<string, NormalizedPaymentEvent[]>();
  const eventsByCnpjRoot8 = new Map<string, NormalizedPaymentEvent[]>();
  const eventsByName = new Map<string, NormalizedPaymentEvent[]>();

  for (const ev of events) {
    if (paymentBasis === 'pago_confirmado' && !ev.isPaidConfirmed) continue;
    if (ev.cnpj14) {
      const list = eventsByDoc.get(ev.cnpj14) || [];
      list.push(ev);
      eventsByDoc.set(ev.cnpj14, list);

      if (ev.docType === 'cnpj') {
        const r8 = ev.cnpj14.slice(0, 8);
        const rList = eventsByCnpjRoot8.get(r8) || [];
        rList.push(ev);
        eventsByCnpjRoot8.set(r8, rList);
      }
    }
    if (ev.normName) {
      const nList = eventsByName.get(ev.normName) || [];
      nList.push(ev);
      eventsByName.set(ev.normName, nList);
    }
  }

  const supplierMap = new Map<
    string,
    {
      name: string;
      cnpjRaw: string;
      doc: ReturnType<typeof normalizeCpfCnpj>;
      supplierRef?: ConsolidatedSupplier;
    }
  >();

  for (const s of params.metrics?.consolidatedSuppliers || []) {
    const doc = normalizeCpfCnpj(s.cnpj || '');
    const key = doc.digits || `NAME:${normalizeSupplierNameForMatching(s.name)}`;
    if (!key || key === 'NAME:') continue;
    if (!supplierMap.has(key)) {
      supplierMap.set(key, {
        name: s.name,
        cnpjRaw: s.cnpj || '',
        doc,
        supplierRef: s,
      });
    }
  }

  for (const entry of metasStore.entries || []) {
    const doc = normalizeCpfCnpj(entry.cnpj14 || entry.cnpjFormatted || '');
    const normN = normalizeSupplierNameForMatching(entry.empresa);
    const key = doc.digits || `NAME:${normN}`;
    if (!key || key === 'NAME:') continue;

    let alreadyPresent = supplierMap.has(key);
    if (!alreadyPresent && doc.digits) {
      alreadyPresent = supplierMap.has(`NAME:${normN}`);
    } else if (!alreadyPresent && !doc.digits && normN) {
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
        doc,
      });
    }
  }

  for (const ev of events) {
    if (paymentBasis === 'pago_confirmado' && !ev.isPaidConfirmed) continue;
    const doc = normalizeCpfCnpj(ev.cnpj14 || '');
    const normN = ev.normName || '';
    const key = doc.digits || (normN ? `NAME:${normN}` : '');
    if (!key) continue;
    if (supplierMap.has(key)) continue;
    if (doc.digits && normN && supplierMap.has(`NAME:${normN}`)) continue;
    supplierMap.set(key, {
      name: normN || doc.formatted || key,
      cnpjRaw: doc.formatted || ev.cnpj14 || 'Sem CNPJ',
      doc,
    });
  }

  const rows: SupplierSixMonthRow[] = [];
  const institutionalRows: SupplierSixMonthRow[] = [];

  for (const item of supplierMap.values()) {
    const { doc } = item;
    const normName = normalizeSupplierNameForMatching(item.name);

    const valoresAllMonths: Record<string, number> = {};
    allRelevantMonthsSet.forEach((k) => {
      valoresAllMonths[k] = 0;
    });

    let matchedEvents: NormalizedPaymentEvent[] = [];
    if (doc.digits) {
      if (doc.type === 'cnpj' && doc.root8) {
        const rootEvents = eventsByCnpjRoot8.get(doc.root8) || [];
        matchedEvents = rootEvents.length > 0 ? rootEvents : eventsByDoc.get(doc.digits) || [];
      } else {
        // CPF: sempre correspondência exata
        matchedEvents = eventsByDoc.get(doc.digits) || [];
      }
    } else if (normName) {
      matchedEvents = eventsByName.get(normName) || [];
    }

    const matchedCnpj14Set = new Set<string>();
    if (doc.type === 'cnpj' && doc.digits) {
      matchedCnpj14Set.add(doc.digits);
    }

    let unmappedCompetenciaValue = 0;
    let unmappedCompetenciaCount = 0;
    let semDataCount = 0;
    let semDataTotal = 0;

    for (const ev of matchedEvents) {
      if (ev.docType === 'cnpj' && ev.cnpj14) {
        matchedCnpj14Set.add(ev.cnpj14);
      }
      if (dateBasis === 'pagamento') {
        if (!ev.paymentMonthKey) {
          semDataCount++;
          semDataTotal += ev.valor;
        } else if (allRelevantMonthsSet.has(ev.paymentMonthKey)) {
          valoresAllMonths[ev.paymentMonthKey] += ev.valor;
        }
      } else {
        if (ev.competenciaMonthKey) {
          if (allRelevantMonthsSet.has(ev.competenciaMonthKey)) {
            valoresAllMonths[ev.competenciaMonthKey] += ev.valor;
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
      for (const k of allRelevantMonthsSet) {
        const entry = item.supplierRef.pagamentosPorMes[k];
        const val = typeof entry === 'number' ? entry : Number(entry?.total || 0);
        if (val > 0) valoresAllMonths[k] = val;
      }
    }

    const valoresPorMes: Record<string, number> = {};
    let total6Meses = 0;
    for (const m of months) {
      const rounded = Math.round((valoresAllMonths[m.key] || 0) * 100) / 100;
      valoresPorMes[m.key] = rounded;
      total6Meses += rounded;
    }
    total6Meses = Math.round(total6Meses * 100) / 100;
    const valorMesAtual = valoresPorMes[currentMonthKey] || 0;

    const closedMonthValues = closed6Keys.map(
      (k) => Math.round((valoresAllMonths[k] || 0) * 100) / 100
    );

    const resolvedMeta = findMetaForSupplier(item.name, doc.digits || item.cnpjRaw, metasStore);
    const goalInfo = resolveEffectiveGoalAndAverage({
      closedMonthValues,
      countZeroMonths,
      resolvedMeta,
    });

    const propStatus = computeProportionalMetaStatus({
      metaMensal: goalInfo.metaMensal,
      valorPagoMes: valorMesAtual,
      monthKey: currentMonthKey,
      referenceDate: params.referenceDate,
    });

    const displayDoc = doc.formatted || item.cnpjRaw || 'Sem CNPJ';
    const matchedCat = categorizeSupplier(item.name, displayDoc, categories, categoryOverrides);
    const isInst = isInstitutionalCategory(matchedCat);
    const hasManualMeta = Boolean(
      resolvedMeta &&
        (resolvedMeta.isManualOverride || resolvedMeta.isDefined) &&
        resolvedMeta.metaMensal !== null &&
        resolvedMeta.metaMensal > 0
    );
    const suppressMetaForInstitutional = isInst && !hasManualMeta;
    const matchedFiliais =
      matchedCnpj14Set.size > 1
        ? Array.from(matchedCnpj14Set)
            .sort()
            .map((d) => formatCpfCnpj(d))
        : [];

    const builtRow: SupplierSixMonthRow = {
      supplierName: item.name,
      cnpj: displayDoc,
      cnpj14: doc.digits,
      docType: doc.type,
      categoryId: matchedCat.id,
      categoryName: matchedCat.name,
      categoryColor: matchedCat.color,
      isInstitutional: isInst,
      hasManualMeta,
      metaMensal: suppressMetaForInstitutional ? null : goalInfo.metaMensal,
      metaOrigin: suppressMetaForInstitutional ? 'sem_meta' : goalInfo.metaOrigin,
      origemValor: suppressMetaForInstitutional
        ? 'Sem meta (repasse institucional)'
        : goalInfo.origemValor,
      suggestedMeta: suppressMetaForInstitutional ? null : goalInfo.suggestedMeta,
      suggestedBaseMonthsCount: suppressMetaForInstitutional ? 0 : goalInfo.suggestedBaseMonthsCount,
      isAutoCalculatedMeta: suppressMetaForInstitutional ? false : goalInfo.isAutoCalculatedMeta,
      mediaBaseMesesCount: goalInfo.mediaBaseMesesCount,
      vinculoPorNome: Boolean(resolvedMeta?.vinculoPorNome),
      isManualOverride: Boolean(resolvedMeta?.isManualOverride),
      hasDuplicateMeta: Boolean(resolvedMeta?.hasDuplicate),
      duplicateMetaCount: resolvedMeta?.duplicateCount || 1,
      valoresPorMes,
      media6Meses: goalInfo.media6Meses,
      total6Meses,
      valorMesAtual,
      esperadoAteHoje: suppressMetaForInstitutional ? null : propStatus.esperadoAteHoje,
      faltaMeta: suppressMetaForInstitutional ? null : propStatus.faltaMeta,
      percentualAtingido: suppressMetaForInstitutional ? null : propStatus.percentualAtingido,
      statusMeta: suppressMetaForInstitutional ? 'sem_meta' : propStatus.status,
      statusMetaLabel: suppressMetaForInstitutional
        ? 'Sem meta (repasse institucional)'
        : propStatus.statusLabel,
      isCurrentMonthRef: propStatus.isCurrentMonth,
      matchedFiliais,
      unmappedCompetenciaValue: Math.round(unmappedCompetenciaValue * 100) / 100,
      unmappedCompetenciaCount,
      semDataCount,
      semDataTotal: Math.round(semDataTotal * 100) / 100,
      supplierRef: item.supplierRef,
    };

    if (suppressMetaForInstitutional) {
      institutionalRows.push(builtRow);
    } else {
      rows.push(builtRow);
    }
  }

  rows.sort((a, b) => {
    const aFalta = a.faltaMeta ?? -1;
    const bFalta = b.faltaMeta ?? -1;
    if (aFalta !== bFalta) return bFalta - aFalta;
    const aMeta = a.metaMensal ?? -1;
    const bMeta = b.metaMensal ?? -1;
    if (aMeta !== bMeta) return bMeta - aMeta;
    return b.media6Meses - a.media6Meses;
  });

  institutionalRows.sort((a, b) => {
    if (b.total6Meses !== a.total6Meses) return b.total6Meses - a.total6Meses;
    return b.valorMesAtual - a.valorMesAtual;
  });

  // Totais por Categoria do app (substituindo Grupo Gerencial)
  const catMap = new Map<string, CategoryGoalSummary>();
  for (const cat of categories) {
    catMap.set(cat.id, {
      categoryId: cat.id,
      categoryName: cat.name,
      categoryColor: cat.color,
      fornecedoresCount: 0,
      pjCount: 0,
      pfCount: 0,
      semDocumentoCount: 0,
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
    let grp = catMap.get(r.categoryId);
    if (!grp) {
      grp = {
        categoryId: r.categoryId,
        categoryName: r.categoryName,
        categoryColor: r.categoryColor,
        fornecedoresCount: 0,
        pjCount: 0,
        pfCount: 0,
        semDocumentoCount: 0,
        fornecedoresComMetaCount: 0,
        somaMetas: 0,
        somaEnviadoMesAtual: 0,
        somaFalta: 0,
        percentualMedio: null,
      };
      catMap.set(r.categoryId, grp);
    }

    grp.fornecedoresCount++;
    const doc = normalizeCpfCnpj(
      r.cnpj && r.cnpj !== 'N/I' && r.cnpj !== 'Sem CNPJ' && r.cnpj !== 'Sem documento'
        ? r.cnpj
        : ''
    );
    if (doc.type === 'cnpj' && doc.digits.length === 14) {
      grp.pjCount++;
    } else if (doc.type === 'cpf' && doc.digits.length === 11) {
      grp.pfCount++;
    } else {
      grp.semDocumentoCount++;
    }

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

  const categoryTotals = Array.from(catMap.values())
    .filter((g) => g.fornecedoresCount > 0)
    .map((g) => ({
      ...g,
      somaMetas: Math.round(g.somaMetas * 100) / 100,
      somaEnviadoMesAtual: Math.round(g.somaEnviadoMesAtual * 100) / 100,
      somaFalta: Math.round(g.somaFalta * 100) / 100,
      percentualMedio:
        g.somaMetas > 0 ? Math.min(999, (g.somaEnviadoMesAtual / g.somaMetas) * 100) : null,
    }));

  let totalSemDataCount = 0;
  let totalSemDataValue = 0;
  for (const ev of events) {
    if (paymentBasis === 'pago_confirmado' && !ev.isPaidConfirmed) continue;
    if (dateBasis === 'pagamento' && !ev.paymentMonthKey) {
      totalSemDataCount++;
      totalSemDataValue += ev.valor;
    }
  }

  const institutionalTotalMesAtual =
    Math.round(institutionalRows.reduce((acc, r) => acc + r.valorMesAtual, 0) * 100) / 100;
  const institutionalTotal6Meses =
    Math.round(institutionalRows.reduce((acc, r) => acc + r.total6Meses, 0) * 100) / 100;

  return {
    months,
    availableReferenceMonths,
    currentMonthKey,
    paymentBasis,
    dateBasis,
    countZeroMonths,
    rows,
    institutionalRows,
    institutionalTotalMesAtual,
    institutionalTotal6Meses,
    categoryTotals,
    grandTotalMetas: Math.round(grandTotalMetas * 100) / 100,
    grandTotalEnviadoMesAtual: Math.round(grandTotalEnviadoMesAtual * 100) / 100,
    grandTotalFalta: Math.round(grandTotalFalta * 100) / 100,
    totalComMetaCount,
    totalSemMetaCount,
    semDataCount: totalSemDataCount,
    semDataTotal: Math.round(totalSemDataValue * 100) / 100,
  };
}

// ============================================================================
// FUNÇÃO CENTRAL — DOCUMENTOS DO FORNECEDOR
// ============================================================================

function findCeCodeInRow(row: Record<string, any>, ceCol?: string): string {
  if (ceCol && row[ceCol] !== undefined && row[ceCol] !== null) {
    const direct = normalizeCeCode(row[ceCol]);
    if (direct) return direct;
  }
  for (const [k, v] of Object.entries(row)) {
    if (v === null || v === undefined) continue;
    const s = String(v).trim();
    if (!s || s === '-' || s === '0') continue;
    const m = s.match(/\b\d{4}CE\d+\b/i);
    if (m) return m[0].toUpperCase();
    const nk = normKey(k);
    if (nk.includes('despesa certificada') || nk.includes('desp certificada') || nk === 'ce' || nk === 'c e') {
      const norm = normalizeCeCode(s);
      if (norm) return norm;
    }
  }
  return '';
}

function inferPeriodFromDates(
  dates: Array<string | undefined>,
  docIds: Array<string | undefined>,
  fileName?: string
): { periodYear: string; periodMonthKey: string } {
  const docYearHint = extractDocYearHint(...docIds, fileName);
  for (const dt of dates) {
    if (!dt) continue;
    const mk = extractMonthKeyFromDate(dt, undefined, docYearHint);
    if (mk && isValidMonthKey(mk)) {
      return { periodYear: mk.slice(0, 4), periodMonthKey: mk };
    }
  }
  const fileMk = extractMonthKeyFromFileName(fileName, docYearHint);
  if (fileMk && isValidMonthKey(fileMk)) {
    return { periodYear: fileMk.slice(0, 4), periodMonthKey: fileMk };
  }
  return { periodYear: docYearHint || '', periodMonthKey: '' };
}

/**
 * Monta a lista completa de documentos do fornecedor cruzando Liquidações (Obedece / Não Obedece),
 * Publicação, Base de PPs, Ordens Bancárias, fila Para Publicar e Conciliação NL/PP.
 */
export function buildSupplierCompleteDossier(params: {
  supplierName: string;
  supplierCnpj?: string;
  files: FileData[];
  ordensBancariasList?: OrdemBancariaItem[] | null;
  metasStore?: MetasMensaisStore;
  referenceDate?: Date;
}): SupplierDossierSummary {
  const referenceDate = params.referenceDate || new Date();
  const targetDoc = normalizeCpfCnpj(params.supplierCnpj || '');
  const targetNormName = normalizeSupplierNameForMatching(params.supplierName);
  const metasStore = params.metasStore || getMetasStore();

  const matchedCnpj14Set = new Set<string>();
  if (targetDoc.type === 'cnpj' && targetDoc.digits) {
    matchedCnpj14Set.add(targetDoc.digits);
  }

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
    const rowDoc = normalizeCpfCnpj(rawCnpj || rawName);
    const rawDigits = String(rawCnpj || '').replace(/\D/g, '');
    const rowNormName = normalizeSupplierNameForMatching(rawName);

    if (targetDoc.digits && rowDoc.digits) {
      if (rowDoc.digits === targetDoc.digits) {
        if (rowDoc.type === 'cnpj') matchedCnpj14Set.add(rowDoc.digits);
        return { matched: true, byName: false };
      }
      // Raiz de 8 dígitos SOMENTE para CNPJ (14 dígitos). CPF (11 dígitos) exige correspondência exata.
      if (
        targetDoc.type === 'cnpj' &&
        rowDoc.type === 'cnpj' &&
        targetDoc.root8 &&
        rowDoc.root8 &&
        rowDoc.root8 === targetDoc.root8
      ) {
        matchedCnpj14Set.add(rowDoc.digits);
        return { matched: true, byName: false };
      }
      return { matched: false, byName: false };
    }

    // CNPJ encurtado de 8 dígitos (comum em relatórios de liquidação SIGEF)
    if (
      targetDoc.type === 'cnpj' &&
      targetDoc.root8 &&
      !rowDoc.digits &&
      rawDigits.length === 8 &&
      rawDigits === targetDoc.root8
    ) {
      return { matched: true, byName: false };
    }

    if (!rowDoc.digits && rowNormName && targetDoc.digits) {
      const resolvedDigits = nameToCnpj.get(rowNormName);
      if (resolvedDigits) {
        if (resolvedDigits === targetDoc.digits) {
          return { matched: true, byName: true };
        }
        if (
          targetDoc.type === 'cnpj' &&
          resolvedDigits.length === 14 &&
          targetDoc.root8 &&
          resolvedDigits.slice(0, 8) === targetDoc.root8
        ) {
          matchedCnpj14Set.add(resolvedDigits);
          return { matched: true, byName: true };
        }
      }
    }

    if (targetNormName && rowNormName) {
      if (rowNormName === targetNormName) {
        return { matched: true, byName: !rowDoc.digits };
      }
      if (
        rowNormName.length >= 8 &&
        targetNormName.length >= 8 &&
        (rowNormName.includes(targetNormName) || targetNormName.includes(rowNormName))
      ) {
        return { matched: true, byName: !rowDoc.digits };
      }
    }

    return { matched: false, byName: false };
  };

  // Detecta se há planilhas de liquidação carregadas sem colunas de CE ou Competência nos dados salvos
  let needsReimportForCeOrComp = false;
  for (const file of params.files || []) {
    if (file.stage !== 'obedece' && file.stage !== 'nao_obedece') continue;
    if (!file.rows || file.rows.length === 0) continue;
    const headers = getFileHeaders(file);
    const hasCeHeader = Boolean(
      file.detectedCeCol ||
        findHeaderByPredicate(
          headers,
          (n) =>
            n.includes('despesa certificada') ||
            n.includes('desp certificada') ||
            n.includes('certificad') ||
            n === 'ce' ||
            n === 'c e'
        )
    );
    const hasCompHeader = Boolean(
      file.detectedCompetenciaCol ||
        findHeaderByPredicate(headers, (n) => n.includes('competenc') || n === 'compet' || n === 'comp')
    );
    if (!hasCeHeader) {
      const sampleHasCeCode = file.rows.slice(0, 40).some((r) => Boolean(findCeCodeInRow(r)));
      if (!sampleHasCeCode) {
        needsReimportForCeOrComp = true;
      }
    }
    if (!hasCompHeader) {
      needsReimportForCeOrComp = true;
    }
  }

  const itemsByKey = new Map<string, SupplierDossierItem>();
  const ppToItemKey = new Map<string, string>();
  const obToItemKeys = new Map<string, string[]>();
  const nlQueueIndex = buildGeneratedPpNlIndex(params.files || [], params.ordensBancariasList);
  const basePpsSel = selectAuthoritativeBasePps(params.files || []);
  const latestBasePpsId = basePpsSel.latestFile?.id || null;

  const registerObKeyLink = (obCode: string, key: string) => {
    if (!obCode) return;
    const arr = obToItemKeys.get(obCode) || [];
    if (!arr.includes(key)) {
      arr.push(key);
      obToItemKeys.set(obCode, arr);
    }
  };

  const upsertItem = (
    key: string,
    patch: Partial<SupplierDossierItem> & { rawSource?: DossierRawSource; origemLabel: string }
  ) => {
    let existing = itemsByKey.get(key);
    if (!existing) {
      existing = {
        id: key,
        documentoPrincipal:
          patch.nlNumero || patch.ppNumero || patch.obNumero || (patch.semNl ? 'Sem NL' : 'S/N'),
        nlNumero: patch.nlNumero || '',
        ppNumero: patch.ppNumero || '',
        obNumero: patch.obNumero || '',
        valor: patch.valor || 0,
        dataAceite: patch.dataAceite || '',
        dataVencimento: patch.dataVencimento || '',
        dataPagamento: patch.dataPagamento || '',
        dateDisplay: patch.dateDisplay || patch.dataPagamento || patch.dataAceite || patch.dataVencimento || '',
        periodYear: patch.periodYear || '',
        periodMonthKey: patch.periodMonthKey || '',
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
        situacaoSigla: patch.situacaoSigla,
        situacaoDescricao: patch.situacaoDescricao,
        situacaoGrupo: patch.situacaoGrupo,
        warnings: patch.warnings ? [...patch.warnings] : undefined,
        isEncerrada: Boolean(patch.isEncerrada),
        isProblemaBanco: Boolean(patch.isProblemaBanco),
        isPagoAguardandoPp: Boolean(patch.isPagoAguardandoPp),
        isStaleQueueNl: Boolean(patch.isStaleQueueNl),
        staleQueueLinkedPp: patch.staleQueueLinkedPp,
        sourceStage: patch.sourceStage || '',
        canMarkParaPublicar: Boolean(patch.canMarkParaPublicar),
        isIncompleteAO: Boolean(patch.isIncompleteAO),
        incompleteAOReason: patch.incompleteAOReason || '',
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
      if (!existing.dateDisplay && patch.dateDisplay) existing.dateDisplay = patch.dateDisplay;
      if (existing.dataPagamento) existing.dateDisplay = existing.dataPagamento;
      if (!existing.periodMonthKey && patch.periodMonthKey) {
        existing.periodMonthKey = patch.periodMonthKey;
        existing.periodYear = patch.periodYear || patch.periodMonthKey.slice(0, 4);
      } else if (!existing.periodYear && patch.periodYear) {
        existing.periodYear = patch.periodYear;
      }
      if (patch.competencia && !existing.competencia) existing.competencia = patch.competencia;
      if (patch.competenciaLabel && !existing.competenciaLabel) existing.competenciaLabel = patch.competenciaLabel;
      if (patch.processoSei && !existing.processoSei) existing.processoSei = patch.processoSei;
      if (patch.idJustificativa && !existing.idJustificativa) existing.idJustificativa = patch.idJustificativa;
      if (patch.despesaCertificada && !existing.despesaCertificada) existing.despesaCertificada = patch.despesaCertificada;
      if (patch.notaEmpenho && !existing.notaEmpenho) existing.notaEmpenho = patch.notaEmpenho;
      if (patch.fonteRecurso && !existing.fonteRecurso) existing.fonteRecurso = patch.fonteRecurso;
      if (patch.categorizacao && !existing.categorizacao) existing.categorizacao = patch.categorizacao;
      if (patch.canMarkParaPublicar) existing.canMarkParaPublicar = true;

      if (patch.warnings && patch.warnings.length > 0) {
        const wSet = new Set(existing.warnings || []);
        for (const w of patch.warnings) wSet.add(w);
        existing.warnings = Array.from(wSet);
      }

      if (patch.nfs && patch.nfs.length > 0) {
        const nfSet = new Set(existing.nfs);
        for (const nf of patch.nfs) {
          if (!nfSet.has(nf)) {
            nfSet.add(nf);
            existing.nfs.push(nf);
          }
        }
      }

      // Base de PPs é autoritativa sobre OB; nunca permite OB rebaixar situação já lida da Base de PPs
      const isFromBasePps = patch.sourceStage === 'base_pps' || patch.sourceStage === 'pp_prontas';
      const existingFromBasePps = existing.sourceStage === 'base_pps' || existing.sourceStage === 'pp_prontas';
      if (patch.status && (isFromBasePps || !existingFromBasePps)) {
        const curPaid = contaComoPago(existing.situacaoGrupo ? { grupo: existing.situacaoGrupo } : null);
        const nextPaid = contaComoPago(patch.situacaoGrupo ? { grupo: patch.situacaoGrupo } : null);
        if (
          isFromBasePps ||
          !existing.status ||
          (!curPaid && nextPaid) ||
          (existing.status === 'Publicação' && patch.status !== 'Publicação')
        ) {
          existing.status = patch.status;
          existing.situacaoSigla = patch.situacaoSigla ?? existing.situacaoSigla;
          existing.situacaoDescricao = patch.situacaoDescricao ?? existing.situacaoDescricao;
          existing.situacaoGrupo = patch.situacaoGrupo ?? existing.situacaoGrupo;
          existing.isEncerrada = Boolean(patch.isEncerrada);
          existing.isProblemaBanco = Boolean(patch.isProblemaBanco);
          existing.isPagoAguardandoPp = Boolean(patch.isPagoAguardandoPp);
          existing.isIncompleteAO = Boolean(patch.isIncompleteAO);
          existing.incompleteAOReason = patch.incompleteAOReason || '';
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
        existing.vinculoPorNome = false;
      }

      const parts = [existing.nlNumero, existing.ppNumero, existing.obNumero].filter(Boolean);
      existing.documentoPrincipal = parts.length > 0 ? parts.join(' / ') : existing.semNl ? 'Sem NL' : 'S/N';
    }

    if (existing.ppNumero) ppToItemKey.set(cleanDocCode(existing.ppNumero), key);
    if (existing.obNumero) registerObKeyLink(cleanDocCode(existing.obNumero), key);
  };

  // Passo 1: Liquidações (Obedece e Não Obedece)
  for (const file of params.files || []) {
    if (file.stage !== 'obedece' && file.stage !== 'nao_obedece') continue;
    const headers = getFileHeaders(file);
    const favCol = resolveEffectiveFavorecidoCol(file);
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
      findHeaderByPredicate(
        headers,
        (n) =>
          n.includes('despesa certificada') ||
          n.includes('desp certificada') ||
          n.includes('certificad') ||
          n === 'ce' ||
          n === 'c e'
      );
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
      findHeaderByPredicate(headers, (n) => !n.includes('cnpj') && !n.includes('cpf') && (n === 'nf' || n === 'nfs' || n.includes('nota fiscal')));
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
      const ceCode = findCeCodeInRow(row, ceCol);
      const compNorm = normalizeCompetencia(compCol ? row[compCol] : '');
      const compLabel = formatCompetenciaLabel(compNorm, compCol ? row[compCol] : '');
      const processoSei = normalizeProcessoSei(procCol ? row[procCol] : '');
      const nfs = parseNfList(nfCol ? row[nfCol] : '');
      const dataAceite = formatSpreadsheetDate(aceiteCol ? row[aceiteCol] : '');
      const dataVencimento = formatSpreadsheetDate(vencCol ? row[vencCol] : '');
      const period = inferPeriodFromDates([dataAceite, dataVencimento], [nlNorm], file.fileName);

      const rawSitText = sitCol && row[sitCol] ? String(row[sitCol]).trim() : '';
      const staleCheck = checkNlAlreadyConvertedToPp(nlNorm, nlQueueIndex);

      const key = nlNorm
        ? `NL:${nlNorm}`
        : `LIQ:${file.id}:${idx}:${Math.round(valor * 100)}`;

      upsertItem(key, {
        nlNumero: nlNorm,
        valor,
        dataAceite,
        dataVencimento,
        dateDisplay: dataAceite || dataVencimento,
        periodYear: period.periodYear,
        periodMonthKey: period.periodMonthKey,
        competencia: compNorm,
        competenciaLabel: compLabel,
        processoSei,
        despesaCertificada: ceCode,
        nfs,
        notaEmpenho: neCol ? String(row[neCol] || '').trim() : '',
        fonteRecurso: fonteCol ? String(row[fonteCol] || '').trim() : '',
        categorizacao: catCol ? String(row[catCol] || '').trim() : '',
        status: staleCheck
          ? 'NL já com PP gerada (fila desatualizada)'
          : rawSitText || stageDisplayLabel(file.stage),
        isStaleQueueNl: Boolean(staleCheck),
        staleQueueLinkedPp: staleCheck?.ppNumber || staleCheck?.obNumber,
        warnings: staleCheck
          ? [
              staleCheck.ppNumber || staleCheck.obNumber
                ? `NL já convertida em ${staleCheck.ppNumber || staleCheck.obNumber} (fila desatualizada)`
                : 'NL já com PP gerada (fila desatualizada)',
            ]
          : undefined,
        sourceStage: file.stage,
        canMarkParaPublicar: !staleCheck,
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

  // Passo 2: Publicação (mescla pela NL com Liquidação; linhas sem NL vinculadas por nome)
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
    const sitCol = file.detectedSituacaoCol;
    const dataCol = file.detectedDataCol;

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
      const rowDate = formatSpreadsheetDate(dataCol ? row[dataCol] : '');
      const period = inferPeriodFromDates([rowDate], [nlNorm], file.fileName);
      const rawSitText = sitCol && row[sitCol] ? String(row[sitCol]).trim() : '';

      if (valor <= 0 && !nlNorm && !processoSei && !idJustificativa && nfs.length === 0) {
        return;
      }

      const key = nlNorm
        ? `NL:${nlNorm}`
        : `PUB_SEMNL:${processoSei || idJustificativa || nfs.join(',') || `${file.id}_${idx}`}:${Math.round(valor * 100)}`;

      upsertItem(key, {
        nlNumero: nlNorm,
        valor,
        dateDisplay: rowDate,
        periodYear: period.periodYear,
        periodMonthKey: period.periodMonthKey,
        competencia: compNorm,
        competenciaLabel: compLabel,
        processoSei,
        idJustificativa,
        nfs,
        status: rawSitText || 'Publicação',
        sourceStage: 'publicacao',
        canMarkParaPublicar: true,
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

  // Passo 3: Fila "Para Publicar"
  try {
    const paraPubItems = paraPublicarService.getItems() || [];
    for (const item of paraPubItems) {
      const m = matchSupplier(item.fornecedor || '', item.cnpj || '');
      if (!m.matched) continue;
      const nlNorm = normalizeNlCode(item.nlNumero || item.documentNumber);
      const key = nlNorm ? `NL:${nlNorm}` : `PARAPUB:${item.id}`;
      const itemDateRaw = item.dataReferencia || item.date || item.dataSelecao;
      const period = inferPeriodFromDates([itemDateRaw], [nlNorm]);
      upsertItem(key, {
        nlNumero: nlNorm,
        valor: Number(item.valor ?? item.value ?? 0),
        dateDisplay: formatSpreadsheetDate(itemDateRaw),
        periodYear: period.periodYear,
        periodMonthKey: period.periodMonthKey,
        processoSei: normalizeProcessoSei(item.observacao),
        fonteRecurso: item.fonteRecurso || '',
        status: item.status === 'publicado' ? 'Publicado' : 'Para Publicar',
        sourceStage: 'para_publicar',
        canMarkParaPublicar: true,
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

  // Passo 4: Somente a Base de PPs mais recente (chave primária = PP; nunca colapsa várias PPs da mesma OB!)
  for (const file of params.files || []) {
    if (file.isIgnoredManualFile || isManualPpsXlsx(file.fileName)) continue;
    if (file.stage !== 'base_pps' && file.stage !== 'pp_prontas') continue;
    if (latestBasePpsId && file.id !== latestBasePpsId) continue;

    const headers = getFileHeaders(file);
    const favCol = resolveEffectiveFavorecidoCol(file);
    const cnpjCol = file.detectedCnpjCol;
    const valCol = file.detectedValorCol;
    const ppCol = file.detectedPpCol || file.detectedNumeroCol;
    const obCol = file.detectedObCol;
    const sitCol = file.detectedSituacaoCol || file.detectedSituacaoObCol;
    const fallbackSitCol = file.detectedSituacaoObCol || file.detectedSituacaoCol;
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
      const rawOb = obCol ? String(row[obCol] || '').trim() : '';
      if (!rawPp && !rawOb) return;
      if (isTotalizadorRow(row, rawFav, rawPp)) return;

      const parsed = parseFavorecidoField(rawFav);
      const rawCnpj = (cnpjCol && row[cnpjCol] ? String(row[cnpjCol]) : '') || parsed.cnpj;
      const m = matchSupplier(parsed.name, rawCnpj);
      if (!m.matched) return;

      const valor = valCol ? parseCurrencyValue(row[valCol]) : 0;
      const ppCode = cleanDocCode(rawPp);
      const obCode = cleanDocCode(rawOb);
      const rawSit = extractSituacaoFromRow(row, sitCol, fallbackSitCol);
      const sitInfo = classifySituacaoSigef(rawSit, 'PP');

      const neVal = neCol ? String(row[neCol] || '').trim() : '';
      const fonteVal = fonteCol ? String(row[fonteCol] || '').trim() : '';
      const ppEval =
        sitInfo.grupo === 'em_andamento'
          ? evaluatePPInProgress({
              situacaoRaw: rawSit,
              numeroPP: rawPp,
              ordemBancaria: rawOb,
              favorecido: rawFav,
              notaEmpenho: neVal,
              fonteRecurso: fonteVal,
              valor,
            })
          : null;
      const isIncompleteAO = Boolean(ppEval && !ppEval.valid);

      const nlFromRow = normalizeNlCode(extractRealNlFromRow(row));
      const nlBridged =
        nlFromRow ||
        (ppCode ? ppOrObToNl.get(ppCode) || '' : '') ||
        (obCode ? ppOrObToNl.get(obCode) || '' : '');

      // Chave primária = NL (se houver) ou PP (nunca colapsa várias PPs da mesma OB!)
      let key = '';
      if (nlBridged && itemsByKey.has(`NL:${nlBridged}`)) {
        key = `NL:${nlBridged}`;
      } else if (ppCode && ppToItemKey.has(ppCode)) {
        key = ppToItemKey.get(ppCode)!;
      } else if (ppCode) {
        key = `PP:${ppCode}`;
      } else if (nlBridged) {
        key = `NL:${nlBridged}`;
      } else if (obCode) {
        key = `OB:${obCode}:${idx}`;
      } else {
        key = `PAY:${file.id}:${idx}`;
      }

      const compNorm = normalizeCompetencia(compCol ? row[compCol] : '');
      const compLabel = formatCompetenciaLabel(compNorm, compCol ? row[compCol] : '');
      const dataPagamento = formatSpreadsheetDate(dataCol ? row[dataCol] : '');
      // Não fabrica data pelo nome do arquivo da Base de PPs
      const period = dataPagamento
        ? inferPeriodFromDates([dataPagamento], [rawOb, rawPp, nlBridged])
        : { periodYear: extractDocYearHint(rawOb, rawPp, nlBridged), periodMonthKey: '' };

      upsertItem(key, {
        nlNumero: nlBridged,
        ppNumero: rawPp,
        obNumero: rawOb,
        valor,
        dataPagamento,
        dateDisplay: dataPagamento,
        periodYear: period.periodYear,
        periodMonthKey: period.periodMonthKey,
        competencia: compNorm,
        competenciaLabel: compLabel,
        processoSei: normalizeProcessoSei(procCol ? row[procCol] : ''),
        notaEmpenho: neVal,
        fonteRecurso: fonteVal,
        status: isIncompleteAO ? ppEval!.reason : sitInfo.descricao,
        situacaoSigla: sitInfo.sigla || undefined,
        situacaoDescricao: sitInfo.descricao,
        situacaoGrupo: sitInfo.grupo,
        warnings: ppEval && ppEval.warnings.length > 0 ? ppEval.warnings : undefined,
        isEncerrada: sitInfo.grupo === 'encerrada',
        isProblemaBanco: sitInfo.grupo === 'problema_banco',
        isPagoAguardandoPp: sitInfo.grupo === 'pago_aguardando_pp',
        sourceStage: file.stage,
        canMarkParaPublicar: false,
        isIncompleteAO,
        incompleteAOReason: isIncompleteAO ? ppEval!.reason : '',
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

  // Passo 5: ordensBancariasList (OBs - sigef - Principal) — enriquece data e fonte em TODAS as PPs da OB, sem duplicar valor
  if (Array.isArray(params.ordensBancariasList) && params.ordensBancariasList.length > 0) {
    params.ordensBancariasList.forEach((ob, idx) => {
      const m = matchSupplier(ob.favorecidoName || ob.favorecidoRaw || '', ob.favorecidoCnpj || '');
      if (!m.matched) return;

      const obCode = cleanDocCode(ob.ob);
      const ppCode = cleanDocCode(ob.pp);
      const sitInfo = classifySituacaoSigef(ob.situacao, 'OB');
      const dataPagamento = formatSpreadsheetDate(ob.dataReferencia || ob.dataIso);
      const period =
        ob.mesAnoKey && isValidMonthKey(ob.mesAnoKey)
          ? { periodYear: ob.mesAnoKey.slice(0, 4), periodMonthKey: ob.mesAnoKey }
          : inferPeriodFromDates([dataPagamento], [ob.ob, ob.pp]);

      // Se a PP já existe no dossiê (vinda da Base de PPs), apenas enriquece data, fonte e OB
      if (ppCode && ppToItemKey.has(ppCode)) {
        const existingKey = ppToItemKey.get(ppCode)!;
        upsertItem(existingKey, {
          obNumero: ob.ob || '',
          dataPagamento,
          dateDisplay: dataPagamento,
          periodYear: period.periodYear,
          periodMonthKey: period.periodMonthKey,
          fonteRecurso: ob.fonteRecurso || '',
          sourceStage: 'ordem_bancaria',
          origemLabel: 'Ordens Bancárias (SIGEF)',
          rawSource: {
            origem: 'Ordens Bancárias (SIGEF)',
            fileName: 'OBs - sigef - Principal',
            stage: 'ordem_bancaria',
            rawData: { ...ob },
          },
        });
        return;
      }

      // Se a OB já está vinculada a 1+ PPs da Base de PPs, enriquece data e fonte em TODAS essas PPs e não duplica
      if (obCode && obToItemKeys.has(obCode)) {
        const linkedKeys = obToItemKeys.get(obCode)!;
        for (const lk of linkedKeys) {
          upsertItem(lk, {
            dataPagamento,
            dateDisplay: dataPagamento,
            periodYear: period.periodYear,
            periodMonthKey: period.periodMonthKey,
            fonteRecurso: ob.fonteRecurso || '',
            sourceStage: 'ordem_bancaria',
            origemLabel: 'Ordens Bancárias (SIGEF)',
          });
        }
        if (!ppCode) return;
      }

      const anyOb = ob as any;
      const nlBridged =
        normalizeNlCode(anyOb.documento) ||
        normalizeNlCode(anyOb.processo) ||
        (ppCode ? ppOrObToNl.get(ppCode) || '' : '') ||
        (obCode ? ppOrObToNl.get(obCode) || '' : '');

      let key = '';
      if (nlBridged && itemsByKey.has(`NL:${nlBridged}`)) {
        key = `NL:${nlBridged}`;
      } else if (ppCode) {
        key = `PP:${ppCode}`;
      } else if (obCode) {
        key = `OB:${obCode}:${Math.round(Number(ob.valor || 0) * 100)}`;
      } else {
        key = `OBLIST:${ob.id || idx}`;
      }

      // Quando há Base de PPs carregada, uma OB cuja PP não consta nela é "sem_vinculo"
      // e a coluna "Situação" da planilha de OB nunca decide status nem soma em totais.
      const basePpsHasData = Boolean(latestBasePpsId);
      const effectiveSitInfo = basePpsHasData ? null : sitInfo;

      upsertItem(key, {
        nlNumero: nlBridged,
        ppNumero: ob.pp || '',
        obNumero: ob.ob || '',
        valor: Number(ob.valor || 0),
        dataPagamento,
        dateDisplay: dataPagamento,
        periodYear: period.periodYear,
        periodMonthKey: period.periodMonthKey,
        fonteRecurso: ob.fonteRecurso || '',
        status: effectiveSitInfo ? effectiveSitInfo.descricao : 'OB sem vínculo na Base de PPs',
        situacaoSigla: effectiveSitInfo ? effectiveSitInfo.sigla || undefined : undefined,
        situacaoDescricao: effectiveSitInfo ? effectiveSitInfo.descricao : 'OB sem vínculo na Base de PPs',
        situacaoGrupo: effectiveSitInfo ? effectiveSitInfo.grupo : undefined,
        warnings: basePpsHasData ? ['PP não encontrada na Base de PPs mais recente'] : undefined,
        isEncerrada: effectiveSitInfo ? effectiveSitInfo.grupo === 'encerrada' : false,
        isProblemaBanco: effectiveSitInfo ? effectiveSitInfo.grupo === 'problema_banco' : false,
        isPagoAguardandoPp: effectiveSitInfo ? effectiveSitInfo.grupo === 'pago_aguardando_pp' : false,
        sourceStage: 'ordem_bancaria',
        canMarkParaPublicar: false,
        semNl: !nlBridged,
        vinculoPorNome: m.byName,
        origemLabel: 'Ordens Bancárias (SIGEF)',
        rawSource: {
          origem: 'Ordens Bancárias (SIGEF)',
          fileName: 'OBs - sigef - Principal',
          stage: 'ordem_bancaria',
          rawData: { ...ob },
        },
      });
    });
  }

  // Após enriquecer fonte e data nas PPs a partir do relatório de OB, remove aviso de fonte quando preenchida
  // e calcula idade em dias das PPs em PPNC/CBNC (pago_aguardando_pp) para o alerta de > 15 dias
  let pagoAguardandoPpCount = 0;
  let pagoAguardandoPpValue = 0;
  let ppncAntigasCount = 0;
  let ppncAntigasValue = 0;
  let ppncSemDataCount = 0;
  let ppncSemDataValue = 0;

  for (const it of itemsByKey.values()) {
    if (it.fonteRecurso && it.warnings && it.warnings.length > 0) {
      it.warnings = it.warnings.filter((w) => w !== 'Sem fonte no relatório de OB');
      if (it.warnings.length === 0) it.warnings = undefined;
    }
    if (it.situacaoGrupo === 'pago_aguardando_pp') {
      it.isPagoAguardandoPp = true;
      it.isPpncAntiga = false;
      it.isPpncSemData = false;
      pagoAguardandoPpCount++;
      pagoAguardandoPpValue += it.valor || 0;
      const ageDays = computeObAgeDays(it.dataPagamento, undefined, referenceDate);
      if (ageDays === null) {
        it.ppncIdadeDias = null;
        it.isPpncSemData = true;
        ppncSemDataCount++;
        ppncSemDataValue += it.valor || 0;
      } else {
        it.ppncIdadeDias = ageDays;
        if (ageDays > PPNC_ALERTA_DIAS) {
          it.isPpncAntiga = true;
          ppncAntigasCount++;
          ppncAntigasValue += it.valor || 0;
        }
      }
    }
  }

  const items = Array.from(itemsByKey.values()).sort((a, b) => {
    if (a.periodMonthKey !== b.periodMonthKey) {
      return (b.periodMonthKey || '').localeCompare(a.periodMonthKey || '');
    }
    if (a.competencia !== b.competencia) {
      return (b.competencia || '').localeCompare(a.competencia || '');
    }
    return b.valor - a.valor;
  });

  const processosSet = new Set<string>();
  const competenciasSet = new Set<string>();
  // Enriquecimento com Detalhamento de OBs/PPs do SIGEF (nunca altera valor nem situação oficial da Base de PPs)
  const obDetalheStore = getObDetalheStore();
  if (obDetalheStore.obs.length > 0 || obDetalheStore.pps.length > 0) {
    const obDetalheLookup = buildObDetalheLookup(obDetalheStore);
    const obNlCrossRef = buildObNlCrossRefIndex(obDetalheStore);
    for (const it of items) {
      if (!it.obNumero && !it.ppNumero) {
        const nlMatch = findObForNl(obNlCrossRef, {
          nl: it.nlNumero,
          processoSei: it.processoSei,
          nfs: it.nfs,
          cnpj: targetDoc.digits || params.supplierCnpj || '',
        });
        if (nlMatch) {
          if (nlMatch.ob) it.obNumero = nlMatch.ob;
          if (nlMatch.pp) it.ppNumero = nlMatch.pp;
        }
      }
      if (!it.obNumero && !it.ppNumero) continue;
      const match = lookupObDetalheForDocument(obDetalheLookup, {
        ob: it.obNumero,
        pp: it.ppNumero,
      });
      if (!match) continue;

      if (!it.processoSei && match.processoSei) {
        it.processoSei = normalizeProcessoSei(match.processoSei) || match.processoSei;
      }
      if (it.nfs.length === 0 && match.nfs) {
        it.nfs = parseNfList(match.nfs);
      }
      if (!it.notaEmpenho && match.ne) {
        it.notaEmpenho = match.ne;
      }
      if (!it.fonteRecurso && match.fonteRecurso) {
        it.fonteRecurso = match.fonteRecurso;
      }
      if (!it.nlNumero && match.nl) {
        it.nlNumero = match.nl;
        it.semNl = false;
      }
      if (!it.dataPagamento && match.dataSituacao) {
        it.dataPagamento = match.dataSituacao;
      }

      if (match.contrato) it.contrato = match.contrato;
      if (match.arp) it.arp = match.arp;
      if (match.vigenciaAte) it.vigenciaAte = match.vigenciaAte;
      if (match.descricao) it.descricaoOb = match.descricao;
      if (match.recursosFederais) it.recursosFederais = match.recursosFederais;
      if (match.situacaoOb) it.situacaoObSigla = match.situacaoOb;
      if (match.situacaoObTexto) it.situacaoObTexto = match.situacaoObTexto;
      if (match.dataLancamento) it.dataLancamentoOb = match.dataLancamento;
      if (match.dataSituacao) it.dataSituacaoOb = match.dataSituacao;
      if (match.motivoCancelamento) it.motivoCancelamentoOb = match.motivoCancelamento;
      if (match.qtdPps > 0) it.qtdPpsOb = match.qtdPps;
      if (match.unidadeGestora) it.unidadeGestoraOb = match.unidadeGestora;

      if (!it.origens.includes('Detalhe OB SIGEF')) {
        it.origens.push('Detalhe OB SIGEF');
      }
      if (match.obDetail) {
        it.rawSources.push({
          origem: 'Detalhe OB SIGEF',
          fileName: match.obDetail.emissaoRelatorio
            ? `SIGEF (${match.obDetail.emissaoRelatorio})`
            : 'Detalhe OBs SIGEF',
          stage: 'ob_detalhe_sigef',
          rawData: {
            OB: match.obDetail.ob,
            'Data Referência': match.obDetail.dataReferencia,
            'Data Lançamento': match.obDetail.dataLancamento,
            Situação: `${match.obDetail.situacao} — ${match.obDetail.situacaoTexto}`,
            'Data da Situação': match.obDetail.dataSituacao,
            'Valor Total OB': match.obDetail.valorTotal,
            'Recursos Federais': match.obDetail.recursosFederais,
            'Processo SEI': match.obDetail.processoSei,
            NFs: match.obDetail.nfs,
            Contrato: match.obDetail.contrato,
            ARP: match.obDetail.arp,
            'Vigência até': match.obDetail.vigenciaAte,
            Descrição: match.obDetail.descricao,
            'Motivo do cancelamento': match.obDetail.motivoCancelamento,
            'Unidade Gestora': match.obDetail.unidadeGestora,
          },
        });
      }
    }
  }

  let valorTotal = 0;
  let comCeCount = 0;
  let semCeCount = 0;
  let semNlCount = 0;
  let vinculoPorNomeCount = 0;
  let incompleteAOCount = 0;
  let encerradasCount = 0;
  let problemaBancoCount = 0;
  let staleQueueNlCount = 0;

  for (const it of items) {
    if (it.isEncerrada) {
      encerradasCount++;
    } else if (it.isProblemaBanco) {
      problemaBancoCount++;
    } else if (it.isStaleQueueNl) {
      staleQueueNlCount++;
    } else {
      valorTotal += it.valor || 0;
    }
    if (it.processoSei) processosSet.add(it.processoSei);
    if (it.competenciaLabel) competenciasSet.add(it.competenciaLabel);
    if (it.despesaCertificada) comCeCount++;
    else semCeCount++;
    if (it.semNl) semNlCount++;
    if (it.vinculoPorNome) vinculoPorNomeCount++;
    if (it.isIncompleteAO) incompleteAOCount++;
  }

  const matchedFiliais =
    matchedCnpj14Set.size > 1
      ? Array.from(matchedCnpj14Set)
          .sort()
          .map((d) => formatCpfCnpj(d))
      : [];

  return {
    supplierName: params.supplierName,
    cnpj: targetDoc.formatted || params.supplierCnpj || 'Sem CNPJ',
    cnpj14: targetDoc.digits,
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
    incompleteAOCount,
    encerradasCount,
    problemaBancoCount,
    pagoAguardandoPpCount,
    pagoAguardandoPpValue: Math.round(pagoAguardandoPpValue * 100) / 100,
    ppncAntigasCount,
    ppncAntigasValue: Math.round(ppncAntigasValue * 100) / 100,
    ppncSemDataCount,
    ppncSemDataValue: Math.round(ppncSemDataValue * 100) / 100,
    staleQueueNlCount,
    matchedFiliais,
    needsReimportForCeOrComp,
  };
}

/**
 * Agrupa documentos por CE (Despesa Certificada), Processo SEI ou Ordem Bancária (OB), somando sem duplicar.
 */
export function groupDossierItems(
  items: SupplierDossierItem[],
  groupBy: 'ce' | 'processo' | 'ob'
): SupplierDossierGroup[] {
  const map = new Map<string, SupplierDossierGroup>();

  for (const item of items) {
    let rawKey = '';
    let baseLabel = '';
    if (groupBy === 'ce') {
      rawKey = item.despesaCertificada || '__SEM_CE__';
      baseLabel = item.despesaCertificada || 'Sem Despesa Certificada (CE)';
    } else if (groupBy === 'processo') {
      rawKey = item.processoSei || '__SEM_PROCESSO__';
      baseLabel = item.processoSei || 'Sem Processo SEI';
    } else {
      rawKey = item.obNumero || '__SEM_OB__';
      baseLabel = item.obNumero || 'Sem Ordem Bancária (OB)';
    }

    let grp = map.get(rawKey);
    if (!grp) {
      grp = {
        groupKey: rawKey,
        groupLabel: baseLabel,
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

  return Array.from(map.values())
    .map((grp) => {
      if (groupBy === 'ob' && !grp.groupKey.startsWith('__SEM_') && grp.itemsCount > 1) {
        return {
          ...grp,
          groupLabel: `OB ${grp.groupKey} paga ${grp.itemsCount} PPs`,
        };
      }
      return grp;
    })
    .sort((a, b) => {
      const aEmpty = a.groupKey.startsWith('__SEM_');
      const bEmpty = b.groupKey.startsWith('__SEM_');
      if (aEmpty !== bEmpty) return aEmpty ? 1 : -1;
      return b.totalValue - a.totalValue;
    });
}

// ============================================================================
// EXPORTAÇÃO PARA EXCEL (.xlsx)
// ============================================================================

export async function exportSixMonthOverviewToExcel(
  overview: SixMonthOverviewResult,
  filteredRows?: SupplierSixMonthRow[]
): Promise<void> {
  const XLSX = await loadXlsx();
  const rowsToExport = filteredRows || overview.rows;
  const wb = XLSX.utils.book_new();

  const mainData = rowsToExport.map((r) => {
    const obj: Record<string, any> = {
      Fornecedor: r.supplierName,
      'CNPJ / CPF': r.cnpj,
      Categoria: r.categoryName,
      'Meta mensal (R$)': r.metaMensal !== null ? r.metaMensal : 'Sem meta',
      'Origem da meta': r.origemValor,
      'Situação no mês': r.statusMetaLabel,
    };
    for (const m of overview.months) {
      obj[m.shortLabel] = r.valoresPorMes[m.key] ?? 0;
    }
    obj['Média 6 meses fechados (R$)'] = r.media6Meses;
    obj['Esperado até hoje (R$)'] = r.esperadoAteHoje !== null ? r.esperadoAteHoje : 'Sem meta';
    obj['Falta para a meta (R$)'] = r.faltaMeta !== null ? r.faltaMeta : 'Sem meta';
    obj['% atingido'] =
      r.percentualAtingido !== null ? `${r.percentualAtingido.toFixed(1).replace('.', ',')}%` : 'Sem meta';
    if (r.semDataCount > 0) obj['Pagos sem data (R$)'] = r.semDataTotal;
    if (r.vinculoPorNome) obj['Observação'] = 'Identificado pelo nome';
    return obj;
  });

  const wsMain = XLSX.utils.json_to_sheet(mainData);
  XLSX.utils.book_append_sheet(wb, wsMain, 'Historico 6 Meses');

  const currentColLabel =
    overview.paymentBasis === 'pago_confirmado'
      ? 'OBs confirmadas no mês (R$)'
      : 'OBs emitidas no mês (R$)';
  const catData = overview.categoryTotals.map((g) => ({
    Categoria: g.categoryName,
    Fornecedores: g.fornecedoresCount,
    'Com meta': g.fornecedoresComMetaCount,
    'Soma das metas (R$)': g.somaMetas,
    [currentColLabel]: g.somaEnviadoMesAtual,
    'Falta para a meta (R$)': g.somaFalta,
    '% atingido':
      g.percentualMedio !== null ? `${g.percentualMedio.toFixed(1).replace('.', ',')}%` : 'Sem meta',
  }));
  const wsCats = XLSX.utils.json_to_sheet(catData);
  XLSX.utils.book_append_sheet(wb, wsCats, 'Totais por Categoria');

  const today = new Date().toISOString().slice(0, 10);
  const basisSlug = overview.paymentBasis === 'pago_confirmado' ? 'obs_confirmadas' : 'todas_emitidas';
  XLSX.writeFile(wb, `historico_6_meses_metas_${basisSlug}_${today}.xlsx`);
}

export async function exportDossierToExcel(
  dossier: SupplierDossierSummary,
  filteredItems?: SupplierDossierItem[]
): Promise<void> {
  const XLSX = await loadXlsx();
  const itemsToExport = filteredItems || dossier.items;
  const wb = XLSX.utils.book_new();

  const rows = itemsToExport.map((it) => ({
    Data: it.dateDisplay,
    'Documento (NL/PP/OB)': it.documentoPrincipal,
    NL: it.nlNumero || (it.semNl ? 'Sem NL' : ''),
    PP: it.ppNumero,
    OB: it.obNumero,
    'Situação': it.status,
    'Valor (R$)': it.valor,
    'Competência': it.competenciaLabel || it.competencia,
    'Processo SEI': it.processoSei,
    'Despesa Certificada (CE)': it.despesaCertificada,
    NF: it.nfs.join(', '),
    'Nota de empenho': it.notaEmpenho,
    Fonte: it.fonteRecurso,
    'Categorização': it.categorizacao,
    'Id. justificativa': it.idJustificativa,
    'Data aceite': it.dataAceite,
    'Data vencimento': it.dataVencimento,
    'Data pagamento': it.dataPagamento,
    Contrato: it.contrato || '',
    ARP: it.arp || '',
    'Vigência até': it.vigenciaAte || '',
    'Recursos Federais': it.recursosFederais || '',
    'Situação OB (SIGEF)': it.situacaoObSigla
      ? `${it.situacaoObSigla} — ${it.situacaoObTexto || ''}`.trim()
      : '',
    'Motivo cancelamento OB': it.motivoCancelamentoOb || '',
    'Descrição / Objeto': it.descricaoOb || '',
    Origem: it.origens.join(' | '),
    'Identificado pelo nome': it.vinculoPorNome ? 'Sim' : 'Não',
  }));

  const ws = XLSX.utils.json_to_sheet(rows);
  XLSX.utils.book_append_sheet(wb, ws, 'Documentos');

  const safeName = dossier.supplierName
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-zA-Z0-9]+/g, '_')
    .slice(0, 40);
  const today = new Date().toISOString().slice(0, 10);
  XLSX.writeFile(wb, `documentos_${safeName}_${today}.xlsx`);
}

export { formatBRL };
