/**
 * Motor de ingestão, persistência, sincronização compacta e enriquecimento das
 * extrações detalhadas de Ordens Bancárias (aba "OBs") e Preparações de Pagamento
 * (aba "PPs") do SIGEF (arquivos .xlsx/.xls multi-abas ou .csv mensais).
 *
 * IMPORTANTE:
 * - Mantém todas as regras financeiras existentes intactas: Base de PPs continua
 *   sendo a fonte autoritativa para situação das PPs e totais pagos/em andamento.
 * - Este módulo atua como camada incremental (multi-mês) de detalhamento:
 *   Processo SEI, NFs, Contrato, ARP, Vigência, Descrição/Objeto, Recursos Federais,
 *   Situação OB (CB, CM, C, ASS), Motivo do cancelamento, Data Lançamento, Data Situação,
 *   Unidade Gestora, Qtd PPs e detalhamento por PP (NL, NE, Fonte, Domicílio, etc.).
 */

import { parseCurrencyValue, parseFavorecidoField } from './excelParser';
import {
  formatSpreadsheetDate,
  normalizeCpfCnpj,
  normalizeNlCode,
  parseNfList,
} from './documentNormalization';
import { loadXlsx } from './lazyLibs';
import { parseDateToMonthInfo } from './ordemBancariaParser';
import { deleteKVFromDB, loadKVFromDB, saveKVToDB } from './storageService';
import { extractFullFonteRecurso, isValidSigefFonteCode } from './sigefUtils';
import { isImportIgnored } from './ignoredImportsService';

export const OB_DETALHE_KV_KEY = 'ob_detalhe_sigef_store_v1';
export const OB_DETALHE_CHANGED_EVENT = 'finance_ob_detalhe_sigef_changed';

const MONTH_ABBR_PT = [
  'Jan',
  'Fev',
  'Mar',
  'Abr',
  'Mai',
  'Jun',
  'Jul',
  'Ago',
  'Set',
  'Out',
  'Nov',
  'Dez',
] as const;

export interface ObDetalheSigefRecord {
  ob: string; // Ex.: 2026OB001251
  dataReferencia: string; // DD/MM/YYYY
  dataReferenciaIso: string; // YYYY-MM-DD
  mesAnoKey: string; // YYYY-MM
  mesAnoLabel: string; // Jan/2026
  dataLancamento: string; // DD/MM/YYYY
  situacao: string; // CB, CM, C, ASS, ...
  situacaoTexto: string; // Confirmada Banco, Confirmada Manual, Cancelada, Assinada dois Ordenadores
  dataSituacao: string; // DD/MM/YYYY
  valorTotal: number;
  unidadeGestora: string;
  recursosFederais: 'Sim' | 'Não' | '';
  processoSei: string;
  nfs: string;
  credorObservacao: string;
  arp: string;
  contrato: string;
  vigenciaAte: string;
  descricao: string;
  motivoCancelamento: string;
  qtdPps: number;
  emissaoRelatorio: string;
  emissaoTs: number;
  batchId: string;
}

export interface PpDetalheSigefRecord {
  key: string; // `${ob}|${pp}`
  ob: string;
  pp: string;
  tipo: string; // Despesa Empenhada, IRRF, ISS, Extra-Orçamentária, Outras Retenções, Repasse, INSS, GRU
  nl: string;
  ne: string;
  favorecido: string;
  cnpj: string;
  fonteRecurso: string;
  domicilioOrigem: string;
  domicilioDestino: string;
  valor: number;
  situacao: string;
  situacaoTexto: string;
  dataReferencia: string;
  processoSei: string;
  nfs: string;
  descricao: string;
  emissaoTs: number;
  batchId: string;
}

export interface ObDetalheImportBatch {
  id: string;
  fileName: string;
  importedAt: string;
  emissaoRelatorio: string;
  months: string[]; // ['2026-01']
  minDateBr?: string;
  maxDateBr?: string;
  obCount: number;
  ppCount: number;
  hasPpsSheet: boolean;
  totalValorObs: number;
}

export interface ObDetalheSigefStore {
  version: 1;
  updatedAt: string;
  batches: ObDetalheImportBatch[];
  obs: ObDetalheSigefRecord[];
  pps: PpDetalheSigefRecord[];
}

export interface ObDetalheLookupIndex {
  byOb: Map<string, ObDetalheSigefRecord>;
  byPp: Map<string, PpDetalheSigefRecord>;
  ppsByOb: Map<string, PpDetalheSigefRecord[]>;
}

export interface ResolvedObDetalheMatch {
  obDetail?: ObDetalheSigefRecord;
  ppDetail?: PpDetalheSigefRecord;
  processoSei: string;
  nfs: string;
  contrato: string;
  arp: string;
  vigenciaAte: string;
  descricao: string;
  recursosFederais: 'Sim' | 'Não' | '';
  situacaoOb: string;
  situacaoObTexto: string;
  dataLancamento: string;
  dataSituacao: string;
  motivoCancelamento: string;
  qtdPps: number;
  unidadeGestora: string;
  nl: string;
  ne: string;
  fonteRecurso: string;
}

export interface ObDetalheSummaryStats {
  totalObs: number;
  totalPps: number;
  totalValorObs: number;
  bySituacao: {
    CB: { count: number; valor: number };
    CM: { count: number; valor: number };
    C: { count: number; valor: number; comMotivo: number };
    ASS: { count: number; valor: number };
    outros: { count: number; valor: number };
  };
  recursosFederais: { count: number; valor: number };
  recursosEstaduais: { count: number; valor: number };
  comProcessoSei: number;
  comNfs: number;
  comContrato: number;
  comArp: number;
  comVigencia: number;
  comDescricao: number;
  months: Array<{ key: string; label: string; obCount: number; valor: number }>;
  batchesCount: number;
  minDateBr: string;
  maxDateBr: string;
  latestEmissaoRelatorio: string;
}

export interface SupplierContractSummary {
  key: string;
  tipo: 'Contrato' | 'ARP';
  numero: string;
  vigenciaAte: string;
  isVencido: boolean;
  obCount: number;
  totalValor: number;
  processosSei: string[];
}

export interface ObDetalheImportResult {
  batch: ObDetalheImportBatch;
  addedObs: number;
  updatedObs: number;
  finalizadasMantidas: number;
  addedPps: number;
  updatedPps: number;
  store: ObDetalheSigefStore;
}

/* -------------------------------------------------------------------------- */
/* Normalização de códigos, cabeçalhos, datas e texto                         */
/* -------------------------------------------------------------------------- */

function stripAccentsLower(raw: unknown): string {
  return String(raw ?? '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
}

function cleanText(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  const s = String(raw).replace(/\u00A0/g, ' ').replace(/\r\n/g, '\n').trim();
  if (!s || s === '-' || s === '--' || /^n\/?i$/i.test(s)) return '';
  return s;
}

export function normalizeObCode(raw: unknown): string {
  const s = cleanText(raw).toUpperCase();
  if (!s) return '';
  const compact = s.replace(/[\s.\-/]/g, '');
  const m = compact.match(/\d{4}OB\d+/);
  return m ? m[0] : compact;
}

export function normalizePpCode(raw: unknown): string {
  const s = cleanText(raw).toUpperCase();
  if (!s) return '';
  const compact = s.replace(/[\s.\-/]/g, '');
  const m = compact.match(/\d{4}PP\d+/);
  return m ? m[0] : compact;
}

function normalizeNeCode(raw: unknown): string {
  const s = cleanText(raw).toUpperCase();
  if (!s) return '';
  const compact = s.replace(/[\s.\-/]/g, '');
  const m = compact.match(/\d{4}NE\d+/);
  return m ? m[0] : s;
}

export function formatMonthKeyShort(monthKey: string): string {
  const m = String(monthKey || '').match(/^(\d{4})-(\d{2})$/);
  if (!m) return monthKey || 'Sem Data';
  const idx = parseInt(m[2], 10) - 1;
  if (idx < 0 || idx > 11) return monthKey;
  return `${MONTH_ABBR_PT[idx]}/${m[1]}`;
}

export function parseEmissaoTimestamp(raw: unknown): number {
  const s = cleanText(raw);
  if (!s) return 0;
  // Formato típico SIGEF: "16/12/2026 às 08:39" ou "16/12/2026 08:39:12"
  const br = s.match(/(\d{1,2})\/(\d{1,2})\/(\d{4})(?:[^\d]*(\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (br) {
    const dd = parseInt(br[1], 10);
    const mm = parseInt(br[2], 10);
    const yyyy = parseInt(br[3], 10);
    const hh = br[4] ? parseInt(br[4], 10) : 0;
    const min = br[5] ? parseInt(br[5], 10) : 0;
    const ss = br[6] ? parseInt(br[6], 10) : 0;
    return Date.UTC(yyyy, mm - 1, dd, hh, min, ss);
  }
  const iso = s.match(/(\d{4})-(\d{2})-(\d{2})(?:[T\s](\d{2}):(\d{2})(?::(\d{2}))?)?/);
  if (iso) {
    return Date.UTC(
      parseInt(iso[1], 10),
      parseInt(iso[2], 10) - 1,
      parseInt(iso[3], 10),
      iso[4] ? parseInt(iso[4], 10) : 0,
      iso[5] ? parseInt(iso[5], 10) : 0,
      iso[6] ? parseInt(iso[6], 10) : 0
    );
  }
  return 0;
}

function normalizeRecursosFederais(raw: unknown): 'Sim' | 'Não' | '' {
  const norm = stripAccentsLower(raw);
  if (!norm) return '';
  if (norm === 'sim' || norm === 's' || norm === 'true' || norm === '1' || norm === 'federal') {
    return 'Sim';
  }
  if (norm === 'nao' || norm === 'n' || norm === 'false' || norm === '0' || norm === 'estadual') {
    return 'Não';
  }
  return '';
}

function normalizeSituacaoCode(raw: unknown, textoFallback?: string): string {
  const code = cleanText(raw).toUpperCase();
  if (code) return code;
  const txt = stripAccentsLower(textoFallback);
  if (!txt) return '';
  if (txt.includes('confirmada banco')) return 'CB';
  if (txt.includes('confirmada manual')) return 'CM';
  if (txt.includes('cancelad')) return 'C';
  if (txt.includes('assinada')) return 'ASS';
  return '';
}

export const FINAL_OB_SITUACOES = new Set(['CB', 'CM', 'C']);

/**
 * Situações finais de OB (CB, CM, C): uma vez gravadas, não mudam e jamais são
 * sobrescritas em novas importações. Demais situações (ASS, AO, EI, EN, etc.)
 * são provisórias e podem ser atualizadas por relatórios mais recentes.
 */
export function isFinalObSituacao(situacao: string | null | undefined): boolean {
  return FINAL_OB_SITUACOES.has(String(situacao || '').trim().toUpperCase());
}

/**
 * Identifica tipos de PP correspondentes a retenções ou repasses/extra-orçamentárias
 * para agrupamento recolhido na Consulta de OBs.
 */
export function isRetencaoOuRepassePp(tipo: string | null | undefined): boolean {
  const norm = stripAccentsLower(tipo);
  if (!norm) return false;
  return (
    norm === 'irrf' ||
    norm === 'iss' ||
    norm === 'inss' ||
    norm === 'gru' ||
    norm.includes('retenc') ||
    norm.includes('extra-orcament') ||
    norm.includes('extra orcament') ||
    norm.includes('extraorcament') ||
    norm.includes('repasse')
  );
}

export function formatObPeriodLabel(minDateBr: string, maxDateBr: string): string {
  const min = cleanText(minDateBr);
  const max = cleanText(maxDateBr);
  if (!min && !max) return '';
  if (!max || min === max) return min;
  if (!min) return max;
  const mMin = min.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  const mMax = max.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (mMin && mMax && mMin[3] === mMax[3]) {
    return `${mMin[1]}/${mMin[2]} a ${mMax[1]}/${mMax[2]}/${mMax[3]}`;
  }
  return `${min} a ${max}`;
}

export function formatEmissaoShort(emissaoRelatorio: string): string {
  const s = cleanText(emissaoRelatorio);
  if (!s) return '';
  const br = s.match(/(\d{1,2})\/(\d{1,2})\/(\d{4})(?:[^\d]*(\d{1,2}):(\d{2}))?/);
  if (br) {
    const dd = br[1].padStart(2, '0');
    const mm = br[2].padStart(2, '0');
    const time = br[4] && br[5] ? ` ${br[4].padStart(2, '0')}:${br[5]}` : '';
    return `${dd}/${mm}${time}`;
  }
  return s;
}

function defaultSituacaoTexto(code: string, rawTexto: string): string {
  if (rawTexto) return rawTexto;
  switch (code.toUpperCase()) {
    case 'CB':
      return 'Confirmada Banco';
    case 'CM':
      return 'Confirmada Manual';
    case 'C':
      return 'Cancelada';
    case 'ASS':
      return 'Assinada dois Ordenadores';
    case 'AO':
      return 'Aguardando Ordem / Assinada Ordenador';
    default:
      return code;
  }
}

export function isVigenciaExpired(vigenciaBr: string, referenceDate = new Date()): boolean {
  const s = cleanText(vigenciaBr);
  const m = s.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (!m) return false;
  const dd = parseInt(m[1], 10);
  const mm = parseInt(m[2], 10);
  const yyyy = parseInt(m[3], 10);
  const vigMs = Date.UTC(yyyy, mm - 1, dd);
  const todayMs = Date.UTC(
    referenceDate.getUTCFullYear(),
    referenceDate.getUTCMonth(),
    referenceDate.getUTCDate()
  );
  return vigMs < todayMs;
}

/* -------------------------------------------------------------------------- */
/* Parser RFC-4180 para CSV em UTF-8 (com fallback Windows-1252)              */
/* Evita corrupção de acentos e valores monetários BR pelo SheetJS em CSV.    */
/* -------------------------------------------------------------------------- */

function detectCsvDelimiter(firstLine: string): ',' | ';' {
  let inQuotes = false;
  let commas = 0;
  let semicolons = 0;
  for (let i = 0; i < firstLine.length; i++) {
    const ch = firstLine[i];
    if (ch === '"') {
      inQuotes = !inQuotes;
    } else if (!inQuotes) {
      if (ch === ',') commas++;
      else if (ch === ';') semicolons++;
    }
  }
  return semicolons > commas ? ';' : ',';
}

export function parseCsvText(rawText: string): string[][] {
  if (!rawText) return [];
  const text = rawText.charCodeAt(0) === 0xfeff ? rawText.slice(1) : rawText;
  const firstNewline = text.indexOf('\n');
  const firstLine = firstNewline >= 0 ? text.slice(0, firstNewline) : text;
  const delimiter = detectCsvDelimiter(firstLine);

  const rows: string[][] = [];
  let currentRow: string[] = [];
  let field = '';
  let inQuotes = false;

  for (let i = 0; i < text.length; i++) {
    const ch = text[i];

    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
      continue;
    }

    if (ch === '"') {
      inQuotes = true;
    } else if (ch === delimiter) {
      currentRow.push(field);
      field = '';
    } else if (ch === '\r') {
      if (text[i + 1] === '\n') i++;
      currentRow.push(field);
      rows.push(currentRow);
      currentRow = [];
      field = '';
    } else if (ch === '\n') {
      currentRow.push(field);
      rows.push(currentRow);
      currentRow = [];
      field = '';
    } else {
      field += ch;
    }
  }

  if (field.length > 0 || currentRow.length > 0) {
    currentRow.push(field);
    rows.push(currentRow);
  }

  return rows.filter((r) => r.some((cell) => cell.trim() !== ''));
}

function decodeTextBuffer(buffer: ArrayBuffer): string {
  const bytes = new Uint8Array(buffer);
  let utf8 = new TextDecoder('utf-8', { fatal: false }).decode(bytes);
  // Se aparecer caractere de substituição (\uFFFD), tenta decodificar como Windows-1252 (Latin-1 BR)
  if (utf8.includes('\uFFFD')) {
    try {
      utf8 = new TextDecoder('windows-1252').decode(bytes);
    } catch {
      // mantém utf8
    }
  }
  return utf8;
}

function isBinarySpreadsheetBuffer(buffer: ArrayBuffer, fileName: string): boolean {
  const bytes = new Uint8Array(buffer.slice(0, 8));
  // ZIP (.xlsx / .xlsm) começa com PK\x03\x04
  if (bytes.length >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04) {
    return true;
  }
  // OLE2 (.xls) começa com D0 CF 11 E0
  if (bytes.length >= 4 && bytes[0] === 0xd0 && bytes[1] === 0xcf && bytes[2] === 0x11 && bytes[3] === 0xe0) {
    return true;
  }
  return /\.(xlsx|xlsm|xls|xlsb)$/i.test(fileName || '');
}

/* -------------------------------------------------------------------------- */
/* Detecção de esquema Detalhe de OBs / PPs (SIGEF)                           */
/* -------------------------------------------------------------------------- */

export function isDetalheObSigefHeaders(headers: string[]): boolean {
  if (!Array.isArray(headers) || headers.length < 5) return false;
  const norms = headers.map(stripAccentsLower);
  const hasOb = norms.some((h) => h === 'ob' || h === 'numero da ob' || h === 'numero ob' || h === 'ordem bancaria');
  if (!hasOb) return false;

  let signals = 0;
  if (norms.some((h) => h.includes('recursos federais'))) signals += 2;
  if (norms.some((h) => h.includes('situacao (texto)') || h === 'situacao texto')) signals += 2;
  if (norms.some((h) => h.includes('motivo do cancelamento') || h.includes('motivo cancelamento'))) signals += 2;
  if (norms.some((h) => h.includes('qtd pps') || h.includes('qtd de pps') || h.includes('quantidade pps'))) signals += 2;
  if (norms.some((h) => h.includes('credor (texto da observacao)') || h.includes('credor observacao'))) signals += 2;
  if (norms.some((h) => h.includes('processo sei'))) signals += 1;
  if (norms.some((h) => h === 'nfs' || h === 'nf' || h.includes('notas fiscais'))) signals += 1;
  if (norms.some((h) => h === 'contrato' || h === 'arp' || h.includes('vigencia'))) signals += 1;
  if (norms.some((h) => h.includes('emissao do relatorio'))) signals += 1;
  if (norms.some((h) => h.includes('data da situacao') || h.includes('data lancamento'))) signals += 1;

  return signals >= 3;
}

function isPpsSheetHeaders(headers: string[]): boolean {
  if (!Array.isArray(headers) || headers.length < 3) return false;
  const norms = headers.map(stripAccentsLower);
  const hasPp = norms.some((h) => h === 'pp' || h.includes('preparacao') || h.includes('numero pp') || h.includes('num pp'));
  const hasObOrNl = norms.some(
    (h) =>
      h === 'ob' ||
      h.includes('ordem bancaria') ||
      h === 'nl' ||
      h.includes('nota de lancamento') ||
      h.includes('valor')
  );
  return hasPp && hasObOrNl;
}

/**
 * Inspeciona rapidamente um arquivo antes do pipeline genérico para saber se trata
 * de uma extração detalhada de OBs/PPs do SIGEF (`.xlsx` com abas `OBs`/`PPs` ou `.csv`).
 */
export async function detectDetalheObSigefFile(file: File): Promise<boolean> {
  if (!file) return false;
  try {
    const buffer = await file.arrayBuffer();
    if (!isBinarySpreadsheetBuffer(buffer, file.name)) {
      // Leitura leve apenas dos primeiros 16 KB do texto para checar o cabeçalho
      const slice = buffer.slice(0, 16384);
      const text = decodeTextBuffer(slice);
      const rows = parseCsvText(text);
      for (let i = 0; i < Math.min(rows.length, 5); i++) {
        if (isDetalheObSigefHeaders(rows[i])) return true;
      }
      return false;
    }

    const XLSX = await loadXlsx();
    const workbook = XLSX.read(new Uint8Array(buffer), {
      type: 'array',
      sheetRows: 6,
      cellDates: false,
    });
    const sheetNames = workbook.SheetNames || [];
    const hasObsTab = sheetNames.some((n) => stripAccentsLower(n) === 'obs');
    const hasPpsTab = sheetNames.some((n) => stripAccentsLower(n) === 'pps');

    // Planilha com abas exatamente "OBs" e "PPs" (padrão confirmado pelo usuário)
    if (hasObsTab && hasPpsTab) {
      return true;
    }

    for (const name of sheetNames) {
      if (stripAccentsLower(name) === 'resumo') continue;
      const ws = workbook.Sheets[name];
      if (!ws) continue;
      const matrix = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1, defval: '' });
      for (let i = 0; i < Math.min(matrix.length, 5); i++) {
        const row = Array.isArray(matrix[i]) ? matrix[i].map((c) => String(c ?? '').trim()) : [];
        if (isDetalheObSigefHeaders(row)) return true;
      }
    }
    return false;
  } catch {
    return false;
  }
}

/* -------------------------------------------------------------------------- */
/* Mapeamento de linhas das abas "OBs" e "PPs"                                */
/* -------------------------------------------------------------------------- */

function findHeaderRowIndex(matrix: any[][], predicate: (headers: string[]) => boolean): number {
  const limit = Math.min(matrix.length, 10);
  for (let i = 0; i < limit; i++) {
    const row = Array.isArray(matrix[i]) ? matrix[i].map((c) => String(c ?? '').trim()) : [];
    if (predicate(row)) return i;
  }
  return -1;
}

function findColumnIndex(normHeaders: string[], matchers: Array<(h: string) => boolean>): number {
  for (const matcher of matchers) {
    const idx = normHeaders.findIndex((h) => h && matcher(h));
    if (idx >= 0) return idx;
  }
  return -1;
}

function parseObsMatrix(
  matrix: any[][],
  batchId: string
): { obs: ObDetalheSigefRecord[]; emissaoRelatorio: string } {
  const headerIdx = findHeaderRowIndex(matrix, isDetalheObSigefHeaders);
  if (headerIdx < 0) return { obs: [], emissaoRelatorio: '' };

  const rawHeaders = matrix[headerIdx].map((c) => String(c ?? '').trim());
  const normHeaders = rawHeaders.map(stripAccentsLower);

  const col = {
    ob: findColumnIndex(normHeaders, [
      (h) => h === 'ob',
      (h) => h === 'numero ob' || h === 'numero da ob' || h === 'ordem bancaria',
      (h) => /\bob\b/.test(h) && !h.includes('observ'),
    ]),
    dataReferencia: findColumnIndex(normHeaders, [
      (h) => h === 'data referencia' || h === 'data de referencia',
      (h) => h.includes('data ref'),
    ]),
    dataLancamento: findColumnIndex(normHeaders, [
      (h) => h === 'data lancamento' || h === 'data de lancamento',
      (h) => h.includes('lancamento'),
    ]),
    situacao: findColumnIndex(normHeaders, [
      (h) => h === 'situacao' || h === 'sigla situacao',
      (h) => h.includes('situacao') && !h.includes('texto') && !h.includes('data'),
    ]),
    situacaoTexto: findColumnIndex(normHeaders, [
      (h) => h === 'situacao (texto)' || h === 'situacao texto',
      (h) => h.includes('situacao') && h.includes('texto'),
    ]),
    dataSituacao: findColumnIndex(normHeaders, [
      (h) => h === 'data da situacao' || h === 'data situacao',
      (h) => h.includes('data') && h.includes('situacao'),
    ]),
    valorTotal: findColumnIndex(normHeaders, [
      (h) => h === 'valor total' || h === 'valor da ob',
      (h) => h.includes('valor'),
    ]),
    unidadeGestora: findColumnIndex(normHeaders, [
      (h) => h === 'unidade gestora' || h === 'ug',
      (h) => h.includes('unidade gestora'),
    ]),
    recursosFederais: findColumnIndex(normHeaders, [
      (h) => h.includes('recursos federais') || h.includes('recurso federal'),
    ]),
    processoSei: findColumnIndex(normHeaders, [
      (h) => h === 'processo sei' || h === 'processos sei',
      (h) => h.includes('processo') && h.includes('sei'),
      (h) => h === 'processo',
    ]),
    nfs: findColumnIndex(normHeaders, [
      (h) => h === 'nfs' || h === 'nf' || h === 'nota fiscal' || h === 'notas fiscais',
      (h) => h.includes('nota') && h.includes('fiscal'),
    ]),
    credorObservacao: findColumnIndex(normHeaders, [
      (h) => h.includes('credor (texto') || h.includes('credor observacao'),
      (h) => h.includes('credor') || h.includes('favorecido') || h.includes('fornecedor'),
    ]),
    arp: findColumnIndex(normHeaders, [(h) => h === 'arp' || h.includes('ata de registro')]),
    contrato: findColumnIndex(normHeaders, [
      (h) => h === 'contrato' || h === 'numero contrato' || h === 'no contrato',
      (h) => h.includes('contrato'),
    ]),
    vigenciaAte: findColumnIndex(normHeaders, [
      (h) => h.includes('vigencia'),
    ]),
    descricao: findColumnIndex(normHeaders, [
      (h) => h === 'descricao' || h === 'objeto' || h === 'observacao' || h === 'historico',
      (h) => h.includes('descricao'),
    ]),
    motivoCancelamento: findColumnIndex(normHeaders, [
      (h) => h.includes('motivo') && h.includes('cancel'),
      (h) => h.includes('cancelamento'),
    ]),
    qtdPps: findColumnIndex(normHeaders, [
      (h) => h.includes('qtd') && h.includes('pp'),
      (h) => h.includes('quantidade') && h.includes('pp'),
    ]),
    emissaoRelatorio: findColumnIndex(normHeaders, [
      (h) => h.includes('emissao') && h.includes('relatorio'),
      (h) => h === 'emissao',
    ]),
  };

  const obs: ObDetalheSigefRecord[] = [];
  let latestEmissao = '';
  let latestEmissaoTs = 0;

  for (let i = headerIdx + 1; i < matrix.length; i++) {
    const row = matrix[i];
    if (!Array.isArray(row)) continue;

    const ob = col.ob >= 0 ? normalizeObCode(row[col.ob]) : '';
    if (!ob || !/\d{4}OB\d+/.test(ob)) continue;

    const rawDataRef = col.dataReferencia >= 0 ? row[col.dataReferencia] : '';
    const dateInfo = parseDateToMonthInfo(rawDataRef);
    const dataReferencia = formatSpreadsheetDate(rawDataRef) || cleanText(rawDataRef);
    const dataReferenciaIso = dateInfo.dateIso || '';
    const mesAnoKey = dateInfo.mesAnoKey || (dataReferenciaIso ? dataReferenciaIso.slice(0, 7) : '');
    const mesAnoLabel = formatMonthKeyShort(mesAnoKey);

    const dataLancamento = col.dataLancamento >= 0 ? formatSpreadsheetDate(row[col.dataLancamento]) : '';
    const situacaoTextoRaw = col.situacaoTexto >= 0 ? cleanText(row[col.situacaoTexto]) : '';
    const situacao = normalizeSituacaoCode(col.situacao >= 0 ? row[col.situacao] : '', situacaoTextoRaw);
    const situacaoTexto = defaultSituacaoTexto(situacao, situacaoTextoRaw);
    const dataSituacao = col.dataSituacao >= 0 ? formatSpreadsheetDate(row[col.dataSituacao]) : '';

    const rawValor = col.valorTotal >= 0 ? row[col.valorTotal] : 0;
    const valorTotal = typeof rawValor === 'number' ? rawValor : parseCurrencyValue(rawValor);

    const unidadeGestora = col.unidadeGestora >= 0 ? cleanText(row[col.unidadeGestora]) : '';
    const recursosFederais = normalizeRecursosFederais(col.recursosFederais >= 0 ? row[col.recursosFederais] : '');
    const processoSei = col.processoSei >= 0 ? cleanText(row[col.processoSei]) : '';
    const nfs = col.nfs >= 0 ? cleanText(row[col.nfs]) : '';
    const credorObservacao = col.credorObservacao >= 0 ? cleanText(row[col.credorObservacao]) : '';
    const arp = col.arp >= 0 ? cleanText(row[col.arp]) : '';
    const contrato = col.contrato >= 0 ? cleanText(row[col.contrato]) : '';
    const vigenciaAte = col.vigenciaAte >= 0 ? formatSpreadsheetDate(row[col.vigenciaAte]) : '';
    const descricao = col.descricao >= 0 ? cleanText(row[col.descricao]) : '';
    const motivoCancelamento = col.motivoCancelamento >= 0 ? cleanText(row[col.motivoCancelamento]) : '';

    const rawQtd = col.qtdPps >= 0 ? row[col.qtdPps] : 0;
    const qtdParsed = typeof rawQtd === 'number' ? Math.round(rawQtd) : parseInt(String(rawQtd ?? '').replace(/\D/g, ''), 10);
    const qtdPps = Number.isFinite(qtdParsed) && qtdParsed >= 0 ? qtdParsed : 0;

    const emissaoRelatorio = col.emissaoRelatorio >= 0 ? cleanText(row[col.emissaoRelatorio]) : '';
    const emissaoTs = parseEmissaoTimestamp(emissaoRelatorio);
    if (emissaoTs > latestEmissaoTs) {
      latestEmissaoTs = emissaoTs;
      latestEmissao = emissaoRelatorio;
    } else if (!latestEmissao && emissaoRelatorio) {
      latestEmissao = emissaoRelatorio;
    }

    obs.push({
      ob,
      dataReferencia,
      dataReferenciaIso,
      mesAnoKey,
      mesAnoLabel,
      dataLancamento,
      situacao,
      situacaoTexto,
      dataSituacao,
      valorTotal: Number.isFinite(valorTotal) ? Math.round(valorTotal * 100) / 100 : 0,
      unidadeGestora,
      recursosFederais,
      processoSei,
      nfs,
      credorObservacao,
      arp,
      contrato,
      vigenciaAte,
      descricao,
      motivoCancelamento,
      qtdPps,
      emissaoRelatorio,
      emissaoTs,
      batchId,
    });
  }

  return { obs, emissaoRelatorio: latestEmissao };
}

function parsePpsMatrix(
  matrix: any[][],
  batchId: string,
  fallbackEmissaoTs: number
): PpDetalheSigefRecord[] {
  const headerIdx = findHeaderRowIndex(matrix, isPpsSheetHeaders);
  if (headerIdx < 0) return [];

  const rawHeaders = matrix[headerIdx].map((c) => String(c ?? '').trim());
  const normHeaders = rawHeaders.map(stripAccentsLower);

  const col = {
    ob: findColumnIndex(normHeaders, [
      (h) => h === 'ob' || h === 'numero ob' || h === 'numero da ob' || h === 'ordem bancaria',
      (h) => /\bob\b/.test(h) && !h.includes('observ'),
    ]),
    pp: findColumnIndex(normHeaders, [
      (h) => h === 'pp' || h === 'numero pp' || h === 'numero da pp' || h === 'preparacao pagamento' || h === 'preparacao de pagamento',
      (h) => h.includes('preparacao') || /\bpp\b/.test(h),
    ]),
    tipo: findColumnIndex(normHeaders, [
      (h) => h === 'tipo' || h === 'tipo pp' || h === 'tipo da pp' || h === 'tipo de pp',
      (h) => h.includes('tipo') && !h.includes('conta') && !h.includes('doc'),
    ]),
    nl: findColumnIndex(normHeaders, [
      (h) => h === 'nl' || h === 'nota de lancamento' || h === 'nota lancamento' || h === 'liquidacao',
      (h) => h.includes('nota') && h.includes('lancamento'),
    ]),
    ne: findColumnIndex(normHeaders, [
      (h) => h === 'ne' || h === 'nota de empenho' || h === 'nota empenho' || h === 'empenho',
      (h) => h.includes('empenho'),
    ]),
    favorecido: findColumnIndex(normHeaders, [
      (h) => h === 'favorecido' || h === 'credor' || h === 'fornecedor' || h === 'nome credor' || h === 'nome favorecido',
      (h) => h.includes('favorecido') || h.includes('credor') || h.includes('fornecedor'),
    ]),
    cnpj: findColumnIndex(normHeaders, [
      (h) => h === 'cnpj' || h === 'cpf/cnpj' || h === 'cnpj/cpf' || h === 'documento credor',
      (h) => h.includes('cnpj') || h.includes('cpf'),
    ]),
    fonteRecurso: findColumnIndex(normHeaders, [
      (h) => h === 'fonte' || h === 'fonte recurso' || h === 'fonte de recurso' || h === 'fonte de recursos',
      (h) => h.includes('fonte'),
    ]),
    domicilioOrigem: findColumnIndex(normHeaders, [
      (h) => h.includes('domicilio') && h.includes('origem'),
      (h) => h.includes('conta') && h.includes('origem'),
    ]),
    domicilioDestino: findColumnIndex(normHeaders, [
      (h) => h.includes('domicilio') && h.includes('destino'),
      (h) => h.includes('conta') && h.includes('destino'),
    ]),
    valor: findColumnIndex(normHeaders, [
      (h) => h === 'valor' || h === 'valor pp' || h === 'valor da pp' || h === 'valor liquido',
      (h) => h.includes('valor'),
    ]),
    situacao: findColumnIndex(normHeaders, [
      (h) => h === 'situacao' || h === 'situacao pp' || h === 'status',
      (h) => h.includes('situacao') && !h.includes('texto') && !h.includes('data'),
    ]),
    situacaoTexto: findColumnIndex(normHeaders, [
      (h) => h.includes('situacao') && h.includes('texto'),
    ]),
    dataReferencia: findColumnIndex(normHeaders, [
      (h) => h === 'data referencia' || h === 'data' || h === 'data pp' || h === 'data pagamento',
      (h) => h.includes('data'),
    ]),
    processoSei: findColumnIndex(normHeaders, [
      (h) => h.includes('processo') && h.includes('sei'),
      (h) => h === 'processo',
    ]),
    nfs: findColumnIndex(normHeaders, [
      (h) => h === 'nfs' || h === 'nf' || h.includes('nota fiscal'),
    ]),
    descricao: findColumnIndex(normHeaders, [
      (h) => h === 'descricao' || h === 'historico' || h === 'observacao',
    ]),
    emissaoRelatorio: findColumnIndex(normHeaders, [
      (h) => h.includes('emissao') && h.includes('relatorio'),
    ]),
  };

  const pps: PpDetalheSigefRecord[] = [];
  for (let i = headerIdx + 1; i < matrix.length; i++) {
    const row = matrix[i];
    if (!Array.isArray(row)) continue;

    const pp = col.pp >= 0 ? normalizePpCode(row[col.pp]) : '';
    const ob = col.ob >= 0 ? normalizeObCode(row[col.ob]) : '';
    if (!pp && !ob) continue;

    const rawFav = col.favorecido >= 0 ? cleanText(row[col.favorecido]) : '';
    const parsedFav = parseFavorecidoField(rawFav);
    const rawCnpj = col.cnpj >= 0 ? cleanText(row[col.cnpj]) : '';
    const normDoc = normalizeCpfCnpj(rawCnpj || parsedFav.cnpj || rawFav);
    const cnpj = normDoc.formatted || rawCnpj || parsedFav.cnpj || '';
    const favorecido = parsedFav.name || rawFav;

    const rawFonte = col.fonteRecurso >= 0 ? cleanText(row[col.fonteRecurso]) : '';
    const fonteRecurso =
      extractFullFonteRecurso(rawFonte) || (isValidSigefFonteCode(rawFonte) ? rawFonte : rawFonte);

    const rawVal = col.valor >= 0 ? row[col.valor] : 0;
    const valor = typeof rawVal === 'number' ? rawVal : parseCurrencyValue(rawVal);

    const situacaoTextoRaw = col.situacaoTexto >= 0 ? cleanText(row[col.situacaoTexto]) : '';
    const situacao = normalizeSituacaoCode(col.situacao >= 0 ? row[col.situacao] : '', situacaoTextoRaw);
    const situacaoTexto = defaultSituacaoTexto(situacao, situacaoTextoRaw);

    const emissaoRaw = col.emissaoRelatorio >= 0 ? cleanText(row[col.emissaoRelatorio]) : '';
    const emissaoTs = parseEmissaoTimestamp(emissaoRaw) || fallbackEmissaoTs;

    pps.push({
      key: `${ob}|${pp}`,
      ob,
      pp,
      tipo: col.tipo >= 0 ? cleanText(row[col.tipo]) : '',
      nl: col.nl >= 0 ? normalizeNlCode(row[col.nl]) || cleanText(row[col.nl]) : '',
      ne: col.ne >= 0 ? normalizeNeCode(row[col.ne]) : '',
      favorecido,
      cnpj,
      fonteRecurso,
      domicilioOrigem: col.domicilioOrigem >= 0 ? cleanText(row[col.domicilioOrigem]) : '',
      domicilioDestino: col.domicilioDestino >= 0 ? cleanText(row[col.domicilioDestino]) : '',
      valor: Number.isFinite(valor) ? Math.round(valor * 100) / 100 : 0,
      situacao,
      situacaoTexto,
      dataReferencia: col.dataReferencia >= 0 ? formatSpreadsheetDate(row[col.dataReferencia]) : '',
      processoSei: col.processoSei >= 0 ? cleanText(row[col.processoSei]) : '',
      nfs: col.nfs >= 0 ? cleanText(row[col.nfs]) : '',
      descricao: col.descricao >= 0 ? cleanText(row[col.descricao]) : '',
      emissaoTs,
      batchId,
    });
  }

  return pps;
}

export async function parseDetalheObSigefBuffer(
  buffer: ArrayBuffer,
  fileName: string
): Promise<{ batch: ObDetalheImportBatch; obs: ObDetalheSigefRecord[]; pps: PpDetalheSigefRecord[] }> {
  const batchId = `obdet_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
  let obs: ObDetalheSigefRecord[] = [];
  let pps: PpDetalheSigefRecord[] = [];
  let emissaoRelatorio = '';
  let hasPpsSheet = false;

  if (!isBinarySpreadsheetBuffer(buffer, fileName)) {
    const text = decodeTextBuffer(buffer);
    const matrix = parseCsvText(text);
    const parsedObs = parseObsMatrix(matrix, batchId);
    obs = parsedObs.obs;
    emissaoRelatorio = parsedObs.emissaoRelatorio;
  } else {
    const XLSX = await loadXlsx();
    const workbook = XLSX.read(new Uint8Array(buffer), {
      type: 'array',
      cellDates: false,
    });
    const sheetNames = (workbook.SheetNames || []).filter((n) => stripAccentsLower(n) !== 'resumo');

    // 1. Localiza aba "OBs" (prioriza nome exato "OBs", depois esquema de cabeçalho; ignora aba "Resumo")
    const obsSheetName =
      sheetNames.find((n) => stripAccentsLower(n) === 'obs') ||
      sheetNames.find((n) => {
        const ws = workbook.Sheets[n];
        if (!ws) return false;
        const sample = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1, defval: '', range: 0 });
        return findHeaderRowIndex(sample.slice(0, 10), isDetalheObSigefHeaders) >= 0;
      });

    if (obsSheetName && workbook.Sheets[obsSheetName]) {
      const matrix = XLSX.utils.sheet_to_json<any[]>(workbook.Sheets[obsSheetName], {
        header: 1,
        defval: '',
        raw: true,
      });
      const parsedObs = parseObsMatrix(matrix, batchId);
      obs = parsedObs.obs;
      emissaoRelatorio = parsedObs.emissaoRelatorio;
    }

    const fallbackEmissaoTs = parseEmissaoTimestamp(emissaoRelatorio);

    // 2. Localiza aba "PPs" (prioriza nome exato "PPs", depois outra aba com cabeçalho de PP; ignora aba "Resumo")
    const ppsSheetName =
      sheetNames.find((n) => stripAccentsLower(n) === 'pps' && n !== obsSheetName) ||
      sheetNames.find((n) => {
        if (n === obsSheetName) return false;
        const ws = workbook.Sheets[n];
        if (!ws) return false;
        const sample = XLSX.utils.sheet_to_json<any[]>(ws, { header: 1, defval: '', range: 0 });
        return findHeaderRowIndex(sample.slice(0, 10), isPpsSheetHeaders) >= 0;
      });

    if (ppsSheetName && workbook.Sheets[ppsSheetName]) {
      const matrix = XLSX.utils.sheet_to_json<any[]>(workbook.Sheets[ppsSheetName], {
        header: 1,
        defval: '',
        raw: true,
      });
      pps = parsePpsMatrix(matrix, batchId, fallbackEmissaoTs);
      hasPpsSheet = pps.length > 0;
    }
  }

  const monthsSet = new Set<string>();
  let totalValorObs = 0;
  let minIso = '';
  let maxIso = '';
  let minDateBr = '';
  let maxDateBr = '';
  for (const r of obs) {
    if (r.mesAnoKey) monthsSet.add(r.mesAnoKey);
    totalValorObs += r.valorTotal;
    if (r.dataReferenciaIso) {
      if (!minIso || r.dataReferenciaIso < minIso) {
        minIso = r.dataReferenciaIso;
        minDateBr = r.dataReferencia;
      }
      if (!maxIso || r.dataReferenciaIso > maxIso) {
        maxIso = r.dataReferenciaIso;
        maxDateBr = r.dataReferencia;
      }
    }
  }

  const batch: ObDetalheImportBatch = {
    id: batchId,
    fileName: fileName || 'Detalhe_OBs.xlsx',
    importedAt: new Date().toISOString(),
    emissaoRelatorio,
    months: Array.from(monthsSet).sort(),
    minDateBr,
    maxDateBr,
    obCount: obs.length,
    ppCount: pps.length,
    hasPpsSheet,
    totalValorObs: Math.round(totalValorObs * 100) / 100,
  };

  return { batch, obs, pps };
}

/* -------------------------------------------------------------------------- */
/* Mesclagem incremental multi-mês                                            */
/* -------------------------------------------------------------------------- */

export function createEmptyObDetalheStore(): ObDetalheSigefStore {
  return {
    version: 1,
    updatedAt: new Date().toISOString(),
    batches: [],
    obs: [],
    pps: [],
  };
}

function mergeObRecord(
  existing: ObDetalheSigefRecord,
  incoming: ObDetalheSigefRecord
): ObDetalheSigefRecord {
  // Se a nova extração tem data de emissão igual ou mais recente (ou o registro antigo não tem emissão),
  // a situação/datas/motivo novos prevalecem, mas preservamos campos preenchidos caso o novo venha vazio.
  const incomingIsNewerOrSame = incoming.emissaoTs >= existing.emissaoTs;
  const primary = incomingIsNewerOrSame ? incoming : existing;
  const secondary = incomingIsNewerOrSame ? existing : incoming;

  return {
    ob: primary.ob || secondary.ob,
    dataReferencia: primary.dataReferencia || secondary.dataReferencia,
    dataReferenciaIso: primary.dataReferenciaIso || secondary.dataReferenciaIso,
    mesAnoKey: primary.mesAnoKey || secondary.mesAnoKey,
    mesAnoLabel: primary.mesAnoLabel !== 'Sem Data' ? primary.mesAnoLabel : secondary.mesAnoLabel,
    dataLancamento: primary.dataLancamento || secondary.dataLancamento,
    situacao: primary.situacao || secondary.situacao,
    situacaoTexto: primary.situacaoTexto || secondary.situacaoTexto,
    dataSituacao: primary.dataSituacao || secondary.dataSituacao,
    valorTotal: primary.valorTotal > 0 ? primary.valorTotal : secondary.valorTotal,
    unidadeGestora: primary.unidadeGestora || secondary.unidadeGestora,
    recursosFederais: primary.recursosFederais || secondary.recursosFederais,
    processoSei: primary.processoSei || secondary.processoSei,
    nfs: primary.nfs || secondary.nfs,
    credorObservacao: primary.credorObservacao || secondary.credorObservacao,
    arp: primary.arp || secondary.arp,
    contrato: primary.contrato || secondary.contrato,
    vigenciaAte: primary.vigenciaAte || secondary.vigenciaAte,
    descricao: primary.descricao || secondary.descricao,
    motivoCancelamento: primary.motivoCancelamento || secondary.motivoCancelamento,
    qtdPps: primary.qtdPps > 0 ? primary.qtdPps : secondary.qtdPps,
    emissaoRelatorio: primary.emissaoRelatorio || secondary.emissaoRelatorio,
    emissaoTs: Math.max(primary.emissaoTs, secondary.emissaoTs),
    batchId: primary.batchId || secondary.batchId,
  };
}

function mergePpRecord(
  existing: PpDetalheSigefRecord,
  incoming: PpDetalheSigefRecord
): PpDetalheSigefRecord {
  const incomingIsNewerOrSame = incoming.emissaoTs >= existing.emissaoTs;
  const primary = incomingIsNewerOrSame ? incoming : existing;
  const secondary = incomingIsNewerOrSame ? existing : incoming;

  return {
    key: primary.key || secondary.key,
    ob: primary.ob || secondary.ob,
    pp: primary.pp || secondary.pp,
    tipo: primary.tipo || secondary.tipo || '',
    nl: primary.nl || secondary.nl,
    ne: primary.ne || secondary.ne,
    favorecido: primary.favorecido || secondary.favorecido,
    cnpj: primary.cnpj || secondary.cnpj,
    fonteRecurso: primary.fonteRecurso || secondary.fonteRecurso,
    domicilioOrigem: primary.domicilioOrigem || secondary.domicilioOrigem,
    domicilioDestino: primary.domicilioDestino || secondary.domicilioDestino,
    valor: primary.valor > 0 ? primary.valor : secondary.valor,
    situacao: primary.situacao || secondary.situacao,
    situacaoTexto: primary.situacaoTexto || secondary.situacaoTexto,
    dataReferencia: primary.dataReferencia || secondary.dataReferencia,
    processoSei: primary.processoSei || secondary.processoSei,
    nfs: primary.nfs || secondary.nfs,
    descricao: primary.descricao || secondary.descricao,
    emissaoTs: Math.max(primary.emissaoTs, secondary.emissaoTs),
    batchId: primary.batchId || secondary.batchId,
  };
}

export function mergeObDetalheBatchIntoStore(
  existing: ObDetalheSigefStore | null | undefined,
  incoming: { batch: ObDetalheImportBatch; obs: ObDetalheSigefRecord[]; pps: PpDetalheSigefRecord[] }
): ObDetalheImportResult {
  const base = existing || createEmptyObDetalheStore();

  const obMap = new Map<string, ObDetalheSigefRecord>();
  const finalExistingObs = new Set<string>();
  for (const r of base.obs) {
    if (r?.ob) {
      obMap.set(r.ob, r);
      if (isFinalObSituacao(r.situacao)) {
        finalExistingObs.add(r.ob);
      }
    }
  }

  let addedObs = 0;
  let updatedObs = 0;
  let finalizadasMantidas = 0;

  for (const r of incoming.obs) {
    if (!r?.ob) continue;
    const prev = obMap.get(r.ob);
    if (prev) {
      // Regra de imutabilidade: OBs já gravadas em situação final (CB, CM, C) nunca mudam
      if (isFinalObSituacao(prev.situacao)) {
        finalizadasMantidas++;
        continue;
      }
      // Situação provisória (ASS, AO, EI, EN, etc.): só substitui se emissão do relatório for >= anterior
      if (r.emissaoTs >= prev.emissaoTs) {
        obMap.set(r.ob, mergeObRecord(prev, r));
        updatedObs++;
      }
    } else {
      obMap.set(r.ob, r);
      addedObs++;
    }
  }

  const ppMap = new Map<string, PpDetalheSigefRecord>();
  for (const r of base.pps) {
    if (r?.key) ppMap.set(r.key, r);
  }

  let addedPps = 0;
  let updatedPps = 0;
  for (const r of incoming.pps) {
    if (!r?.key) continue;
    const prev = ppMap.get(r.key);
    if (prev) {
      // PPs de OBs já finalizadas não são sobrescritas
      if (r.ob && finalExistingObs.has(r.ob)) {
        continue;
      }
      if (r.emissaoTs >= prev.emissaoTs) {
        ppMap.set(r.key, mergePpRecord(prev, r));
        updatedPps++;
      }
    } else {
      ppMap.set(r.key, r);
      addedPps++;
    }
  }

  // Mantém batches existentes; se houver reimportação de arquivo com mesmo nome e exatamente os mesmos meses, substitui o registro do lote antigo
  const incomingMonthsKey = incoming.batch.months.join(',');
  const keptBatches = base.batches.filter(
    (b) => !(b.fileName === incoming.batch.fileName && b.months.join(',') === incomingMonthsKey)
  );
  keptBatches.push(incoming.batch);

  const sortedObs = Array.from(obMap.values()).sort((a, b) => {
    if (a.dataReferenciaIso !== b.dataReferenciaIso) {
      return (b.dataReferenciaIso || '').localeCompare(a.dataReferenciaIso || '');
    }
    return b.ob.localeCompare(a.ob);
  });

  const sortedPps = Array.from(ppMap.values()).sort((a, b) => a.ob.localeCompare(b.ob) || a.pp.localeCompare(b.pp));

  const store: ObDetalheSigefStore = {
    version: 1,
    updatedAt: new Date().toISOString(),
    batches: keptBatches.sort((a, b) => (b.months[0] || '').localeCompare(a.months[0] || '')),
    obs: sortedObs,
    pps: sortedPps,
  };

  return {
    batch: incoming.batch,
    addedObs,
    updatedObs,
    finalizadasMantidas,
    addedPps,
    updatedPps,
    store,
  };
}

export function mergeObDetalheStores(
  localStore: ObDetalheSigefStore | null | undefined,
  remoteStore: ObDetalheSigefStore | null | undefined
): ObDetalheSigefStore {
  if (!localStore || (localStore.obs.length === 0 && localStore.pps.length === 0)) {
    return remoteStore || createEmptyObDetalheStore();
  }
  if (!remoteStore || (remoteStore.obs.length === 0 && remoteStore.pps.length === 0)) {
    return localStore;
  }

  const obMap = new Map<string, ObDetalheSigefRecord>();
  const finalObs = new Set<string>();
  for (const r of localStore.obs) {
    obMap.set(r.ob, r);
    if (isFinalObSituacao(r.situacao)) finalObs.add(r.ob);
  }
  for (const r of remoteStore.obs) {
    const prev = obMap.get(r.ob);
    if (!prev) {
      obMap.set(r.ob, r);
      if (isFinalObSituacao(r.situacao)) finalObs.add(r.ob);
    } else if (isFinalObSituacao(prev.situacao)) {
      // Local já é final: mantém intacto
      continue;
    } else if (isFinalObSituacao(r.situacao)) {
      // Remoto já finalizou uma OB que estava provisória localmente
      obMap.set(r.ob, mergeObRecord(prev, r));
      finalObs.add(r.ob);
    } else if (r.emissaoTs >= prev.emissaoTs) {
      obMap.set(r.ob, mergeObRecord(prev, r));
    }
  }

  const ppMap = new Map<string, PpDetalheSigefRecord>();
  for (const r of localStore.pps) ppMap.set(r.key, r);
  for (const r of remoteStore.pps) {
    const prev = ppMap.get(r.key);
    if (!prev) {
      ppMap.set(r.key, r);
    } else if (!finalObs.has(r.ob) && r.emissaoTs >= prev.emissaoTs) {
      ppMap.set(r.key, mergePpRecord(prev, r));
    }
  }

  const batchMap = new Map<string, ObDetalheImportBatch>();
  for (const b of localStore.batches) batchMap.set(b.id, b);
  for (const b of remoteStore.batches) batchMap.set(b.id, b);

  return {
    version: 1,
    updatedAt: new Date().toISOString(),
    batches: Array.from(batchMap.values()).sort((a, b) => (b.months[0] || '').localeCompare(a.months[0] || '')),
    obs: Array.from(obMap.values()).sort((a, b) =>
      a.dataReferenciaIso !== b.dataReferenciaIso
        ? (b.dataReferenciaIso || '').localeCompare(a.dataReferenciaIso || '')
        : b.ob.localeCompare(a.ob)
    ),
    pps: Array.from(ppMap.values()).sort((a, b) => a.ob.localeCompare(b.ob) || a.pp.localeCompare(b.pp)),
  };
}

/* -------------------------------------------------------------------------- */
/* Índice de consulta rápida e enriquecimento                                 */
/* -------------------------------------------------------------------------- */

let cachedLookupStoreRef: ObDetalheSigefStore | null = null;
let cachedLookupIndex: ObDetalheLookupIndex | null = null;

export function buildObDetalheLookup(store: ObDetalheSigefStore | null | undefined): ObDetalheLookupIndex {
  if (store && store === cachedLookupStoreRef && cachedLookupIndex) {
    return cachedLookupIndex;
  }

  const byOb = new Map<string, ObDetalheSigefRecord>();
  const byPp = new Map<string, PpDetalheSigefRecord>();
  const ppsByOb = new Map<string, PpDetalheSigefRecord[]>();

  if (store) {
    for (const r of store.obs) {
      if (r.ob) byOb.set(r.ob, r);
    }
    for (const p of store.pps) {
      if (p.pp) byPp.set(p.pp, p);
      if (p.ob) {
        const list = ppsByOb.get(p.ob);
        if (list) list.push(p);
        else ppsByOb.set(p.ob, [p]);
      }
    }
  }

  const index: ObDetalheLookupIndex = { byOb, byPp, ppsByOb };
  if (store) {
    cachedLookupStoreRef = store;
    cachedLookupIndex = index;
  }
  return index;
}

export function lookupObDetalheForDocument(
  lookup: ObDetalheLookupIndex,
  refs: { ob?: string | null; pp?: string | null }
): ResolvedObDetalheMatch | null {
  const normOb = refs.ob ? normalizeObCode(refs.ob) : '';
  const normPp = refs.pp ? normalizePpCode(refs.pp) : '';

  const ppDetail = normPp ? lookup.byPp.get(normPp) : undefined;
  const resolvedObKey = normOb || ppDetail?.ob || '';
  const obDetail = resolvedObKey ? lookup.byOb.get(resolvedObKey) : undefined;

  if (!obDetail && !ppDetail) return null;

  return {
    obDetail,
    ppDetail,
    processoSei: ppDetail?.processoSei || obDetail?.processoSei || '',
    nfs: ppDetail?.nfs || obDetail?.nfs || '',
    contrato: obDetail?.contrato || '',
    arp: obDetail?.arp || '',
    vigenciaAte: obDetail?.vigenciaAte || '',
    descricao: ppDetail?.descricao || obDetail?.descricao || '',
    recursosFederais: obDetail?.recursosFederais || '',
    situacaoOb: obDetail?.situacao || '',
    situacaoObTexto: obDetail?.situacaoTexto || '',
    dataLancamento: obDetail?.dataLancamento || '',
    dataSituacao: obDetail?.dataSituacao || '',
    motivoCancelamento: obDetail?.motivoCancelamento || '',
    qtdPps: obDetail?.qtdPps || 0,
    unidadeGestora: obDetail?.unidadeGestora || '',
    nl: ppDetail?.nl || '',
    ne: ppDetail?.ne || '',
    fonteRecurso: ppDetail?.fonteRecurso || '',
  };
}

export function summarizeObDetalheStore(store: ObDetalheSigefStore | null | undefined): ObDetalheSummaryStats {
  const empty: ObDetalheSummaryStats = {
    totalObs: 0,
    totalPps: 0,
    totalValorObs: 0,
    bySituacao: {
      CB: { count: 0, valor: 0 },
      CM: { count: 0, valor: 0 },
      C: { count: 0, valor: 0, comMotivo: 0 },
      ASS: { count: 0, valor: 0 },
      outros: { count: 0, valor: 0 },
    },
    recursosFederais: { count: 0, valor: 0 },
    recursosEstaduais: { count: 0, valor: 0 },
    comProcessoSei: 0,
    comNfs: 0,
    comContrato: 0,
    comArp: 0,
    comVigencia: 0,
    comDescricao: 0,
    months: [],
    batchesCount: 0,
    minDateBr: '',
    maxDateBr: '',
    latestEmissaoRelatorio: '',
  };
  if (!store || store.obs.length === 0) {
    empty.totalPps = store?.pps.length || 0;
    empty.batchesCount = store?.batches.length || 0;
    return empty;
  }

  const monthMap = new Map<string, { key: string; label: string; obCount: number; valor: number }>();
  let minIso = '';
  let maxIso = '';
  let latestEmissaoTs = 0;

  for (const r of store.obs) {
    empty.totalObs++;
    empty.totalValorObs += r.valorTotal;

    if (r.dataReferenciaIso) {
      if (!minIso || r.dataReferenciaIso < minIso) {
        minIso = r.dataReferenciaIso;
        empty.minDateBr = r.dataReferencia;
      }
      if (!maxIso || r.dataReferenciaIso > maxIso) {
        maxIso = r.dataReferenciaIso;
        empty.maxDateBr = r.dataReferencia;
      }
    }
    if (r.emissaoTs > latestEmissaoTs && r.emissaoRelatorio) {
      latestEmissaoTs = r.emissaoTs;
      empty.latestEmissaoRelatorio = r.emissaoRelatorio;
    } else if (!empty.latestEmissaoRelatorio && r.emissaoRelatorio) {
      empty.latestEmissaoRelatorio = r.emissaoRelatorio;
    }

    const sit = (r.situacao || '').toUpperCase();
    if (sit === 'CB') {
      empty.bySituacao.CB.count++;
      empty.bySituacao.CB.valor += r.valorTotal;
    } else if (sit === 'CM') {
      empty.bySituacao.CM.count++;
      empty.bySituacao.CM.valor += r.valorTotal;
    } else if (sit === 'C') {
      empty.bySituacao.C.count++;
      empty.bySituacao.C.valor += r.valorTotal;
      if (r.motivoCancelamento) empty.bySituacao.C.comMotivo++;
    } else if (sit === 'ASS' || sit === 'AO') {
      empty.bySituacao.ASS.count++;
      empty.bySituacao.ASS.valor += r.valorTotal;
    } else {
      empty.bySituacao.outros.count++;
      empty.bySituacao.outros.valor += r.valorTotal;
    }

    if (r.recursosFederais === 'Sim') {
      empty.recursosFederais.count++;
      empty.recursosFederais.valor += r.valorTotal;
    } else if (r.recursosFederais === 'Não') {
      empty.recursosEstaduais.count++;
      empty.recursosEstaduais.valor += r.valorTotal;
    }

    if (r.processoSei) empty.comProcessoSei++;
    if (r.nfs) empty.comNfs++;
    if (r.contrato) empty.comContrato++;
    if (r.arp) empty.comArp++;
    if (r.vigenciaAte) empty.comVigencia++;
    if (r.descricao) empty.comDescricao++;

    const mKey = r.mesAnoKey || 'sem-data';
    const existingMonth = monthMap.get(mKey);
    if (existingMonth) {
      existingMonth.obCount++;
      existingMonth.valor += r.valorTotal;
    } else {
      monthMap.set(mKey, {
        key: mKey,
        label: r.mesAnoLabel || formatMonthKeyShort(mKey),
        obCount: 1,
        valor: r.valorTotal,
      });
    }
  }

  empty.totalPps = store.pps.length;
  empty.batchesCount = store.batches.length;
  empty.totalValorObs = Math.round(empty.totalValorObs * 100) / 100;
  empty.months = Array.from(monthMap.values()).sort((a, b) => b.key.localeCompare(a.key));

  return empty;
}

export function extractSupplierContractsFromItems(
  items: Array<{
    contrato?: string;
    arp?: string;
    vigenciaAte?: string;
    valor?: number;
    ob?: string;
    processoSei?: string;
  }>,
  referenceDate = new Date()
): SupplierContractSummary[] {
  const map = new Map<
    string,
    {
      tipo: 'Contrato' | 'ARP';
      numero: string;
      vigenciaAte: string;
      obs: Set<string>;
      totalValor: number;
      processosSei: Set<string>;
    }
  >();

  const register = (
    tipo: 'Contrato' | 'ARP',
    rawNumero: string | undefined,
    item: { vigenciaAte?: string; valor?: number; ob?: string; processoSei?: string }
  ) => {
    const clean = cleanText(rawNumero);
    if (!clean) return;
    // Pode haver múltiplos números separados por vírgula ou ponto-e-vírgula
    const parts = clean
      .split(/\s*[;,]\s*/)
      .map((p) => p.trim())
      .filter(Boolean);
    for (const numero of parts) {
      const key = `${tipo}:${numero.toUpperCase()}`;
      let entry = map.get(key);
      if (!entry) {
        entry = {
          tipo,
          numero,
          vigenciaAte: cleanText(item.vigenciaAte),
          obs: new Set<string>(),
          totalValor: 0,
          processosSei: new Set<string>(),
        };
        map.set(key, entry);
      }
      if (!entry.vigenciaAte && item.vigenciaAte) {
        entry.vigenciaAte = cleanText(item.vigenciaAte);
      }
      if (item.ob) entry.obs.add(item.ob);
      entry.totalValor += Number(item.valor) || 0;
      if (item.processoSei) entry.processosSei.add(item.processoSei);
    }
  };

  for (const item of items) {
    register('Contrato', item.contrato, item);
    register('ARP', item.arp, item);
  }

  return Array.from(map.entries())
    .map(([key, e]) => ({
      key,
      tipo: e.tipo,
      numero: e.numero,
      vigenciaAte: e.vigenciaAte,
      isVencido: isVigenciaExpired(e.vigenciaAte, referenceDate),
      obCount: e.obs.size || 1,
      totalValor: Math.round(e.totalValor * 100) / 100,
      processosSei: Array.from(e.processosSei).slice(0, 5),
    }))
    .sort((a, b) => b.totalValor - a.totalValor);
}

/**
 * Formata uma lista curta de NFs para exibição clara na tabela.
 */
export function formatNfsPreview(nfsRaw: string, maxItems = 3): string {
  const list = parseNfList(nfsRaw);
  if (list.length === 0) return cleanText(nfsRaw);
  if (list.length <= maxItems) return list.join(', ');
  return `${list.slice(0, maxItems).join(', ')} +${list.length - maxItems}`;
}

/* -------------------------------------------------------------------------- */
/* Codificação colunar compacta para sincronização no Google Drive            */
/* -------------------------------------------------------------------------- */

export const COMPACT_OB_DESC_MAX_LEN = 120;
export const COMPACT_OB_NFS_MAX_ITEMS = 5;

export function capObDescription(raw: string, maxLen = COMPACT_OB_DESC_MAX_LEN): string {
  const s = cleanText(raw);
  if (!s || s.length <= maxLen) return s;
  return s.slice(0, maxLen).trimEnd();
}

export function capObNfsList(raw: string, maxItems = COMPACT_OB_NFS_MAX_ITEMS): string {
  const s = cleanText(raw);
  if (!s) return '';
  const list = parseNfList(s);
  if (list.length === 0) return s.length > 80 ? s.slice(0, 80).trimEnd() : s;
  return list.slice(0, maxItems).join(', ');
}

function escapeCsvCell(value: string): string {
  if (/[",\r\n]/.test(value)) {
    return `"${value.replace(/"/g, '""')}"`;
  }
  return value;
}

/**
 * Gera CSV (OB,Situação,Valor,Data) contendo apenas as OBs que ainda não estão
 * em situação final (CB, CM ou C), para facilitar a conferência de atualizações no SIGEF.
 */
export function exportOngoingObsToCsv(store: ObDetalheSigefStore | null | undefined): {
  csv: string;
  count: number;
} {
  const ongoing = (store?.obs || []).filter((r) => !isFinalObSituacao(r.situacao));
  const lines = ['OB,Situação,Valor,Data'];
  for (const r of ongoing) {
    const valStr = Number(r.valorTotal || 0).toFixed(2).replace('.', ',');
    lines.push(
      [
        escapeCsvCell(r.ob || ''),
        escapeCsvCell(r.situacao || ''),
        escapeCsvCell(valStr),
        escapeCsvCell(r.dataReferencia || ''),
      ].join(',')
    );
  }
  return { csv: `\uFEFF${lines.join('\r\n')}`, count: ongoing.length };
}

export function downloadOngoingObsCsv(store: ObDetalheSigefStore | null | undefined): number {
  const { csv, count } = exportOngoingObsToCsv(store);
  if (typeof window === 'undefined' || typeof document === 'undefined') return count;
  const blob = new Blob([csv], { type: 'text/csv;charset=utf-8;' });
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = `OBs_em_andamento_${new Date().toISOString().slice(0, 10)}.csv`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  setTimeout(() => URL.revokeObjectURL(url), 1000);
  return count;
}

// OB tuple:
// [ob, dataRefIso, dataLanc, sitIdx, sitTxtIdx, dataSit, valorCents, ugIdx, fedFlag, sei, nfs, credorIdx, arpIdx, contratoIdx, vig, desc, motivo, qtdPps, emissaoIdx, batchIdx]
type CompactObDetalheTuple = [
  string,
  string,
  string,
  number,
  number,
  string,
  number,
  number,
  0 | 1 | 2,
  string,
  string,
  number,
  number,
  number,
  string,
  string,
  string,
  number,
  number,
  number,
];

// PP tuple:
// [ob, pp, nl, ne, favIdx, cnpjIdx, fonteIdx, domOrigIdx, domDestIdx, valorCents, sitIdx, sitTxtIdx, dataRef, sei, nfs, desc, emissaoTs, batchIdx, tipoIdx?]
type CompactPpDetalheTuple = [
  string,
  string,
  string,
  string,
  number,
  number,
  number,
  number,
  number,
  number,
  number,
  number,
  string,
  string,
  string,
  string,
  number,
  number,
  number?,
];

export interface CompactObDetalheStoreV1 {
  v: 1;
  updatedAt: string;
  batches: ObDetalheImportBatch[];
  dict: {
    sits: string[];
    sitTexts: string[];
    ugs: string[];
    credores: string[];
    arps: string[];
    contratos: string[];
    emissoes: string[];
    cnpjs: string[];
    fontes: string[];
    domicilios: string[];
    tiposPp?: string[];
  };
  obs: CompactObDetalheTuple[];
  pps: CompactPpDetalheTuple[];
}

function intern(val: string, list: string[], map: Map<string, number>): number {
  const clean = val || '';
  const hit = map.get(clean);
  if (hit !== undefined) return hit;
  const idx = list.length;
  list.push(clean);
  map.set(clean, idx);
  return idx;
}

export function encodeCompactObDetalheStore(
  store: ObDetalheSigefStore | null | undefined
): CompactObDetalheStoreV1 | null {
  if (!store || (store.obs.length === 0 && store.pps.length === 0)) return null;

  const sits: string[] = [];
  const sitTexts: string[] = [];
  const ugs: string[] = [];
  const credores: string[] = [];
  const arps: string[] = [];
  const contratos: string[] = [];
  const emissoes: string[] = [];
  const cnpjs: string[] = [];
  const fontes: string[] = [];
  const domicilios: string[] = [];
  const tiposPp: string[] = [];

  const sitMap = new Map<string, number>();
  const sitTextMap = new Map<string, number>();
  const ugMap = new Map<string, number>();
  const credorMap = new Map<string, number>();
  const arpMap = new Map<string, number>();
  const contratoMap = new Map<string, number>();
  const emissaoMap = new Map<string, number>();
  const cnpjMap = new Map<string, number>();
  const fonteMap = new Map<string, number>();
  const domMap = new Map<string, number>();
  const tipoPpMap = new Map<string, number>();

  const batchIndexMap = new Map<string, number>();
  store.batches.forEach((b, i) => batchIndexMap.set(b.id, i));

  const obs: CompactObDetalheTuple[] = store.obs.map((r) => [
    r.ob,
    r.dataReferenciaIso || r.dataReferencia,
    r.dataLancamento,
    intern(r.situacao, sits, sitMap),
    intern(r.situacaoTexto, sitTexts, sitTextMap),
    r.dataSituacao,
    Math.round((Number(r.valorTotal) || 0) * 100),
    intern(r.unidadeGestora, ugs, ugMap),
    r.recursosFederais === 'Sim' ? 1 : r.recursosFederais === 'Não' ? 2 : 0,
    r.processoSei,
    capObNfsList(r.nfs),
    intern(r.credorObservacao, credores, credorMap),
    intern(r.arp, arps, arpMap),
    intern(r.contrato, contratos, contratoMap),
    r.vigenciaAte,
    capObDescription(r.descricao),
    r.motivoCancelamento,
    r.qtdPps,
    intern(r.emissaoRelatorio, emissoes, emissaoMap),
    batchIndexMap.get(r.batchId) ?? -1,
  ]);

  const pps: CompactPpDetalheTuple[] = store.pps.map((p) => [
    p.ob,
    p.pp,
    p.nl,
    p.ne,
    intern(p.favorecido, credores, credorMap),
    intern(p.cnpj, cnpjs, cnpjMap),
    intern(p.fonteRecurso, fontes, fonteMap),
    intern(p.domicilioOrigem, domicilios, domMap),
    intern(p.domicilioDestino, domicilios, domMap),
    Math.round((Number(p.valor) || 0) * 100),
    intern(p.situacao, sits, sitMap),
    intern(p.situacaoTexto, sitTexts, sitTextMap),
    p.dataReferencia,
    p.processoSei,
    capObNfsList(p.nfs),
    capObDescription(p.descricao),
    p.emissaoTs || 0,
    batchIndexMap.get(p.batchId) ?? -1,
    intern(p.tipo || '', tiposPp, tipoPpMap),
  ]);

  return {
    v: 1,
    updatedAt: store.updatedAt || new Date().toISOString(),
    batches: store.batches,
    dict: { sits, sitTexts, ugs, credores, arps, contratos, emissoes, cnpjs, fontes, domicilios, tiposPp },
    obs,
    pps,
  };
}

export function isValidCompactObDetalheStore(value: unknown): value is CompactObDetalheStoreV1 {
  if (!value || typeof value !== 'object') return false;
  const v = value as any;
  return v.v === 1 && Array.isArray(v.obs) && Array.isArray(v.pps) && v.dict && typeof v.dict === 'object';
}

export function decodeCompactObDetalheStore(
  compact: CompactObDetalheStoreV1 | null | undefined
): ObDetalheSigefStore {
  if (!isValidCompactObDetalheStore(compact)) return createEmptyObDetalheStore();

  const d = compact.dict;
  const batches = Array.isArray(compact.batches) ? compact.batches : [];

  const obs: ObDetalheSigefRecord[] = compact.obs.map((t) => {
    const rawDate = t[1] || '';
    const isIso = /^\d{4}-\d{2}-\d{2}$/.test(rawDate);
    const dataReferenciaIso = isIso ? rawDate : '';
    const dataReferencia = isIso
      ? `${rawDate.slice(8, 10)}/${rawDate.slice(5, 7)}/${rawDate.slice(0, 4)}`
      : rawDate;
    const mesAnoKey = isIso ? rawDate.slice(0, 7) : parseDateToMonthInfo(rawDate).mesAnoKey;
    const emissaoRelatorio = d.emissoes?.[t[18]] || '';
    const fedFlag = t[8];
    const batchIdx = t[19];

    return {
      ob: t[0] || '',
      dataReferencia,
      dataReferenciaIso,
      mesAnoKey,
      mesAnoLabel: formatMonthKeyShort(mesAnoKey),
      dataLancamento: t[2] || '',
      situacao: d.sits?.[t[3]] || '',
      situacaoTexto: d.sitTexts?.[t[4]] || '',
      dataSituacao: t[5] || '',
      valorTotal: (Number(t[6]) || 0) / 100,
      unidadeGestora: d.ugs?.[t[7]] || '',
      recursosFederais: fedFlag === 1 ? 'Sim' : fedFlag === 2 ? 'Não' : '',
      processoSei: t[9] || '',
      nfs: t[10] || '',
      credorObservacao: d.credores?.[t[11]] || '',
      arp: d.arps?.[t[12]] || '',
      contrato: d.contratos?.[t[13]] || '',
      vigenciaAte: t[14] || '',
      descricao: t[15] || '',
      motivoCancelamento: t[16] || '',
      qtdPps: Number(t[17]) || 0,
      emissaoRelatorio,
      emissaoTs: parseEmissaoTimestamp(emissaoRelatorio),
      batchId: batchIdx >= 0 && batches[batchIdx] ? batches[batchIdx].id : '',
    };
  });

  const pps: PpDetalheSigefRecord[] = compact.pps.map((t) => {
    const ob = t[0] || '';
    const pp = t[1] || '';
    const batchIdx = t[17];
    const tipoIdx = typeof t[18] === 'number' ? t[18] : -1;
    return {
      key: `${ob}|${pp}`,
      ob,
      pp,
      tipo: tipoIdx >= 0 && d.tiposPp ? d.tiposPp[tipoIdx] || '' : '',
      nl: t[2] || '',
      ne: t[3] || '',
      favorecido: d.credores?.[t[4]] || '',
      cnpj: d.cnpjs?.[t[5]] || '',
      fonteRecurso: d.fontes?.[t[6]] || '',
      domicilioOrigem: d.domicilios?.[t[7]] || '',
      domicilioDestino: d.domicilios?.[t[8]] || '',
      valor: (Number(t[9]) || 0) / 100,
      situacao: d.sits?.[t[10]] || '',
      situacaoTexto: d.sitTexts?.[t[11]] || '',
      dataReferencia: t[12] || '',
      processoSei: t[13] || '',
      nfs: t[14] || '',
      descricao: t[15] || '',
      emissaoTs: Number(t[16]) || 0,
      batchId: batchIdx >= 0 && batches[batchIdx] ? batches[batchIdx].id : '',
    };
  });

  return {
    version: 1,
    updatedAt: compact.updatedAt || new Date().toISOString(),
    batches,
    obs,
    pps,
  };
}

/* -------------------------------------------------------------------------- */
/* Store em memória + persistência durável no IndexedDB + eventos reativos    */
/* -------------------------------------------------------------------------- */

let memoryStore: ObDetalheSigefStore = createEmptyObDetalheStore();
let storeLoadedFromIdb = false;

function notifyStoreChanged(): void {
  cachedLookupStoreRef = null;
  cachedLookupIndex = null;
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent(OB_DETALHE_CHANGED_EVENT, { detail: memoryStore }));
  }
}

export function getObDetalheStore(): ObDetalheSigefStore {
  return memoryStore;
}

export function setObDetalheStoreInMemory(store: ObDetalheSigefStore): void {
  memoryStore = store || createEmptyObDetalheStore();
  notifyStoreChanged();
}

export function filterIgnoredObDetalheStore(store: ObDetalheSigefStore): ObDetalheSigefStore {
  if (!store || store.batches.length === 0) return store;
  const ignoredBatchIds = new Set(
    store.batches.filter((b) => isImportIgnored(b.fileName)).map((b) => b.id)
  );
  if (ignoredBatchIds.size === 0) return store;
  return {
    version: 1,
    updatedAt: store.updatedAt || new Date().toISOString(),
    batches: store.batches.filter((b) => !ignoredBatchIds.has(b.id)),
    obs: store.obs.filter((r) => !ignoredBatchIds.has(r.batchId)),
    pps: store.pps.filter((r) => !ignoredBatchIds.has(r.batchId)),
  };
}

export async function loadObDetalheStoreAsync(): Promise<ObDetalheSigefStore> {
  if (storeLoadedFromIdb && (memoryStore.obs.length > 0 || memoryStore.pps.length > 0)) {
    const pruned = filterIgnoredObDetalheStore(memoryStore);
    if (pruned !== memoryStore) {
      await saveObDetalheStore(pruned);
    }
    return memoryStore;
  }
  try {
    const saved = await loadKVFromDB<CompactObDetalheStoreV1 | ObDetalheSigefStore>(OB_DETALHE_KV_KEY);
    if (saved) {
      let decoded: ObDetalheSigefStore | null = null;
      if (isValidCompactObDetalheStore(saved)) {
        decoded = decodeCompactObDetalheStore(saved);
      } else if ((saved as ObDetalheSigefStore).version === 1 && Array.isArray((saved as ObDetalheSigefStore).obs)) {
        decoded = saved as ObDetalheSigefStore;
      }
      if (decoded) {
        memoryStore = filterIgnoredObDetalheStore(decoded);
      }
      storeLoadedFromIdb = true;
      notifyStoreChanged();
    } else {
      storeLoadedFromIdb = true;
    }
  } catch (err) {
    console.warn('[obDetalheSigefService] Falha ao carregar do IndexedDB:', err);
  }
  return memoryStore;
}

export async function saveObDetalheStore(store: ObDetalheSigefStore): Promise<void> {
  memoryStore = store;
  storeLoadedFromIdb = true;
  notifyStoreChanged();
  const compact = encodeCompactObDetalheStore(store);
  if (compact) {
    await saveKVToDB(OB_DETALHE_KV_KEY, compact);
  } else {
    await deleteKVFromDB(OB_DETALHE_KV_KEY);
  }
}

export async function importObDetalheFile(file: File): Promise<ObDetalheImportResult> {
  if (!storeLoadedFromIdb) {
    await loadObDetalheStoreAsync();
  }
  const buffer = await file.arrayBuffer();
  const parsed = await parseDetalheObSigefBuffer(buffer, file.name);
  if (parsed.obs.length === 0 && parsed.pps.length === 0) {
    throw new Error(
      `O arquivo "${file.name}" não contém registros válidos de OBs ou PPs detalhadas do SIGEF.`
    );
  }
  const result = mergeObDetalheBatchIntoStore(memoryStore, parsed);
  await saveObDetalheStore(result.store);
  return result;
}

export async function removeObDetalheBatch(batchId: string): Promise<ObDetalheSigefStore> {
  const remainingBatches = memoryStore.batches.filter((b) => b.id !== batchId);
  const remainingObs = memoryStore.obs.filter((r) => r.batchId !== batchId);
  const remainingPps = memoryStore.pps.filter((r) => r.batchId !== batchId);
  const next: ObDetalheSigefStore = {
    version: 1,
    updatedAt: new Date().toISOString(),
    batches: remainingBatches,
    obs: remainingObs,
    pps: remainingPps,
  };
  await saveObDetalheStore(next);
  return next;
}

export async function clearObDetalheStore(): Promise<void> {
  memoryStore = createEmptyObDetalheStore();
  storeLoadedFromIdb = true;
  notifyStoreChanged();
  await deleteKVFromDB(OB_DETALHE_KV_KEY);
}

export async function mergeObDetalheFromCloud(
  compact: CompactObDetalheStoreV1 | null | undefined,
  mode: 'replace' | 'merge' = 'merge'
): Promise<ObDetalheSigefStore> {
  const remote = filterIgnoredObDetalheStore(decodeCompactObDetalheStore(compact));
  const localPruned = filterIgnoredObDetalheStore(memoryStore);
  if (remote.obs.length === 0 && remote.pps.length === 0) {
    if (mode === 'replace') {
      await clearObDetalheStore();
    } else if (localPruned !== memoryStore) {
      await saveObDetalheStore(localPruned);
    }
    return memoryStore;
  }
  const next = mode === 'replace' ? remote : mergeObDetalheStores(localPruned, remote);
  await saveObDetalheStore(filterIgnoredObDetalheStore(next));
  return memoryStore;
}

export function subscribeObDetalheStore(callback: (store: ObDetalheSigefStore) => void): () => void {
  if (typeof window === 'undefined') return () => {};
  const handler = () => callback(getObDetalheStore());
  window.addEventListener(OB_DETALHE_CHANGED_EVENT, handler);
  return () => window.removeEventListener(OB_DETALHE_CHANGED_EVENT, handler);
}
