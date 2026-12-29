/**
 * Vínculo de cada Ordem Bancária (OB) com a situação real da sua PP
 * na Base de PPs mais recente (autorizada).
 *
 * - Nunca sobrescreve `item.situacao` original do relatório de OB.
 * - Preenche novos campos: `situacaoPp`, `situacaoPpDescricao`, `grupoSituacaoPp`.
 * - A coluna de situação da planilha de OBs é ignorada para decisões financeiras:
 *   a verdade da situação vem exclusivamente da Base de PPs autorizada.
 * - Usa índice `Map<string, BasePpStatusEntry>` e cache por impressão digital
 *   (com invalidação automática e explícita).
 */

import { FileData } from '../types';
import { OrdemBancariaItem } from './ordemBancariaParser';
import {
  classifySituacaoSigef,
  contaComoPago,
  PPNC_ALERTA_DIAS,
  PPNC_CONTA_COMO_PAGO,
  SituacaoSigefClassification,
  SituacaoSigefGrupo,
} from './situacoesSigef';
import {
  extractFileExtractionTimestamp,
  selectAuthoritativeBasePps,
} from './sourceDateUtils';
import { parseExcelSerialToUtcMs } from './documentNormalization';

export type GrupoSituacaoPpVinculo = SituacaoSigefGrupo | 'sem_vinculo';

export type PagamentosPorFonteSituacaoFiltro =
  | 'pago_confirmado'
  | 'somente_pp_confirmada'
  | 'pago_e_em_andamento'
  | 'todas_exceto_encerradas';

export const PAGAMENTOS_FONTE_SITUACAO_OPTIONS: Array<{
  value: PagamentosPorFonteSituacaoFiltro;
  label: string;
  shortLabel: string;
}> = [
  {
    value: 'pago_confirmado',
    label: 'Pago (OB confirmada)',
    shortLabel: 'Pago (OB confirmada — PPCB, CB, CM, PPNC, CBNC)',
  },
  {
    value: 'somente_pp_confirmada',
    label: 'Somente PP confirmada (PPCB, CB e CM)',
    shortLabel: 'Somente PP confirmada (PPCB, CB, CM)',
  },
  {
    value: 'pago_e_em_andamento',
    label: 'Pago + em andamento',
    shortLabel: 'Pago + em andamento',
  },
  {
    value: 'todas_exceto_encerradas',
    label: 'Todas, exceto encerradas',
    shortLabel: 'Todas, exceto encerradas (inclui RJ e sem vínculo)',
  },
];

export interface BasePpStatusEntry {
  ppKey: string;
  sigla: string;
  descricao: string;
  grupo: SituacaoSigefGrupo;
  classification: SituacaoSigefClassification;
}

export interface LinkedOrdemBancariaItem extends OrdemBancariaItem {
  situacaoPp: string;
  situacaoPpDescricao: string;
  grupoSituacaoPp: GrupoSituacaoPpVinculo;
  obIdadeDias?: number | null;
}

export interface ObPpLinkResult {
  items: LinkedOrdemBancariaItem[];
  hasBasePps: boolean;
  basePpsFileName: string;
  basePpsExtractedDisplay: string;
  basePpsExtractedAtIso: string;
  semVinculoCount: number;
  semVinculoValue: number;
  rejeitadasCount: number;
  rejeitadasValue: number;
  aguardandoPpCount: number;
  aguardandoPpValue: number;
  aguardandoPpAntigasCount: number;
  aguardandoPpAntigasValue: number;
  aguardandoPpSemDataCount: number;
  aguardandoPpSemDataValue: number;
  encerradasCount: number;
  encerradasValue: number;
}

const PP_TOKEN_REGEX = /\b(20\d{2}PP\d{4,})\b/i;

/**
 * Normaliza o código da PP para lookup exato no índice da Base de PPs.
 */
export function normalizePpLookupKey(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  const s = String(raw).trim().toUpperCase();
  if (!s || s === '-' || s === '—' || s === '0' || s === 'N/I') return '';
  const explicit = s.match(PP_TOKEN_REGEX);
  if (explicit) return explicit[1];
  const compact = s.replace(/[\s.\-/]/g, '');
  if (/^\d{4}PP\d{3,}$/.test(compact)) return compact;
  return compact.includes('PP') ? compact : '';
}

/**
 * Converte data (ISO YYYY-MM-DD, BR DD/MM/YYYY ou número serial do Excel) em timestamp UTC (meia-noite).
 */
export function parseObDateToUtcMs(
  dateRef?: string | number | Date | null,
  dataIso?: string | number | null
): number | null {
  if (dataIso !== undefined && dataIso !== null && dataIso !== '') {
    const isoSerial = parseExcelSerialToUtcMs(dataIso);
    if (isoSerial !== null) return isoSerial;
    const isoStr = String(dataIso).trim();
    if (/^\d{4}-\d{2}-\d{2}/.test(isoStr)) {
      const [y, m, d] = isoStr.slice(0, 10).split('-').map(Number);
      if (y >= 1950 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
        return Date.UTC(y, m - 1, d);
      }
    }
  }
  if (dateRef !== undefined && dateRef !== null && dateRef !== '') {
    if (dateRef instanceof Date && !isNaN(dateRef.getTime())) {
      const y = dateRef.getUTCFullYear();
      if (y >= 1950 && y <= 2120) {
        return Date.UTC(y, dateRef.getUTCMonth(), dateRef.getUTCDate());
      }
    }
    const serialUtcMs = parseExcelSerialToUtcMs(dateRef);
    if (serialUtcMs !== null) {
      return serialUtcMs;
    }
    const s = String(dateRef).trim();
    const br = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
    if (br) {
      const d = Number(br[1]);
      const m = Number(br[2]);
      const y = Number(br[3]);
      if (y >= 1950 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
        return Date.UTC(y, m - 1, d);
      }
    }
    const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (iso) {
      const y = Number(iso[1]);
      const m = Number(iso[2]);
      const d = Number(iso[3]);
      if (y >= 1950 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
        return Date.UTC(y, m - 1, d);
      }
    }
  }
  return null;
}

/**
 * Calcula a idade em dias inteiros entre a data informada e a data de referência (padrão = hoje).
 */
export function computeObAgeDays(
  dateRef?: string | number | Date | null,
  dataIso?: string | number | null,
  referenceDate: Date = new Date()
): number | null {
  const obMs = parseObDateToUtcMs(dateRef, dataIso);
  if (obMs === null) return null;
  const refUtcMs = Date.UTC(
    referenceDate.getFullYear(),
    referenceDate.getMonth(),
    referenceDate.getDate()
  );
  const diffDays = Math.floor((refUtcMs - obMs) / (24 * 60 * 60 * 1000));
  return diffDays >= 0 ? diffDays : 0;
}

function readPpFromBaseRow(row: Record<string, any>, detectedPpCol?: string, detectedNumeroCol?: string): string {
  const preferredCols = [detectedPpCol, detectedNumeroCol].filter(Boolean) as string[];
  for (const col of preferredCols) {
    const key = normalizePpLookupKey(row[col]);
    if (key) return key;
  }
  for (const [k, v] of Object.entries(row)) {
    const kl = k.toLowerCase();
    if (kl.includes('pp') || kl.includes('prepar') || kl.includes('numero') || kl.includes('número')) {
      const key = normalizePpLookupKey(v);
      if (key) return key;
    }
  }
  for (const v of Object.values(row)) {
    const s = String(v ?? '');
    const m = s.match(PP_TOKEN_REGEX);
    if (m) return m[1].toUpperCase();
  }
  return '';
}

function readSitFromBaseRow(row: Record<string, any>, detectedSituacaoCol?: string): string {
  if (detectedSituacaoCol && row[detectedSituacaoCol] !== undefined) {
    return String(row[detectedSituacaoCol] ?? '').trim();
  }
  for (const [k, v] of Object.entries(row)) {
    const kl = k.toLowerCase();
    if (kl.includes('situa') || kl.includes('status')) {
      return String(v ?? '').trim();
    }
  }
  return '';
}

function hashStringStep(hash: number, str: string): number {
  let h = hash;
  for (let i = 0; i < str.length; i++) {
    h = (Math.imul(31, h) + str.charCodeAt(i)) | 0;
  }
  return h;
}

/**
 * Calcula uma impressão digital rápida da Base de PPs autorizada e da lista de OBs
 * para cachear o vínculo sem nunca devolver dados obsoletos.
 */
function buildCacheFingerprint(
  baseFile: FileData | null,
  obList: OrdemBancariaItem[],
  refDayKey: string
): string {
  const baseId = baseFile?.id || 'none';
  const baseRowsCount = baseFile?.rows?.length || 0;
  const baseExtracted = baseFile?.sourceExtractedAtIso || baseFile?.importedAtIso || '';
  const baseName = baseFile?.fileName || '';

  // Hash rápido de conteúdo (PP + situação) garante invalidação mesmo se o mesmo objeto FileData for mutado ou substituído com mesmo ID
  let contentHash = 17;
  if (baseFile && Array.isArray(baseFile.rows)) {
    const rows = baseFile.rows;
    const ppCol = baseFile.detectedPpCol || baseFile.detectedNumeroCol;
    const sitCol = baseFile.detectedSituacaoCol;
    for (let i = 0; i < rows.length; i++) {
      const r = rows[i];
      const ppVal = ppCol ? String(r[ppCol] ?? '') : '';
      const sitVal = sitCol ? String(r[sitCol] ?? '') : '';
      contentHash = hashStringStep(contentHash, ppVal);
      contentHash = hashStringStep(contentHash, sitVal);
    }
  }

  let obHash = 23;
  const obLen = obList.length;
  if (obLen > 0) {
    const sampleIndices = [0, Math.floor(obLen / 2), obLen - 1];
    for (const idx of sampleIndices) {
      const it = obList[idx];
      if (!it) continue;
      obHash = hashStringStep(
        obHash,
        `${it.ob || ''}|${it.pp || ''}|${it.valor || 0}|${it.dataReferencia || ''}`
      );
    }
  }

  return `${baseId}|${baseName}|${baseRowsCount}|${baseExtracted}|${contentHash}|${obLen}|${obHash}|${refDayKey}`;
}

let cachedFingerprint = '';
let cachedLinkResult: ObPpLinkResult | null = null;
let cachedIndexFingerprint = '';
let cachedStatusIndex: {
  byPp: Map<string, BasePpStatusEntry>;
  hasBasePps: boolean;
  basePpsFileName: string;
  basePpsExtractedDisplay: string;
  basePpsExtractedAtIso: string;
} | null = null;

/**
 * Invalida explicitamente o cache do vínculo OB ↔ Base de PPs
 * (chamado ao importar, remover ou sincronizar arquivos).
 */
export function invalidateObPpStatusCache(): void {
  cachedFingerprint = '';
  cachedLinkResult = null;
  cachedIndexFingerprint = '';
  cachedStatusIndex = null;
}

/**
 * Constrói (com cache) o índice `Map<ppKey, BasePpStatusEntry>` a partir da
 * Base de PPs mais recente (autorizada).
 */
export function buildBasePpsStatusIndex(files: FileData[]): {
  byPp: Map<string, BasePpStatusEntry>;
  hasBasePps: boolean;
  basePpsFileName: string;
  basePpsExtractedDisplay: string;
  basePpsExtractedAtIso: string;
} {
  const sel = selectAuthoritativeBasePps(files || []);
  const latest = sel.latestFile;

  const idxFp = buildCacheFingerprint(latest, [], 'idx');
  if (cachedStatusIndex && cachedIndexFingerprint === idxFp) {
    return cachedStatusIndex;
  }

  const byPp = new Map<string, BasePpStatusEntry>();
  if (latest && Array.isArray(latest.rows)) {
    for (const row of latest.rows) {
      const ppKey = readPpFromBaseRow(row, latest.detectedPpCol, latest.detectedNumeroCol);
      if (!ppKey) continue;
      const sitRaw = readSitFromBaseRow(row, latest.detectedSituacaoCol);
      const cls = classifySituacaoSigef(sitRaw, 'PP');

      const existing = byPp.get(ppKey);
      if (!existing) {
        byPp.set(ppKey, {
          ppKey,
          sigla: cls.sigla,
          descricao: cls.descricao,
          grupo: cls.grupo,
          classification: cls,
        });
      } else {
        // Se a mesma PP aparecer repetida no mesmo arquivo, prioriza situação conhecida/conclusiva
        const newRank =
          cls.grupo === 'pago'
            ? 5
            : cls.grupo === 'pago_aguardando_pp'
            ? 4
            : cls.grupo === 'problema_banco' || cls.grupo === 'encerrada'
            ? 3
            : cls.grupo === 'em_andamento'
            ? 2
            : cls.isKnown
            ? 1
            : 0;
        const oldRank =
          existing.grupo === 'pago'
            ? 5
            : existing.grupo === 'pago_aguardando_pp'
            ? 4
            : existing.grupo === 'problema_banco' || existing.grupo === 'encerrada'
            ? 3
            : existing.grupo === 'em_andamento'
            ? 2
            : existing.classification.isKnown
            ? 1
            : 0;
        if (newRank >= oldRank) {
          byPp.set(ppKey, {
            ppKey,
            sigla: cls.sigla,
            descricao: cls.descricao,
            grupo: cls.grupo,
            classification: cls,
          });
        }
      }
    }
  }

  const tsInfo = latest ? extractFileExtractionTimestamp(latest) : null;
  const result = {
    byPp,
    hasBasePps: Boolean(latest && latest.rows && latest.rows.length > 0),
    basePpsFileName: latest?.fileName || '',
    basePpsExtractedDisplay: tsInfo?.displayShort || '',
    basePpsExtractedAtIso: tsInfo?.iso || '',
  };

  cachedIndexFingerprint = idxFp;
  cachedStatusIndex = result;
  return result;
}

/**
 * Vincula cada item da lista de OBs à situação real da sua PP na Base de PPs autorizada.
 * Nunca sobrescreve `item.situacao`; adiciona `situacaoPp`, `situacaoPpDescricao` e `grupoSituacaoPp`.
 */
export function linkOrdensBancariasToBasePps(
  ordensBancariasList: OrdemBancariaItem[] | null | undefined,
  files: FileData[],
  referenceDate: Date = new Date()
): ObPpLinkResult {
  const safeObs = Array.isArray(ordensBancariasList) ? ordensBancariasList : [];
  const sel = selectAuthoritativeBasePps(files || []);
  const latest = sel.latestFile;
  const refDayKey = `${referenceDate.getFullYear()}-${referenceDate.getMonth() + 1}-${referenceDate.getDate()}`;
  const fp = buildCacheFingerprint(latest, safeObs, refDayKey);

  if (cachedLinkResult && cachedFingerprint === fp) {
    return cachedLinkResult;
  }

  const index = buildBasePpsStatusIndex(files || []);

  let semVinculoCount = 0;
  let semVinculoValue = 0;
  let rejeitadasCount = 0;
  let rejeitadasValue = 0;
  let aguardandoPpCount = 0;
  let aguardandoPpValue = 0;
  let aguardandoPpAntigasCount = 0;
  let aguardandoPpAntigasValue = 0;
  let aguardandoPpSemDataCount = 0;
  let aguardandoPpSemDataValue = 0;
  let encerradasCount = 0;
  let encerradasValue = 0;

  const items: LinkedOrdemBancariaItem[] = safeObs.map((item) => {
    const val = typeof item.valor === 'number' && Number.isFinite(item.valor) ? item.valor : 0;
    const ppKey = normalizePpLookupKey(item.pp);
    const matched = ppKey ? index.byPp.get(ppKey) : undefined;
    const obIdadeDias = computeObAgeDays(item.dataReferencia, item.dataIso, referenceDate);

    if (!matched) {
      semVinculoCount += 1;
      semVinculoValue += val;
      return {
        ...item,
        situacaoPp: '',
        situacaoPpDescricao: 'Sem vínculo na Base de PPs',
        grupoSituacaoPp: 'sem_vinculo' as const,
        obIdadeDias,
      };
    }

    if (matched.grupo === 'problema_banco') {
      rejeitadasCount += 1;
      rejeitadasValue += val;
    } else if (matched.grupo === 'pago_aguardando_pp') {
      aguardandoPpCount += 1;
      aguardandoPpValue += val;
      if (obIdadeDias === null) {
        aguardandoPpSemDataCount += 1;
        aguardandoPpSemDataValue += val;
      } else if (obIdadeDias > PPNC_ALERTA_DIAS) {
        aguardandoPpAntigasCount += 1;
        aguardandoPpAntigasValue += val;
      }
    } else if (matched.grupo === 'encerrada' || matched.grupo === 'desconhecida') {
      encerradasCount += 1;
      encerradasValue += val;
    }

    return {
      ...item,
      situacaoPp: matched.sigla,
      situacaoPpDescricao: matched.descricao,
      grupoSituacaoPp: matched.grupo,
      obIdadeDias,
    };
  });

  const result: ObPpLinkResult = {
    items,
    hasBasePps: index.hasBasePps,
    basePpsFileName: index.basePpsFileName,
    basePpsExtractedDisplay: index.basePpsExtractedDisplay,
    basePpsExtractedAtIso: index.basePpsExtractedAtIso,
    semVinculoCount,
    semVinculoValue,
    rejeitadasCount,
    rejeitadasValue,
    aguardandoPpCount,
    aguardandoPpValue,
    aguardandoPpAntigasCount,
    aguardandoPpAntigasValue,
    aguardandoPpSemDataCount,
    aguardandoPpSemDataValue,
    encerradasCount,
    encerradasValue,
  };

  cachedFingerprint = fp;
  cachedLinkResult = result;
  return result;
}

/**
 * Decide se um item de OB vinculado entra no seletor escolhido na tela Pagamentos por Fonte.
 *
 * - PPs encerradas (`encerrada`) e não reconhecidas (`desconhecida`, ex.: REE) ficam SEMPRE fora.
 * - `pago_confirmado` (padrão): usa `contaComoPago` (PPCB, CB, CM, PPNC, CBNC quando constante ligada).
 * - `somente_pp_confirmada`: somente grupo `'pago'` (PPCB, CB, CM).
 * - `pago_e_em_andamento`: `contaComoPago` + `'em_andamento'` (AO, OB, LD, LI, II, EI, EN, SD, SI, OP, OS, LA, SA).
 * - `todas_exceto_encerradas`: todas, exceto `'encerrada'` e `'desconhecida'` (inclui RJ e `sem_vinculo`).
 */
export function matchesPagamentosFonteSituacaoFilter(
  grupo: GrupoSituacaoPpVinculo,
  filtro: PagamentosPorFonteSituacaoFiltro,
  incluirAguardandoPp: boolean = PPNC_CONTA_COMO_PAGO
): boolean {
  if (grupo === 'encerrada' || grupo === 'desconhecida') {
    return false;
  }
  switch (filtro) {
    case 'pago_confirmado':
      return contaComoPago(grupo, incluirAguardandoPp);
    case 'somente_pp_confirmada':
      return grupo === 'pago';
    case 'pago_e_em_andamento':
      return contaComoPago(grupo, incluirAguardandoPp) || grupo === 'em_andamento';
    case 'todas_exceto_encerradas':
      return true;
    default:
      return contaComoPago(grupo, incluirAguardandoPp);
  }
}

export function filterLinkedObsBySelector(
  items: LinkedOrdemBancariaItem[],
  filtro: PagamentosPorFonteSituacaoFiltro,
  incluirAguardandoPp: boolean = PPNC_CONTA_COMO_PAGO
): LinkedOrdemBancariaItem[] {
  return items.filter((it) =>
    matchesPagamentosFonteSituacaoFilter(it.grupoSituacaoPp, filtro, incluirAguardandoPp)
  );
}
