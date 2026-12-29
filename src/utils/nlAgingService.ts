/**
 * Análise da fila de liquidações (Obedece e Não obedece) por exercício fiscal da NL
 * e por faixa de idade (Data Aceite com fallback no ano da NL).
 *
 * Não altera nenhum cálculo ou total consolidado do painel principal.
 */

import { FileData } from '../types';
import {
  parseCurrencyValue,
  parseFavorecidoField,
  resolveEffectiveFavorecidoCol,
} from './excelParser';
import {
  buildGeneratedPpNlIndex,
  checkNlAlreadyConvertedToPp,
  normalizeNlKey,
} from './nlQueueDedupe';
import { computeObAgeDays, parseObDateToUtcMs } from './obPpStatus';
import { normalizeCpfCnpj, normalizeSupplierNameForMatching } from './documentNormalization';
import { resolveOfficialSupplierDisplayName } from './supplierAliasService';

export type NlAgeBucketKey =
  | 'ate_30'
  | '31_90'
  | '91_365'
  | '1_5_anos'
  | 'mais_5_anos';

export interface NlAgeBucket {
  key: NlAgeBucketKey;
  label: string;
  obedeceCount: number;
  obedeceValor: number;
  naoObedeceCount: number;
  naoObedeceValor: number;
  totalCount: number;
  totalValor: number;
}

export interface PriorYearCreditorSummary {
  key: string;
  fornecedor: string;
  cnpj: string;
  qtdNls: number;
  valorTotal: number;
  obedeceValor: number;
  naoObedeceValor: number;
  nlMaisAntiga: string;
  anoMaisAntigo: number;
}

export interface SupplierFiscalYearFlag {
  hasCurrentYearNl: boolean;
  hasPriorYearNl: boolean;
  currentYearValor: number;
  priorYearValor: number;
}

export interface NlQueueAgingSummary {
  referenceYear: number;
  totalQueueCount: number;
  totalQueueValor: number;
  exercicioAtualCount: number;
  exercicioAtualValor: number;
  exerciciosAnterioresCount: number;
  exerciciosAnterioresValor: number;
  buckets: NlAgeBucket[];
  topPriorYearCreditors: PriorYearCreditorSummary[];
  supplierYearFlags: Record<string, SupplierFiscalYearFlag>;
}

const NL_YEAR_REGEX = /\b(20\d{2})NL\d{4,}\b/i;

export function parseNlYear(nlRaw?: string | null): number | null {
  if (!nlRaw) return null;
  const m = String(nlRaw).trim().toUpperCase().match(NL_YEAR_REGEX);
  if (!m) return null;
  const year = Number(m[1]);
  return Number.isFinite(year) && year >= 2000 && year <= 2099 ? year : null;
}

export function classifyNlAgeBucket(ageDays: number): NlAgeBucketKey {
  if (ageDays <= 30) return 'ate_30';
  if (ageDays <= 90) return '31_90';
  if (ageDays <= 365) return '91_365';
  if (ageDays <= 365 * 5) return '1_5_anos';
  return 'mais_5_anos';
}

function readCellStr(row: Record<string, any>, col?: string): string {
  if (!col || !row) return '';
  const v = row[col];
  return v === null || v === undefined ? '' : String(v).trim();
}

function readRowValor(row: Record<string, any>, file: FileData): number {
  const col = file.detectedValorCol;
  if (col && row[col] !== undefined && row[col] !== null && row[col] !== '') {
    return Math.max(0, parseCurrencyValue(row[col]));
  }
  const fallback = (file.headers || []).find((h) => /valor|vlr|liquido/i.test(h));
  if (fallback && row[fallback] !== undefined) {
    return Math.max(0, parseCurrencyValue(row[fallback]));
  }
  return 0;
}

function findAceiteDateInRow(row: Record<string, any>, file: FileData): string | number | Date | null {
  const candidates = [
    file.detectedDataAceiteCol,
    ...(file.headers || []).filter((h) => /aceite|data.*liquida|dt.*aceite/i.test(h)),
    file.detectedDataCol,
  ].filter(Boolean) as string[];

  const seen = new Set<string>();
  for (const col of candidates) {
    if (seen.has(col)) continue;
    seen.add(col);
    const rawVal = row ? row[col] : undefined;
    if (rawVal === null || rawVal === undefined || rawVal === '') continue;
    if (typeof rawVal === 'string') {
      const trimmed = rawVal.trim();
      if (!trimmed || trimmed === '-' || trimmed === '0') continue;
    }
    if (parseObDateToUtcMs(rawVal) !== null) {
      return rawVal;
    }
  }
  return null;
}

function readNlFromRow(row: Record<string, any>, file: FileData): string {
  const direct =
    readCellStr(row, file.detectedNumeroCol) ||
    Object.values(row)
      .map((v) => String(v || ''))
      .find((s) => NL_YEAR_REGEX.test(s)) ||
    '';
  return normalizeNlKey(direct);
}

export function getSupplierFlagLookupKeys(name: string, cnpj?: string | null): string[] {
  const keys: string[] = [];
  const doc = normalizeCpfCnpj(cnpj && cnpj !== 'N/I' ? cnpj : '');
  if (doc.digits.length >= 11) keys.push(`DOC:${doc.digits}`);
  const norm = normalizeSupplierNameForMatching(name || '');
  if (norm) keys.push(`NAME:${norm}`);
  return keys;
}

export function analyzeNlQueueAging(
  files: FileData[],
  referenceDate: Date = new Date()
): NlQueueAgingSummary {
  const safeFiles = Array.isArray(files) ? files : [];
  const referenceYear = referenceDate.getFullYear();
  const nlIndex = buildGeneratedPpNlIndex(safeFiles);

  const bucketsMap: Record<NlAgeBucketKey, NlAgeBucket> = {
    ate_30: {
      key: 'ate_30',
      label: 'Até 30 dias',
      obedeceCount: 0,
      obedeceValor: 0,
      naoObedeceCount: 0,
      naoObedeceValor: 0,
      totalCount: 0,
      totalValor: 0,
    },
    '31_90': {
      key: '31_90',
      label: '31 a 90 dias',
      obedeceCount: 0,
      obedeceValor: 0,
      naoObedeceCount: 0,
      naoObedeceValor: 0,
      totalCount: 0,
      totalValor: 0,
    },
    '91_365': {
      key: '91_365',
      label: '91 a 365 dias',
      obedeceCount: 0,
      obedeceValor: 0,
      naoObedeceCount: 0,
      naoObedeceValor: 0,
      totalCount: 0,
      totalValor: 0,
    },
    '1_5_anos': {
      key: '1_5_anos',
      label: '1 a 5 anos',
      obedeceCount: 0,
      obedeceValor: 0,
      naoObedeceCount: 0,
      naoObedeceValor: 0,
      totalCount: 0,
      totalValor: 0,
    },
    mais_5_anos: {
      key: 'mais_5_anos',
      label: 'Mais de 5 anos',
      obedeceCount: 0,
      obedeceValor: 0,
      naoObedeceCount: 0,
      naoObedeceValor: 0,
      totalCount: 0,
      totalValor: 0,
    },
  };

  let totalQueueCount = 0;
  let totalQueueValor = 0;
  let exercicioAtualCount = 0;
  let exercicioAtualValor = 0;
  let exerciciosAnterioresCount = 0;
  let exerciciosAnterioresValor = 0;

  const priorCreditorsMap = new Map<string, PriorYearCreditorSummary>();
  const supplierYearFlags: Record<string, SupplierFiscalYearFlag> = {};
  const seenStageNl = new Set<string>();

  for (const file of safeFiles) {
    if (!file || (file.stage !== 'obedece' && file.stage !== 'nao_obedece')) continue;
    if (!Array.isArray(file.rows) || file.rows.length === 0) continue;

    const isObedece = file.stage === 'obedece';
    const favCol = resolveEffectiveFavorecidoCol(file);
    const cnpjCol = file.detectedCnpjCol;

    for (let idx = 0; idx < file.rows.length; idx++) {
      const row = file.rows[idx];
      const valor = readRowValor(row, file);
      if (valor <= 0) continue;

      const nlKey = readNlFromRow(row, file);
      if (nlKey) {
        const dedupeKey = `${file.stage}::${nlKey}`;
        if (seenStageNl.has(dedupeKey)) continue;
        seenStageNl.add(dedupeKey);
        if (checkNlAlreadyConvertedToPp(nlKey, nlIndex)) continue;
      }

      const rawFav = favCol ? row[favCol] : '';
      const parsed = parseFavorecidoField(rawFav);
      const explicitCnpj = cnpjCol ? readCellStr(row, cnpjCol) : '';
      const finalCnpj = parsed.cnpj && parsed.cnpj !== 'N/I' ? parsed.cnpj : explicitCnpj;
      const rawName = parsed.name || 'Credor não identificado';
      const displayName = resolveOfficialSupplierDisplayName(rawName, finalCnpj).displayName;

      const nlYear = parseNlYear(nlKey);
      const isPriorYear = nlYear !== null && nlYear < referenceYear;
      const isCurrentYear = nlYear === null || nlYear >= referenceYear;

      totalQueueCount += 1;
      totalQueueValor += valor;

      if (isPriorYear) {
        exerciciosAnterioresCount += 1;
        exerciciosAnterioresValor += valor;
      } else {
        exercicioAtualCount += 1;
        exercicioAtualValor += valor;
      }

      // Flags por fornecedor para o filtro na tabela principal
      for (const flagKey of getSupplierFlagLookupKeys(rawName, finalCnpj)) {
        if (!supplierYearFlags[flagKey]) {
          supplierYearFlags[flagKey] = {
            hasCurrentYearNl: false,
            hasPriorYearNl: false,
            currentYearValor: 0,
            priorYearValor: 0,
          };
        }
        if (isPriorYear) {
          supplierYearFlags[flagKey].hasPriorYearNl = true;
          supplierYearFlags[flagKey].priorYearValor += valor;
        } else if (isCurrentYear) {
          supplierYearFlags[flagKey].hasCurrentYearNl = true;
          supplierYearFlags[flagKey].currentYearValor += valor;
        }
      }

      // Idade pela Data Aceite (fallback: 01/07 do ano da NL; sem data nem ano -> 0 dias)
      const aceiteRaw = findAceiteDateInRow(row, file);
      let ageDays = aceiteRaw !== null ? computeObAgeDays(aceiteRaw, undefined, referenceDate) : null;
      if (ageDays === null && nlYear !== null) {
        ageDays = computeObAgeDays(`01/07/${nlYear}`, `${nlYear}-07-01`, referenceDate);
      }
      const safeAge = ageDays !== null && ageDays >= 0 ? ageDays : 0;
      const bucketKey = classifyNlAgeBucket(safeAge);
      const bucket = bucketsMap[bucketKey];
      bucket.totalCount += 1;
      bucket.totalValor += valor;
      if (isObedece) {
        bucket.obedeceCount += 1;
        bucket.obedeceValor += valor;
      } else {
        bucket.naoObedeceCount += 1;
        bucket.naoObedeceValor += valor;
      }

      // Acumula credores com NLs de exercícios anteriores
      if (isPriorYear && nlYear !== null) {
        const doc = normalizeCpfCnpj(finalCnpj);
        const credKey = doc.digits.length >= 11 ? doc.digits : normalizeSupplierNameForMatching(displayName);
        let cred = priorCreditorsMap.get(credKey);
        if (!cred) {
          cred = {
            key: credKey,
            fornecedor: displayName,
            cnpj: finalCnpj,
            qtdNls: 0,
            valorTotal: 0,
            obedeceValor: 0,
            naoObedeceValor: 0,
            nlMaisAntiga: nlKey,
            anoMaisAntigo: nlYear,
          };
          priorCreditorsMap.set(credKey, cred);
        }
        cred.qtdNls += 1;
        cred.valorTotal += valor;
        if (isObedece) cred.obedeceValor += valor;
        else cred.naoObedeceValor += valor;
        if (nlYear < cred.anoMaisAntigo || (nlYear === cred.anoMaisAntigo && nlKey < cred.nlMaisAntiga)) {
          cred.anoMaisAntigo = nlYear;
          cred.nlMaisAntiga = nlKey;
        }
      }
    }
  }

  const bucketsOrder: NlAgeBucketKey[] = [
    'ate_30',
    '31_90',
    '91_365',
    '1_5_anos',
    'mais_5_anos',
  ];

  const buckets = bucketsOrder.map((k) => {
    const b = bucketsMap[k];
    return {
      ...b,
      obedeceValor: Math.round(b.obedeceValor * 100) / 100,
      naoObedeceValor: Math.round(b.naoObedeceValor * 100) / 100,
      totalValor: Math.round(b.totalValor * 100) / 100,
    };
  });

  const topPriorYearCreditors = Array.from(priorCreditorsMap.values())
    .map((c) => ({
      ...c,
      valorTotal: Math.round(c.valorTotal * 100) / 100,
      obedeceValor: Math.round(c.obedeceValor * 100) / 100,
      naoObedeceValor: Math.round(c.naoObedeceValor * 100) / 100,
    }))
    .sort((a, b) => b.valorTotal - a.valorTotal)
    .slice(0, 10);

  return {
    referenceYear,
    totalQueueCount,
    totalQueueValor: Math.round(totalQueueValor * 100) / 100,
    exercicioAtualCount,
    exercicioAtualValor: Math.round(exercicioAtualValor * 100) / 100,
    exerciciosAnterioresCount,
    exerciciosAnterioresValor: Math.round(exerciciosAnterioresValor * 100) / 100,
    buckets,
    topPriorYearCreditors,
    supplierYearFlags,
  };
}
