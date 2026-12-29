/**
 * Serviço de Qualidade dos Dados e Diagnóstico de Tamanho do Estado no Drive.
 *
 * Responsabilidades:
 * 1. Identificar CNPJs (14 dígitos) que aparecem com nomes diferentes entre planilhas/OBs
 *    e permitir unificação sob um nome oficial único (via supplierAliasService).
 * 2. Identificar fornecedores sem CNPJ válido (14 dígitos).
 * 3. Calcular o tamanho real (em bytes e MB) de cada parte do payload enviado ao Google Drive:
 *    arquivos, índice de OBs, alertas, preferências e outros, alertando quando passar de 30 MB.
 */

import { FileData } from '../types';
import { OrdemBancariaItem } from './ordemBancariaParser';
import {
  formatCpfCnpj,
  normalizeCpfCnpj,
  normalizeSupplierNameForMatching,
} from './documentNormalization';
import {
  parseFavorecidoField,
  resolveEffectiveFavorecidoCol,
} from './excelParser';
import { isManualPpsXlsx } from './sourceDateUtils';
import { isTruncatedSupplierName } from './supplierAliasService';

export const DRIVE_PAYLOAD_WARNING_BYTES = 30 * 1024 * 1024; // 30 MB

export interface DuplicateNameCnpjItem {
  cnpj14: string;
  cnpjFormatted: string;
  names: string[];
  suggestedOfficialName: string;
  currentOfficialAlias: string | null;
  hasUnifiedAlias: boolean;
  occurrences: number;
  sources: string[];
}

export interface SupplierWithoutCnpjItem {
  key: string;
  name: string;
  occurrences: number;
  sources: string[];
}

export interface SupplierDataQualityReport {
  duplicateNameCnpjs: DuplicateNameCnpjItem[];
  /** Fornecedores realmente sem documento válido (nem CNPJ de 14, nem CPF de 11, nem UG) */
  suppliersWithoutCnpj: SupplierWithoutCnpjItem[];
  suppliersWithoutDoc: SupplierWithoutCnpjItem[];
  totalDuplicateCnpjs: number;
  unresolvedDuplicateCnpjs: number;
  totalWithoutCnpj: number;
  totalWithoutDoc: number;
  totalPessoaFisica: number;
  totalUg: number;
}

export type DrivePayloadPartKey =
  | 'arquivos'
  | 'indice_obs'
  | 'alertas'
  | 'preferencias'
  | 'outros';

export interface DrivePayloadPartBreakdown {
  key: DrivePayloadPartKey;
  label: string;
  bytes: number;
  megabytes: number;
  formattedSize: string;
  percent: number;
}

export interface DrivePayloadSizeBreakdown {
  items: DrivePayloadPartBreakdown[];
  totalBytes: number;
  totalMegabytes: number;
  formattedTotal: string;
  warningThresholdBytes: number;
  exceeds30Mb: boolean;
}

const TOTAL_ROW_REGEX = /^(total|subtotal|geral|resumo|consolidado)\b/i;

function cleanDisplayName(raw: string): string {
  return String(raw || '').replace(/\s+/g, ' ').trim();
}

function isIgnorableSupplierName(name: string): boolean {
  const cleaned = cleanDisplayName(name);
  if (!cleaned || cleaned.length < 2) return true;
  if (cleaned === '-' || cleaned === '—' || cleaned === '0') return true;
  if (/^\d+$/.test(cleaned)) return true;
  if (TOTAL_ROW_REGEX.test(cleaned)) return true;
  return false;
}

function pickBestCandidateName(names: string[]): string {
  const sorted = [...names].sort((a, b) => {
    const truncA = isTruncatedSupplierName(a) ? 1 : 0;
    const truncB = isTruncatedSupplierName(b) ? 1 : 0;
    if (truncA !== truncB) return truncA - truncB;
    if (b.length !== a.length) return b.length - a.length;
    return a.localeCompare(b, 'pt-BR');
  });
  return sorted[0] || '';
}

function stageLabel(file: FileData): string {
  switch (file.stage) {
    case 'base_pps':
    case 'pp_prontas':
      return 'Base de PPs';
    case 'obedece':
      return 'Obedece';
    case 'nao_obedece':
      return 'Não obedece';
    case 'ordem_bancaria':
      return 'OBs';
    case 'publicacao':
      return 'Publicação';
    case 'natureza_despesa':
      return 'Nota de Empenho';
    default:
      return file.fileName || 'Outros';
  }
}

/**
 * Analisa a qualidade cadastral dos fornecedores em todas as fontes carregadas:
 * - CNPJs de 14 dígitos que aparecem com 2 ou mais nomes distintos
 * - Fornecedores sem CNPJ válido de 14 dígitos
 */
export function analyzeSupplierDataQuality(
  files: FileData[],
  ordensBancariasList?: OrdemBancariaItem[] | null,
  manualAliases?: Record<string, string>
): SupplierDataQualityReport {
  const aliases = manualAliases || {};

  const byCnpj = new Map<
    string,
    {
      namesByNorm: Map<string, string>;
      occurrences: number;
      sources: Set<string>;
    }
  >();

  const byCpf = new Map<string, Set<string>>();
  const byUg = new Map<string, Set<string>>();

  const withoutDoc = new Map<
    string,
    {
      name: string;
      occurrences: number;
      sources: Set<string>;
    }
  >();

  const registerRecord = (rawName: string, rawCnpj: string, source: string) => {
    const cleanedName = cleanDisplayName(rawName);
    if (isIgnorableSupplierName(cleanedName)) return;

    const parsedDoc = normalizeCpfCnpj(rawCnpj);
    if (parsedDoc.type === 'cnpj' && parsedDoc.digits.length === 14) {
      const cnpjDigits = parsedDoc.digits;
      let bucket = byCnpj.get(cnpjDigits);
      if (!bucket) {
        bucket = {
          namesByNorm: new Map<string, string>(),
          occurrences: 0,
          sources: new Set<string>(),
        };
        byCnpj.set(cnpjDigits, bucket);
      }
      bucket.occurrences += 1;
      bucket.sources.add(source);

      const normName = normalizeSupplierNameForMatching(cleanedName);
      if (normName) {
        const existing = bucket.namesByNorm.get(normName);
        if (!existing || cleanedName.length > existing.length) {
          bucket.namesByNorm.set(normName, cleanedName);
        }
      }
      return;
    }

    // Unidade Gestora (UG, 6+5 dígitos): contabiliza à parte e NUNCA entra em "sem documento"
    if (parsedDoc.type === 'ug' && parsedDoc.digits) {
      let namesSet = byUg.get(parsedDoc.digits);
      if (!namesSet) {
        namesSet = new Set<string>();
        byUg.set(parsedDoc.digits, namesSet);
      }
      const normName = normalizeSupplierNameForMatching(cleanedName);
      if (normName) namesSet.add(normName);
      return;
    }

    // Pessoa Física (CPF válido de 11 dígitos): contabiliza à parte e NUNCA entra em "sem documento"
    if (parsedDoc.type === 'cpf' && parsedDoc.digits.length === 11) {
      let namesSet = byCpf.get(parsedDoc.digits);
      if (!namesSet) {
        namesSet = new Set<string>();
        byCpf.set(parsedDoc.digits, namesSet);
      }
      const normName = normalizeSupplierNameForMatching(cleanedName);
      if (normName) namesSet.add(normName);
      return;
    }

    // Realmente sem documento válido (nem CNPJ de 14, nem CPF de 11, nem UG)
    const normKey = normalizeSupplierNameForMatching(cleanedName);
    if (!normKey) return;
    let noDocEntry = withoutDoc.get(normKey);
    if (!noDocEntry) {
      noDocEntry = {
        name: cleanedName,
        occurrences: 0,
        sources: new Set<string>(),
      };
      withoutDoc.set(normKey, noDocEntry);
    }
    noDocEntry.occurrences += 1;
    noDocEntry.sources.add(source);
    if (cleanedName.length > noDocEntry.name.length) {
      noDocEntry.name = cleanedName;
    }
  };

  for (const file of files || []) {
    if (!file || file.isIgnoredManualFile || isManualPpsXlsx(file.fileName)) continue;
    const rows = file.rows || [];
    if (rows.length === 0) continue;

    const favCol = resolveEffectiveFavorecidoCol(file);
    const cnpjCol = file.detectedCnpjCol || '';
    const source = stageLabel(file);

    for (let i = 0; i < rows.length; i++) {
      const row = rows[i];
      if (!row || typeof row !== 'object') continue;
      const rawFav = favCol ? String(row[favCol] ?? '') : '';
      const rawCnpjCell = cnpjCol ? String(row[cnpjCol] ?? '') : '';
      if (!rawFav && !rawCnpjCell) continue;

      const parsed = parseFavorecidoField(rawFav);
      const effectiveName = parsed.name || rawFav;
      const effectiveCnpj = rawCnpjCell || parsed.cnpj || '';
      registerRecord(effectiveName, effectiveCnpj, source);
    }
  }

  for (const ob of ordensBancariasList || []) {
    if (!ob) continue;
    const parsed = parseFavorecidoField(ob.favorecidoRaw || ob.favorecidoName || '');
    const effectiveName = ob.favorecidoName || parsed.name || ob.favorecidoRaw || '';
    const effectiveCnpj = ob.favorecidoCnpj || parsed.cnpj || '';
    registerRecord(effectiveName, effectiveCnpj, 'OBs');
  }

  const duplicateNameCnpjs: DuplicateNameCnpjItem[] = [];
  for (const [cnpj14, bucket] of byCnpj.entries()) {
    if (bucket.namesByNorm.size < 2) continue;
    const names = Array.from(bucket.namesByNorm.values()).sort((a, b) => {
      const truncA = isTruncatedSupplierName(a) ? 1 : 0;
      const truncB = isTruncatedSupplierName(b) ? 1 : 0;
      if (truncA !== truncB) return truncA - truncB;
      if (b.length !== a.length) return b.length - a.length;
      return a.localeCompare(b, 'pt-BR');
    });
    const currentOfficialAlias = aliases[cnpj14] ? cleanDisplayName(aliases[cnpj14]) : null;
    duplicateNameCnpjs.push({
      cnpj14,
      cnpjFormatted: formatCpfCnpj(cnpj14),
      names,
      suggestedOfficialName: currentOfficialAlias || pickBestCandidateName(names),
      currentOfficialAlias,
      hasUnifiedAlias: Boolean(currentOfficialAlias),
      occurrences: bucket.occurrences,
      sources: Array.from(bucket.sources).sort((a, b) => a.localeCompare(b, 'pt-BR')),
    });
  }

  duplicateNameCnpjs.sort((a, b) => {
    if (a.hasUnifiedAlias !== b.hasUnifiedAlias) return a.hasUnifiedAlias ? 1 : -1;
    if (b.names.length !== a.names.length) return b.names.length - a.names.length;
    if (b.occurrences !== a.occurrences) return b.occurrences - a.occurrences;
    return a.suggestedOfficialName.localeCompare(b.suggestedOfficialName, 'pt-BR');
  });

  // Remove da lista "sem documento" nomes que já foram resolvidos com CNPJ, CPF ou UG válido em outra fonte
  const knownNamesWithDoc = new Set<string>();
  for (const bucket of byCnpj.values()) {
    for (const normName of bucket.namesByNorm.keys()) {
      knownNamesWithDoc.add(normName);
    }
  }
  for (const namesSet of byCpf.values()) {
    for (const normName of namesSet) {
      knownNamesWithDoc.add(normName);
    }
  }
  for (const namesSet of byUg.values()) {
    for (const normName of namesSet) {
      knownNamesWithDoc.add(normName);
    }
  }

  const suppliersWithoutDoc: SupplierWithoutCnpjItem[] = [];
  for (const [normKey, entry] of withoutDoc.entries()) {
    if (knownNamesWithDoc.has(normKey)) continue;
    suppliersWithoutDoc.push({
      key: normKey,
      name: entry.name,
      occurrences: entry.occurrences,
      sources: Array.from(entry.sources).sort((a, b) => a.localeCompare(b, 'pt-BR')),
    });
  }

  suppliersWithoutDoc.sort((a, b) => {
    if (b.occurrences !== a.occurrences) return b.occurrences - a.occurrences;
    return a.name.localeCompare(b.name, 'pt-BR');
  });

  return {
    duplicateNameCnpjs,
    suppliersWithoutCnpj: suppliersWithoutDoc,
    suppliersWithoutDoc,
    totalDuplicateCnpjs: duplicateNameCnpjs.length,
    unresolvedDuplicateCnpjs: duplicateNameCnpjs.filter((d) => !d.hasUnifiedAlias).length,
    totalWithoutCnpj: suppliersWithoutDoc.length,
    totalWithoutDoc: suppliersWithoutDoc.length,
    totalPessoaFisica: byCpf.size,
    totalUg: byUg.size,
  };
}

export function utf8ByteLength(text: string): number {
  if (!text) return 0;
  if (typeof TextEncoder !== 'undefined') {
    return new TextEncoder().encode(text).length;
  }
  return text.length;
}

export function formatByteSize(bytes: number): string {
  const safe = Math.max(0, Number.isFinite(bytes) ? bytes : 0);
  if (safe < 1024) {
    return `${Math.round(safe)} B`;
  }
  if (safe < 1024 * 1024) {
    return `${(safe / 1024).toFixed(1).replace('.', ',')} KB`;
  }
  return `${(safe / (1024 * 1024)).toFixed(2).replace('.', ',')} MB`;
}

function safeJsonBytes(value: unknown): number {
  if (value === undefined || value === null) return 0;
  try {
    return utf8ByteLength(JSON.stringify(value));
  } catch {
    return 0;
  }
}

/**
 * Calcula a distribuição do tamanho do JSON salvo no Google Drive por bloco lógico.
 */
export function computeDrivePayloadSizeBreakdown(parts: {
  filesSummary: unknown;
  compactObIndex: unknown;
  alerts: unknown;
  preferences: unknown;
  other?: unknown;
}): DrivePayloadSizeBreakdown {
  const rawSizes: Array<{ key: DrivePayloadPartKey; label: string; bytes: number }> = [
    { key: 'arquivos', label: 'Arquivos (planilhas)', bytes: safeJsonBytes(parts.filesSummary) },
    { key: 'indice_obs', label: 'Índice de OBs', bytes: safeJsonBytes(parts.compactObIndex) },
    { key: 'alertas', label: 'Alertas e eventos', bytes: safeJsonBytes(parts.alerts) },
    { key: 'preferencias', label: 'Preferências e cadastro', bytes: safeJsonBytes(parts.preferences) },
    { key: 'outros', label: 'Outros (métricas, publicação, conciliação)', bytes: safeJsonBytes(parts.other) },
  ];

  const totalBytes = rawSizes.reduce((acc, item) => acc + item.bytes, 0);
  const items: DrivePayloadPartBreakdown[] = rawSizes.map((item) => ({
    key: item.key,
    label: item.label,
    bytes: item.bytes,
    megabytes: item.bytes / (1024 * 1024),
    formattedSize: formatByteSize(item.bytes),
    percent: totalBytes > 0 ? (item.bytes / totalBytes) * 100 : 0,
  }));

  const totalMegabytes = totalBytes / (1024 * 1024);

  return {
    items,
    totalBytes,
    totalMegabytes,
    formattedTotal: formatByteSize(totalBytes),
    warningThresholdBytes: DRIVE_PAYLOAD_WARNING_BYTES,
    exceeds30Mb: totalBytes > DRIVE_PAYLOAD_WARNING_BYTES,
  };
}
