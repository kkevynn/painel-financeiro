/**
 * Utilitários de data/hora de extração das fontes SIGEF, seleção do relatório
 * mais recente da Base de PPs, bloqueio de planilhas manuais obsoletas (PPs.xlsx)
 * e limpeza de cabeçalhos numéricos/metadados em Obedece e Não obedece.
 */

import { FileData } from '../types';
import { classifySituacaoSigef } from './situacoesSigef';

const EXCEL_EPOCH_UTC_MS = Date.UTC(1899, 11, 30, 0, 0, 0);
const STALE_THRESHOLD_MS = 24 * 60 * 60 * 1000;

/**
 * Identifica a planilha manual antiga `PPs.xlsx` que não é mais usada.
 */
export function isManualPpsXlsx(fileName?: string | null): boolean {
  if (!fileName) return false;
  const base = fileName
    .split(/[\\/]/)
    .pop()
    ?.trim()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase();
  if (!base) return false;
  return base === 'pps.xlsx' || base === 'pps.xls' || base === 'pps.csv';
}

/**
 * Converte serial numérico do Excel (inclusive fração de hora, ex.: 46363.2729)
 * em ISO local sem deslocamento de fuso (`YYYY-MM-DDTHH:mm:ss`) e timestamp.
 */
export function parseExcelSerialDateTime(serial: unknown): {
  iso: string;
  timestampMs: number;
  displayShort: string;
} | null {
  let num: number;
  if (typeof serial === 'number') {
    num = serial;
  } else if (typeof serial === 'string') {
    const cleaned = serial.trim().replace(',', '.');
    if (!/^\d{5}(?:\.\d+)?$/.test(cleaned)) return null;
    num = Number(cleaned);
  } else {
    return null;
  }

  if (!Number.isFinite(num) || num < 38000 || num > 65000) return null;

  const msFromEpoch = Math.round(num * 86400 * 1000);
  const d = new Date(EXCEL_EPOCH_UTC_MS + msFromEpoch);
  const year = d.getUTCFullYear();
  const month = d.getUTCMonth() + 1;
  const day = d.getUTCDate();
  const hours = d.getUTCHours();
  const minutes = d.getUTCMinutes();
  const seconds = d.getUTCSeconds();

  if (year < 2015 || year > 2050) return null;

  const pad = (n: number) => String(n).padStart(2, '0');
  const iso = `${year}-${pad(month)}-${pad(day)}T${pad(hours)}:${pad(minutes)}:${pad(seconds)}`;
  const localDate = new Date(year, month - 1, day, hours, minutes, seconds);
  const displayShort = `${pad(day)}/${pad(month)} ${pad(hours)}:${pad(minutes)}`;

  return {
    iso,
    timestampMs: localDate.getTime(),
    displayShort,
  };
}

/**
 * Extrai a data/hora de extração a partir do nome do arquivo SIGEF.
 * Ex.: `Relatorio_07122026064241.xls` -> `07/12/2026 06:42:41`
 */
export function parseSigefFileNameTimestamp(fileName?: string | null): {
  iso: string;
  timestampMs: number;
  displayShort: string;
} | null {
  if (!fileName) return null;
  const pad = (n: number) => String(n).padStart(2, '0');

  // Padrão SIGEF: DDMMYYYYHHMMSS (ex.: Relatorio_07122026064241.xls)
  const m14 = fileName.match(/(?:^|[^0-9])(\d{2})(\d{2})(20\d{2})(\d{2})(\d{2})(\d{2})(?:[^0-9]|$)/);
  if (m14) {
    const dd = Number(m14[1]);
    const mm = Number(m14[2]);
    const yyyy = Number(m14[3]);
    const hh = Number(m14[4]);
    const min = Number(m14[5]);
    const ss = Number(m14[6]);
    if (mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31 && hh <= 23 && min <= 59 && ss <= 59) {
      const localDate = new Date(yyyy, mm - 1, dd, hh, min, ss);
      return {
        iso: `${yyyy}-${pad(mm)}-${pad(dd)}T${pad(hh)}:${pad(min)}:${pad(ss)}`,
        timestampMs: localDate.getTime(),
        displayShort: `${pad(dd)}/${pad(mm)} ${pad(hh)}:${pad(min)}`,
      };
    }
  }

  // Padrão alternativo: YYYYMMDDHHMMSS
  const mIso14 = fileName.match(/(?:^|[^0-9])(20\d{2})(\d{2})(\d{2})[_-]?(\d{2})(\d{2})(\d{2})(?:[^0-9]|$)/);
  if (mIso14) {
    const yyyy = Number(mIso14[1]);
    const mm = Number(mIso14[2]);
    const dd = Number(mIso14[3]);
    const hh = Number(mIso14[4]);
    const min = Number(mIso14[5]);
    const ss = Number(mIso14[6]);
    if (mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31 && hh <= 23 && min <= 59 && ss <= 59) {
      const localDate = new Date(yyyy, mm - 1, dd, hh, min, ss);
      return {
        iso: `${yyyy}-${pad(mm)}-${pad(dd)}T${pad(hh)}:${pad(min)}:${pad(ss)}`,
        timestampMs: localDate.getTime(),
        displayShort: `${pad(dd)}/${pad(mm)} ${pad(hh)}:${pad(min)}`,
      };
    }
  }

  return null;
}

/**
 * Analisa as primeiras linhas de uma matriz Obedece / Não obedece para encontrar
 * a célula de data serial (ex.: 46363.2729) próxima a "Ultima atualização".
 */
export function extractObedeceHeaderSerialDate(matrix: any[][]): string | undefined {
  if (!Array.isArray(matrix) || matrix.length === 0) return undefined;
  const maxScanRows = Math.min(matrix.length, 6);

  for (let r = 0; r < maxScanRows; r++) {
    const row = matrix[r];
    if (!Array.isArray(row)) continue;

    let hasUltimaAtualizacao = false;
    for (let c = 0; c < row.length; c++) {
      const cellStr = String(row[c] ?? '')
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .toLowerCase()
        .trim();
      if (cellStr.includes('ultima atualizac') || cellStr.includes('atualizado em')) {
        hasUltimaAtualizacao = true;
        break;
      }
    }

    if (hasUltimaAtualizacao) {
      // Busca serial ou string de data na mesma linha ou na linha logo acima/abaixo
      const candidateRows = [row, matrix[r - 1], matrix[r + 1]].filter(Array.isArray) as any[][];
      for (const cRow of candidateRows) {
        for (const cell of cRow) {
          const parsedSerial = parseExcelSerialDateTime(cell);
          if (parsedSerial) return parsedSerial.iso;

          if (typeof cell === 'string') {
            const mBr = cell.match(/(\d{2})\/(\d{2})\/(20\d{2})(?:\s+(\d{2}):(\d{2})(?::(\d{2}))?)?/);
            if (mBr) {
              const [, dd, mm, yyyy, hh = '00', min = '00', ss = '00'] = mBr;
              return `${yyyy}-${mm}-${dd}T${hh}:${min}:${ss}`;
            }
          }
        }
      }
    }
  }

  return undefined;
}

/**
 * Identifica nomes de coluna que são metadados do topo das planilhas Obedece / Não obedece
 * (ex.: número serial de data, "Ultima atualização", totalizador numérico no cabeçalho)
 * e não devem ser tratados como colunas de dados.
 */
export function isMetadataHeaderColumn(headerName: string): boolean {
  const raw = String(headerName ?? '').trim();
  if (!raw) return true;

  const norm = raw
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .trim();

  if (norm.includes('ultima atualizac')) return true;
  if (/^__empty(_\d+)?$/i.test(norm)) return true;

  // Cabeçalho puramente numérico (serial de data ou totalizador de valor monetário)
  if (/^\d+(?:[.,]\d+)?$/.test(raw)) return true;
  if (/^r\$\s*\d[\d.,]*$/i.test(raw)) return true;
  if (/^\d{1,3}(?:\.\d{3})+(?:,\d{1,2})?$/.test(raw)) return true;

  return false;
}

function parseIsoToLocalTimestamp(iso?: string): {
  iso: string;
  timestampMs: number;
  displayShort: string;
} | null {
  if (!iso) return null;
  const pad = (n: number) => String(n).padStart(2, '0');

  // Local ISO sem Z (YYYY-MM-DDTHH:mm:ss)
  const localMatch = iso.match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})(?::(\d{2}))?$/);
  if (localMatch) {
    const [, y, m, d, hh, min, ss = '00'] = localMatch;
    const dt = new Date(Number(y), Number(m) - 1, Number(d), Number(hh), Number(min), Number(ss));
    if (!isNaN(dt.getTime())) {
      return {
        iso: `${y}-${m}-${d}T${hh}:${min}:${ss}`,
        timestampMs: dt.getTime(),
        displayShort: `${d}/${m} ${hh}:${min}`,
      };
    }
  }

  const dt = new Date(iso);
  if (isNaN(dt.getTime())) return null;
  return {
    iso: dt.toISOString(),
    timestampMs: dt.getTime(),
    displayShort: `${pad(dt.getDate())}/${pad(dt.getMonth() + 1)} ${pad(dt.getHours())}:${pad(dt.getMinutes())}`,
  };
}

export interface FileExtractionTimestampInfo {
  timestampMs: number;
  displayShort: string;
  iso: string;
  origin: 'filename' | 'header_cell' | 'imported_at' | 'none';
}

/**
 * Determina a data/hora oficial de extração de um FileData:
 * 1. Nome do arquivo SIGEF (Relatorio_DDMMYYYYHHMMSS.xls)
 * 2. Célula de atualização extraída do cabeçalho (Obedece / Não obedece)
 * 3. Data/hora da importação (`importedAtIso`)
 */
export function extractFileExtractionTimestamp(file: {
  fileName?: string;
  sourceExtractedAtIso?: string;
  importedAtIso?: string;
}): FileExtractionTimestampInfo {
  const fromName = parseSigefFileNameTimestamp(file.fileName);
  if (fromName) {
    return { ...fromName, origin: 'filename' };
  }

  const fromHeader = parseIsoToLocalTimestamp(file.sourceExtractedAtIso);
  if (fromHeader) {
    return { ...fromHeader, origin: 'header_cell' };
  }

  const fromImport = parseIsoToLocalTimestamp(file.importedAtIso);
  if (fromImport) {
    return { ...fromImport, origin: 'imported_at' };
  }

  return {
    timestampMs: 0,
    displayShort: '',
    iso: '',
    origin: 'none',
  };
}

function normalizePpToken(val: unknown): string {
  if (val === null || val === undefined) return '';
  const s = String(val).trim().toUpperCase();
  const m = s.match(/\b(20\d{2}PP\d{4,})\b/);
  if (m) return m[1];
  return s.replace(/\s+/g, '');
}

function parseSimpleCurrency(val: unknown): number {
  if (typeof val === 'number') return Number.isFinite(val) ? val : 0;
  if (val === null || val === undefined) return 0;
  const s = String(val).replace(/R\$/gi, '').trim();
  if (!s) return 0;
  const cleaned = s.includes(',') ? s.replace(/\./g, '').replace(',', '.') : s;
  const n = Number(cleaned.replace(/[^0-9.-]/g, ''));
  return Number.isFinite(n) ? n : 0;
}

function readPpFromRow(row: Record<string, any>, detectedPpCol?: string): string {
  if (detectedPpCol && row[detectedPpCol] !== undefined) {
    const tok = normalizePpToken(row[detectedPpCol]);
    if (tok) return tok;
  }
  for (const [k, v] of Object.entries(row)) {
    const lk = k.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    if (lk === 'pp' || lk.includes('numero pp') || lk.includes('preparacao') || lk.includes('nº pp')) {
      const tok = normalizePpToken(v);
      if (tok) return tok;
    }
  }
  for (const v of Object.values(row)) {
    if (typeof v === 'string' && /20\d{2}PP\d{4,}/i.test(v)) {
      const tok = normalizePpToken(v);
      if (tok) return tok;
    }
  }
  return '';
}

function readSitFromRow(row: Record<string, any>, detectedSitCol?: string): string {
  if (detectedSitCol && row[detectedSitCol] !== undefined) {
    return String(row[detectedSitCol] ?? '').trim();
  }
  for (const [k, v] of Object.entries(row)) {
    const lk = k.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    if (lk.includes('situac') || lk === 'status' || lk === 'sit') {
      return String(v ?? '').trim();
    }
  }
  return '';
}

function readValFromRow(row: Record<string, any>, detectedValCol?: string): number {
  if (detectedValCol && row[detectedValCol] !== undefined) {
    return parseSimpleCurrency(row[detectedValCol]);
  }
  for (const [k, v] of Object.entries(row)) {
    const lk = k.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
    if (lk.includes('valor')) {
      const n = parseSimpleCurrency(v);
      if (n > 0) return n;
    }
  }
  return 0;
}

export interface AuthoritativeBasePpsSelection {
  latestFile: FileData | null;
  olderFiles: FileData[];
  ignoredManualFiles: FileData[];
  latestPpKeys: Set<string>;
  onlyInOlderPpKeys: Set<string>;
  onlyInOlderCount: number;
  onlyInOlderValue: number;
  extractionHistory: Array<{
    fileName: string;
    extractedAtIso: string;
    displayShort: string;
    rowsCount: number;
    isLatest: boolean;
  }>;
}

/**
 * Seleciona o relatório mais recente da Base de PPs como única fonte oficial
 * da situação de cada PP. Ignora a planilha manual `PPs.xlsx` e contabiliza
 * PPs que aparecem apenas em relatórios antigos (ficando fora de todos os totais).
 */
export function selectAuthoritativeBasePps(files: FileData[]): AuthoritativeBasePpsSelection {
  const allBasePps = (files || []).filter(
    (f) => f && (f.stage === 'base_pps' || f.stage === 'pp_prontas')
  );

  const ignoredManualFiles: FileData[] = [];
  const validCandidates: Array<{ file: FileData; ts: FileExtractionTimestampInfo; origIdx: number }> = [];

  allBasePps.forEach((file, origIdx) => {
    if (file.isIgnoredManualFile || isManualPpsXlsx(file.fileName)) {
      ignoredManualFiles.push(file);
      return;
    }
    if (Array.isArray(file.rows) && file.rows.length > 0) {
      validCandidates.push({
        file,
        ts: extractFileExtractionTimestamp(file),
        origIdx,
      });
    }
  });

  // Ordena do mais recente para o mais antigo (desempate: mais recente no array de upload)
  validCandidates.sort((a, b) => {
    if (b.ts.timestampMs !== a.ts.timestampMs) {
      return b.ts.timestampMs - a.ts.timestampMs;
    }
    return b.origIdx - a.origIdx;
  });

  const latestFile = validCandidates[0]?.file || null;
  const olderFiles = validCandidates.slice(1).map((c) => c.file);

  const latestPpKeys = new Set<string>();
  if (latestFile) {
    for (const row of latestFile.rows) {
      const pp = readPpFromRow(row, latestFile.detectedPpCol);
      if (pp) latestPpKeys.add(pp);
    }
  }

  const onlyInOlderPpKeys = new Set<string>();
  let onlyInOlderValue = 0;

  for (const oldFile of olderFiles) {
    for (const row of oldFile.rows) {
      const pp = readPpFromRow(row, oldFile.detectedPpCol);
      if (!pp || latestPpKeys.has(pp) || onlyInOlderPpKeys.has(pp)) continue;
      const sit = readSitFromRow(row, oldFile.detectedSituacaoCol);
      const cls = classifySituacaoSigef(sit, 'PP');
      if (cls.isEncerrada) continue;
      onlyInOlderPpKeys.add(pp);
      onlyInOlderValue += Math.max(0, readValFromRow(row, oldFile.detectedValorCol));
    }
  }

  const extractionHistory = validCandidates.map((c, idx) => ({
    fileName: c.file.fileName,
    extractedAtIso: c.ts.iso,
    displayShort: c.ts.displayShort,
    rowsCount: c.file.rows.length,
    isLatest: idx === 0,
  }));

  return {
    latestFile,
    olderFiles,
    ignoredManualFiles,
    latestPpKeys,
    onlyInOlderPpKeys,
    onlyInOlderCount: onlyInOlderPpKeys.size,
    onlyInOlderValue,
    extractionHistory,
  };
}

export interface SourceFreshnessEntry {
  stage: 'base_pps' | 'obedece' | 'nao_obedece' | 'ordem_bancaria';
  label: string;
  fileName: string;
  displayShort: string;
  timestampMs: number;
  isStale: boolean;
}

export interface SourcesFreshnessOptions {
  ordensBancariasList?: Array<{ dataReferencia?: string; dataIso?: string }> | null;
  ordensBancariasFileName?: string | null;
  staleThresholdHours?: number;
}

export interface SourcesFreshnessSummary {
  entries: SourceFreshnessEntry[];
  formattedLine: string;
  hasStaleSource: boolean;
  staleLabels: string[];
  ignoredManualFileNames: string[];
}

function parseSimpleDateToLocalMs(raw?: string | null): {
  timestampMs: number;
  displayShort: string;
} | null {
  if (!raw) return null;
  const s = String(raw).trim();
  if (!s) return null;
  const pad = (n: number) => String(n).padStart(2, '0');

  const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) {
    const y = Number(iso[1]);
    const m = Number(iso[2]);
    const d = Number(iso[3]);
    if (y >= 2015 && y <= 2050 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return {
        timestampMs: new Date(y, m - 1, d, 23, 59, 59).getTime(),
        displayShort: `${pad(d)}/${pad(m)}/${y}`,
      };
    }
  }

  const br = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](20\d{2})/);
  if (br) {
    const d = Number(br[1]);
    const m = Number(br[2]);
    const y = Number(br[3]);
    if (y >= 2015 && y <= 2050 && m >= 1 && m <= 12 && d >= 1 && d <= 31) {
      return {
        timestampMs: new Date(y, m - 1, d, 23, 59, 59).getTime(),
        displayShort: `${pad(d)}/${pad(m)}/${y}`,
      };
    }
  }

  const serial = parseExcelSerialDateTime(s);
  if (serial) {
    return {
      timestampMs: serial.timestampMs,
      displayShort: serial.displayShort,
    };
  }

  return null;
}

/**
 * Monta o resumo compacto de atualização das fontes principais (Base de PPs, Obedece, Não obedece e OBs)
 * para exibir no topo do painel principal, no cabeçalho do extrato e nas pendências de frescor.
 */
export function buildSourcesFreshnessSummary(
  files: FileData[],
  nowMs: number = Date.now(),
  options?: SourcesFreshnessOptions
): SourcesFreshnessSummary {
  const safeFiles = Array.isArray(files) ? files : [];
  const baseSel = selectAuthoritativeBasePps(safeFiles);
  const thresholdMs =
    typeof options?.staleThresholdHours === 'number' && options.staleThresholdHours > 0
      ? options.staleThresholdHours * 60 * 60 * 1000
      : STALE_THRESHOLD_MS;

  const pickLatestByStage = (stage: 'obedece' | 'nao_obedece' | 'ordem_bancaria'): FileData | null => {
    const list = safeFiles.filter(
      (f) => f && f.stage === stage && Array.isArray(f.rows) && f.rows.length > 0
    );
    if (list.length === 0) return null;
    return list
      .map((f, idx) => ({ f, ts: extractFileExtractionTimestamp(f).timestampMs, idx }))
      .sort((a, b) => (b.ts !== a.ts ? b.ts - a.ts : b.idx - a.idx))[0].f;
  };

  const candidates: Array<{ stage: 'base_pps' | 'obedece' | 'nao_obedece'; label: string; file: FileData | null }> = [
    { stage: 'base_pps', label: 'Base de PPs', file: baseSel.latestFile },
    { stage: 'obedece', label: 'Obedece', file: pickLatestByStage('obedece') },
    { stage: 'nao_obedece', label: 'Não obedece', file: pickLatestByStage('nao_obedece') },
  ];

  const entries: SourceFreshnessEntry[] = [];
  const staleLabels: string[] = [];

  for (const c of candidates) {
    if (!c.file) continue;
    const info = extractFileExtractionTimestamp(c.file);
    const isStale = info.timestampMs > 0 && nowMs - info.timestampMs > thresholdMs;
    if (isStale) staleLabels.push(c.label);
    entries.push({
      stage: c.stage,
      label: c.label,
      fileName: c.file.fileName,
      displayShort: info.displayShort || 'sem data',
      timestampMs: info.timestampMs,
      isStale,
    });
  }

  // Fonte de Ordens Bancárias (OBs): usa data do nome do arquivo quando disponível ou a maior Data Referência
  const obFile = pickLatestByStage('ordem_bancaria');
  const obList = Array.isArray(options?.ordensBancariasList) ? options!.ordensBancariasList : [];
  const obFileName = options?.ordensBancariasFileName || obFile?.fileName || '';
  if (obFile || obList.length > 0) {
    let resolvedTs = 0;
    let resolvedDisplay = '';

    const fnTs = parseSigefFileNameTimestamp(obFileName);
    if (fnTs) {
      resolvedTs = fnTs.timestampMs;
      resolvedDisplay = fnTs.displayShort;
    }

    if (!resolvedTs && obFile) {
      const obFileInfo = extractFileExtractionTimestamp(obFile);
      if (obFileInfo.origin === 'filename' || obFileInfo.origin === 'header_cell') {
        resolvedTs = obFileInfo.timestampMs;
        resolvedDisplay = obFileInfo.displayShort;
      }
    }

    if (!resolvedTs && obList.length > 0) {
      let maxTs = 0;
      let maxDisplay = '';
      for (const item of obList) {
        const parsed = parseSimpleDateToLocalMs(item?.dataIso || item?.dataReferencia);
        if (parsed && parsed.timestampMs > maxTs) {
          maxTs = parsed.timestampMs;
          maxDisplay = parsed.displayShort;
        }
      }
      if (maxTs > 0) {
        resolvedTs = maxTs;
        resolvedDisplay = maxDisplay;
      }
    }

    if (!resolvedTs && obFile) {
      // Fallback: maior data de referência nas linhas do arquivo de OB ou data de importação
      let maxTs = 0;
      let maxDisplay = '';
      const dateCol =
        obFile.detectedDataCol ||
        obFile.headers?.find((h) => /data|refer/i.test(h));
      if (dateCol) {
        for (const r of obFile.rows) {
          const parsed = parseSimpleDateToLocalMs(r[dateCol] != null ? String(r[dateCol]) : '');
          if (parsed && parsed.timestampMs > maxTs) {
            maxTs = parsed.timestampMs;
            maxDisplay = parsed.displayShort;
          }
        }
      }
      if (maxTs > 0) {
        resolvedTs = maxTs;
        resolvedDisplay = maxDisplay;
      } else {
        const fallbackInfo = extractFileExtractionTimestamp(obFile);
        resolvedTs = fallbackInfo.timestampMs;
        resolvedDisplay = fallbackInfo.displayShort;
      }
    }

    const isStale = resolvedTs > 0 && nowMs - resolvedTs > thresholdMs;
    if (isStale) staleLabels.push('OBs');
    entries.push({
      stage: 'ordem_bancaria',
      label: 'OBs',
      fileName: obFileName || 'Relatório de Ordens Bancárias',
      displayShort: resolvedDisplay || 'sem data',
      timestampMs: resolvedTs,
      isStale,
    });
  }

  const formattedLine = entries.map((e) => `${e.label}: ${e.displayShort}`).join(' · ');

  return {
    entries,
    formattedLine,
    hasStaleSource: staleLabels.length > 0,
    staleLabels,
    ignoredManualFileNames: baseSel.ignoredManualFiles.map((f) => f.fileName),
  };
}
