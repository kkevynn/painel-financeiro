import { parseCurrencyValue, parseFavorecidoField, isSituacaoConclusivaPagamento, readSpreadsheetAsMatrix, isTotalizadorRow, isFonteHeader, isFonteString } from './excelParser';
import { FileData } from '../types';
import { yieldWithoutThrottling } from './backgroundScheduler';
import { isValidSigefFonteCode, extractFullFonteRecurso } from './sigefUtils';
import { classifySituacaoSigef, contaComoPago } from './situacoesSigef';
import { linkOrdensBancariasToBasePps, LinkedOrdemBancariaItem } from './obPpStatus';

/**
 * Checks if a filename indicates an Ordem Bancária (OB) spreadsheet
 */
export function isObFileName(fileName: string): boolean {
  if (!fileName) return false;
  const norm = fileName
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  if (
    norm.includes('ordem bancaria') ||
    norm.includes('ordens bancarias') ||
    norm.includes('listar ordem') ||
    norm.includes('listar ob') ||
    norm.includes('relacao de ob') ||
    norm.includes('relatorio ob') ||
    norm.includes('relatorio de ob') ||
    norm.includes('planilha ob') ||
    norm.includes('planilha de ob') ||
    ((norm.includes('obs') || norm.includes('ob')) && norm.includes('principal'))
  ) {
    return true;
  }

  // Não classificar planilhas funcionais (Obedece, Não Obedece, Publicação, Natureza) como Ordem Bancária pelo termo genérico "obs"
  if (
    norm.includes('obedece') ||
    norm.includes('cronolog') ||
    norm.includes('publicac') ||
    norm.includes('publicar') ||
    norm.includes('publicado') ||
    norm.includes('natureza') ||
    /\bdoe\b/.test(norm)
  ) {
    return false;
  }

  return /\bobs?\b/.test(norm);
}

/**
 * Detects if a Fonte de Recursos is F600 or any of its derivatives
 * (e.g. 0.6.00.000600, 0.6.00, 0.6.02..., 0.6.20..., 0.6.xx, 600, F600, etc.)
 */
export function isFonte600OuDerivada(fonteRaw: any): boolean {
  if (fonteRaw === null || fonteRaw === undefined) return false;
  const str = String(fonteRaw)
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim()
    .toUpperCase();
  if (!str || str === '-' || str === '0') return false;

  // Direct check
  if (str.includes('F600') || str.includes('F.600') || str.includes('FONTE 600') || str.includes('FONTE600') || str.includes('FONTE_600')) {
    return true;
  }

  // Dot format: 0.6.00, 0.6.02, 0.6.20, etc.
  if (str.includes('0.6.') || str.includes('0. 6.') || str.includes('.600') || str.includes('0.600')) {
    return true;
  }

  // Exact 600 or starting with 600
  if (str === '600' || str.startsWith('600 ') || str.startsWith('600-') || str.startsWith('600.')) {
    return true;
  }

  // Numbers only analysis: 0600, 600, 000600...
  const digits = str.replace(/\D/g, '');
  if (digits === '600' || digits === '0600' || digits.startsWith('0600') || digits.startsWith('06') || digits.endsWith('000600') || digits.endsWith('600')) {
    if (digits.length <= 12) {
      return true;
    }
  }

  return false;
}

/**
 * Strictly validates whether a cell value represents a valid Fonte de Recursos code
 * (accepts SIGEF/RN dotted and numeric formats while rejecting monetary values, dates, OB/PP/NE, or 'OUTRAS').
 */
export function isValidFonteRecursoCode(val: any): boolean {
  return isValidSigefFonteCode(val);
}

/**
 * Searches a row for any cell that is a strictly valid Fonte de Recurso code,
 * preserving the full code verbatim without truncation or omission.
 */
export function findFonteRecursoInRow(row: any[]): string {
  if (!Array.isArray(row)) return '';
  // 1a passada: prioriza strings com pontos ou prefixo FONTE/FR (evita confundir valor monetário inteiro com fonte)
  for (const cell of row) {
    if (typeof cell !== 'string') continue;
    const s = cell.trim();
    if (!s) continue;
    const upper = s.toUpperCase();
    if ((upper.includes('.') || upper.startsWith('FONTE') || upper.startsWith('FR ')) && isValidSigefFonteCode(s)) {
      const full = extractFullFonteRecurso(s);
      if (full) return full;
    }
  }
  // 2a passada: qualquer string válida de fonte (ex: '0500', '0600', '1500', '1600', '15001002', '621', '704')
  for (const cell of row) {
    if (typeof cell !== 'string') continue;
    if (isValidSigefFonteCode(cell)) {
      const full = extractFullFonteRecurso(cell);
      if (full) return full;
    }
  }
  return '';
}

export interface OrdemBancariaItem {
  id: string;
  ob: string; // Ex: 2026OB001251
  dataReferencia: string; // Ex: 21/01/2026
  dataIso?: string; // Ex: 2026-01-21
  mesAnoKey: string; // Ex: 2026-01 (format YYYY-MM)
  mesAnoLabel: string; // Ex: Janeiro/2026
  valor: number; // Ex: 1620.37
  situacao: string; // Ex: CB
  pp: string; // Preparação de Pagamento
  fonteRecurso: string; // Ex: 0.6.00.000600
  favorecidoRaw: string; // Ex: 30.386.911/0001-60 NOME DA EMPRESA
  favorecidoCnpj: string;
  favorecidoName: string;
  linhaOrigem?: number;
  isFonteProviderOnly?: boolean;
}

const MONTH_NAMES_PT = [
  'Janeiro', 'Fevereiro', 'Março', 'Abril', 'Maio', 'Junho',
  'Julho', 'Agosto', 'Setembro', 'Outubro', 'Novembro', 'Dezembro'
];

/**
 * Parses Brazilian date strings (DD/MM/YYYY or YYYY-MM-DD) or Excel numeric serial dates
 * into monthKey ("YYYY-MM"), monthLabel ("Janeiro/2026"), and dateIso ("YYYY-MM-DD").
 */
export function parseDateToMonthInfo(rawDate: any): {
  mesAnoKey: string;
  mesAnoLabel: string;
  dateIso?: string;
} {
  if (rawDate === null || rawDate === undefined || rawDate === '') {
    return { mesAnoKey: '', mesAnoLabel: 'Sem Data' };
  }

  // Handle native Date objects (preserving UTC midnight so UTC-3 Brazil never shifts back 1 day/month)
  if (rawDate instanceof Date && !isNaN(rawDate.getTime())) {
    const isUtcMidnight =
      rawDate.getUTCHours() === 0 &&
      rawDate.getUTCMinutes() === 0 &&
      rawDate.getUTCSeconds() === 0;
    const year = isUtcMidnight ? rawDate.getUTCFullYear() : rawDate.getFullYear();
    const month = isUtcMidnight ? rawDate.getUTCMonth() + 1 : rawDate.getMonth() + 1;
    const day = isUtcMidnight ? rawDate.getUTCDate() : rawDate.getDate();
    if (year >= 2000 && year <= 2100 && month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      const monthStr = String(month).padStart(2, '0');
      const dayStr = String(day).padStart(2, '0');
      const key = `${year}-${monthStr}`;
      const label = `${MONTH_NAMES_PT[month - 1]}/${year}`;
      return { mesAnoKey: key, mesAnoLabel: label, dateIso: `${year}-${monthStr}-${dayStr}` };
    }
  }

  // Handle Excel numeric serial dates (e.g. 46043 -> 2026-01-21)
  const numSerial =
    typeof rawDate === 'number'
      ? rawDate
      : typeof rawDate === 'string' && /^\d{5}(\.\d+)?$/.test(rawDate.trim())
      ? parseFloat(rawDate.trim())
      : NaN;

  if (!isNaN(numSerial) && numSerial > 30000 && numSerial < 70000) {
    try {
      const utcDays = Math.floor(numSerial - 25569 + 1e-6);
      const utcValue = utcDays * 86400 * 1000;
      const dateObj = new Date(utcValue);
      const year = dateObj.getUTCFullYear();
      const monthNum = dateObj.getUTCMonth() + 1;
      const dayNum = dateObj.getUTCDate();
      const monthStr = String(monthNum).padStart(2, '0');
      const dayStr = String(dayNum).padStart(2, '0');
      const key = `${year}-${monthStr}`;
      const label = `${MONTH_NAMES_PT[monthNum - 1]}/${year}`;
      return { mesAnoKey: key, mesAnoLabel: label, dateIso: `${year}-${monthStr}-${dayStr}` };
    } catch {
      // Fallback
    }
  }

  const str = String(rawDate).trim();

  // Pattern YYYY-MM-DD or YYYY/MM/DD (tested FIRST to avoid matching DD-MM-YY on ISO strings)
  const isoMatch = str.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})/);
  if (isoMatch) {
    const year = parseInt(isoMatch[1], 10);
    const month = parseInt(isoMatch[2], 10);
    const day = parseInt(isoMatch[3], 10);
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31 && year >= 2000 && year <= 2100) {
      const monthStr = String(month).padStart(2, '0');
      const dayStr = String(day).padStart(2, '0');
      const key = `${year}-${monthStr}`;
      const label = `${MONTH_NAMES_PT[month - 1]}/${year}`;
      return { mesAnoKey: key, mesAnoLabel: label, dateIso: `${year}-${monthStr}-${dayStr}` };
    }
  }

  // Pattern DD/MM/YYYY, DD-MM-YYYY, DD.MM.YYYY or DD/MM/YY
  const brMatch = str.match(/(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{2,4})/);
  if (brMatch) {
    let day = parseInt(brMatch[1], 10);
    let month = parseInt(brMatch[2], 10);
    let year = parseInt(brMatch[3], 10);
    if (year < 100) {
      year = year >= 50 ? 1900 + year : 2000 + year;
    }
    if (month > 12 && day >= 1 && day <= 12 && month <= 31) {
      const tmp = day;
      day = month;
      month = tmp;
    }
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31 && year >= 2000 && year <= 2100) {
      const monthStr = String(month).padStart(2, '0');
      const dayStr = String(day).padStart(2, '0');
      const key = `${year}-${monthStr}`;
      const label = `${MONTH_NAMES_PT[month - 1]}/${year}`;
      return { mesAnoKey: key, mesAnoLabel: label, dateIso: `${year}-${monthStr}-${dayStr}` };
    }
  }

  return { mesAnoKey: '', mesAnoLabel: str || 'Sem Data' };
}

/**
 * Checks if a string looks like an Ordem Bancária (OB) number,
 * e.g., 2026OB001251, 2025OB..., OB123456, 2026-OB-001251, etc.
 */
export function isObNumber(val: any): boolean {
  if (!val) return false;
  const str = String(val).trim().toUpperCase();
  const clean = str.replace(/[\s\.\-\/]/g, '');
  return (
    /\b\d{4}OB\d+\b/i.test(clean) ||
    /\bOB\d{3,}\b/i.test(clean) ||
    /^\d{4}[A-Z]{2}\d{3,}$/.test(clean) ||
    /^OB[\s\-_]?\d+/i.test(str)
  );
}

/**
 * Checks if a situation string is explicitly rejected or cancelled.
 * All other non-rejected statuses in an OB spreadsheet represent valid payments.
 */
function isRejectedOb(sitRaw: any): boolean {
  const str = String(sitRaw ?? '').trim().toUpperCase();
  if (!str) return false;
  return (
    str.startsWith('RJ') ||
    str.startsWith('PPRJ') ||
    str.includes('CANCEL') ||
    str.includes('REJEIT') ||
    str.includes('ESTORN') ||
    str.includes('DEVOLV')
  );
}

/**
 * Extracts OrdemBancariaItem[] directly from an uploaded FileData.
 */
export function extractOrdensBancariasFromFileData(file: FileData): OrdemBancariaItem[] {
  if (!file || !file.rows || file.rows.length === 0) return [];
  const items: OrdemBancariaItem[] = [];
  const isFonteOnlyOb = file.stage === 'ordem_bancaria' || isObFileName(file.fileName || '');

  const headers = (file.headers && file.headers.length > 0)
    ? file.headers
    : Object.keys(file.rows[0] || {});

  const normalizedHeaders = headers.map((k) => ({
    key: k,
    lk: k.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, ''),
  }));

  let obCol =
    file.detectedObCol ||
    normalizedHeaders.find(({ lk }) => lk === 'ob' || /\bob\b/.test(lk) || lk.includes('ordem') || lk.includes('documento'))?.key;

  // Fallback por conteúdo real (essencial quando Página3 inicia com dados ou cabeçalhos sintéticos Coluna_1..)
  if (!obCol) {
    const sampleLimit = Math.min(file.rows.length, 60);
    for (const h of headers) {
      for (let i = 0; i < sampleLimit; i++) {
        const val = file.rows[i]?.[h];
        if (val && /\b\d{4}OB\d+\b/i.test(String(val))) {
          obCol = h;
          break;
        }
      }
      if (obCol) break;
    }
  }

  const fonteCol =
    file.detectedFonteCol ||
    headers.find((k) => isFonteHeader(k) || k.toLowerCase().includes('fonte'));

  const valCol =
    (file.detectedValorCol && !isFonteHeader(file.detectedValorCol) && file.detectedValorCol !== fonteCol ? file.detectedValorCol : null) ||
    normalizedHeaders.find(({ key, lk }) => {
      if (isFonteHeader(key) || key === fonteCol) return false;
      return lk.includes('valor') || lk.includes('pago') || lk.includes('vlr');
    })?.key;

  const favCol =
    file.detectedFavorecidoCol ||
    normalizedHeaders.find(({ lk }) => lk.includes('favorecido') || lk.includes('credor') || lk.includes('fornecedor'))?.key;
  const cnpjCol =
    file.detectedCnpjCol ||
    normalizedHeaders.find(({ lk }) => lk.includes('cnpj') || lk.includes('cpf'))?.key;
  const sitCol =
    file.detectedSituacaoCol ||
    normalizedHeaders.find(({ lk }) => lk.includes('situacao') || lk.includes('status'))?.key;
  const ppCol =
    file.detectedPpCol ||
    file.detectedNumeroCol ||
    normalizedHeaders.find(({ lk }) => lk === 'pp' || lk.includes('proposta') || lk.includes('preparacao') || lk.includes('num pp') || lk.includes('no pp') || lk.includes('num. pp'))?.key;

  // Prioritize Payment/OB/Confirmation date column over Emission/Proposal date column
  const paymentDateKeywords = [
    'data pagamento', 'dt pagamento', 'data do pagamento', 'data pgto', 'dt pgto',
    'data ob', 'data da ob', 'dt ob', 'data confirmacao', 'data confirmacao banco',
    'data situacao', 'data da situacao', 'dt situacao', 'data movimento', 'data baixa', 'data efetivacao'
  ];

  const paymentDateCol = normalizedHeaders.find(({ lk }) => {
    const trimmedLk = lk.trim();
    return paymentDateKeywords.some((kw) => trimmedLk.includes(kw));
  })?.key;

  const generalDateCol =
    paymentDateCol ||
    file.detectedDataCol ||
    normalizedHeaders.find(({ lk }) => lk.includes('data') || lk.includes('dt'))?.key;

  // Pre-compute fallback value and date column lists ONCE before looping over rows
  const fallbackValCols = normalizedHeaders
    .filter(({ key, lk }) => !isFonteHeader(key) && key !== fonteCol && key !== valCol && (lk.includes('valor') || lk.includes('pago') || lk.includes('liquid') || lk.includes('total')))
    .map(({ key }) => key);

  const fallbackDateCols = normalizedHeaders
    .filter(({ lk }) => lk.includes('data') || lk.includes('dt') || lk.includes('emiss') || lk.includes('pagamento') || lk.includes('ob'))
    .map(({ key }) => key);

  const findFonteInObj = (row: Record<string, any>): string => {
    const vals: any[] = [];
    for (const k in row) {
      const v = row[k];
      if (v !== null && v !== undefined && v !== '') vals.push(v);
    }
    return vals.length > 0 ? findFonteRecursoInRow(vals) : '';
  };

  for (let idx = 0; idx < file.rows.length; idx++) {
    const row = file.rows[idx];
    let rawOb = obCol ? String(row[obCol] || '').trim() : '';
    if (!rawOb) {
      for (const k in row) {
        const cellVal = row[k];
        if (cellVal === null || cellVal === undefined) continue;
        const m = String(cellVal).trim().match(/\b\d{4}OB\d+\b/i);
        if (m) {
          rawOb = m[0].toUpperCase();
          break;
        }
      }
    }

    if (isTotalizadorRow(row, favCol ? row[favCol] : undefined, rawOb)) {
      continue;
    }

    const cleanOb = rawOb.toUpperCase().replace(/[\s\.\-\/]/g, '');
    if (!cleanOb || cleanOb === '-' || cleanOb === '0') continue;

    let rawVal = valCol ? row[valCol] : 0;
    if (
      isFonteString(rawVal) ||
      (fonteCol && rawVal === row[fonteCol]) ||
      (typeof rawVal === 'number' && (rawVal === 600 || rawVal === 500 || rawVal === 1500 || rawVal === 1600 || rawVal === 0.6 || rawVal === 0.5))
    ) {
      rawVal = 0;
    }
    if (typeof rawVal === 'string' && (/\b\d{3}\s+\d{4,5}[-\s]|\b\d{3}\s+\d{5}/.test(rawVal) || /^\d{4,}[-\s]\w$/.test(rawVal))) {
      rawVal = 0;
    }
    let valor = typeof rawVal === 'number' ? rawVal : parseCurrencyValue(rawVal);
    if (valor <= 0 || valor >= 1e11 || isFonteString(valor) || valor === 600 || valor === 500 || valor === 1500 || valor === 1600 || valor === 0.6 || valor === 0.5) {
      // Re-scan pre-filtered monetary columns if rawVal was a fonte code or empty
      let realVal = 0;
      for (let vcIdx = 0; vcIdx < fallbackValCols.length; vcIdx++) {
        const v = row[fallbackValCols[vcIdx]];
        if (!v || isFonteString(v)) continue;
        const pv = parseCurrencyValue(v);
        if (pv > 0 && pv < 1e11 && pv !== 600 && pv !== 500 && pv !== 1500 && pv !== 1600 && pv !== 0.6 && pv !== 0.5) {
          realVal = pv;
          break;
        }
      }
      // Fallback para cabeçalhos sintéticos (Coluna_1..N) quando não há coluna nomeada de Valor ou ela veio zerada
      if (realVal === 0 && (!valCol || /^Coluna_\d+$/i.test(valCol))) {
        for (const k in row) {
          if (k === obCol || k === fonteCol || k === cnpjCol || isFonteHeader(k)) continue;
          const v = row[k];
          if (v === null || v === undefined || v === '' || isFonteString(v)) continue;
          const s = String(v).trim();
          if (/\b\d{4}(?:OB|PP|NL|NE)\d+\b/i.test(s) || /^\d{2}\/\d{2}\/\d{2,4}$/.test(s) || /\d{2}\.\d{3}\.\d{3}\/\d{4}-\d{2}/.test(s)) continue;
          const pv = typeof v === 'number' ? v : parseCurrencyValue(s);
          if (pv > 0 && pv < 1e11 && pv !== 600 && pv !== 500 && pv !== 1500 && pv !== 1600 && pv !== 0.6 && pv !== 0.5) {
            realVal = pv;
            break;
          }
        }
      }
      valor = realVal;
    }

    // Em planilhas de OB (stage === 'ordem_bancaria' ou isObFileName), não inventar 'CB' sintético quando não há coluna de situação;
    // e sua propriedade situacao serve apenas como metadado auxiliar, nunca sobrescrevendo situações oficiais de outras bases.
    const rawSit = sitCol ? String(row[sitCol] || '').trim().toUpperCase() : (isFonteOnlyOb ? '' : 'CB');

    // Prioritize payment date column, then general date column, then pre-computed candidate date columns
    let rawData = paymentDateCol ? row[paymentDateCol] : (generalDateCol ? row[generalDateCol] : '');
    let dateInfo = parseDateToMonthInfo(rawData);

    for (let dcIdx = 0; dcIdx < fallbackDateCols.length; dcIdx++) {
      const v = row[fallbackDateCols[dcIdx]];
      if (!v) continue;
      const cand = parseDateToMonthInfo(v);
      if (cand.dateIso) {
        if (!dateInfo.dateIso || cand.dateIso > dateInfo.dateIso) {
          dateInfo = cand;
          rawData = v;
        }
      }
    }

    let rawFonte = fonteCol ? String(row[fonteCol] || '').trim() : '';
    if (!isValidFonteRecursoCode(rawFonte)) {
      const scannedFonte = findFonteInObj(row);
      if (scannedFonte) rawFonte = scannedFonte;
    }
    let rawFav = favCol ? String(row[favCol] || '').trim() : '';
    if (
      !rawFav ||
      /^\d{4}(?:OB|PP|NL|NE)\d+$/i.test(rawFav) ||
      /^\d{2}\/\d{2}\/\d{2,4}$/.test(rawFav) ||
      /^\d{2}\.\d{3}\.\d{3}\/\d{4}-\d{2}$/.test(rawFav)
    ) {
      for (const k in row) {
        if (k === obCol || k === fonteCol || k === cnpjCol || k === valCol || k === sitCol) continue;
        const v = row[k];
        if (typeof v !== 'string') continue;
        const s = v.trim();
        if (
          s.length >= 4 &&
          /[A-Za-zÀ-ÿ]{3,}/.test(s) &&
          !/\b\d{4}(?:OB|PP|NL|NE)\d+\b/i.test(s) &&
          !/^R?\$?\s*[\d.,]+$/.test(s) &&
          !/^(CB|RJ|PPCB|PPNC|PPRJ|AO|PAGA|LIQUIDADA)$/i.test(s) &&
          !isFonteString(s)
        ) {
          rawFav = s;
          break;
        }
      }
    }
    let finalCnpj = cnpjCol ? String(row[cnpjCol] || '').trim() : '';
    let ppVal = ppCol ? String(row[ppCol] || '').trim() : '';
    if (!ppVal) {
      for (const k in row) {
        const cellVal = row[k];
        if (cellVal === null || cellVal === undefined) continue;
        const m = String(cellVal).trim().match(/\b\d{4}PP\d+\b/i);
        if (m) {
          ppVal = m[0].toUpperCase();
          break;
        }
      }
    }

    // Only if 2-row block structure and current row lacks Favorecido or Fonte, check next row
    const isSingleRowComplete = (rawFav && rawFav.length >= 3) && isValidFonteRecursoCode(rawFonte);
    if (!isSingleRowComplete) {
      const nextRow = idx + 1 < file.rows.length ? file.rows[idx + 1] : null;
      let nextRowHasOb = false;
      if (nextRow) {
        if (obCol && isObNumber(nextRow[obCol])) {
          nextRowHasOb = true;
        } else {
          for (const k in nextRow) {
            const v = nextRow[k];
            if (v && /\b\d{4}OB\d+\b/i.test(String(v))) {
              nextRowHasOb = true;
              break;
            }
          }
        }
      }
      if (!nextRowHasOb && nextRow) {
        if (!isValidFonteRecursoCode(rawFonte)) {
          const nFonte = fonteCol ? String(nextRow[fonteCol] || '').trim() : '';
          if (isValidFonteRecursoCode(nFonte)) {
            rawFonte = nFonte;
          } else {
            const scannedNext = findFonteInObj(nextRow);
            if (scannedNext) rawFonte = scannedNext;
          }
        }
        if (!rawFav || rawFav.length < 3) {
          const nFav = favCol ? String(nextRow[favCol] || '').trim() : '';
          if (nFav && nFav.length >= 3) {
            rawFav = nFav;
          }
        }
        if (!ppVal) {
          if (ppCol && nextRow[ppCol]) {
            ppVal = String(nextRow[ppCol]).trim();
          } else {
            for (const k in nextRow) {
              const cellVal = nextRow[k];
              if (cellVal === null || cellVal === undefined) continue;
              const m = String(cellVal).trim().match(/\b\d{4}PP\d+\b/i);
              if (m) {
                ppVal = m[0].toUpperCase();
                break;
              }
            }
          }
        }
        idx++; // Consume row 2 of the block
      }
    }

    const extractedFonte = extractFullFonteRecurso(rawFonte);
    const validFonte = extractedFonte || (isValidFonteRecursoCode(rawFonte) ? String(rawFonte).trim().toUpperCase() : 'Fonte Não Identificada');
    const cleanPp = ppVal ? ppVal.trim().toUpperCase() : '';

    const { cnpj: parsedCnpj, name: parsedName } = parseFavorecidoField(rawFav);
    finalCnpj = finalCnpj || parsedCnpj || 'N/I';
    const finalName = parsedName || rawFav || 'NÃO INFORMADO';

    items.push({
      id: `${file.id}_ob_${idx}_${cleanOb}`,
      ob: cleanOb,
      dataReferencia: dateInfo.dateIso || String(rawData || '').trim(),
      dataIso: dateInfo.dateIso,
      mesAnoKey: dateInfo.mesAnoKey,
      mesAnoLabel: dateInfo.mesAnoLabel,
      valor,
      situacao: isFonteOnlyOb ? rawSit : (rawSit || 'CB'),
      pp: cleanPp,
      fonteRecurso: validFonte,
      favorecidoRaw: rawFav,
      favorecidoCnpj: finalCnpj,
      favorecidoName: finalName,
      linhaOrigem: idx + 1,
      isFonteProviderOnly: isFonteOnlyOb,
    });
  }

  return items;
}

/**
 * Universal parser for "Listar Ordem Bancária" using strict Regex text patterns and 2-row blocks.
 * Implements exact line 1 (OB, Data, Situação, Valor) and line 2 (PP, Fonte, Favorecido) reading.
 */
export function parseListarOrdemBancariaMatrix(matrix: any[][]): OrdemBancariaItem[] {
  if (!matrix || matrix.length < 1) return [];

  const items: OrdemBancariaItem[] = [];

  for (let i = 0; i < matrix.length; i++) {
    const row1 = matrix[i];
    if (!Array.isArray(row1)) continue;

    // Verifique se row1 contém uma string que case com o Regex de OB (/\b\d{4}OB\d+\b/i). Se NÃO contiver, faça continue (pule a linha).
    let ob = '';
    for (let c = 0; c < row1.length; c++) {
      const cell = row1[c];
      if (cell !== null && cell !== undefined) {
        const s = String(cell).trim();
        const m = s.match(/\b\d{4}OB\d+\b/i);
        if (m) {
          ob = m[0].toUpperCase();
          break;
        }
      }
    }
    if (!ob) continue;

    // Se achou a OB, sabemos que estamos na "Linha 1". Extraia da row1:
    // OB: A string que deu match no regex \d{4}OB\d+. (já em `ob`)

    // Data: A string que der match no regex \d{2}\/\d{2}\/\d{4}.
    let dataReferencia = '';
    for (let c = 0; c < row1.length; c++) {
      const cell = row1[c];
      if (cell !== null && cell !== undefined) {
        const s = String(cell).trim();
        const m = s.match(/\b\d{2}\/\d{2}\/\d{4}\b/);
        if (m) {
          dataReferencia = m[0];
          break;
        }
      }
    }
    const dateInfo = parseDateToMonthInfo(dataReferencia);

    // Situação: captura apenas se informada explicitamente na matriz (sem assumir 'CB' como verdade bancária oficial).
    let situacao = '';
    for (let c = 0; c < row1.length; c++) {
      const cell = row1[c];
      if (cell !== null && cell !== undefined) {
        const s = String(cell).trim().toUpperCase();
        const m = s.match(/\b(CB|RJ|PPCB|PPNC|PPRJ|AO|C|PAGA|LIQUIDADA)\b/);
        if (m) {
          situacao = m[1];
          break;
        }
      }
    }

    // Valor: Filtre a row1 buscando o maior valor numérico válido com parseCurrencyValue().
    let valor = 0;
    for (let c = 0; c < row1.length; c++) {
      const cell = row1[c];
      if (cell === null || cell === undefined) continue;
      const s = String(cell).trim();
      if (!s) continue;
      // Rejeita células que sejam a própria OB ou Data
      if (/\b\d{4}OB\d+\b/i.test(s)) continue;
      if (/\b\d{2}\/\d{2}\/\d{4}\b/.test(s)) continue;
      // Rejeita domicílio bancário (ex: 001 03795-8 000011655-6) para evitar parsing indevido
      if (/\b\d{3}\s+\d{4,5}[-\s]|\b\d{3}\s+\d{5}/.test(s) || /^\d{4,}[-\s]\w$/.test(s)) continue;
      // Rejeita expressamente códigos de Fonte de Recursos para não confundir com o valor monetário da despesa
      if (isFonteString(s) || isFonteString(cell) || isFonte600OuDerivada(s)) continue;

      if (typeof cell === 'number') {
        if (cell === 600 || cell === 500 || cell === 1500 || cell === 1600 || cell === 0.6 || cell === 0.5) continue;
        if (cell > 0 && cell < 1e11 && cell > valor) {
          valor = cell;
        }
        continue;
      }
      const valParsed = parseCurrencyValue(cell);
      if (valParsed === 600 || valParsed === 500 || valParsed === 1500 || valParsed === 1600 || valParsed === 0.6 || valParsed === 0.5) continue;
      if (valParsed > 0 && valParsed < 1e11 && valParsed > valor) {
        valor = valParsed;
      }
    }

    // Verifique fonteRecurso, favorecidoRaw e pp já na row1
    let pp = '';
    for (let c = 0; c < row1.length; c++) {
      const cell = row1[c];
      if (cell !== null && cell !== undefined) {
        const s = String(cell).trim();
        const m = s.match(/\b\d{4}PP\d+\b/i);
        if (m) {
          pp = m[0].toUpperCase();
          break;
        }
      }
    }

    let fonteRecurso = findFonteRecursoInRow(row1);
    let favorecidoRaw = '';

    for (let c = 0; c < row1.length; c++) {
      const cell = row1[c];
      if (cell === null || cell === undefined) continue;
      const s = String(cell).trim();
      if (/\d{2}\.\d{3}\.\d{3}\/\d{4}\-\d{2}/.test(s)) {
        favorecidoRaw = s;
        break;
      }
    }
    if (!favorecidoRaw) {
      for (let c = 0; c < row1.length; c++) {
        const cell = row1[c];
        if (cell === null || cell === undefined) continue;
        const s = String(cell).trim();
        if (/\b\d{4}OB\d+\b/i.test(s) || /\b\d{4}PP\d+\b/i.test(s)) continue;
        if (/\b\d{2}\/\d{2}\/\d{4}\b/.test(s)) continue;
        if (/\b(CB|RJ|PPCB|PPNC|PPRJ|AO|C|PAGA|LIQUIDADA)\b/i.test(s) && s.length <= 10) continue;
        if (/\b\d{3}\s+\d{4,5}[-\s]\w\b/i.test(s) || /\b\d{3}\s\d{5}\-\d\b/i.test(s)) continue;
        if (isValidFonteRecursoCode(s)) continue;
        if (s.length > 10 && /[A-Za-z]/.test(s)) {
          favorecidoRaw = s;
          break;
        }
      }
    }

    // Só avança para row2 (i++) se a row1 não tiver fonte/favorecido E a row2 não contiver outra OB
    const row2 = i + 1 < matrix.length ? matrix[i + 1] : null;
    const row2HasOB =
      Array.isArray(row2) &&
      row2.some((cell) => cell !== null && cell !== undefined && /\b\d{4}OB\d+\b/i.test(String(cell)));

    if (row2 && Array.isArray(row2) && (!fonteRecurso || !favorecidoRaw) && !row2HasOB) {
      if (!pp) {
        for (let c = 0; c < row2.length; c++) {
          const cell = row2[c];
          if (cell !== null && cell !== undefined) {
            const s = String(cell).trim();
            const m = s.match(/\b\d{4}PP\d+\b/i);
            if (m) {
              pp = m[0].toUpperCase();
              break;
            }
          }
        }
      }

      if (!fonteRecurso) {
        fonteRecurso = findFonteRecursoInRow(row2);
      }

      if (!favorecidoRaw) {
        for (let c = 0; c < row2.length; c++) {
          const cell = row2[c];
          if (cell === null || cell === undefined) continue;
          const s = String(cell).trim();
          if (/\d{2}\.\d{3}\.\d{3}\/\d{4}\-\d{2}/.test(s)) {
            favorecidoRaw = s;
            break;
          }
        }
        if (!favorecidoRaw) {
          for (let c = 0; c < row2.length; c++) {
            const cell = row2[c];
            if (cell === null || cell === undefined) continue;
            const s = String(cell).trim();
            if (/\b\d{3}\s+\d{4,5}[-\s]\w\b/i.test(s) || /\b\d{3}\s\d{5}\-\d\b/i.test(s)) continue;
            if (/\b\d{4}PP\d+\b/i.test(s)) continue;
            if (isValidFonteRecursoCode(s)) continue;
            if (s.length > 10 && /[A-Za-z]/.test(s)) {
              favorecidoRaw = s;
              break;
            }
          }
        }
      }

      // Se valor não foi encontrado em row1, confere row2
      if (valor <= 0) {
        for (let c = 0; c < row2.length; c++) {
          const cell = row2[c];
          if (cell === null || cell === undefined) continue;
          const s = String(cell).trim();
          if (!s) continue;
          if (/\b\d{4}PP\d+\b/i.test(s)) continue;
          if (/\b\d{3}\s+\d{4,5}/.test(s) || /^\d{4,}[-\s]\w$/.test(s)) continue;
          if (/\d{2}\.\d{3}\.\d{3}\/\d{4}\-\d{2}/.test(s)) continue;
          if (isValidFonteRecursoCode(s)) continue;
          if (typeof cell === 'number') {
            if (cell > 0 && cell < 1e11 && cell > valor) valor = cell;
            continue;
          }
          const valParsed = parseCurrencyValue(cell);
          if (valParsed > 0 && valParsed < 1e11 && valParsed > valor) valor = valParsed;
        }
      }

      // Avança i++ para pular a row2 consumida no bloco
      i++;
    }

    // Limpe as strings, valide se o valor > 0, e faça o .push() no array items.
    if (valor > 0) {
      const { cnpj: parsedCnpj, name: parsedName } = parseFavorecidoField(favorecidoRaw);
      const cnpjMatch = favorecidoRaw.match(/\d{2}\.\d{3}\.\d{3}\/\d{4}\-\d{2}/);
      const finalCnpj = parsedCnpj || cnpjMatch?.[0] || 'N/I';
      const finalName = (parsedName || (cnpjMatch ? favorecidoRaw.replace(cnpjMatch[0], '').trim() : favorecidoRaw) || 'NÃO INFORMADO').trim();

      items.push({
        id: `ob_${ob}_${i}`,
        ob,
        dataReferencia: dateInfo.dateIso || dataReferencia,
        dataIso: dateInfo.dateIso,
        mesAnoKey: dateInfo.mesAnoKey,
        mesAnoLabel: dateInfo.mesAnoLabel,
        valor,
        situacao,
        pp: pp ? pp.trim().toUpperCase() : '',
        fonteRecurso: isValidFonteRecursoCode(fonteRecurso) ? fonteRecurso.trim().toUpperCase() : 'Fonte Não Identificada',
        favorecidoRaw: favorecidoRaw.trim(),
        favorecidoCnpj: finalCnpj,
        favorecidoName: finalName,
        linhaOrigem: i + 1,
        isFonteProviderOnly: true,
      });
    }
  }

  return items;
}

/**
 * Asynchronous chunked parser for large spreadsheets using the exact same strict regex logic.
 * Iterates in chunks of 1000 rows and pauses with setTimeout(0) between chunks
 * so the browser main thread breathes and never freezes or crashes.
 */
export async function parseListarOrdemBancariaMatrixAsync(
  matrix: any[][],
  onProgress?: (percent: number) => void
): Promise<OrdemBancariaItem[]> {
  if (!matrix || matrix.length < 1) return [];

  const items: OrdemBancariaItem[] = [];
  const total = matrix.length;
  const CHUNK_SIZE = 1000;

  for (let i = 0; i < total; i++) {
    if (i > 0 && i % CHUNK_SIZE === 0) {
      if (onProgress) onProgress(Math.min(99, Math.round((i / total) * 100)));
      await yieldWithoutThrottling();
    }

    const row1 = matrix[i];
    if (!Array.isArray(row1)) continue;

    let ob = '';
    for (let c = 0; c < row1.length; c++) {
      const cell = row1[c];
      if (cell !== null && cell !== undefined) {
        const s = String(cell).trim();
        const m = s.match(/\b\d{4}OB\d+\b/i);
        if (m) {
          ob = m[0].toUpperCase();
          break;
        }
      }
    }
    if (!ob) continue;

    let dataReferencia = '';
    for (let c = 0; c < row1.length; c++) {
      const cell = row1[c];
      if (cell !== null && cell !== undefined) {
        const s = String(cell).trim();
        const m = s.match(/\b\d{2}\/\d{2}\/\d{4}\b/);
        if (m) {
          dataReferencia = m[0];
          break;
        }
      }
    }
    const dateInfo = parseDateToMonthInfo(dataReferencia);

    let situacao = '';
    for (let c = 0; c < row1.length; c++) {
      const cell = row1[c];
      if (cell !== null && cell !== undefined) {
        const s = String(cell).trim().toUpperCase();
        const m = s.match(/\b(CB|RJ|PPCB|PPNC|PPRJ|AO|C|PAGA|LIQUIDADA)\b/);
        if (m) {
          situacao = m[1];
          break;
        }
      }
    }

    let valor = 0;
    for (let c = 0; c < row1.length; c++) {
      const cell = row1[c];
      if (cell === null || cell === undefined) continue;
      const s = String(cell).trim();
      if (!s) continue;
      if (/\b\d{4}OB\d+\b/i.test(s)) continue;
      if (/\b\d{2}\/\d{2}\/\d{4}\b/.test(s)) continue;
      if (/\b\d{3}\s+\d{4,5}[-\s]|\b\d{3}\s+\d{5}/.test(s) || /^\d{4,}[-\s]\w$/.test(s)) continue;
      // Rejeita expressamente códigos de Fonte de Recursos para não confundir com o valor monetário da despesa
      if (isFonteString(s) || isFonteString(cell) || isFonte600OuDerivada(s)) continue;

      if (typeof cell === 'number') {
        if (cell === 600 || cell === 500 || cell === 1500 || cell === 1600 || cell === 0.6 || cell === 0.5) continue;
        if (cell > 0 && cell < 1e11 && cell > valor) {
          valor = cell;
        }
        continue;
      }
      const valParsed = parseCurrencyValue(cell);
      if (valParsed === 600 || valParsed === 500 || valParsed === 1500 || valParsed === 1600 || valParsed === 0.6 || valParsed === 0.5) continue;
      if (valParsed > 0 && valParsed < 1e11 && valParsed > valor) {
        valor = valParsed;
      }
    }

    // Verifique fonteRecurso, favorecidoRaw e pp já na row1
    let pp = '';
    for (let c = 0; c < row1.length; c++) {
      const cell = row1[c];
      if (cell !== null && cell !== undefined) {
        const s = String(cell).trim();
        const m = s.match(/\b\d{4}PP\d+\b/i);
        if (m) {
          pp = m[0].toUpperCase();
          break;
        }
      }
    }

    let fonteRecurso = findFonteRecursoInRow(row1);
    let favorecidoRaw = '';

    for (let c = 0; c < row1.length; c++) {
      const cell = row1[c];
      if (cell !== null && cell !== undefined) {
        const s = String(cell).trim();
        if (/\d{2}\.\d{3}\.\d{3}\/\d{4}\-\d{2}/.test(s)) {
          favorecidoRaw = s;
          break;
        }
      }
    }
    if (!favorecidoRaw) {
      for (let c = 0; c < row1.length; c++) {
        const cell = row1[c];
        if (cell === null || cell === undefined) continue;
        const s = String(cell).trim();
        if (/\b\d{4}OB\d+\b/i.test(s) || /\b\d{4}PP\d+\b/i.test(s)) continue;
        if (/\b\d{2}\/\d{2}\/\d{4}\b/.test(s)) continue;
        if (/\b(CB|RJ|PPCB|PPNC|PPRJ|AO|C|PAGA|LIQUIDADA)\b/i.test(s) && s.length <= 10) continue;
        if (/\b\d{3}\s+\d{4,5}[-\s]\w\b/i.test(s) || /\b\d{3}\s\d{5}\-\d\b/i.test(s)) continue;
        if (isValidFonteRecursoCode(s)) continue;
        if (s.length > 10 && /[A-Za-z]/.test(s)) {
          favorecidoRaw = s;
          break;
        }
      }
    }

    // Só avança para row2 (i++) se a row1 não tiver fonte/favorecido E a row2 não contiver outra OB
    const row2 = i + 1 < total ? matrix[i + 1] : null;
    const row2HasOB =
      Array.isArray(row2) &&
      row2.some((cell) => cell !== null && cell !== undefined && /\b\d{4}OB\d+\b/i.test(String(cell)));

    if (row2 && Array.isArray(row2) && (!fonteRecurso || !favorecidoRaw) && !row2HasOB) {
      if (!pp) {
        for (let c = 0; c < row2.length; c++) {
          const cell = row2[c];
          if (cell !== null && cell !== undefined) {
            const s = String(cell).trim();
            const m = s.match(/\b\d{4}PP\d+\b/i);
            if (m) {
              pp = m[0].toUpperCase();
              break;
            }
          }
        }
      }

      if (!fonteRecurso) {
        fonteRecurso = findFonteRecursoInRow(row2);
      }

      if (!favorecidoRaw) {
        for (let c = 0; c < row2.length; c++) {
          const cell = row2[c];
          if (cell !== null && cell !== undefined) {
            const s = String(cell).trim();
            if (/\d{2}\.\d{3}\.\d{3}\/\d{4}\-\d{2}/.test(s)) {
              favorecidoRaw = s;
              break;
            }
          }
        }
        if (!favorecidoRaw) {
          for (let c = 0; c < row2.length; c++) {
            const cell = row2[c];
            if (cell === null || cell === undefined) continue;
            const s = String(cell).trim();
            if (/\b\d{3}\s+\d{4,5}[-\s]\w\b/i.test(s) || /\b\d{3}\s\d{5}\-\d\b/i.test(s)) continue;
            if (/\b\d{4}PP\d+\b/i.test(s)) continue;
            if (isValidFonteRecursoCode(s)) continue;
            if (s.length > 10 && /[A-Za-z]/.test(s)) {
              favorecidoRaw = s;
              break;
            }
          }
        }
      }

      if (valor <= 0) {
        for (let c = 0; c < row2.length; c++) {
          const cell = row2[c];
          if (cell === null || cell === undefined) continue;
          const s = String(cell).trim();
          if (!s) continue;
          if (/\b\d{4}PP\d+\b/i.test(s)) continue;
          if (/\b\d{3}\s+\d{4,5}/.test(s) || /^\d{4,}[-\s]\w$/.test(s)) continue;
          if (/\d{2}\.\d{3}\.\d{3}\/\d{4}\-\d{2}/.test(s)) continue;
          if (isValidFonteRecursoCode(s)) continue;
          if (typeof cell === 'number') {
            if (cell > 0 && cell < 1e11 && cell > valor) valor = cell;
            continue;
          }
          const valParsed = parseCurrencyValue(cell);
          if (valParsed > 0 && valParsed < 1e11 && valParsed > valor) valor = valParsed;
        }
      }

      i++;
    }

    if (valor > 0) {
      const { cnpj: parsedCnpj, name: parsedName } = parseFavorecidoField(favorecidoRaw);
      const cnpjMatch = favorecidoRaw.match(/\d{2}\.\d{3}\.\d{3}\/\d{4}\-\d{2}/);
      const finalCnpj = parsedCnpj || cnpjMatch?.[0] || 'N/I';
      const finalName = (parsedName || (cnpjMatch ? favorecidoRaw.replace(cnpjMatch[0], '').trim() : favorecidoRaw) || 'NÃO INFORMADO').trim();

      items.push({
        id: `ob_${ob}_${i}`,
        ob,
        dataReferencia: dateInfo.dateIso || dataReferencia,
        dataIso: dateInfo.dateIso,
        mesAnoKey: dateInfo.mesAnoKey,
        mesAnoLabel: dateInfo.mesAnoLabel,
        valor,
        situacao,
        pp: pp ? pp.trim().toUpperCase() : '',
        fonteRecurso: isValidFonteRecursoCode(fonteRecurso) ? fonteRecurso.trim().toUpperCase() : 'Fonte Não Identificada',
        favorecidoRaw: favorecidoRaw.trim(),
        favorecidoCnpj: finalCnpj,
        favorecidoName: finalName,
        linhaOrigem: i + 1,
        isFonteProviderOnly: true,
      });
    }
  }

  if (onProgress) onProgress(100);
  return items;
}

/**
 * Storage helpers for Ordens Bancárias
 * Uses IndexedDB as primary store to support large datasets without localStorage quota limits.
 * Synchronous in-memory caching and localStorage fallback for small metadata.
 */
const DB_NAME_OB = 'FINANCE_OB_STORE';
const DB_VERSION_OB = 1;
const STORE_NAME_OB = 'ordens_bancarias';
const STORAGE_KEY_OB_FILENAME = 'painel_financeiro_ordens_bancarias_filename_v1';
const STORAGE_KEY_OB_FALLBACK = 'painel_financeiro_ordens_bancarias_v1';

let memoryCachedOBItems: OrdemBancariaItem[] | null = null;
let memoryCachedOBFileName: string = '';

function openOBDatabase(): Promise<IDBDatabase> {
  const dbPromise = new Promise<IDBDatabase>((resolve, reject) => {
    try {
      if (typeof window === 'undefined' || !window.indexedDB) {
        reject(new Error('IndexedDB indisponível.'));
        return;
      }
      const request = indexedDB.open(DB_NAME_OB, DB_VERSION_OB);
      request.onupgradeneeded = (e) => {
        try {
          const db = (e.target as IDBOpenDBRequest).result;
          if (!db.objectStoreNames.contains(STORE_NAME_OB)) {
            db.createObjectStore(STORE_NAME_OB);
          }
        } catch (err) {
          reject(err);
        }
      };
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error || new Error('Falha ao abrir IndexedDB OB'));
      request.onblocked = () => reject(new Error('IndexedDB OB bloqueado'));
    } catch (err) {
      reject(err);
    }
  });

  const timeoutPromise = new Promise<IDBDatabase>((_, reject) => {
    setTimeout(() => reject(new Error('Timeout ao conectar com IndexedDB OB')), 7000);
  });

  return Promise.race([dbPromise, timeoutPromise]);
}

async function saveOBToIndexedDB(items: OrdemBancariaItem[] | null, fileName: string): Promise<void> {
  try {
    const db = await openOBDatabase();
    const tx = db.transaction(STORE_NAME_OB, 'readwrite');
    const store = tx.objectStore(STORE_NAME_OB);
    if (!items || items.length === 0) {
      store.delete('current_dataset');
    } else {
      store.put({ items, fileName, updatedAt: new Date().toISOString() }, 'current_dataset');
    }
    await new Promise<void>((resolve, reject) => {
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  } catch (err) {
    console.warn('Erro ao salvar Ordens Bancárias no IndexedDB:', err);
  }
}

async function loadOBFromIndexedDB(): Promise<{ items: OrdemBancariaItem[] | null; fileName: string } | null> {
  try {
    const db = await openOBDatabase();
    if (!db.objectStoreNames.contains(STORE_NAME_OB)) return null;
    const tx = db.transaction(STORE_NAME_OB, 'readonly');
    const store = tx.objectStore(STORE_NAME_OB);
    const result = await new Promise<any>((resolve, reject) => {
      const req = store.get('current_dataset');
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
    if (result && Array.isArray(result.items)) {
      return { items: result.items, fileName: result.fileName || '' };
    }
    return null;
  } catch (err) {
    console.warn('Erro ao carregar Ordens Bancárias do IndexedDB:', err);
    return null;
  }
}

export function saveOrdensBancariasToStorage(items: OrdemBancariaItem[] | null, fileName?: string): void {
  const finalFileName = fileName !== undefined ? fileName : memoryCachedOBFileName;
  memoryCachedOBItems = items;
  memoryCachedOBFileName = finalFileName;

  // Persist to IndexedDB asynchronously (handles large 10MB+ datasets easily)
  saveOBToIndexedDB(items, finalFileName);

  // Store file name in localStorage (small footprint)
  try {
    if (finalFileName) {
      localStorage.setItem(STORAGE_KEY_OB_FILENAME, finalFileName);
    } else {
      localStorage.removeItem(STORAGE_KEY_OB_FILENAME);
    }
  } catch (e) {
    // Ignore
  }

  // Only mirror items to localStorage if very small (< 200 items) to prevent quota exceeded error
  try {
    if (!items || items.length === 0) {
      localStorage.removeItem(STORAGE_KEY_OB_FALLBACK);
    } else if (items.length < 200) {
      const json = JSON.stringify(items);
      if (json.length < 500 * 1024) {
        localStorage.setItem(STORAGE_KEY_OB_FALLBACK, json);
      }
    } else {
      // Remove stale large data from localStorage so it doesn't take quota
      localStorage.removeItem(STORAGE_KEY_OB_FALLBACK);
    }
  } catch (err) {
    // localStorage quota reached - safely ignored since IndexedDB and memory already stored it
    try {
      localStorage.removeItem(STORAGE_KEY_OB_FALLBACK);
    } catch (_) {
      // Ignore
    }
  }

  if (typeof window !== 'undefined') {
    window.dispatchEvent(
      new CustomEvent('finance_ordens_bancarias_changed', { detail: { items, fileName: finalFileName } })
    );
  }
}

export function loadOrdensBancariasFromStorage(): { items: OrdemBancariaItem[] | null; fileName: string } {
  // If already in memory cache, return immediately
  if (memoryCachedOBItems) {
    return { items: memoryCachedOBItems, fileName: memoryCachedOBFileName };
  }

  // Otherwise check localStorage fallback (for small cached sets or file name)
  try {
    const fileName = localStorage.getItem(STORAGE_KEY_OB_FILENAME) || '';
    const raw = localStorage.getItem(STORAGE_KEY_OB_FALLBACK);
    if (raw) {
      const items = JSON.parse(raw);
      if (Array.isArray(items)) {
        memoryCachedOBItems = items;
        memoryCachedOBFileName = fileName;
        return { items, fileName };
      }
    }
    return { items: null, fileName };
  } catch (err) {
    return { items: null, fileName: '' };
  }
}

export async function loadOrdensBancariasAsync(): Promise<{ items: OrdemBancariaItem[] | null; fileName: string }> {
  try {
    // 1. Try IndexedDB first (most complete source)
    const idbData = await loadOBFromIndexedDB();
    if (idbData && idbData.items && idbData.items.length > 0) {
      memoryCachedOBItems = idbData.items;
      memoryCachedOBFileName = idbData.fileName;
      return idbData;
    }
  } catch (err) {
    console.warn('Erro ao carregar OBs do IndexedDB, usando fallback:', err);
  }

  // 2. Fallback to synchronous load
  return loadOrdensBancariasFromStorage();
}

// Aliases for compatibility
export const getStoredOrdensBancarias = () => {
  const res = loadOrdensBancariasFromStorage();
  return { items: res.items || [], fileName: res.fileName };
};
export const saveStoredOrdensBancarias = (items: OrdemBancariaItem[], fileName: string) =>
  saveOrdensBancariasToStorage(items, fileName);
export const clearStoredOrdensBancarias = () =>
  saveOrdensBancariasToStorage(null, '');

/**
 * Normalizes text for robust matching between OB record and ConsolidatedSupplier
 */
function normalizeText(text: string): string {
  if (!text) return '';
  return text
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Extracts digits from CNPJ / CPF
 */
function extractDigits(val: string): string {
  return (val || '').replace(/\D/g, '');
}

/**
 * Matches an OrdemBancariaItem to a ConsolidatedSupplier
 */
export function matchesSupplierOB(
  supplier: { name: string; cnpj: string },
  item: OrdemBancariaItem
): boolean {
  const suppDigits = extractDigits(supplier.cnpj);
  const obDigits = extractDigits(item.favorecidoCnpj);

  // 1. Direct CNPJ match if >= 11 digits
  if (suppDigits.length >= 11 && obDigits.length >= 11) {
    if (suppDigits === obDigits) return true;
  }

  // 2. CNPJ root match (first 8 digits) if both are company CNPJs
  if (suppDigits.length === 14 && obDigits.length === 14) {
    if (suppDigits.substring(0, 8) === obDigits.substring(0, 8)) {
      return true;
    }
  }

  // 3. Name match
  const suppNorm = normalizeText(supplier.name);
  const obNorm = normalizeText(item.favorecidoName);

  if (suppNorm && obNorm) {
    if (suppNorm === obNorm) return true;
    if (suppNorm.length >= 6 && obNorm.length >= 6) {
      if (suppNorm.includes(obNorm) || obNorm.includes(suppNorm)) return true;
    }
  }

  return false;
}

/**
 * Attaches or recalculates payment breakdown by Fonte de Recurso and by Mês
 * on ConsolidatedSupplier objects based on the uploaded Ordens Bancárias list.
 * Acts strictly as a Fonte de Recurso provider — never altering official payment/PP situations or financial totals.
 * Highly optimized with pre-indexed hash maps (O(N + M)) so it executes in ~2ms even for thousands of records.
 */
export function enrichSuppliersWithOrdensBancarias(
  suppliers: any[],
  obItems: OrdemBancariaItem[],
  files?: FileData[]
): void {
  if (!suppliers || suppliers.length === 0 || !obItems || obItems.length === 0) {
    return;
  }

  const normalizeDocKey = (val: string) => String(val || '').trim().toUpperCase().replace(/[\s\.\-\/]/g, '');

  // Vincula cada linha de OB à situação real da sua PP na Base de PPs mais recente (quando disponível).
  // A coluna de situação da planilha de OBs é ignorada quando há Base de PPs.
  const linkedResult = linkOrdensBancariasToBasePps(obItems, files || []);
  const linkedItems: LinkedOrdemBancariaItem[] = linkedResult.items;
  const hasBasePps = linkedResult.hasBasePps;

  const isPaidForAggregation = (it: LinkedOrdemBancariaItem): boolean => {
    if (hasBasePps) {
      return contaComoPago(it.grupoSituacaoPp);
    }
    // Sem Base de PPs carregada: se a linha trouxer situação, usa contaComoPago; se vier vazia (planilha sem situação), mantém compatibilidade
    if (it.situacao && it.situacao.trim()) {
      const cls = classifySituacaoSigef(it.situacao, 'OB');
      return contaComoPago(cls);
    }
    return true;
  };

  // 1. Build fast lookup maps for OB items:
  // - by PP / OB match keys (strictly prioritized)
  // - by exact CNPJ / CPF (digits only)
  // - by root CNPJ (8 digits)
  // - by normalized company name
  const obByPp = new Map<string, LinkedOrdemBancariaItem[]>();
  const obByOb = new Map<string, LinkedOrdemBancariaItem[]>();
  const obByCnpj = new Map<string, LinkedOrdemBancariaItem[]>();
  const obByCnpjRoot = new Map<string, LinkedOrdemBancariaItem[]>();
  const obByName = new Map<string, LinkedOrdemBancariaItem[]>();
  const obByNamePrefix = new Map<string, LinkedOrdemBancariaItem[]>();

  for (let i = 0; i < linkedItems.length; i++) {
    const item = linkedItems[i];
    const ppKey = normalizeDocKey(item.pp);
    const obKey = normalizeDocKey(item.ob);
    const cnpjDigits = extractDigits(item.favorecidoCnpj);
    const cnpjRoot = cnpjDigits.length === 14 ? cnpjDigits.substring(0, 8) : '';
    const normName = normalizeText(item.favorecidoName);

    if (ppKey && isValidFonteRecursoCode(item.fonteRecurso)) {
      const arr = obByPp.get(ppKey);
      if (arr) arr.push(item);
      else obByPp.set(ppKey, [item]);
    }

    if (obKey && isValidFonteRecursoCode(item.fonteRecurso)) {
      const arr = obByOb.get(obKey);
      if (arr) arr.push(item);
      else obByOb.set(obKey, [item]);
    }

    if (cnpjDigits.length >= 11) {
      const arr = obByCnpj.get(cnpjDigits);
      if (arr) arr.push(item);
      else obByCnpj.set(cnpjDigits, [item]);
    }

    if (cnpjRoot) {
      const arr = obByCnpjRoot.get(cnpjRoot);
      if (arr) arr.push(item);
      else obByCnpjRoot.set(cnpjRoot, [item]);
    }

    if (normName && normName.length >= 4) {
      const arr = obByName.get(normName);
      if (arr) arr.push(item);
      else obByName.set(normName, [item]);

      if (normName.length >= 8) {
        const prefix = normName.substring(0, 14);
        const pArr = obByNamePrefix.get(prefix);
        if (pArr) pArr.push(item);
        else obByNamePrefix.set(prefix, [item]);
      }
    }
  }

  // 2. Enrich each supplier in O(1) average lookup
  for (let sIdx = 0; sIdx < suppliers.length; sIdx++) {
    const s = suppliers[sIdx];
    const suppDigits = extractDigits(s.cnpj);
    const suppRoot = suppDigits.length === 14 ? suppDigits.substring(0, 8) : '';
    const suppNorm = normalizeText(s.name);

    let matchedItems: LinkedOrdemBancariaItem[] | undefined;

    // A. Direct full CNPJ match
    if (suppDigits.length >= 11 && obByCnpj.has(suppDigits)) {
      matchedItems = obByCnpj.get(suppDigits);
    }
    // B. Root CNPJ match (first 8 digits)
    else if (suppRoot && obByCnpjRoot.has(suppRoot)) {
      matchedItems = obByCnpjRoot.get(suppRoot);
    }
    // C. Exact normalized name match
    else if (suppNorm && obByName.has(suppNorm)) {
      matchedItems = obByName.get(suppNorm);
    }
    // D. Prefix name match O(1)
    else if (suppNorm && suppNorm.length >= 8) {
      const prefix = suppNorm.substring(0, 14);
      if (obByNamePrefix.has(prefix)) {
        matchedItems = obByNamePrefix.get(prefix);
      }
    }
    // E. Fallback match by PP or OB lists attached to the supplier
    else {
      const docMatches: LinkedOrdemBancariaItem[] = [];
      const seenDocIds = new Set<string>();
      const supplierObs: string[] = Array.isArray(s.obs) ? s.obs : [];
      const supplierPps: string[] = Array.isArray(s.pps) ? s.pps : [];

      for (const ob of supplierObs) {
        const list = obByOb.get(normalizeDocKey(ob));
        if (list) {
          for (const it of list) {
            const uid = it.id || `${it.ob}_${it.pp}_${it.valor}`;
            if (!seenDocIds.has(uid)) {
              seenDocIds.add(uid);
              docMatches.push(it);
            }
          }
        }
      }
      for (const pp of supplierPps) {
        const list = obByPp.get(normalizeDocKey(pp));
        if (list) {
          for (const it of list) {
            const uid = it.id || `${it.ob}_${it.pp}_${it.valor}`;
            if (!seenDocIds.has(uid)) {
              seenDocIds.add(uid);
              docMatches.push(it);
            }
          }
        }
      }
      if (docMatches.length > 0) {
        matchedItems = docMatches;
      }
    }

    if (!matchedItems || matchedItems.length === 0) continue;

    const porFonte: Record<string, number> = {};
    const porMes: Record<string, { total: number; count: number; porFonte: Record<string, number> }> = {};
    let primaryFonte = '';
    let primaryFonteValor = -1;
    let fallbackFonte = '';

    for (let m = 0; m < matchedItems.length; m++) {
      const it = matchedItems[m];
      const validFonte = isValidFonteRecursoCode(it.fonteRecurso)
        ? it.fonteRecurso.trim().toUpperCase()
        : '';
      if (validFonte && !fallbackFonte) {
        fallbackFonte = validFonte;
      }

      // Somente PPs/OBs que contam como pagas (via Base de PPs + contaComoPago) entram nos totais pagos por fonte e por mês
      if (!isPaidForAggregation(it)) continue;

      const fonteKey = validFonte || 'Fonte Não Identificada';
      porFonte[fonteKey] = (porFonte[fonteKey] || 0) + it.valor;

      if (isValidFonteRecursoCode(fonteKey) && porFonte[fonteKey] > primaryFonteValor) {
        primaryFonteValor = porFonte[fonteKey];
        primaryFonte = fonteKey;
      }

      const mesKey = it.mesAnoKey || 'sem_mes';
      let mesData = porMes[mesKey];
      if (!mesData) {
        mesData = { total: 0, count: 0, porFonte: {} };
        porMes[mesKey] = mesData;
      }
      mesData.total += it.valor;
      mesData.count += 1;
      mesData.porFonte[fonteKey] = (mesData.porFonte[fonteKey] || 0) + it.valor;
    }

    s.pagamentosDetalhePorFonte = porFonte;
    s.pagamentosPorMes = porMes;
    const chosenFonte = primaryFonte || fallbackFonte;
    if (chosenFonte && !s.fonteRecurso) {
      s.fonteRecurso = chosenFonte;
    }
  }
}

