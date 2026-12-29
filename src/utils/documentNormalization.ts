/**
 * Utilitários centrais de normalização de documentos e identificadores
 * (Competência, NF múltipla, Processo SEI, CE, NL, CNPJ 14 dígitos e nome de fornecedor).
 */

const PT_MONTH_ABBR = [
  'jan',
  'fev',
  'mar',
  'abr',
  'mai',
  'jun',
  'jul',
  'ago',
  'set',
  'out',
  'nov',
  'dez',
] as const;

const PT_MONTH_MAP: Record<string, number> = {
  jan: 1,
  janeiro: 1,
  fev: 2,
  fevereiro: 2,
  mar: 3,
  marco: 3,
  abr: 4,
  abril: 4,
  mai: 5,
  maio: 5,
  jun: 6,
  junho: 6,
  jul: 7,
  julho: 7,
  ago: 8,
  agosto: 8,
  set: 9,
  setembro: 9,
  out: 10,
  outubro: 10,
  nov: 11,
  novembro: 11,
  dez: 12,
  dezembro: 12,
};

const CORPORATE_SUFFIX_REGEX =
  /\b(LTDA|LIMITADA|EIRELI|EPP|ME|MEI|SLU|S\s*A|SA|S\s*S|SS|CIA|COMPANHIA|SOCIEDADE\s+ANONIMA|SOCIEDADE\s+LIMITADA|SOCIEDADE\s+SIMPLES)\b/g;

/**
 * Formata chave interna "YYYY-MM" para o padrão de exibição "set./26".
 * Se monthKey estiver vazio e fallbackRaw for informado, retorna o texto limpo original.
 */
const EXCEL_EPOCH_UTC_MS = Date.UTC(1899, 11, 30);
const MS_PER_DAY = 86400 * 1000;
const EXCEL_SERIAL_MIN = 20000;
const EXCEL_SERIAL_MAX = 80000;

/**
 * Converte um número serial de data do Excel (número ou texto numérico, inteiro ou
 * com decimais usando "." ou ",", no intervalo 20000..80000) para timestamp UTC (meia-noite),
 * com base em 30/12/1899. Retorna null se o valor não for um serial válido.
 */
export function parseExcelSerialToUtcMs(raw: unknown): number | null {
  if (raw === null || raw === undefined || raw === '') return null;
  let serialNum = NaN;
  if (typeof raw === 'number') {
    serialNum = raw;
  } else if (typeof raw === 'string') {
    const trimmed = raw.trim();
    if (/^\d{5}(?:[.,]\d+)?$/.test(trimmed)) {
      serialNum = parseFloat(trimmed.replace(',', '.'));
    }
  }
  if (!Number.isFinite(serialNum) || serialNum < EXCEL_SERIAL_MIN || serialNum > EXCEL_SERIAL_MAX) {
    return null;
  }
  const wholeDays = Math.floor(serialNum + 1e-6);
  const utcMs = EXCEL_EPOCH_UTC_MS + wholeDays * MS_PER_DAY;
  const dt = new Date(utcMs);
  return isNaN(dt.getTime()) ? null : utcMs;
}

export function formatCompetenciaLabel(
  monthKey?: string | null,
  fallbackRaw?: unknown
): string {
  const rawKey = String(monthKey || '').trim();
  const resolvedKey =
    rawKey && /^\d{4}-\d{2}$/.test(rawKey)
      ? rawKey
      : (rawKey ? normalizeCompetencia(rawKey) : '') ||
        (fallbackRaw !== undefined && fallbackRaw !== null ? normalizeCompetencia(fallbackRaw) : '');

  if (!resolvedKey) {
    if (fallbackRaw !== undefined && fallbackRaw !== null) {
      const fb = String(fallbackRaw).trim();
      if (fb && fb !== '-' && fb !== '--' && fb !== '0' && !/^n\/?i$/i.test(fb)) {
        return fb;
      }
    }
    return rawKey;
  }
  const m = resolvedKey.match(/^(\d{4})-(\d{2})$/);
  if (!m) return resolvedKey;
  const year = m[1];
  const monthIdx = parseInt(m[2], 10) - 1;
  if (monthIdx < 0 || monthIdx > 11) return resolvedKey;
  return `${PT_MONTH_ABBR[monthIdx]}./${year.slice(-2)}`;
}

function getSafeDateParts(dt: Date): { year: number; month: number; day: number } {
  // Evita deslocamento de -3h (UTC-3 Brasil) quando a data veio como meia-noite UTC (00:00:00Z)
  if (dt.getUTCHours() === 0 && dt.getUTCMinutes() === 0 && dt.getUTCSeconds() === 0) {
    return {
      year: dt.getUTCFullYear(),
      month: dt.getUTCMonth() + 1,
      day: dt.getUTCDate(),
    };
  }
  return {
    year: dt.getFullYear(),
    month: dt.getMonth() + 1,
    day: dt.getDate(),
  };
}

/**
 * Normaliza competência ("set./26", "ago./26", "dez./25", "09/2026", "2026-09", serial Excel)
 * para a chave interna "YYYY-MM" (ex: "2026-09"). Retorna "" para "-" ou vazio.
 */
export function normalizeCompetencia(raw: unknown): string {
  if (raw === null || raw === undefined) return '';

  // Date object
  if (raw instanceof Date && !isNaN(raw.getTime())) {
    const { year, month } = getSafeDateParts(raw);
    if (year >= 1950 && year <= 2120) {
      return `${year}-${String(month).padStart(2, '0')}`;
    }
    return '';
  }

  // Excel serial date (numérico ou texto numérico entre 20000 e 80000, inteiro ou decimal)
  const serialUtcMs = parseExcelSerialToUtcMs(raw);
  if (serialUtcMs !== null) {
    const dt = new Date(serialUtcMs);
    const y = dt.getUTCFullYear();
    const m = dt.getUTCMonth() + 1;
    return `${y}-${String(m).padStart(2, '0')}`;
  }

  const trimmed = String(raw).trim();
  if (!trimmed || trimmed === '-' || trimmed === '--' || trimmed === '0' || /^n\/?i$/i.test(trimmed)) {
    return '';
  }

  const normalized = trimmed
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();

  // Pattern 1: "set./26", "set/26", "set. 2026", "setembro/2026", "ago-26"
  const ptMatch = normalized.match(/^([a-z]{3,10})\.?\s*[\/\-.\s]\s*(\d{2,4})$/);
  if (ptMatch) {
    const monthNum = PT_MONTH_MAP[ptMatch[1]] || PT_MONTH_MAP[ptMatch[1].slice(0, 3)];
    if (monthNum) {
      const yearNum = ptMatch[2].length === 2 ? 2000 + parseInt(ptMatch[2], 10) : parseInt(ptMatch[2], 10);
      if (yearNum >= 2000 && yearNum <= 2100) {
        return `${yearNum}-${String(monthNum).padStart(2, '0')}`;
      }
    }
  }

  // Pattern 2: "YYYY-MM" or "YYYY/MM"
  const isoMatch = normalized.match(/^(\d{4})[\-\/](\d{1,2})(?:[\-\/]\d{1,2})?$/);
  if (isoMatch) {
    const yearNum = parseInt(isoMatch[1], 10);
    const monthNum = parseInt(isoMatch[2], 10);
    if (yearNum >= 2000 && yearNum <= 2100 && monthNum >= 1 && monthNum <= 12) {
      return `${yearNum}-${String(monthNum).padStart(2, '0')}`;
    }
  }

  // Pattern 3: "MM/YYYY" or "MM/YY"
  const mmYyyyMatch = normalized.match(/^(\d{1,2})[\-\/](\d{2,4})$/);
  if (mmYyyyMatch) {
    const monthNum = parseInt(mmYyyyMatch[1], 10);
    const yearNum = mmYyyyMatch[2].length === 2 ? 2000 + parseInt(mmYyyyMatch[2], 10) : parseInt(mmYyyyMatch[2], 10);
    if (yearNum >= 2000 && yearNum <= 2100 && monthNum >= 1 && monthNum <= 12) {
      return `${yearNum}-${String(monthNum).padStart(2, '0')}`;
    }
  }

  // Pattern 4: "DD/MM/YYYY"
  const brDateMatch = normalized.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
  if (brDateMatch) {
    const monthNum = parseInt(brDateMatch[2], 10);
    const yearNum = brDateMatch[3].length === 2 ? 2000 + parseInt(brDateMatch[3], 10) : parseInt(brDateMatch[3], 10);
    if (yearNum >= 2000 && yearNum <= 2100 && monthNum >= 1 && monthNum <= 12) {
      return `${yearNum}-${String(monthNum).padStart(2, '0')}`;
    }
  }

  return '';
}

/**
 * Extrai lista de Notas Fiscais (NF) de uma célula que pode conter várias notas
 * separadas por vírgula, ponto e vírgula, barra ou "e" (ex: "87174, 87219, 87285 e 87349").
 */
export function parseNfList(raw: unknown): string[] {
  if (raw === null || raw === undefined) return [];
  const str = String(raw).trim();
  if (!str || str === '-' || str === '--' || str === '0' || /^n\/?i$/i.test(str)) {
    return [];
  }

  const tokens = str
    .split(/(?:\s*[,;\n|]\s*|\s+e\s+|\s*&\s*)/i)
    .map((part) => {
      const cleaned = part
        .replace(/^(?:nfs?|nota(?:s)?\s*fisca(?:l|is)?)\s*[:#º°\-.]?\s*/i, '')
        .trim();
      // Remove separador de milhar brasileiro em números de NF (ex.: "86.845" -> "86845", "1.234.567" -> "1234567")
      if (/^\d{1,3}(\.\d{3})+$/.test(cleaned)) {
        return cleaned.replace(/\./g, '');
      }
      return cleaned;
    })
    .filter((part) => part && part !== '-' && part !== '0');

  const unique: string[] = [];
  const seen = new Set<string>();
  for (const t of tokens) {
    const key = t.toUpperCase();
    if (!seen.has(key)) {
      seen.add(key);
      unique.push(t);
    }
  }
  return unique;
}

/**
 * Padroniza PROCESSO SEI removendo espaços extras (ex: "00610999.000673/2026-42").
 */
export function normalizeProcessoSei(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  const str = String(raw).trim();
  if (!str || str === '-' || str === '--' || str === '0' || /^n\/?i$/i.test(str)) {
    return '';
  }

  const compact = str.replace(/\s+/g, '').toUpperCase();
  const seiMatch = compact.match(/\d{5,9}\.\d{4,8}\/\d{4}-\d{2}/);
  if (seiMatch) {
    return seiMatch[0];
  }
  return compact;
}

/**
 * Normaliza código de Despesa Certificada (CE) em maiúsculas, sem espaços (ex: "2026CE020742").
 */
export function normalizeCeCode(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  const str = String(raw).trim();
  if (!str || str === '-' || str === '--' || str === '0' || /^n\/?i$/i.test(str)) {
    return '';
  }
  const compact = str.replace(/\s+/g, '').toUpperCase();
  const ceMatch = compact.match(/\d{4}CE\d+/);
  if (ceMatch) {
    return ceMatch[0];
  }
  return compact;
}

/**
 * Normaliza código de Nota de Lançamento (NL) em maiúsculas, sem espaços (ex: "2026NL070563").
 */
export function normalizeNlCode(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  const str = String(raw).trim();
  if (!str || str === '-' || str === '--' || str === '0' || /^s\/n$/i.test(str) || /^nl\s*pendente$/i.test(str)) {
    return '';
  }
  const compact = str.replace(/\s+/g, '').toUpperCase();
  const nlMatch = compact.match(/\d{4}NL\d+/);
  if (nlMatch) {
    return nlMatch[0];
  }
  if (/^NL\d+$/.test(compact)) {
    return compact;
  }
  return '';
}

/**
 * Normaliza ID de Justificativa (remove espaços extras e ignora placeholders).
 */
export function normalizeIdJustificativa(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  const str = String(raw).trim();
  if (!str || str === '-' || str === '--' || str === '0' || /^n\/?i$/i.test(str)) {
    return '';
  }
  return str.replace(/\s+/g, '');
}

/**
 * Normaliza CNPJ para 14 dígitos puros (aceita formatado, 14 dígitos puros ou 12-13 dígitos sem zero à esquerda).
 * Retorna "" se não houver CNPJ válido.
 */
export function normalizeCnpj14(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  const str = String(raw).trim();
  if (!str || str === '-' || str === '--' || /^n\/?i$/i.test(str)) {
    return '';
  }

  // Primeiro tenta extrair CNPJ formatado dentro de string composta (ex: "02.800.122/0001-98 Cirúrgica...")
  const formattedMatch = str.match(/\b(\d{2}\.\d{3}\.\d{3}\/\d{4}-\d{2})\b/);
  if (formattedMatch) {
    return formattedMatch[1].replace(/\D/g, '');
  }

  // Caso contrário, extrai sequência de dígitos
  const seqMatch = str.match(/\b(\d{12,14})\b/);
  let digits = seqMatch ? seqMatch[1] : str.replace(/\D/g, '');

  // Se o Excel removeu zeros à esquerda de um CNPJ numérico (12 ou 13 dígitos), completa para 14
  if (digits.length === 12 || digits.length === 13) {
    digits = digits.padStart(14, '0');
  }

  if (digits.length !== 14) {
    return '';
  }

  return digits;
}

export const UG_CODE_REGEX = /\b(?:UG\s*)?(\d{6}-\d{5})\b/i;

/**
 * Extrai código de Unidade Gestora (UG) no formato de 6 dígitos + hífen + 5 dígitos (ex.: 220500-00001).
 */
export function normalizeUgCode(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  const str = String(raw).trim();
  if (!str) return '';
  const m = str.match(UG_CODE_REGEX);
  return m ? m[1] : '';
}

export interface NormalizedCpfCnpj {
  digits: string;
  type: 'cnpj' | 'cpf' | 'ug' | '';
  formatted: string;
  /** Raiz de 8 dígitos preenchida SOMENTE para CNPJ (14 dígitos). Sempre vazia para CPF e UG. */
  root8: string;
}

/**
 * Normaliza CNPJ (14 dígitos, ou 12-13 sem zero à esquerda), código de Unidade Gestora (UG: 6+5 dígitos)
 * e CPF (11 dígitos). CPF e UG nunca recebem raiz de 8 dígitos e sempre usam correspondência exata.
 */
export function normalizeCpfCnpj(raw: unknown): NormalizedCpfCnpj {
  const empty: NormalizedCpfCnpj = { digits: '', type: '', formatted: '', root8: '' };
  if (raw === null || raw === undefined) return empty;
  const str = String(raw).trim();
  if (!str || str === '-' || str === '--' || /^n\/?i$/i.test(str)) {
    return empty;
  }

  // 0. Código de Unidade Gestora (UG) no formato 6 dígitos + hífen + 5 dígitos (ex.: 220500-00001)
  // IMPORTANTE: deve ser verificado ANTES de allDigits.length === 11 para nunca ser confundido com CPF!
  const ugMatch = str.match(UG_CODE_REGEX);
  if (ugMatch) {
    const ugCode = ugMatch[1];
    return {
      digits: ugCode,
      type: 'ug',
      formatted: `UG ${ugCode}`,
      root8: '',
    };
  }

  // 1. CNPJ formatado explícito
  const formattedCnpj = str.match(/\b(\d{2}\.\d{3}\.\d{3}\/\d{4}-\d{2})\b/);
  if (formattedCnpj) {
    const digits = formattedCnpj[1].replace(/\D/g, '');
    return {
      digits,
      type: 'cnpj',
      formatted: digits.replace(/^(\d{2})(\d{3})(\d{3})(\d{4})(\d{2})$/, '$1.$2.$3/$4-$5'),
      root8: digits.slice(0, 8),
    };
  }

  // 2. CPF formatado explícito
  const formattedCpf = str.match(/\b(\d{3}\.\d{3}\.\d{3}-\d{2})\b/);
  if (formattedCpf) {
    const digits = formattedCpf[1].replace(/\D/g, '');
    return {
      digits,
      type: 'cpf',
      formatted: digits.replace(/^(\d{3})(\d{3})(\d{3})(\d{2})$/, '$1.$2.$3-$4'),
      root8: '',
    };
  }

  // 3. Sequência numérica pura (14, 12-13 sem zero à esquerda, ou 11 para CPF)
  const seq12to14 = str.match(/\b(\d{12,14})\b/);
  if (seq12to14) {
    const digits = seq12to14[1].padStart(14, '0');
    return {
      digits,
      type: 'cnpj',
      formatted: digits.replace(/^(\d{2})(\d{3})(\d{3})(\d{4})(\d{2})$/, '$1.$2.$3/$4-$5'),
      root8: digits.slice(0, 8),
    };
  }

  const allDigits = str.replace(/\D/g, '');
  if (allDigits.length === 14 || allDigits.length === 13 || allDigits.length === 12) {
    const digits = allDigits.padStart(14, '0');
    return {
      digits,
      type: 'cnpj',
      formatted: digits.replace(/^(\d{2})(\d{3})(\d{3})(\d{4})(\d{2})$/, '$1.$2.$3/$4-$5'),
      root8: digits.slice(0, 8),
    };
  }

  if (allDigits.length === 11) {
    return {
      digits: allDigits,
      type: 'cpf',
      formatted: allDigits.replace(/^(\d{3})(\d{3})(\d{3})(\d{2})$/, '$1.$2.$3-$4'),
      root8: '',
    };
  }

  return empty;
}

/**
 * Formata CNPJ (XX.XXX.XXX/XXXX-XX), CPF (XXX.XXX.XXX-XX) ou UG (UG XXXXXX-XXXXX).
 */
export function formatCpfCnpj(raw: unknown): string {
  return normalizeCpfCnpj(raw).formatted;
}

/**
 * Formata um CNPJ (14 dígitos ou string bruta) para XX.XXX.XXX/XXXX-XX.
 */
export function formatCnpj14(raw: unknown): string {
  const digits = normalizeCnpj14(raw);
  if (!digits) return '';
  return digits.replace(/^(\d{2})(\d{3})(\d{3})(\d{4})(\d{2})$/, '$1.$2.$3/$4-$5');
}

/**
 * Normaliza nome de fornecedor para cruzamento tolerante:
 * sem acentos, maiúsculas, sem pontuação e sem sufixos societários comuns (LTDA, ME, EPP, etc.).
 */
export function normalizeSupplierNameForMatching(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  let str = String(raw).trim();
  if (!str || str === '-' || /^n\/?i$/i.test(str)) return '';

  // Remove CNPJ ou código de Unidade Gestora (UG) embutido no início/meio do texto
  str = str.replace(/\b(?:UG\s*)?\d{6}-\d{5}\b/gi, ' ');
  str = str.replace(/\b\d{2}\.\d{3}\.\d{3}\/\d{4}-\d{2}\b/g, ' ');
  str = str.replace(/\b\d{14}\b/g, ' ');

  const cleaned = str
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase()
    .replace(/[^A-Z0-9\s]/g, ' ')
    .replace(CORPORATE_SUFFIX_REGEX, ' ')
    .replace(/\s+/g, ' ')
    .trim();

  return cleaned;
}

/**
 * Formata data bruta (serial Excel numérico ou string, Date, ISO ou DD/MM/YYYY) para DD/MM/YYYY
 */
export function formatSpreadsheetDate(raw: unknown): string {
  if (raw === null || raw === undefined || raw === '') return '';
  if (raw instanceof Date && !isNaN(raw.getTime())) {
    const { year, month, day } = getSafeDateParts(raw);
    if (year >= 2000 && year <= 2100) {
      return `${String(day).padStart(2, '0')}/${String(month).padStart(2, '0')}/${year}`;
    }
    return '';
  }

  const serialUtcMs = parseExcelSerialToUtcMs(raw);
  if (serialUtcMs !== null) {
    const dt = new Date(serialUtcMs);
    const dd = String(dt.getUTCDate()).padStart(2, '0');
    const mm = String(dt.getUTCMonth() + 1).padStart(2, '0');
    return `${dd}/${mm}/${dt.getUTCFullYear()}`;
  }

  const str = String(raw).trim();
  if (!str || str === '-' || str === '--' || str === '0') return '';

  // ISO: YYYY-MM-DD ou YYYY/MM/DD
  const isoMatch = str.match(/^(\d{4})[\-\/](\d{1,2})[\-\/](\d{1,2})/);
  if (isoMatch) {
    const yr = parseInt(isoMatch[1], 10);
    const mm = parseInt(isoMatch[2], 10);
    const dd = parseInt(isoMatch[3], 10);
    if (yr >= 2000 && yr <= 2100 && mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31) {
      return `${String(dd).padStart(2, '0')}/${String(mm).padStart(2, '0')}/${yr}`;
    }
  }

  // BR: DD/MM/YYYY, DD-MM-YYYY, DD.MM.YYYY ou DD/MM/YY (com validação de mês/dia)
  const brMatch = str.match(/(?:^|\s)(\d{1,2})[\/\-\.](\d{1,2})[\/\-\.](\d{2,4})(?:\s|$|T)/);
  if (brMatch) {
    let dd = parseInt(brMatch[1], 10);
    let mm = parseInt(brMatch[2], 10);
    const yrNum = brMatch[3].length === 2 ? 2000 + parseInt(brMatch[3], 10) : parseInt(brMatch[3], 10);
    // Se veio invertido em formato US (MM/DD/YYYY) onde mm > 12 e dd <= 12, corrige
    if (mm > 12 && dd >= 1 && dd <= 12 && mm <= 31) {
      const tmp = dd;
      dd = mm;
      mm = tmp;
    }
    if (yrNum >= 2000 && yrNum <= 2100 && mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31) {
      return `${String(dd).padStart(2, '0')}/${String(mm).padStart(2, '0')}/${yrNum}`;
    }
  }

  // DD/MM (sem ano)
  const dmMatch = str.match(/^(\d{1,2})[\/\-\.](\d{1,2})$/);
  if (dmMatch) {
    const dd = parseInt(dmMatch[1], 10);
    const mm = parseInt(dmMatch[2], 10);
    if (mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31) {
      return `${String(dd).padStart(2, '0')}/${String(mm).padStart(2, '0')}`;
    }
  }

  return str;
}
