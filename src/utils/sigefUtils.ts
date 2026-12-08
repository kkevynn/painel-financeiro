/**
 * Utilitários centrais para padronização SIGEF:
 * - Extração estrita de siglas de situação SIGEF (para PDFs e Excels)
 * - Preservação integral dos códigos de Fonte de Recursos sem omissões ou truncamentos
 */

const KNOWN_SIGEF_SITUACAO_SIGLAS = new Set([
  'C',
  'AO',
  'AP',
  'OB',
  'CB',
  'CM',
  'PPCB',
  'PPNC',
  'PPRJ',
  'CBNC',
  'REPP',
  'RENE',
  'CAOB',
  'CA',
  'LI',
  'LD',
  'II',
  'EI',
  'EN',
  'SD',
  'SI',
  'OP',
  'OS',
  'LA',
  'SA',
  'RJ',
  'EST',
  'AB',
  'IN',
  'PG',
  'EX',
  'PR',
  'PE',
  'CN',
  'CR',
  'AN',
  'RE',
  'EM',
  'AU',
  'CO',
  'LC',
  'PL',
  'TR',
]);

/**
 * Extrai estritamente a sigla de situação no padrão SIGEF (ex: AO, PPCB, CB, LI, CAOB, RJ, EST)
 * a partir de qualquer texto de status/situação, removendo descrições extensas para exportações PDF/Excel.
 */
export function extractSigefSituacaoSigla(rawStatus?: string | null): string {
  if (rawStatus === null || rawStatus === undefined) return '-';
  const raw = String(rawStatus).trim();
  if (!raw || raw === '-' || raw === '—') return '-';

  const upper = raw
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase()
    .trim();

  if (!upper || upper === 'N/I' || upper === 'N/D' || upper === 'NAO INFORMADO') return '-';

  // 1. Já é exatamente uma sigla conhecida de situação SIGEF
  if (KNOWN_SIGEF_SITUACAO_SIGLAS.has(upper)) {
    return upper;
  }

  // 2. Começa com sigla explícita antes de separador estrutural: "PPCB - Pago (...)", "C - Cancelada", "AO - Associada..."
  const strictPrefixMatch = upper.match(/^([A-Z]{1,5})\s*[-–:/]/);
  if (strictPrefixMatch && KNOWN_SIGEF_SITUACAO_SIGLAS.has(strictPrefixMatch[1])) {
    return strictPrefixMatch[1];
  }

  // 3. Sigla explícita entre parênteses: "PP Pronta (AO)", "Pago (PPCB)", "Confirmada (CB)"
  const parenMatches = upper.match(/\(([A-Z]{1,5})\)/g);
  if (parenMatches) {
    for (const pm of parenMatches) {
      const code = pm.slice(1, -1);
      if (KNOWN_SIGEF_SITUACAO_SIGLAS.has(code)) {
        return code;
      }
    }
  }

  // 4. Token isolado de sigla prioritária no texto (ex: "SITUACAO PPCB", "OB AO")
  const tokens = upper.split(/[^A-Z0-9]+/).filter(Boolean);
  const priorityOrder = [
    'PPCB', 'PPNC', 'PPRJ', 'CBNC', 'REPP', 'RENE', 'CAOB',
    'AO', 'AP', 'CB', 'CM', 'EST', 'RJ', 'CA',
    'LI', 'LD', 'II', 'EI', 'EN', 'SD', 'SI', 'OP', 'OS', 'LA', 'SA', 'OB', 'AB', 'PG',
  ];
  for (const sig of priorityOrder) {
    if (tokens.includes(sig)) {
      return sig;
    }
  }

  // 5. Já é uma sigla curta puramente alfabética (2 a 4 letras)
  if (/^[A-Z]{2,4}$/.test(upper)) {
    return upper;
  }

  // 6. Mapeamento semântico de textos descritivos internos para a respectiva sigla SIGEF
  if (upper.includes('COMPENSACAO') || upper.includes('PPCB')) return 'PPCB';
  if (upper.includes('CONFIRMADA NO BANCO') || upper.includes('PAGO NO BANCO') || upper === 'PAGO' || upper === 'PAGA') return 'CB';
  if (upper.includes('ASSOCIADA') || upper.includes('PP PRONTA') || upper.includes('A ENVIAR') || upper.includes('PRONTA PARA BANCO')) return 'AO';
  if (upper.includes('CANCELADA') || upper.includes('CANCELADO')) return 'CA';
  if (upper.includes('REJEITADA') || upper.includes('REJEITADO')) return 'RJ';
  if (upper.includes('ESTORNADA') || upper.includes('ESTORNADO')) return 'EST';
  if (upper.includes('LIQUIDAD') || upper.includes('OBEDECE')) return 'LI';
  if (upper.includes('EMPENH')) return 'NE';

  // 7. Se houver prefixo curto de 2-5 letras seguido de separador (ex: "XX - Descrição")
  if (strictPrefixMatch && /^[A-Z]{2,5}$/.test(strictPrefixMatch[1])) {
    return strictPrefixMatch[1];
  }

  return upper.slice(0, 6);
}

/**
 * Valida se uma string/valor representa um código autêntico de Fonte de Recursos SIGEF,
 * aceitando qualquer numeração completa (ex: 0.6.00.000600, 1.5.00.000000, 2.7.04.000000,
 * 0.6.21, 0.5.00, 0.600, 15001002, 1600, 500, 600, 621, etc.) sem omitir ou truncar códigos.
 * Rejeita estritamente datas, valores monetários, CNPJs e códigos de documentos (OB/PP/NL/NE).
 */
export function isValidSigefFonteCode(raw: any): boolean {
  if (raw === null || raw === undefined) return false;
  let s = String(raw).trim();
  if (!s || s === '-' || s === '—' || s === '0') return false;

  const upper = s.toUpperCase();
  if (
    upper === 'N/I' ||
    upper === 'N/D' ||
    upper === 'NAO INFORMADA' ||
    upper === 'NÃO INFORMADA' ||
    upper === 'NAO INFORMADO' ||
    upper === 'NÃO INFORMADO' ||
    upper === 'SEM FONTE' ||
    upper === 'OUTRAS' ||
    upper === 'TOTAL' ||
    upper === 'GERAL'
  ) {
    return false;
  }

  // Rejeita valores monetários explícitos
  if (upper.includes('R$') || /,\d{2}$/.test(s)) return false;

  // Rejeita datas (DD/MM/YYYY, YYYY-MM-DD, DD/MM)
  if (/\d{1,2}\/\d{1,2}(?:\/\d{2,4})?/.test(s) || /^\d{4}-\d{2}-\d{2}/.test(s)) return false;

  // Rejeita códigos de documento SIGEF (OB, PP, NL, NE, PD, GR)
  if (/^\d{4}(?:OB|PP|NL|NE|PD|GR|DF)/i.test(s) || /\b(?:OB|PP|NL|NE)\d{4,}/i.test(s)) return false;

  // Rejeita CNPJs / CPFs formatados ou com 11/14 dígitos
  if (/^\d{2}\.\d{3}\.\d{3}\/\d{4}-\d{2}$/.test(s) || /^\d{3}\.\d{3}\.\d{3}-\d{2}$/.test(s)) return false;
  const digitsOnly = s.replace(/\D/g, '');
  if (digitsOnly.length === 14 || digitsOnly.length === 11) {
    // Só permite se tiver pontos estruturais de fonte (ex: 0.6.00.000600 tem 10 dígitos, 1.5.00.000001 tem 10)
    if (!/^\d(?:\.\d{1,4}){2,5}$/.test(s)) return false;
  }

  // Se vier no formato "0.6.00.000600 - DESCRICAO" ou "FONTE: 0.5.00.000000", extrai o token numérico
  const extracted = extractFullFonteRecurso(s);
  if (!extracted) return false;

  // Aceita padrões pontuados do SIGEF (qualquer dígito inicial 0-9):
  // Ex: 0.6.00.000600, 1.5.00.000000, 2.7.04.000000, 0.6.21, 0.5.00, 0.600, 1.500, 0.6, 0.5
  if (/^\d(?:\.\d{1,6}){1,5}$/.test(extracted)) return true;
  if (/^\d{2,4}(?:\.\d{1,6}){1,4}$/.test(extracted)) return true;

  // Aceita códigos numéricos puros de Fonte (3 a 10 dígitos), evitando anos soltos (2020-2035)
  if (/^\d{3,10}$/.test(extracted)) {
    const asNum = Number(extracted);
    if (extracted.length === 4 && asNum >= 2015 && asNum <= 2040) return false;
    // Rejeita sequências triviais ou zeros
    if (/^0+$/.test(extracted)) return false;
    return true;
  }

  return false;
}

/**
 * Extrai e preserva integralmente o número completo da Fonte de Recursos
 * a partir de uma célula ou texto importado, sem encurtar, agrupar ou inventar valores padrão.
 * Retorna '' quando não houver código válido.
 */
export function extractFullFonteRecurso(raw: any): string {
  if (raw === null || raw === undefined) return '';
  let s = String(raw).trim();
  if (!s || s === '-' || s === '—' || s === '0') return '';

  const upper = s.toUpperCase();
  if (
    upper === 'N/I' ||
    upper === 'N/D' ||
    upper === 'NAO INFORMADA' ||
    upper === 'NÃO INFORMADA' ||
    upper === 'SEM FONTE' ||
    upper.includes('R$') ||
    /,\d{2}$/.test(s)
  ) {
    return '';
  }

  // Rejeita datas
  if (/^\d{1,2}\/\d{1,2}(?:\/\d{2,4})?$/.test(s) || /^\d{4}-\d{2}-\d{2}/.test(s)) return '';

  // Rejeita CNPJ/CPF e documentos SIGEF
  if (/^\d{2}\.\d{3}\.\d{3}\/\d{4}-\d{2}$/.test(s) || /^\d{3}\.\d{3}\.\d{3}-\d{2}$/.test(s)) return '';
  if (/^\d{4}(?:OB|PP|NL|NE|PD|GR|DF)/i.test(s)) return '';

  // Remove prefixos comuns como "FONTE:", "FR:", "FONTE DE RECURSO:"
  s = s.replace(/^(?:FONTE(?:\s+DE\s+RECURSOS?)?|FR|COD\.?\s*FONTE)\s*[:\-]?\s*/i, '').trim();

  // Caso tenha formato "0.6.00.000600 - DESCRICAO DA FONTE", captura o código completo antes do separador
  const dottedWithDesc = s.match(/^(\d{1,4}(?:\.\d{1,6}){1,5})(?:\s*[-–/:]\s*.*|\s+[A-Za-zÀ-ÿ].*)?$/);
  if (dottedWithDesc) {
    return dottedWithDesc[1].trim();
  }

  // Caso vírgula seja usada no lugar de ponto em fontes como "0,600" ou "0,500" ou "1,500"
  if (/^\d,[0-9]{1,3}$/.test(s)) {
    return s.replace(',', '.');
  }

  // Caso número puro seguido de descrição: "15001002 - RECURSOS SUS" ou "0600 - SUS" ou "600"
  const pureNumWithDesc = s.match(/^(\d{3,10})(?:\s*[-–/:]\s*.*|\s+[A-Za-zÀ-ÿ].*)?$/);
  if (pureNumWithDesc) {
    const code = pureNumWithDesc[1];
    const asNum = Number(code);
    if (code.length === 4 && asNum >= 2015 && asNum <= 2040) return '';
    if (/^0+$/.test(code)) return '';
    return code;
  }

  // Procura um padrão pontuado estruturado dentro de um texto maior (ex: "RECURSO 0.6.00.000600 SUS")
  const embeddedDotted = s.match(/\b(\d(?:\.\d{1,6}){2,5})\b/);
  if (embeddedDotted) {
    return embeddedDotted[1];
  }

  return '';
}

/**
 * Classifica a origem (Federal/Estadual/Outra) de uma Fonte preservando sempre o código original completo.
 */
export function classifyFonteOrigin(fullCode: string): {
  code: string;
  tipo: 'federal' | 'estadual' | 'outro';
  originLabel: string;
} {
  const code = String(fullCode || '').trim();
  const normalized = code.replace(/[^0-9]/g, '');
  if (!code) {
    return { code: '', tipo: 'outro', originLabel: 'Não informada' };
  }
  // Fontes federais SUS (600, 601, 602, 603, 621, 0.6.xx, 1.6.xx, 2.6.xx, 1600, etc.)
  if (
    /^[0-9]\.6(?:\.|$)/.test(code) ||
    /^[0-9]\.6\d{2}/.test(code) ||
    /^(?:0?600|0?601|0?602|0?603|0?621|1600|1601|1602|1603|1621|2600|2621)/.test(normalized)
  ) {
    return { code, tipo: 'federal', originLabel: 'Federal' };
  }
  // Fontes estaduais Tesouro (500, 501, 0.5.xx, 1.5.xx, 2.5.xx, 1500, etc.)
  if (
    /^[0-9]\.5(?:\.|$)/.test(code) ||
    /^[0-9]\.5\d{2}/.test(code) ||
    /^(?:0?500|0?501|1500|1501|2500)/.test(normalized)
  ) {
    return { code, tipo: 'estadual', originLabel: 'Estadual' };
  }
  return { code, tipo: 'outro', originLabel: 'Fonte' };
}
