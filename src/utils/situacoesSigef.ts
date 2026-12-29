/**
 * Dicionário único e classificador oficial das situações do SIGEF (PP e OB).
 * Fonte única da verdade para painel principal, extrato, histórico de 6 meses,
 * recorrência, alertas e indicadores de qualidade de dados.
 */

export type SituacaoSigefGrupo =
  | 'pago'
  | 'pago_aguardando_pp'
  | 'em_andamento'
  | 'a_pagar'
  | 'problema_banco'
  | 'encerrada'
  | 'desconhecida';

export const SITUACAO_GRUPO_LABELS: Record<SituacaoSigefGrupo, string> = {
  pago: 'Pago (PP confirmada)',
  pago_aguardando_pp: 'Pago, PP aguardando confirmação',
  em_andamento: 'Em andamento',
  a_pagar: 'A pagar, sem OB',
  problema_banco: 'Rejeitada pelo banco',
  encerrada: 'Encerrada / cancelada',
  desconhecida: 'Situação não reconhecida',
};

/**
 * Define se PPNC e CBNC (OB confirmada pelo banco, aguardando confirmação da PP)
 * contam nos totais de "Pago". Fácil de alternar em um único ponto.
 */
export const PPNC_CONTA_COMO_PAGO = true;

/**
 * Limite em dias (a partir da Data Referência da OB) para alertar PPs em PPNC/CBNC
 * que podem precisar de regularização no SIGEF.
 */
export const PPNC_ALERTA_DIAS = 15;

/**
 * Rótulo oficial do valor consolidado de Ordens Bancárias em situação AO
 * (Com OB associada dois ordenadores). Use sempre esta constante para textos
 * exibidos nas telas e sua versão em caixa alta para cabeçalhos de exportação.
 */
export const LABEL_OB_AO = 'Ordens bancárias - AO';
export const LABEL_OB_AO_UPPER = 'ORDENS BANCÁRIAS - AO';

/**
 * Siglas do grupo EM ANDAMENTO que representam outras OBs em trânsito
 * (não-AO), exibidas fora do total principal na linha de apoio.
 */
export const OUTRAS_OBS_EM_TRANSITO_SIGLAS = [
  'OB',
  'LD',
  'LI',
  'II',
  'EI',
  'EN',
  'SD',
  'SI',
  'OP',
  'OS',
] as const;

export interface SituacaoSigefDef {
  sigla: string;
  descricao: string;
  grupo: SituacaoSigefGrupo;
}

export interface SituacaoSigefClassification {
  sigla: string;
  descricao: string;
  grupo: SituacaoSigefGrupo;
  isKnown: boolean;
  isEmpty: boolean;
  isPaid: boolean;
  isPagoAguardandoPp: boolean;
  isEmAndamento: boolean;
  isAPagar: boolean;
  isProblemaBanco: boolean;
  isEncerrada: boolean;
  isUnknown: boolean;
  raw: string;
}

/**
 * Função única da verdade para decidir se uma classificação ou grupo entra na soma de "Pago".
 * Devolve true para 'pago' (PPCB, CB, CM) e, quando `incluirAguardandoPp` (padrão = PPNC_CONTA_COMO_PAGO)
 * for true, também para 'pago_aguardando_pp' (PPNC, CBNC).
 */
export function contaComoPago(
  classificacao: Pick<SituacaoSigefClassification, 'grupo'> | SituacaoSigefGrupo | 'sem_vinculo' | null | undefined,
  incluirAguardandoPp: boolean = PPNC_CONTA_COMO_PAGO
): boolean {
  if (!classificacao) return false;
  const grupo = typeof classificacao === 'string' ? classificacao : classificacao.grupo;
  if (grupo === 'pago') return true;
  if (incluirAguardandoPp && grupo === 'pago_aguardando_pp') return true;
  return false;
}

export const SITUACOES_PP: Record<string, SituacaoSigefDef> = {
  C: { sigla: 'C', descricao: 'Cancelada', grupo: 'encerrada' },
  AP: { sigla: 'AP', descricao: 'A pagar', grupo: 'a_pagar' },
  PPRJ: { sigla: 'PPRJ', descricao: 'Cancelada banco', grupo: 'encerrada' },
  PPNC: {
    sigla: 'PPNC',
    descricao: 'PP não confirmada, OB confirmada pelo banco',
    grupo: 'pago_aguardando_pp',
  },
  REPP: { sigla: 'REPP', descricao: 'Resolvida por outra PP', grupo: 'encerrada' },
  RENE: { sigla: 'RENE', descricao: 'Resolvida por NE', grupo: 'encerrada' },
  PPCB: { sigla: 'PPCB', descricao: 'Confirmada pagamento banco', grupo: 'pago' },
  OB: { sigla: 'OB', descricao: 'Com OB sem situação', grupo: 'em_andamento' },
  AO: { sigla: 'AO', descricao: 'Com OB associada dois ordenadores', grupo: 'em_andamento' },
  LD: { sigla: 'LD', descricao: 'Com OB liberada arquivo diário', grupo: 'em_andamento' },
  LI: { sigla: 'LI', descricao: 'Com OB liberada pagamento imediato', grupo: 'em_andamento' },
  II: { sigla: 'II', descricao: 'Com OB impressa pagamento imediato', grupo: 'em_andamento' },
  EI: { sigla: 'EI', descricao: 'Com OB enviada imediato', grupo: 'em_andamento' },
  EN: { sigla: 'EN', descricao: 'Com OB enviada normal', grupo: 'em_andamento' },
  CM: { sigla: 'CM', descricao: 'Com OB confirmada manual', grupo: 'pago' },
  CB: { sigla: 'CB', descricao: 'Com OB confirmada banco', grupo: 'pago' },
  RJ: { sigla: 'RJ', descricao: 'Com OB rejeitada banco', grupo: 'problema_banco' },
  CBNC: {
    sigla: 'CBNC',
    descricao: 'Com OB confirmada banco e PP não confirmada banco',
    grupo: 'pago_aguardando_pp',
  },
  SD: { sigla: 'SD', descricao: 'Com OB solicitada arquivo diário', grupo: 'em_andamento' },
  SI: { sigla: 'SI', descricao: 'Com OB solicitada pagamento imediato', grupo: 'em_andamento' },
  OP: { sigla: 'OP', descricao: 'Com OB assinada ordenador primário', grupo: 'em_andamento' },
  OS: { sigla: 'OS', descricao: 'Com OB assinada ordenador secundário', grupo: 'em_andamento' },
  LA: { sigla: 'LA', descricao: 'Com OB liberada arquivo imediato', grupo: 'em_andamento' },
  SA: { sigla: 'SA', descricao: 'Com OB solicitada arquivo imediato', grupo: 'em_andamento' },
};

export const SITUACOES_OB: Record<string, SituacaoSigefDef> = {
  AO: { sigla: 'AO', descricao: 'Assinada ordenadores', grupo: 'em_andamento' },
  C: { sigla: 'C', descricao: 'Cancelada', grupo: 'encerrada' },
  CB: { sigla: 'CB', descricao: 'Confirmada banco', grupo: 'pago' },
  CM: { sigla: 'CM', descricao: 'Confirmada manual', grupo: 'pago' },
  EI: { sigla: 'EI', descricao: 'Enviada imediato', grupo: 'em_andamento' },
  EN: { sigla: 'EN', descricao: 'Enviada normal', grupo: 'em_andamento' },
  II: { sigla: 'II', descricao: 'Impressa pagamento imediato', grupo: 'em_andamento' },
  LA: { sigla: 'LA', descricao: 'Liberada arquivo imediato', grupo: 'em_andamento' },
  LD: { sigla: 'LD', descricao: 'Liberada arquivo diário', grupo: 'em_andamento' },
  LI: { sigla: 'LI', descricao: 'Liberada impressa imediato', grupo: 'em_andamento' },
  RJ: { sigla: 'RJ', descricao: 'Rejeitada banco', grupo: 'problema_banco' },
  SA: { sigla: 'SA', descricao: 'Solicitada arquivo imediato', grupo: 'em_andamento' },
  SD: { sigla: 'SD', descricao: 'Solicitada arquivo diário', grupo: 'em_andamento' },
  SI: { sigla: 'SI', descricao: 'Solicitada impressa imediato', grupo: 'em_andamento' },
  OP: { sigla: 'OP', descricao: 'Assinada ordenador primário', grupo: 'em_andamento' },
  OS: { sigla: 'OS', descricao: 'Assinada ordenador secundário', grupo: 'em_andamento' },
  // Siglas de PP que eventualmente aparecem em planilhas consolidadas de OB
  PPCB: { sigla: 'PPCB', descricao: 'Confirmada pagamento banco', grupo: 'pago' },
  PPRJ: { sigla: 'PPRJ', descricao: 'Cancelada banco', grupo: 'encerrada' },
  PPNC: {
    sigla: 'PPNC',
    descricao: 'PP não confirmada, OB confirmada pelo banco',
    grupo: 'pago_aguardando_pp',
  },
  CBNC: {
    sigla: 'CBNC',
    descricao: 'Com OB confirmada banco e PP não confirmada banco',
    grupo: 'pago_aguardando_pp',
  },
  REPP: { sigla: 'REPP', descricao: 'Resolvida por outra PP', grupo: 'encerrada' },
  RENE: { sigla: 'RENE', descricao: 'Resolvida por NE', grupo: 'encerrada' },
  AP: { sigla: 'AP', descricao: 'A pagar', grupo: 'a_pagar' },
  OB: { sigla: 'OB', descricao: 'Com OB sem situação', grupo: 'em_andamento' },
};

function normalizeToken(val: unknown): string {
  if (val === null || val === undefined) return '';
  return String(val)
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim()
    .toUpperCase()
    .replace(/\s+/g, ' ');
}

function buildResult(
  def: SituacaoSigefDef,
  isKnown: boolean,
  isEmpty: boolean,
  raw: string
): SituacaoSigefClassification {
  return {
    sigla: def.sigla,
    descricao: def.descricao,
    grupo: def.grupo,
    isKnown,
    isEmpty,
    isPaid: def.grupo === 'pago',
    isPagoAguardandoPp: def.grupo === 'pago_aguardando_pp',
    isEmAndamento: def.grupo === 'em_andamento',
    isAPagar: def.grupo === 'a_pagar',
    isProblemaBanco: def.grupo === 'problema_banco',
    isEncerrada: def.grupo === 'encerrada',
    isUnknown: def.grupo === 'desconhecida',
    raw,
  };
}

/**
 * Classifica uma situação bruta do SIGEF (sigla ou texto descritivo)
 * retornando sigla normalizada, descrição legível e grupo oficial.
 */
export function classifySituacaoSigef(
  raw: unknown,
  tipo: 'PP' | 'OB' = 'PP'
): SituacaoSigefClassification {
  const dict = tipo === 'OB' ? SITUACOES_OB : SITUACOES_PP;
  const rawStr = raw === null || raw === undefined ? '' : String(raw).trim();
  const norm = normalizeToken(rawStr);

  if (
    !norm ||
    norm === '-' ||
    norm === '—' ||
    norm === '0' ||
    norm === 'N/I' ||
    norm === 'NULL' ||
    norm === 'UNDEFINED' ||
    norm === 'NAO INFORMADO'
  ) {
    return buildResult(
      { sigla: '', descricao: 'Sem situação', grupo: 'desconhecida' },
      false,
      true,
      rawStr
    );
  }

  // 1) Correspondência exata por sigla
  if (dict[norm]) {
    return buildResult(dict[norm], true, false, rawStr);
  }

  // 2) Prefixo "SIGLA - descrição", "SIGLA: descrição", "SIGLA (descrição)" ou "SIGLA descrição"
  const prefixMatch = norm.match(/^([A-Z]{1,4})(?:\s*[-–—:/(]\s*|\s+)(.+)$/);
  if (prefixMatch && dict[prefixMatch[1]]) {
    return buildResult(dict[prefixMatch[1]], true, false, rawStr);
  }

  // 3) Sigla explícita (ex.: "Enviada a Banco (Confirmada - PPCB)").
  // Nota: "OB" fica fora desta varredura solta porque quase todas as descrições da Base de PPs
  // começam com "Com OB ..." (ex.: "Com OB associada dois ordenadores"); OB continua casando
  // nos passos 1, 2 e 4 ("Com OB sem situação" / "OB emitida").
  const parenCodes = norm.match(/\b(PPCB|PPRJ|PPNC|CBNC|REPP|RENE|CB|CM|RJ|AO|AP|LD|LI|II|EI|EN|SD|SI|LA|SA|OP|OS)\b/g);
  if (parenCodes && parenCodes.length > 0) {
    // Prioriza códigos de 4 letras (mais específicos) antes de 2 letras
    const prioritized = [...parenCodes].sort((a, b) => b.length - a.length);
    for (const code of prioritized) {
      if (dict[code]) {
        return buildResult(dict[code], true, false, rawStr);
      }
    }
  }

  // 4) Textos descritivos legados (ordem específica para evitar falsos positivos)
  if (norm.includes('NAO CONFIRMADA') || norm.includes('PPNC')) {
    return buildResult(dict.PPNC || SITUACOES_PP.PPNC, true, false, rawStr);
  }
  if (norm.includes('CBNC')) {
    return buildResult(dict.CBNC || SITUACOES_PP.CBNC, true, false, rawStr);
  }
  if (norm.includes('RESOLVIDA POR OUTRA PP')) {
    return buildResult(dict.REPP || SITUACOES_PP.REPP, true, false, rawStr);
  }
  if (norm.includes('RESOLVIDA POR NE')) {
    return buildResult(dict.RENE || SITUACOES_PP.RENE, true, false, rawStr);
  }
  if (norm.includes('CANCELADA BANCO') || norm.includes('CANCELADO BANCO')) {
    return buildResult(dict.PPRJ || SITUACOES_PP.PPRJ, true, false, rawStr);
  }
  if (norm.includes('REJEITAD')) {
    return buildResult(dict.RJ, true, false, rawStr);
  }
  if (
    norm.includes('CANCELAD') ||
    norm.includes('ESTORNAD') ||
    norm.includes('ANULAD') ||
    norm.includes('DEVOLVID')
  ) {
    return buildResult(dict.C, true, false, rawStr);
  }
  if (norm.includes('CONFIRMADA MANUAL') || norm.includes('CONFIRMADO MANUAL')) {
    return buildResult(dict.CM, true, false, rawStr);
  }
  if (
    norm.includes('CONFIRMADA PAGAMENTO BANCO') ||
    norm.includes('CONFIRMADA BANCO') ||
    norm.includes('CONFIRMADA NO BANCO') ||
    norm.includes('PAGAMENTO CONFIRMADO') ||
    norm.includes('PAGAMENTO EFETIVADO') ||
    norm === 'PAGO' ||
    norm === 'PAGA' ||
    norm === 'CONFIRMADA' ||
    norm === 'CONFIRMADO'
  ) {
    const code = tipo === 'PP' ? 'PPCB' : 'CB';
    return buildResult(dict[code], true, false, rawStr);
  }
  if (norm.includes('ASSOCIADA DOIS ORDENADORES') || norm.includes('ASSINADA ORDENADORES')) {
    return buildResult(dict.AO, true, false, rawStr);
  }
  if (norm.includes('ORDENADOR PRIMARIO')) {
    return buildResult(dict.OP, true, false, rawStr);
  }
  if (norm.includes('ORDENADOR SECUNDARIO')) {
    return buildResult(dict.OS, true, false, rawStr);
  }
  if (norm.includes('LIBERADA ARQUIVO DIARIO')) {
    return buildResult(dict.LD, true, false, rawStr);
  }
  if (norm.includes('LIBERADA ARQUIVO IMEDIATO')) {
    return buildResult(dict.LA, true, false, rawStr);
  }
  if (norm.includes('LIBERADA PAGAMENTO IMEDIATO') || norm.includes('LIBERADA IMPRESSA IMEDIATO')) {
    return buildResult(dict.LI, true, false, rawStr);
  }
  if (norm.includes('IMPRESSA PAGAMENTO IMEDIATO') || norm.includes('IMPRESSA PAGTO IMEDIATO')) {
    return buildResult(dict.II, true, false, rawStr);
  }
  if (norm.includes('ENVIADA IMEDIATO')) {
    return buildResult(dict.EI, true, false, rawStr);
  }
  if (norm.includes('ENVIADA NORMAL')) {
    return buildResult(dict.EN, true, false, rawStr);
  }
  if (norm.includes('SOLICITADA ARQUIVO DIARIO')) {
    return buildResult(dict.SD, true, false, rawStr);
  }
  if (norm.includes('SOLICITADA ARQUIVO IMEDIATO')) {
    return buildResult(dict.SA, true, false, rawStr);
  }
  if (norm.includes('SOLICITADA PAGAMENTO IMEDIATO') || norm.includes('SOLICITADA IMPRESSA IMEDIATO')) {
    return buildResult(dict.SI, true, false, rawStr);
  }
  if (norm.includes('OB EMITIDA') || norm.includes('COM OB SEM SITUACAO')) {
    return buildResult(dict.OB || SITUACOES_PP.OB, true, false, rawStr);
  }
  if (norm === 'A PAGAR' || norm.startsWith('A PAGAR')) {
    return buildResult(dict.AP || SITUACOES_PP.AP, true, false, rawStr);
  }

  // 5) Sigla desconhecida (ex.: REE) — fica fora de todos os totais e vai para observações
  const cleanCode = norm.split(/\s+/)[0] || norm;
  return buildResult(
    {
      sigla: cleanCode,
      descricao: `Situação não reconhecida (${cleanCode})`,
      grupo: 'desconhecida',
    },
    false,
    false,
    rawStr
  );
}

/**
 * Formata descrição amigável para exibição (sempre por extenso, nunca sigla solta).
 */
export function getSituacaoSigefLabel(raw: unknown, tipo: 'PP' | 'OB' = 'PP'): {
  descricao: string;
  sigla: string;
  tooltip: string;
  grupo: SituacaoSigefGrupo;
} {
  const cls = classifySituacaoSigef(raw, tipo);
  const tooltip = cls.sigla ? `${cls.sigla} — ${cls.descricao}` : cls.descricao;
  return {
    descricao: cls.descricao,
    sigla: cls.sigla,
    tooltip,
    grupo: cls.grupo,
  };
}

export interface PPInProgressValidationInput {
  situacaoRaw?: unknown;
  numeroPP?: unknown;
  ordemBancaria?: unknown;
  favorecido?: unknown;
  valor?: number;
  notaEmpenho?: unknown;
  fonteRecurso?: unknown;
}

export interface PPInProgressValidationResult {
  classification: SituacaoSigefClassification;
  valid: boolean;
  countsAsEmAndamento: boolean;
  countsAsAo: boolean;
  countsAsOutrasObsEmTransito: boolean;
  countsAsAPagar: boolean;
  missingFields: string[];
  reason: string;
  warnings: string[];
}

function cleanFieldValue(val: unknown): string {
  if (val === null || val === undefined) return '';
  const s = String(val).trim();
  if (!s || s === '-' || s === '—' || s === '0' || s.toUpperCase() === 'N/I' || s.toUpperCase() === 'NULL') {
    return '';
  }
  return s;
}

/**
 * Regra única compartilhada (painel principal, extrato, recorrência) para validar
 * se uma linha da Base de PPs entra em "Em andamento" ou "A pagar, sem OB" (AP).
 *
 * - Para `em_andamento` (AO, OB, LD, LI, II, EI, EN, SD, SI, OP, OS, LA, SA):
 *   exige PP preenchida, OB preenchida, favorecido preenchido e valor > 0.
 * - Para `a_pagar` (AP):
 *   exige PP preenchida, favorecido preenchido e valor > 0 (OB NÃO é obrigatória).
 * - Nota de empenho e fonte NÃO são obrigatórias: quando ausentes, a linha entra
 *   normalmente na soma e recebe avisos em `warnings`.
 */
export function evaluatePPInProgress(
  input: PPInProgressValidationInput
): PPInProgressValidationResult {
  const classification = classifySituacaoSigef(input.situacaoRaw, 'PP');
  const pp = cleanFieldValue(input.numeroPP);
  const ob = cleanFieldValue(input.ordemBancaria);
  const fav = cleanFieldValue(input.favorecido);
  const ne = cleanFieldValue(input.notaEmpenho);
  const fonte = cleanFieldValue(input.fonteRecurso);
  const valor = typeof input.valor === 'number' && Number.isFinite(input.valor) ? input.valor : 0;

  const warnings: string[] = [];
  if (!ne || /^\d{4}$/.test(ne)) warnings.push('Sem nota de empenho');
  if (ob && !fonte) warnings.push('Sem fonte no relatório de OB');

  if (classification.grupo !== 'em_andamento' && classification.grupo !== 'a_pagar') {
    return {
      classification,
      valid: false,
      countsAsEmAndamento: false,
      countsAsAo: false,
      countsAsOutrasObsEmTransito: false,
      countsAsAPagar: false,
      missingFields: [],
      reason: '',
      warnings: [],
    };
  }

  const missingFields: string[] = [];
  if (!pp) missingFields.push('número da PP');
  if (classification.grupo === 'em_andamento' && !ob) missingFields.push('OB');
  if (!fav) missingFields.push('favorecido');
  if (valor <= 0) missingFields.push('valor maior que zero');

  const valid = missingFields.length === 0;
  const reason = valid
    ? ''
    : `${classification.sigla || 'PP'} incompleta: falta ${missingFields.join(', ')}`;

  const countsAsEmAndamento = valid && classification.grupo === 'em_andamento';
  const countsAsAo = countsAsEmAndamento && classification.sigla === 'AO';
  const countsAsOutrasObsEmTransito = countsAsEmAndamento && classification.sigla !== 'AO';

  return {
    classification,
    valid,
    countsAsEmAndamento,
    countsAsAo,
    countsAsOutrasObsEmTransito,
    countsAsAPagar: valid && classification.grupo === 'a_pagar',
    missingFields,
    reason,
    warnings: valid ? warnings : [],
  };
}

/**
 * Regra única da verdade para decidir se uma PP da Base de PPs entra no valor de
 * "Ordens bancárias - AO" (painel geral, extrato do fornecedor, tabela de credores,
 * recorrência e divisão fornecedores × repasses).
 *
 * Exige situação exatamente AO ("Com OB associada dois ordenadores"), número da PP,
 * OB, favorecido e valor maior que zero. Nota de empenho e fonte NÃO são obrigatórias.
 */
export function isAoValida(input: PPInProgressValidationInput): boolean {
  return evaluatePPInProgress(input).countsAsAo;
}

/**
 * Indica se uma PP válida pertence às demais OBs em trânsito do grupo EM ANDAMENTO
 * (OB, LD, LI, II, EI, EN, SD, SI, OP, OS, LA, SA — excluindo AO), exibidas fora do total.
 */
export function isOutraObEmTransitoValida(input: PPInProgressValidationInput): boolean {
  return evaluatePPInProgress(input).countsAsOutrasObsEmTransito;
}
