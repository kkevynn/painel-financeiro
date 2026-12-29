/**
 * Configurações e tipos centrais do sistema de Pendências (ação) e Eventos (rotina).
 * Todos os limiares podem ser ajustados aqui sem tocar na lógica de cálculo.
 */

export const PENDENCIAS_CONFIG = {
  /** Dias em PPNC / CBNC (pela data da OB) antes de virar pendência */
  PPNC_DIAS_LIMITE: 15,
  /** Dias em AO ou em andamento (pela data da OB quando houver) antes de virar pendência */
  AO_EM_ANDAMENTO_DIAS_LIMITE: 5,
  /** Horas de defasagem de uma fonte (Base de PPs, OBs, Obedece, Não obedece) para alertar */
  FONTE_DESATUALIZADA_HORAS: 24,
  /** Retenção máxima de eventos no histórico / estado do Drive (em dias) */
  EVENTOS_RETENCAO_DIAS: 90,
  /** Cobertura mínima de PPs pagas da Base de PPs encontradas no relatório de OB (50%) */
  OB_REPORT_MIN_COVERAGE_RATIO: 0.5,
  /** Exclui órgãos de "Repasses e obrigações institucionais" das listas detalhadas de pendências (exceto RJ), resumindo PPNC em 1 linha por órgão */
  EXCLUIR_REPASSES_DA_LISTA: true,
} as const;

export type PendenciaTipo =
  | 'ppnc_antiga'
  | 'pp_em_andamento_parada'
  | 'pp_rejeitada'
  | 'nl_exercicio_anterior'
  | 'reconciliacao_ob_pp'
  | 'fonte_desatualizada'
  | 'repasses_aguardando_pp';

export type PendenciaGravidade = 'alta' | 'media' | 'baixa';

export type PendenciaWorkflowStatus = 'aberta' | 'em_analise' | 'resolvida';

export interface PendenciaMetaInfo {
  tipo: PendenciaTipo;
  titulo: string;
  descricaoCurta: string;
  gravidadePadrao: PendenciaGravidade;
}

export const PENDENCIA_TIPOS_META: Record<PendenciaTipo, PendenciaMetaInfo> = {
  pp_rejeitada: {
    tipo: 'pp_rejeitada',
    titulo: 'PPs rejeitadas pelo banco (RJ)',
    descricaoCurta: 'Ordens rejeitadas pelo banco que exigem regularização ou reemissão.',
    gravidadePadrao: 'alta',
  },
  ppnc_antiga: {
    tipo: 'ppnc_antiga',
    titulo: `PPs aguardando confirmação há mais de ${PENDENCIAS_CONFIG.PPNC_DIAS_LIMITE} dias`,
    descricaoCurta: 'PPs em PPNC ou CBNC com OB confirmada pelo banco sem confirmação final da PP.',
    gravidadePadrao: 'media',
  },
  pp_em_andamento_parada: {
    tipo: 'pp_em_andamento_parada',
    titulo: `PPs em AO ou em andamento há mais de ${PENDENCIAS_CONFIG.AO_EM_ANDAMENTO_DIAS_LIMITE} dias`,
    descricaoCurta: 'PPs paradas em AO ou tramitação bancária além do prazo esperado.',
    gravidadePadrao: 'media',
  },
  nl_exercicio_anterior: {
    tipo: 'nl_exercicio_anterior',
    titulo: 'NLs de exercícios anteriores na fila',
    descricaoCurta: 'Liquidações de anos anteriores ainda aguardando pagamento em Obedece ou Não obedece.',
    gravidadePadrao: 'media',
  },
  reconciliacao_ob_pp: {
    tipo: 'reconciliacao_ob_pp',
    titulo: 'PPs pagas sem data/OB e OBs sem PP na Base de PPs',
    descricaoCurta: 'Diferenças entre a Base de PPs e o relatório de Ordens Bancárias.',
    gravidadePadrao: 'baixa',
  },
  fonte_desatualizada: {
    tipo: 'fonte_desatualizada',
    titulo: `Fontes de dados desatualizadas (>${PENDENCIAS_CONFIG.FONTE_DESATUALIZADA_HORAS}h)`,
    descricaoCurta: 'Planilhas com extração mais antiga que o limite recomendado.',
    gravidadePadrao: 'baixa',
  },
  repasses_aguardando_pp: {
    tipo: 'repasses_aguardando_pp',
    titulo: 'Repasses institucionais com PPs aguardando confirmação',
    descricaoCurta: 'Resumo por órgão público das PPs em PPNC/CBNC (baixa gravidade).',
    gravidadePadrao: 'baixa',
  },
};

export const GRAVIDADE_WEIGHT: Record<PendenciaGravidade, number> = {
  alta: 3,
  media: 2,
  baixa: 1,
};

export interface PendenciaStateRecord {
  id: string;
  status: PendenciaWorkflowStatus;
  updatedBy: string;
  updatedAtIso: string;
  observacao?: string;
}

export interface PendenciaItem {
  id: string;
  tipo: PendenciaTipo;
  gravidade: PendenciaGravidade;
  titulo: string;
  descricao: string;
  fornecedor: string;
  cnpj: string;
  valor: number;
  idadeDias: number | null;
  quantidadeDocs?: number;
  pp?: string;
  ob?: string;
  nlMaisAntiga?: string;
  situacao?: string;
  dataReferencia?: string;
  /** Filtro sugerido ao clicar em "Abrir extrato" */
  extratoFiltroInicial?:
    | 'all'
    | 'problema_banco'
    | 'aguardando_pp'
    | 'ppnc_antigas'
    | 'stale_nl'
    | 'sem_ne';
  status: PendenciaWorkflowStatus;
  updatedBy?: string;
  updatedAtIso?: string;
  observacao?: string;
}

export interface PendenciaGroupSummary {
  tipo: PendenciaTipo;
  titulo: string;
  descricaoCurta: string;
  gravidadeMaxima: PendenciaGravidade;
  totalCount: number;
  openCount: number;
  totalValor: number;
  items: PendenciaItem[];
}

export type EventoCategoria = 'confirmacao' | 'alteracao_situacao' | 'rejeicao';

export interface GroupedAlertEvent {
  groupId: string;
  categoria: EventoCategoria;
  dateKey: string; // YYYY-MM-DD
  dateLabel: string; // DD/MM/YYYY
  isGrouped: boolean;
  titulo: string;
  count: number;
  totalValor: number;
  unreadCount: number;
  unresolvedCount: number;
  latestTimestampMs: number;
  items: import('../types').ToastAlert[];
}
