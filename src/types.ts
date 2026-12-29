export type StageKey = 'base_pps' | 'obedece' | 'nao_obedece' | 'outros' | 'pp_prontas' | 'natureza_despesa' | 'ordem_bancaria' | 'publicacao';

export interface StageInfo {
  id: StageKey;
  label: string;
  shortLabel: string;
  badgeBg: string;
  badgeText: string;
  border: string;
  text: string;
  bgLight: string;
  description: string;
}

export const STAGES_CONFIG: Record<StageKey, StageInfo> = {
  ordem_bancaria: {
    id: 'ordem_bancaria',
    label: 'Detalhamento de Pagamentos (Listar OB)',
    shortLabel: 'Pagamentos / OB',
    badgeBg: 'bg-teal-600',
    badgeText: 'bg-teal-100 text-teal-900 border-teal-300',
    border: 'border-teal-300 hover:border-teal-500',
    text: 'text-teal-950',
    bgLight: 'bg-teal-50/70',
    description: '',
  },
  base_pps: {
    id: 'base_pps',
    label: 'Arquivo Base de PPs (Relatório SIGEF)',
    shortLabel: 'Base de PPs',
    badgeBg: 'bg-emerald-600',
    badgeText: 'bg-emerald-100 text-emerald-900 border-emerald-300',
    border: 'border-emerald-300 hover:border-emerald-500',
    text: 'text-emerald-950',
    bgLight: 'bg-emerald-50/70',
    description: '',
  },
  pp_prontas: {
    id: 'pp_prontas',
    label: 'Arquivo Base de PPs (Relatório SIGEF)',
    shortLabel: 'Base de PPs',
    badgeBg: 'bg-emerald-600',
    badgeText: 'bg-emerald-100 text-emerald-900 border-emerald-300',
    border: 'border-emerald-300 hover:border-emerald-500',
    text: 'text-emerald-950',
    bgLight: 'bg-emerald-50/70',
    description: '',
  },
  obedece: {
    id: 'obedece',
    label: 'Liquidação - Obedece à Ordem Cronológica',
    shortLabel: 'Liquidado - Obedece',
    badgeBg: 'bg-blue-500',
    badgeText: 'bg-blue-100 text-blue-900 border-blue-300',
    border: 'border-blue-300 hover:border-blue-500',
    text: 'text-blue-950',
    bgLight: 'bg-blue-50/70',
    description: '',
  },
  nao_obedece: {
    id: 'nao_obedece',
    label: 'Liquidação - Não Obedece à Ordem Cronológica',
    shortLabel: 'Liquidado - Não Obedece',
    badgeBg: 'bg-amber-500',
    badgeText: 'bg-amber-100 text-amber-900 border-amber-300',
    border: 'border-amber-300 hover:border-amber-500',
    text: 'text-amber-950',
    bgLight: 'bg-amber-50/70',
    description: '',
  },
  natureza_despesa: {
    id: 'natureza_despesa',
    label: 'Natureza da Despesa (Empenhos)',
    shortLabel: 'Natureza Despesa',
    badgeBg: 'bg-violet-500',
    badgeText: 'bg-violet-100 text-violet-900 border-violet-300',
    border: 'border-violet-300 hover:border-violet-500',
    text: 'text-violet-950',
    bgLight: 'bg-violet-50/70',
    description: '',
  },
  publicacao: {
    id: 'publicacao',
    label: 'NLs para Publicação (Controle DOE / Publicação)',
    shortLabel: 'Para Publicação',
    badgeBg: 'bg-indigo-600',
    badgeText: 'bg-indigo-100 text-indigo-900 border-indigo-300',
    border: 'border-indigo-300 hover:border-indigo-500',
    text: 'text-indigo-950',
    bgLight: 'bg-indigo-50/70',
    description: 'NLs enviadas para publicação com verificação de saída de Obedece e equivalência com PP/OB',
  },
  outros: {
    id: 'outros',
    label: 'Outras Planilhas / Geral',
    shortLabel: 'Geral',
    badgeBg: 'bg-slate-500',
    badgeText: 'bg-slate-100 text-slate-900 border-slate-300',
    border: 'border-slate-300 hover:border-slate-500',
    text: 'text-slate-950',
    bgLight: 'bg-slate-50/70',
    description: '',
  },
};

export type PublicacaoStatus = 'concluido' | 'pendente';

export interface PublicacaoItem {
  id: string;
  nlNumero: string;
  fornecedor: string;
  cnpj: string;
  valorNL: number;
  valorPublicacao?: number;
  fonteRecurso?: string;
  observacao?: string;
  processo?: string;
  processoSei?: string;
  competencia?: string; // Formato interno "YYYY-MM" (ex: "2026-09")
  competenciaLabel?: string; // Exibição (ex: "set./26")
  idJustificativa?: string;
  nfs?: string[];
  vinculoPorNome?: boolean;
  semNl?: boolean;
  dataNL?: string;
  diaPublicacao?: string;
  status: PublicacaoStatus;
  statusDetalhe: string;
  sumiuObedece: boolean;
  pendenteEmObedece?: boolean;
  equivalentePP?: string;
  equivalenteOB?: string;
  valorEquivalente?: number;
  situacaoEquivalente?: string;
  diferencaValor?: number;
  percentualRetencao?: number;
  fileName?: string;
  rawData?: Record<string, any>;
}

export interface FileData {
  id: string;
  fileName: string;
  headers: string[];
  rows: Record<string, any>[];
  detectedFavorecidoCol: string;
  detectedValorCol: string;
  detectedCnpjCol?: string;
  detectedSituacaoCol?: string;
  detectedSituacaoObCol?: string;
  detectedPpCol?: string;
  detectedObCol?: string;
  detectedNumeroCol?: string;
  detectedNotaEmpenhoCol?: string;
  detectedFavorecidoNECol?: string;
  detectedProcessoCol?: string;
  detectedFonteCol?: string;
  detectedNaturezaCol?: string;
  detectedDataCol?: string;
  detectedCompetenciaCol?: string;
  detectedCeCol?: string;
  detectedCategorizacaoCol?: string;
  detectedDataAceiteCol?: string;
  detectedDataVencimentoCol?: string;
  detectedIdJustificativaCol?: string;
  detectedNfCol?: string;
  stage?: StageKey;
  totalCount?: number;
  rowCount?: number;
  isSummaryOnly?: boolean;
  sourceExtractedAtIso?: string;
  importedAtIso?: string;
  isIgnoredManualFile?: boolean;
}

export interface ColumnMappingConfig {
  favorecidoCol: string;
  valorCol: string;
  stage?: StageKey;
  cnpjCol?: string;
  situacaoCol?: string;
  situacaoObCol?: string;
  numeroCol?: string;
  obCol?: string;
  notaEmpenhoCol?: string;
  favorecidoNECol?: string;
  processoCol?: string;
  fonteCol?: string;
  naturezaCol?: string;
  dataCol?: string;
  competenciaCol?: string;
  ceCol?: string;
  categorizacaoCol?: string;
  dataAceiteCol?: string;
  dataVencimentoCol?: string;
  idJustificativaCol?: string;
  nfCol?: string;
}

export interface ConsolidatedSupplier {
  name: string;
  cnpj: string;
  basePpsValue?: number;
  ppProntasValue: number;
  liqObedeceValue: number;
  liqNaoObedeceValue: number;
  outrosValue: number;
  enviadasBancoValue?: number;
  countPpProntasAO?: number;
  countEnviadasBanco?: number;
  valorPagoAno?: number; // Total acumulado pago no ano (via contaComoPago)
  countPagoAno?: number;
  pagoAguardandoPpValue?: number; // Situações PPNC e CBNC (OB confirmada, aguardando confirmação da PP)
  pagoAguardandoPpCount?: number;
  aPagarSemObValue?: number; // Situação AP (A pagar, sem OB)
  aPagarSemObCount?: number;
  outrasObsEmTransitoValue?: number; // Grupo em_andamento exceto AO (OB, LD, LI, II, EI, EN, SD, SI, OP, OS)
  outrasObsEmTransitoCount?: number;
  problemaBancoValue?: number; // Situação RJ (OB rejeitada pelo banco)
  problemaBancoCount?: number;
  pagamentosDetalhePorFonte?: Record<string, number>; // Agrupamento { [fonteRecurso]: valorTotal }
  pagamentosPorMes?: Record<string, { total: number; count: number; porFonte: Record<string, number> }>; // Por mesKey (ex: "2026-01")
  totalValue: number;
  totalCount: number;
  obs?: string[];
  pps?: string[];
  notasEmpenho?: string[];
  favorecidoNE?: string;
  hasFullSigefFields?: boolean;
  naturezasDespesa?: string[];
}

export interface CategoryDefinition {
  id: string;
  name: string;
  color: string;
  keywords: string[];
  description?: string;
  isDefault?: boolean;
  isInstitutional?: boolean;
}

export interface CategoryMetrics {
  category: CategoryDefinition;
  totalValue: number;
  totalCount: number;
  suppliers: ConsolidatedSupplier[];
}

export interface DashboardDataObservations {
  problemaBancoCount: number;
  problemaBancoValue: number;
  pagoAguardandoPpCount: number;
  pagoAguardandoPpValue: number;
  ppncAntigasCount: number;
  ppncAntigasValue: number;
  ppncSemDataCount: number;
  ppncSemDataValue: number;
  aPagarSemObCount: number;
  aPagarSemObValue: number;
  outrasObsEmTransitoCount?: number;
  outrasObsEmTransitoValue?: number;
  basePpsSemSituacao?: boolean;
  onlyInOlderBasePpsCount: number;
  onlyInOlderBasePpsValue: number;
  staleQueueNlCount: number;
  staleQueueNlValue: number;
  totalQueueNlCount: number;
  unknownSituations: Array<{ sigla: string; count: number; value: number }>;
  ignoredManualFiles: string[];
}

export interface DashboardMetrics {
  grandTotalValue: number;
  grandTotalCount: number;
  totalBasePps?: number;
  totalPpProntas: number;
  totalOutrasObsEmTransito?: number;
  countOutrasObsEmTransito?: number;
  totalAPagarSemOb?: number;
  countAPagarSemOb?: number;
  totalProblemaBanco?: number;
  countProblemaBanco?: number;
  totalPagoAguardandoPp?: number;
  countPagoAguardandoPp?: number;
  totalLiqObedece: number;
  totalLiqNaoObedece: number;
  totalOutros: number;
  totalEnviadasBanco?: number;
  countPpProntasAO?: number;
  countEnviadasBanco?: number;
  totalPagoAno?: number; // Total pago no ano em toda a base (via contaComoPago)
  countPagoAnoTotal?: number;
  dataObservations?: DashboardDataObservations;
  consolidatedSuppliers: ConsolidatedSupplier[];
  isProcessed: boolean;
}

export type SituacaoCategory = 'pp_pronta' | 'enviada_banco' | 'confirmada' | 'rejeitada' | 'pendente' | 'nao_localizada';

export interface LiberacaoItem {
  id: string;
  pp: string;
  ob: string;
  fornecedor: string;
  valor: number;
  sigla: string;
  situacaoTraduzida: string;
  categoria: SituacaoCategory;
  origemLinha?: number;
  notaEmpenho?: string;
  favorecidoNE?: string;
  hasFullSigefFields?: boolean;
  foundInDatabase: boolean;
  searchQueryKey?: string;
}

export interface LiberacaoCrossResult {
  totalPesquisado: number;
  totalEncontrado: number;
  totalNaoEncontrado: number;
  valorTotalEncontrado: number;
  items: LiberacaoItem[];
  databaseFileName?: string;
  pesquisaFileName?: string;
  processedAt?: Date;
}

export interface RecurringSupplierDetail {
  id: string;
  fileName: string;
  stage: StageKey;
  rawFavorecido: string;
  valor: number;
  rowNumber: number;
  rowData: Record<string, any>;
}

export interface ManualRecurringSupplierEntry {
  id: string;
  name: string;
  cnpj: string;
  categoryTag?: string;
  notes?: string;
  createdAt: string;
}

export interface RecurringSupplier {
  id?: string;
  name: string;
  cnpj: string;
  notes?: string;
  categoryTag?: string;
  createdAt?: string;
  basePpsValue?: number;
  ppProntasValue: number;
  liqObedeceValue: number;
  liqNaoObedeceValue: number;
  outrosValue: number;
  totalValue: number;
  totalCount: number;
  averageValue: number;
  stagesCount: number;
  isMultiStage: boolean;
  recurrenceLevel: 'alta' | 'media' | 'moderada';
  details?: RecurringSupplierDetail[];
}

export interface QuebraOrdemItem {
  id: string;
  favorecido: string;
  cnpj: string;
  valorOB: number;
  pp: string;
  ob: string;
  processo?: string;
  notaEmpenho?: string;
  fonteRecurso: string;
  situacao: string; // e.g. "AO"
  isPossivelQuebraOrdem?: boolean;
  fonteMonitorada?: string;
  isFluxoRapido?: boolean;
  fonteFluxoRapido?: string;
  liquidacaoCorrespondente?: {
    valorLiquidacao: number;
    etapaOrigem: StageKey;
    nomePlanilha: string;
    documento?: string;
    diferencaImpostos: number;
    percentualDiferenca: number;
    matched: boolean;
    fonteRecurso?: string;
    isFonteMonitorada?: boolean;
    isFluxoRapido?: boolean;
    fonteFluxoRapido?: string;
  };
  rawRow?: Record<string, any>;
}

export interface QuebraOrdemResult {
  totalProcessados: number;
  totalAOEncontrados: number;
  totalIgnoradosFonte600: number;
  totalValidos: number;
  totalComLiquidacaoCasada: number;
  totalPossivelQuebraOrdem: number;
  valorPossivelQuebraOrdem: number;
  totalFluxoRapido?: number;
  valorFluxoRapido?: number;
  valorTotalOB: number;
  valorTotalLiquidacao: number;
  valorTotalImpostos: number;
  items: QuebraOrdemItem[];
  fileName?: string;
  processedAt?: Date;
}

// ----------------------------------------------------
// Toast Alert Notification System
// ----------------------------------------------------
export type ToastAlertType = 'sucesso' | 'critico' | 'info' | 'aviso';

export interface ToastAlert {
  id: string;
  tipo: ToastAlertType;
  titulo: string;
  mensagem: string;
  fornecedor?: string;
  cnpj?: string;
  pp?: string;
  ob?: string;
  ne?: string;
  nl?: string;
  valorNL?: number;
  fileName?: string;
  valor?: number;
  situacaoAnterior?: string;
  situacaoNova?: string;
  fonteRecurso?: string;
  isFonte600?: boolean;
  etapaOrigem?: string;
  observacao?: string;
  dataHora: Date;
  dataReferencia?: string;
  read?: boolean;
  resolvido?: boolean;
  requerValidacao?: boolean;
  conciliacaoMatchId?: string;
}

// ----------------------------------------------------
// Conciliação de Pagamento e Registro de Retenções
// ----------------------------------------------------
export interface ConciliacaoNlPpItem {
  id: string;
  nlNumero: string; // Nota de Lançamento que saiu de Obedece / Não Obedece
  processo?: string;
  credor: string;
  cnpj: string;
  valorNL: number;
  ppNumero: string;
  obNumero?: string;
  valorPP: number;
  diferencaImpostos: number;
  percentualRetencao: number;
  statusSituacaoPP: string;
  dataConciliacao: string;
  statusValidacao: 'pendente' | 'confirmado' | 'rejeitado';
  confianca: number; // 0 a 100
  motivo: string;
  baseOrigem: 'obedece' | 'nao_obedece' | 'pp_prontas';
  automaticamenteConfirmado?: boolean;
  isFonte600?: boolean;
  fonteRecurso?: string;
}

export interface RegraRetencaoCredor {
  cnpj: string;
  credor: string;
  aliquotaImpostoRetidoMedia: number; // ex.: 0.0585 (5,85%)
  toleranciaPercentual: number; // ex.: 0.02 (2%)
  totalConfirmacoes: number;
  ultimaConfirmacao: string;
  sampleNL: string;
  samplePP: string;
}

export interface AuditRowItem {
  id: string;
  sourceType: StageKey | 'status_banco' | 'pagamentos_emitidos';
  sourceLabel: string;
  sourceFileName: string;
  documentNumber: string;
  date?: string;
  value: number;
  status?: string;
  fonteRecurso?: string;
  details?: string;
  pp?: string;
  ob?: string;
  notaEmpenho?: string;
  favorecidoNE?: string;
  competencia?: string;
  competenciaLabel?: string;
  despesaCertificada?: string;
  categorizacao?: string;
  dataAceite?: string;
  dataVencimento?: string;
  processoSei?: string;
  idJustificativa?: string;
  nfs?: string[];
  isIncompleteAO?: boolean;
  incompleteAOMissingFields?: string[];
  incompleteAOReason?: string;
  situacaoSigla?: string;
  situacaoDescricao?: string;
  situacaoGrupo?: 'pago' | 'pago_aguardando_pp' | 'em_andamento' | 'a_pagar' | 'problema_banco' | 'encerrada' | 'desconhecida';
  ppncIdadeDias?: number | null;
  isPpncAntiga?: boolean;
  isPpncSemData?: boolean;
  warnings?: string[];
  isStaleQueueNl?: boolean;
  staleQueueLinkedPp?: string;
  matchedByName?: boolean;
  matchedCnpj?: string;
  rawData: Record<string, any>;
}

export interface CompanyAuditSummary {
  supplierName: string;
  cnpj: string;
  totalConsolidatedValue: number;
  ppProntasValue: number;
  ppProntasCount: number;
  ppProntasAOValue?: number;
  ppProntasAOCount?: number;
  pagoAguardandoPpValue?: number;
  pagoAguardandoPpCount?: number;
  ppncAntigasCount?: number;
  ppncAntigasValue?: number;
  ppncSemDataCount?: number;
  ppncSemDataValue?: number;
  aPagarSemObValue?: number;
  aPagarSemObCount?: number;
  outrasObsEmTransitoValue?: number;
  outrasObsEmTransitoCount?: number;
  basePpsSemSituacao?: boolean;
  problemaBancoValue?: number;
  problemaBancoCount?: number;
  encerradasCount?: number;
  encerradasValue?: number;
  staleQueueNlCount?: number;
  staleQueueNlValue?: number;
  unknownSituations?: Array<{ sigla: string; count: number; value: number }>;
  onlyInOlderBasePpsCount?: number;
  onlyInOlderBasePpsValue?: number;
  incompleteAOCount?: number;
  incompleteAOValue?: number;
  enviadasBancoValue?: number;
  enviadasBancoCount?: number;
  liqObedeceValue: number;
  liqObedeceCount: number;
  liqNaoObedeceValue: number;
  liqNaoObedeceCount: number;
  bancoRecordsCount: number;
  bancoConfirmedCount: number;
  bancoConfirmedValue?: number;
  bancoPendingAOCount?: number;
  bancoPendingAOValue?: number;
  quebraOrdemCount: number;
  quebraOrdemValue: number;
  matchedFiliais?: string[];
  allRows: AuditRowItem[];
}

export interface RawPagamentoEmitido {
  favorecidoRaw: string;
  cnpj: string;
  name: string;
  valorOB: number;
  pp: string;
  ob: string;
  processo: string;
  notaEmpenho: string;
  fonteRecurso: string;
  situacao: string;
  rawRow: Record<string, any>;
  isAO: boolean;
  isIgnoradaFonte600: boolean;
}

