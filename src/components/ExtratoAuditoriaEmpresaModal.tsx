import React, { useState, useMemo, useEffect } from 'react';
import {
  X,
  Download,
  Printer,
  Search,
  ChevronLeft,
  ChevronRight,
  ChevronDown,
  ChevronUp,
  Code2,
  Edit3,
  Check,
  RotateCcw,
  Columns,
  Clock,
  CheckCircle2,
  Target,
  TrendingUp,
  FileText,
} from 'lucide-react';
import { FileData, QuebraOrdemItem } from '../types';
import { formatBRL, parseCurrencyValue } from '../utils/excelParser';
import {
  buildCompanyAuditSummary,
  computeMonthlyPaymentsBreakdown,
  exportCompanyAuditToExcel,
  exportCompanyAuditToPdf,
  filterAuditSummaryByPeriod,
  getAuditRowPeriodInfo,
  AuditPeriodMode,
  AuditPeriodSelection,
  BankAuditRecord,
} from '../utils/auditCompanyService';
import { OrdemBancariaItem } from '../utils/ordemBancariaParser';
import { paraPublicarService } from '../utils/paraPublicarService';
import { resolveCnpj } from '../utils/appKnowledgeDirectory';
import { isAdmin } from '../utils/authService';
import {
  MetasMensaisStore,
  getMetasStore,
  upsertManualMetaForSupplier,
  clearManualMetaOverride,
  buildSupplierMetaKey,
} from '../utils/metasMensaisService';
import {
  PaymentBasis,
  DateBasis,
  SupplierDossierItem,
  buildSupplierCompleteDossier,
  buildSupplierSixMonthHistory,
  groupDossierItems,
  exportDossierToExcel,
} from '../utils/supplierDossierService';
import { computeProportionalMetaStatus, ProportionalMetaStatus } from '../utils/metaCalculation';
import {
  getCategories,
  saveSupplierOverride,
  subscribeToCategories,
} from '../utils/categoryService';
import { formatCpfCnpj } from '../utils/documentNormalization';
import { buildSourcesFreshnessSummary } from '../utils/sourceDateUtils';
import {
  PAGAMENTOS_FONTE_SITUACAO_OPTIONS,
  PagamentosPorFonteSituacaoFiltro,
} from '../utils/obPpStatus';
import { OUTRAS_OBS_EM_TRANSITO_SIGLAS } from '../utils/situacoesSigef';
import {
  extractSupplierContractsFromItems,
  subscribeObDetalheStore,
} from '../utils/obDetalheSigefService';
import {
  Badge,
  DATA_TABLE_CLASSES,
  EmptyState,
  InlineAlert,
  KpiCard,
  SemanticTone,
  StatusDot,
  UiButton,
} from './common/ui';

interface ExtratoAuditoriaEmpresaModalProps {
  supplier: { name: string; cnpj: string } | null;
  initialSituacaoFiltro?: PagamentosPorFonteSituacaoFiltro;
  initialObsFilter?: ObsFilterKey;
  initialDocSearch?: string;
  onClose: () => void;
  files: FileData[];
  quebraOrdemItems?: QuebraOrdemItem[];
  bankRecords?: BankAuditRecord[];
  ordensBancariasList?: OrdemBancariaItem[] | null;
  isRecurring?: boolean;
  onOpenConsultaObs?: (filter: { cnpj?: string; supplierName?: string }) => void;
}

type ModalTab = 'resumo' | 'documentos' | 'historico';
export type ObsFilterKey =
  | 'all'
  | 'sem_nl'
  | 'por_nome'
  | 'ao_incompleta'
  | 'sem_ce'
  | 'problema_banco'
  | 'aguardando_pp'
  | 'ppnc_antigas'
  | 'stale_nl'
  | 'sem_ne';

function pluralize(count: number, singular: string, plural: string): string {
  return count === 1 ? `1 ${singular}` : `${count} ${plural}`;
}

function getMetaStatusTone(status: ProportionalMetaStatus): SemanticTone {
  switch (status) {
    case 'atingida':
    case 'atingiu':
      return 'teal';
    case 'no_ritmo':
      return 'sky';
    case 'atrasada':
    case 'nao_atingiu':
      return 'amber';
    default:
      return 'slate';
  }
}

function getDocumentStatusTone(item: SupplierDossierItem): SemanticTone {
  if (item.isIncompleteAO) return 'amber';
  if (item.situacaoGrupo === 'pago') return 'teal';
  if (item.situacaoGrupo === 'pago_aguardando_pp') return 'violet';
  if (item.situacaoGrupo === 'problema_banco') return 'rose';
  if (item.situacaoGrupo === 'encerrada') return 'slate';
  if (item.situacaoGrupo === 'a_pagar') return 'amber';
  if (item.situacaoGrupo === 'em_andamento') return 'emerald';
  if (item.situacaoGrupo === 'desconhecida') return 'amber';
  const st = (item.status || '').toUpperCase();
  if (st.includes('NÃO OBEDECE') || st.includes('NAO OBEDECE')) {
    return 'amber';
  }
  if (st.includes('OBEDECE') || st.includes('LIQUID')) {
    return 'sky';
  }
  return 'slate';
}

export const ExtratoAuditoriaEmpresaModal: React.FC<ExtratoAuditoriaEmpresaModalProps> = ({
  supplier,
  initialSituacaoFiltro,
  initialObsFilter,
  initialDocSearch,
  onClose,
  files,
  quebraOrdemItems,
  bankRecords,
  ordensBancariasList,
  isRecurring,
  onOpenConsultaObs,
}) => {
  const userIsAdmin = isAdmin();
  const [activeTab, setActiveTab] = useState<ModalTab>(
    initialObsFilter && initialObsFilter !== 'all' ? 'documentos' : initialDocSearch ? 'documentos' : 'resumo'
  );
  const [sourceSituacaoFiltro, setSourceSituacaoFiltro] = useState<PagamentosPorFonteSituacaoFiltro | undefined>(
    initialSituacaoFiltro
  );
  const [periodMode, setPeriodMode] = useState<AuditPeriodMode>('completo');
  const [selectedYear, setSelectedYear] = useState<string>(String(new Date().getFullYear()));
  const [selectedMonth, setSelectedMonth] = useState<string>('');
  const [obsExpanded, setObsExpanded] = useState(false);
  const [, setPublicarTick] = useState(0);
  const [categoriesTick, setCategoriesTick] = useState(0);
  const [obDetalheTick, setObDetalheTick] = useState(0);

  // Filtros — Aba Documentos
  const [docSearch, setDocSearch] = useState(initialDocSearch || '');
  const [docFilterStatus, setDocFilterStatus] = useState<string>('all');
  const [docFilterComp, setDocFilterComp] = useState<string>('all');
  const [docFilterProc, setDocFilterProc] = useState<string>('all');
  const [docFilterCe, setDocFilterCe] = useState<string>('all');
  const [docObsFilter, setDocObsFilter] = useState<ObsFilterKey>(initialObsFilter || 'all');
  const [docGroupBy, setDocGroupBy] = useState<'none' | 'ce' | 'processo' | 'ob'>('none');
  const [showEncerradas, setShowEncerradas] = useState(false);
  const [showMoreCols, setShowMoreCols] = useState(false);
  const [docPage, setDocPage] = useState(1);
  const pageSize = 50;
  const [rawInspectionItem, setRawInspectionItem] = useState<SupplierDossierItem | null>(null);

  // Estados — Aba Histórico e meta
  const [metasStore, setMetasStore] = useState<MetasMensaisStore>(() => getMetasStore());
  const [historyPaymentBasis, setHistoryPaymentBasis] = useState<PaymentBasis>('pago_confirmado');
  const [historyDateBasis, setHistoryDateBasis] = useState<DateBasis>('pagamento');
  const [countZeroMonths, setCountZeroMonths] = useState<boolean>(true);
  const [isEditingMeta, setIsEditingMeta] = useState(false);
  const [editMetaVal, setEditMetaVal] = useState('');
  const [editMetaSemMeta, setEditMetaSemMeta] = useState(false);
  const [editCategoryId, setEditCategoryId] = useState<string>('');

  useEffect(() => {
    setSourceSituacaoFiltro(initialSituacaoFiltro);
    if (initialObsFilter && initialObsFilter !== 'all') {
      setDocObsFilter(initialObsFilter);
      setActiveTab('documentos');
    } else if (initialDocSearch) {
      setDocSearch(initialDocSearch);
      setActiveTab('documentos');
    }
  }, [initialSituacaoFiltro, initialObsFilter, initialDocSearch, supplier]);

  // Impede rolagem do fundo enquanto o modal está aberto
  useEffect(() => {
    const originalOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';
    return () => {
      document.body.style.overflow = originalOverflow;
    };
  }, []);

  // Assina atualizações externas (Para Publicar, Metas e Categorias)
  useEffect(() => {
    const unsubPub = paraPublicarService.subscribe(() => {
      setPublicarTick((t) => t + 1);
    });
    const unsubCat = subscribeToCategories(() => {
      setCategoriesTick((t) => t + 1);
    });
    const unsubObDet = subscribeObDetalheStore(() => {
      setObDetalheTick((t) => t + 1);
    });
    const onMetasChange = () => setMetasStore(getMetasStore());
    window.addEventListener('finance_metas_mensais_changed', onMetasChange);
    return () => {
      unsubPub();
      unsubCat();
      unsubObDet();
      window.removeEventListener('finance_metas_mensais_changed', onMetasChange);
    };
  }, []);

  // Fecha com tecla Escape
  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (rawInspectionItem) {
          setRawInspectionItem(null);
        } else {
          onClose();
        }
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [onClose, rawInspectionItem]);

  const categories = useMemo(() => {
    void categoriesTick;
    return getCategories();
  }, [categoriesTick]);

  // Resumo completo de auditoria (mesma regra AO compartilhada com o painel principal)
  const baseSummary = useMemo(() => {
    if (!supplier) return null;
    return buildCompanyAuditSummary(
      supplier,
      files,
      quebraOrdemItems,
      bankRecords,
      ordensBancariasList
    );
  }, [supplier, files, quebraOrdemItems, bankRecords, ordensBancariasList]);

  // Documentos consolidados do fornecedor
  const dossier = useMemo(() => {
    void obDetalheTick;
    if (!supplier) return null;
    return buildSupplierCompleteDossier({
      supplierName: supplier.name,
      supplierCnpj: supplier.cnpj,
      files,
      ordensBancariasList,
      metasStore,
    });
  }, [supplier, files, ordensBancariasList, metasStore, obDetalheTick]);

  // Histórico de 6 meses e meta mensal
  const sixMonthHistory = useMemo(() => {
    void categoriesTick;
    if (!supplier) return null;
    return buildSupplierSixMonthHistory({
      supplierName: supplier.name,
      supplierCnpj: supplier.cnpj,
      files,
      ordensBancariasList,
      paymentBasis: historyPaymentBasis,
      dateBasis: historyDateBasis,
      metasStore,
      countZeroMonths,
    });
  }, [
    supplier,
    files,
    ordensBancariasList,
    historyPaymentBasis,
    historyDateBasis,
    metasStore,
    countZeroMonths,
    categoriesTick,
  ]);

  // Anos e meses disponíveis considerando auditoria e documentos
  const { availableYears, availableMonths } = useMemo(() => {
    const yearSet = new Set<string>();
    const monthMap = new Map<string, string>();
    const monthNames = [
      'Jan',
      'Fev',
      'Mar',
      'Abr',
      'Mai',
      'Jun',
      'Jul',
      'Ago',
      'Set',
      'Out',
      'Nov',
      'Dez',
    ];

    if (baseSummary) {
      baseSummary.allRows.forEach((row) => {
        const info = getAuditRowPeriodInfo(row);
        if (info.year) yearSet.add(info.year);
        if (info.mesAnoKey) {
          monthMap.set(info.mesAnoKey, info.mesAnoLabel || info.mesAnoKey);
        }
      });
    }
    if (dossier) {
      dossier.items.forEach((it) => {
        if (it.periodYear) yearSet.add(it.periodYear);
        if (it.periodMonthKey && /^\d{4}-\d{2}$/.test(it.periodMonthKey)) {
          if (!monthMap.has(it.periodMonthKey)) {
            const [y, m] = it.periodMonthKey.split('-');
            const mIdx = Number(m) - 1;
            const label =
              mIdx >= 0 && mIdx < 12 ? `${monthNames[mIdx]}/${y}` : it.periodMonthKey;
            monthMap.set(it.periodMonthKey, label);
          }
        }
      });
    }

    const years = Array.from(yearSet).sort((a, b) => b.localeCompare(a));
    if (years.length === 0) years.push(String(new Date().getFullYear()));
    const months = Array.from(monthMap.entries())
      .map(([key, label]) => ({ key, label }))
      .sort((a, b) => b.key.localeCompare(a.key));
    return { availableYears: years, availableMonths: months };
  }, [baseSummary, dossier]);

  useEffect(() => {
    if (availableYears.length > 0 && !availableYears.includes(selectedYear)) {
      setSelectedYear(availableYears[0]);
    }
  }, [availableYears, selectedYear]);

  useEffect(() => {
    if (
      availableMonths.length > 0 &&
      (!selectedMonth || !availableMonths.some((m) => m.key === selectedMonth))
    ) {
      setSelectedMonth(availableMonths[0].key);
    }
  }, [availableMonths, selectedMonth]);

  // Seleção de período ativa
  const activePeriodSelection: AuditPeriodSelection = useMemo(() => {
    if (periodMode === 'anual') {
      return {
        mode: 'anual',
        year: selectedYear,
        label: `Total anual (${selectedYear})`,
      };
    }
    if (periodMode === 'mensal') {
      const mObj = availableMonths.find((m) => m.key === selectedMonth);
      return {
        mode: 'mensal',
        month: selectedMonth,
        label: mObj ? mObj.label : 'Mensal',
      };
    }
    return {
      mode: 'completo',
      label: 'Completo',
    };
  }, [periodMode, selectedYear, selectedMonth, availableMonths]);

  // Resumo filtrado pelo período
  const summary = useMemo(() => {
    if (!baseSummary) return null;
    return filterAuditSummaryByPeriod(baseSummary, activePeriodSelection);
  }, [baseSummary, activePeriodSelection]);

  // Pagamentos confirmados no período
  const paymentsBreakdown = useMemo(() => {
    if (!summary) return null;
    return computeMonthlyPaymentsBreakdown(summary);
  }, [summary]);

  const sourcesFreshness = useMemo(
    () => buildSourcesFreshnessSummary(files, Date.now(), { ordensBancariasList }),
    [files, ordensBancariasList]
  );

  // Itens da aba Documentos filtrados pelo período selecionado
  const periodDossierItems = useMemo(() => {
    if (!dossier) return [];
    if (periodMode === 'completo') return dossier.items;
    return dossier.items.filter((it) => {
      if (periodMode === 'anual') {
        return it.periodYear === selectedYear;
      }
      if (periodMode === 'mensal') {
        return it.periodMonthKey === selectedMonth;
      }
      return true;
    });
  }, [dossier, periodMode, selectedYear, selectedMonth]);

  const encerradasCount = useMemo(
    () => periodDossierItems.filter((it) => it.isEncerrada || it.situacaoGrupo === 'encerrada').length,
    [periodDossierItems]
  );

  const visiblePeriodDossierItems = useMemo(
    () =>
      showEncerradas
        ? periodDossierItems
        : periodDossierItems.filter((it) => !it.isEncerrada && it.situacaoGrupo !== 'encerrada'),
    [periodDossierItems, showEncerradas]
  );

  // Contratos e ARPs identificados a partir do Detalhamento de OBs (SIGEF)
  const supplierContracts = useMemo(
    () =>
      extractSupplierContractsFromItems(
        visiblePeriodDossierItems.map((it) => ({
          contrato: it.contrato,
          arp: it.arp,
          vigenciaAte: it.vigenciaAte,
          valor: it.valor,
          ob: it.obNumero || it.documentoPrincipal,
          processoSei: it.processoSei,
        }))
      ),
    [visiblePeriodDossierItems]
  );

  // Opções de filtros da aba Documentos
  const docFilterOptions = useMemo(() => {
    const statusSet = new Set<string>();
    const compSet = new Set<string>();
    const procSet = new Set<string>();
    const ceSet = new Set<string>();
    let hasProblemaBanco = false;
    let hasAguardandoPp = false;
    let hasPpncAntigas = false;

    for (const it of visiblePeriodDossierItems) {
      if (it.isProblemaBanco || it.situacaoGrupo === 'problema_banco') {
        hasProblemaBanco = true;
      }
      if (it.isPagoAguardandoPp || it.situacaoGrupo === 'pago_aguardando_pp') {
        hasAguardandoPp = true;
      }
      if (it.isPpncAntiga) {
        hasPpncAntigas = true;
      }
      const stLabel = it.isIncompleteAO
        ? 'PP incompleta'
        : it.situacaoDescricao || it.status;
      if (stLabel) statusSet.add(stLabel);
      if (it.competencia) compSet.add(it.competencia);
      if (it.processoSei) procSet.add(it.processoSei);
      if (it.despesaCertificada) ceSet.add(it.despesaCertificada);
    }

    return {
      statuses: Array.from(statusSet).sort((a, b) => a.localeCompare(b, 'pt-BR')),
      competencias: Array.from(compSet).sort((a, b) => b.localeCompare(a)),
      processos: Array.from(procSet).sort((a, b) => a.localeCompare(b, 'pt-BR')),
      ces: Array.from(ceSet).sort((a, b) => a.localeCompare(b, 'pt-BR')),
      hasProblemaBanco,
      hasAguardandoPp,
      hasPpncAntigas,
    };
  }, [visiblePeriodDossierItems]);

  // Itens filtrados na aba Documentos
  const filteredDossierItems = useMemo(() => {
    const q = docSearch
      .trim()
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '');

    return visiblePeriodDossierItems.filter((it) => {
      if (docObsFilter === 'sem_nl' && !it.semNl) return false;
      if (docObsFilter === 'por_nome' && !it.vinculoPorNome) return false;
      if (docObsFilter === 'ao_incompleta' && !it.isIncompleteAO) return false;
      if (docObsFilter === 'sem_ce' && Boolean(it.despesaCertificada)) return false;
      if (
        docObsFilter === 'problema_banco' &&
        !it.isProblemaBanco &&
        it.situacaoGrupo !== 'problema_banco'
      ) {
        return false;
      }
      if (
        docObsFilter === 'aguardando_pp' &&
        !it.isPagoAguardandoPp &&
        it.situacaoGrupo !== 'pago_aguardando_pp'
      ) {
        return false;
      }
      if (docObsFilter === 'ppnc_antigas' && !it.isPpncAntiga && !it.isPpncSemData) {
        return false;
      }
      if (docObsFilter === 'stale_nl' && !it.isStaleQueueNl) return false;
      if (
        docObsFilter === 'sem_ne' &&
        !(it.warnings || []).some((w) => w.toLowerCase().includes('sem nota de empenho'))
      ) {
        return false;
      }

      if (docFilterStatus === '__problema_banco__') {
        if (!it.isProblemaBanco && it.situacaoGrupo !== 'problema_banco') return false;
      } else if (docFilterStatus === '__aguardando_pp__') {
        if (!it.isPagoAguardandoPp && it.situacaoGrupo !== 'pago_aguardando_pp') return false;
      } else if (docFilterStatus !== 'all') {
        const stLabel = it.isIncompleteAO
          ? 'PP incompleta'
          : it.situacaoDescricao || it.status;
        if (stLabel !== docFilterStatus) return false;
      }
      if (docFilterComp !== 'all' && it.competencia !== docFilterComp) return false;
      if (docFilterProc !== 'all' && it.processoSei !== docFilterProc) return false;
      if (docFilterCe !== 'all' && it.despesaCertificada !== docFilterCe) return false;

      if (!q) return true;
      const haystack = [
        it.documentoPrincipal,
        it.nlNumero,
        it.ppNumero,
        it.obNumero,
        it.despesaCertificada,
        it.processoSei,
        it.competenciaLabel,
        it.competencia,
        it.nfs.join(' '),
        it.notaEmpenho,
        it.fonteRecurso,
        it.categorizacao,
        it.idJustificativa,
        it.status,
        it.situacaoSigla || '',
        it.situacaoDescricao || '',
        (it.warnings || []).join(' '),
        it.incompleteAOReason,
        it.dateDisplay,
        it.origens.join(' '),
        it.contrato || '',
        it.arp || '',
        it.descricaoOb || '',
        it.motivoCancelamentoOb || '',
        it.recursosFederais || '',
      ]
        .join(' ')
        .toLowerCase()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '');
      return haystack.includes(q);
    });
  }, [
    visiblePeriodDossierItems,
    docSearch,
    docFilterStatus,
    docFilterComp,
    docFilterProc,
    docFilterCe,
    docObsFilter,
  ]);

  const filteredDossierSubtotal = useMemo(() => {
    return filteredDossierItems.reduce((acc, it) => acc + (it.valor || 0), 0);
  }, [filteredDossierItems]);

  // Auto-esconde colunas que estiverem vazias em todas as linhas visíveis
  const visibleColumns = useMemo(() => {
    const has = (fn: (it: SupplierDossierItem) => boolean) =>
      filteredDossierItems.some((it) => fn(it));

    return {
      competencia: has((it) => Boolean(it.competenciaLabel || it.competencia)),
      processoSei: has((it) => Boolean(it.processoSei)),
      publicar: userIsAdmin && has((it) => it.canMarkParaPublicar),
      ce: showMoreCols && has((it) => Boolean(it.despesaCertificada)),
      nf: showMoreCols && has((it) => it.nfs.length > 0),
      notaEmpenho: showMoreCols && has((it) => Boolean(it.notaEmpenho)),
      fonte: showMoreCols && has((it) => Boolean(it.fonteRecurso)),
      categorizacao: showMoreCols && has((it) => Boolean(it.categorizacao)),
      idJustificativa: showMoreCols && has((it) => Boolean(it.idJustificativa)),
      dataAceite: showMoreCols && has((it) => Boolean(it.dataAceite)),
      dataVencimento: showMoreCols && has((it) => Boolean(it.dataVencimento)),
      contratoArp: showMoreCols && has((it) => Boolean(it.contrato || it.arp)),
      recursosFederais: showMoreCols && has((it) => Boolean(it.recursosFederais)),
      descricaoOb: showMoreCols && has((it) => Boolean(it.descricaoOb)),
      origem: showMoreCols && has((it) => it.origens.length > 0),
    };
  }, [filteredDossierItems, showMoreCols, userIsAdmin]);

  // Agrupamento (quando ativado)
  const groupedDossier = useMemo(() => {
    if (docGroupBy === 'none') return [];
    return groupDossierItems(filteredDossierItems, docGroupBy);
  }, [filteredDossierItems, docGroupBy]);

  // Paginação na aba Documentos
  useEffect(() => {
    setDocPage(1);
  }, [
    docSearch,
    docFilterStatus,
    docFilterComp,
    docFilterProc,
    docFilterCe,
    docObsFilter,
    periodMode,
    selectedYear,
    selectedMonth,
  ]);

  const totalDocPages = Math.max(1, Math.ceil(filteredDossierItems.length / pageSize));
  const paginatedDossierItems = useMemo(() => {
    const start = (docPage - 1) * pageSize;
    return filteredDossierItems.slice(start, start + pageSize);
  }, [filteredDossierItems, docPage]);

  // Observações discretas para a aba Resumo (calculadas sobre os itens do período ativo)
  const observations = useMemo(() => {
    const activeItems = periodDossierItems.filter((it) => !it.isEncerrada && it.situacaoGrupo !== 'encerrada');
    const semNlCount = activeItems.filter((it) => it.semNl).length;
    const porNomeCount = activeItems.filter((it) => it.vinculoPorNome).length;
    const aoIncompletaItems = activeItems.filter((it) => it.isIncompleteAO);
    const aoIncompletaCount = aoIncompletaItems.length;
    const aoIncompletaValue = aoIncompletaItems.reduce((acc, it) => acc + (it.valor || 0), 0);
    const problemaBancoItems = activeItems.filter(
      (it) => it.isProblemaBanco || it.situacaoGrupo === 'problema_banco'
    );
    const problemaBancoCount = problemaBancoItems.length;
    const problemaBancoValue = problemaBancoItems.reduce((acc, it) => acc + (it.valor || 0), 0);
    const aguardandoPpItems = activeItems.filter(
      (it) => it.isPagoAguardandoPp || it.situacaoGrupo === 'pago_aguardando_pp'
    );
    const aguardandoPpCount = aguardandoPpItems.length;
    const aguardandoPpValue = aguardandoPpItems.reduce((acc, it) => acc + (it.valor || 0), 0);
    const ppncAntigasItems = aguardandoPpItems.filter((it) => it.isPpncAntiga);
    const ppncAntigasCount = ppncAntigasItems.length;
    const ppncAntigasValue = ppncAntigasItems.reduce((acc, it) => acc + (it.valor || 0), 0);
    const ppncSemDataItems = aguardandoPpItems.filter((it) => it.isPpncSemData);
    const ppncSemDataCount = ppncSemDataItems.length;
    const ppncSemDataValue = ppncSemDataItems.reduce((acc, it) => acc + (it.valor || 0), 0);
    const staleNlItems = activeItems.filter((it) => it.isStaleQueueNl);
    const semNeCount = activeItems.filter((it) =>
      (it.warnings || []).some((w) => w.toLowerCase().includes('sem nota de empenho'))
    ).length;
    const semCeCount = activeItems.filter((it) => !it.despesaCertificada).length;

    const filiaisSet = new Set<string>([
      ...(summary?.matchedFiliais || []),
      ...(dossier?.matchedFiliais || []),
    ]);
    const matchedFiliais = Array.from(filiaisSet).filter(Boolean);
    const hasFiliais = matchedFiliais.length > 1;

    const entries: Array<{
      key: string;
      label: string;
      detail?: string;
      tooltip?: string;
      filterKey?: ObsFilterKey;
    }> = [];

    if (problemaBancoCount > 0) {
      entries.push({
        key: 'problema_banco',
        label: `${pluralize(problemaBancoCount, 'PP rejeitada pelo banco (RJ)', 'PPs rejeitadas pelo banco (RJ)')} (fora dos totais)`,
        detail: `${formatBRL(problemaBancoValue)} — situação RJ`,
        filterKey: 'problema_banco',
      });
    }
    if (ppncAntigasCount > 0 || ppncSemDataCount > 0) {
      const label =
        ppncAntigasCount > 0
          ? `${pluralize(ppncAntigasCount, 'PP aguardando confirmação há mais de 15 dias', 'PPs aguardando confirmação há mais de 15 dias')} (${formatBRL(ppncAntigasValue)}): podem precisar de regularização no SIGEF`
          : `${pluralize(ppncSemDataCount, 'PP aguardando confirmação sem data de OB', 'PPs aguardando confirmação sem data de OB')} (${formatBRL(ppncSemDataValue)})`;
      const detail =
        ppncAntigasCount > 0 && ppncSemDataCount > 0
          ? `Além disso, sem data de OB: ${pluralize(ppncSemDataCount, 'PP', 'PPs')} (${formatBRL(ppncSemDataValue)})`
          : ppncAntigasCount > 0
          ? 'Situação PPNC/CBNC — OB confirmada pelo banco, PP pendente há mais de 15 dias'
          : 'Situação PPNC/CBNC — sem data de referência no relatório de OB';
      entries.push({
        key: 'ppnc_antigas',
        label,
        detail,
        filterKey: 'ppnc_antigas',
      });
    }
    if (aguardandoPpCount > 0) {
      entries.push({
        key: 'aguardando_pp',
        label: `${pluralize(aguardandoPpCount, 'PP aguardando confirmação (PPNC/CBNC)', 'PPs aguardando confirmação (PPNC/CBNC)')}`,
        detail: `${formatBRL(aguardandoPpValue)} — OB confirmada pelo banco, PP ainda não confirmada`,
        filterKey: 'aguardando_pp',
      });
    }
    if (summary?.unknownSituations && summary.unknownSituations.length > 0) {
      for (const unk of summary.unknownSituations) {
        entries.push({
          key: `unk_${unk.sigla}`,
          label: `Situação não reconhecida: ${unk.sigla}`,
          detail: `${pluralize(unk.count, 'registro', 'registros')} · ${formatBRL(unk.value)} (fora dos totais)`,
        });
      }
    }
    if ((summary?.onlyInOlderBasePpsCount || 0) > 0) {
      entries.push({
        key: 'older_base_pps',
        label: `${pluralize(summary!.onlyInOlderBasePpsCount!, 'PP aparece', 'PPs aparecem')} só em relatórios antigos`,
        detail: `${formatBRL(summary!.onlyInOlderBasePpsValue || 0)} (fora dos totais)`,
      });
    }
    if (staleNlItems.length > 0) {
      const staleVal = staleNlItems.reduce((acc, it) => acc + (it.valor || 0), 0);
      entries.push({
        key: 'stale_nl',
        label: `${pluralize(staleNlItems.length, 'NL na fila já com PP gerada', 'NLs na fila já com PP gerada')} (fila desatualizada)`,
        detail: `${formatBRL(staleVal)} excluídos do total "Em andamento"`,
        filterKey: 'stale_nl',
      });
    }
    if (aoIncompletaCount > 0) {
      entries.push({
        key: 'ao_incompleta',
        label: `${pluralize(aoIncompletaCount, 'PP incompleta', 'PPs incompletas')} fora do total "Em andamento"`,
        detail: `${formatBRL(aoIncompletaValue)} — falta campo obrigatório na planilha de PPs`,
        filterKey: 'ao_incompleta',
      });
    }
    if (semNeCount > 0) {
      entries.push({
        key: 'sem_ne',
        label: `${pluralize(semNeCount, 'PP sem nota de empenho', 'PPs sem nota de empenho')}`,
        detail: 'Entra normalmente em "Em andamento", com alerta para conferência',
        filterKey: 'sem_ne',
      });
    }
    if (paymentsBreakdown && (paymentsBreakdown.semDataCount || 0) > 0) {
      entries.push({
        key: 'sem_data',
        label: `${pluralize(paymentsBreakdown.semDataCount || 0, 'pagamento confirmado sem data', 'pagamentos confirmados sem data')} no relatório de OB`,
        detail: `${formatBRL(paymentsBreakdown.semDataTotal || 0)} — fora das colunas mensais`,
      });
    }
    if (semNlCount > 0) {
      entries.push({
        key: 'sem_nl',
        label: `${pluralize(semNlCount, 'documento', 'documentos')} sem número de NL`,
        filterKey: 'sem_nl',
      });
    }
    if (porNomeCount > 0) {
      entries.push({
        key: 'por_nome',
        label: `${pluralize(porNomeCount, 'documento identificado', 'documentos identificados')} pelo nome`,
        tooltip: 'o documento de origem não tem CNPJ',
        filterKey: 'por_nome',
      });
    }
    if (semCeCount > 0) {
      entries.push({
        key: 'sem_ce',
        label: `${pluralize(semCeCount, 'documento', 'documentos')} sem Despesa Certificada (CE)`,
        filterKey: 'sem_ce',
      });
    }
    if (hasFiliais) {
      entries.push({
        key: 'filiais',
        label: `Inclui ${matchedFiliais.length} CNPJs/filiais da mesma raiz`,
        detail: matchedFiliais.map((c) => formatCpfCnpj(c) || c).join(', '),
      });
    }

    return {
      count: entries.length,
      entries,
    };
  }, [periodDossierItems, summary, dossier, paymentsBreakdown]);

  if (!supplier || !baseSummary || !summary || !paymentsBreakdown || !dossier || !sixMonthHistory) {
    return null;
  }

  const formattedCnpj =
    summary.cnpj && summary.cnpj !== 'Sem CNPJ' && summary.cnpj !== 'Sem documento'
      ? formatCpfCnpj(summary.cnpj) || summary.cnpj
      : 'Sem documento';

  const activeInProgressCount =
    (summary.ppProntasAOCount || 0) +
    (summary.liqObedeceCount || 0) +
    (summary.liqNaoObedeceCount || 0);

  const confirmedOrdersCount = paymentsBreakdown.confirmedBankOrders.length;
  const histRow = sixMonthHistory.row;
  const currentMonthMeta = sixMonthHistory.months[sixMonthHistory.months.length - 1];

  const openDocumentsWithObservation = (filterKey: ObsFilterKey) => {
    setDocObsFilter(filterKey);
    setDocFilterStatus('all');
    setDocFilterComp('all');
    setDocFilterProc('all');
    setDocFilterCe('all');
    setDocSearch('');
    setActiveTab('documentos');
  };

  const hasActiveDocFilters =
    Boolean(docSearch.trim()) ||
    docFilterStatus !== 'all' ||
    docFilterComp !== 'all' ||
    docFilterProc !== 'all' ||
    docFilterCe !== 'all' ||
    docObsFilter !== 'all';

  const clearDocFilters = () => {
    setDocSearch('');
    setDocFilterStatus('all');
    setDocFilterComp('all');
    setDocFilterProc('all');
    setDocFilterCe('all');
    setDocObsFilter('all');
  };

  const startEditMeta = () => {
    setEditMetaVal(
      histRow.metaMensal !== null ? histRow.metaMensal.toFixed(2).replace('.', ',') : ''
    );
    setEditMetaSemMeta(histRow.metaMensal === null);
    setEditCategoryId(histRow.categoryId || (categories[0]?.id ?? ''));
    setIsEditingMeta(true);
  };

  const handleAcceptSuggestedMeta = () => {
    if (!userIsAdmin || histRow.suggestedMeta === null || histRow.suggestedMeta <= 0) return;
    upsertManualMetaForSupplier({
      empresa: supplier.name,
      cnpj: supplier.cnpj !== 'Sem CNPJ' ? supplier.cnpj : undefined,
      metaMensal: histRow.suggestedMeta,
      categoria: histRow.categoryName,
    });
    setMetasStore(getMetasStore());
  };

  const handleSaveMetaAndCategory = () => {
    if (!userIsAdmin) return;
    const parsedVal = editMetaSemMeta ? null : parseCurrencyValue(editMetaVal);
    const selectedCat = categories.find((c) => c.id === editCategoryId);
    upsertManualMetaForSupplier({
      empresa: supplier.name,
      cnpj: supplier.cnpj !== 'Sem CNPJ' ? supplier.cnpj : undefined,
      metaMensal: parsedVal && parsedVal > 0 ? parsedVal : null,
      categoria: selectedCat?.name || histRow.categoryName,
    });
    if (editCategoryId && editCategoryId !== histRow.categoryId) {
      const catKey =
        supplier.cnpj && supplier.cnpj !== 'Sem CNPJ' ? supplier.cnpj : supplier.name;
      saveSupplierOverride(catKey, editCategoryId);
    }
    setMetasStore(getMetasStore());
    setIsEditingMeta(false);
  };

  const handleRevertToSuggested = () => {
    if (!userIsAdmin) return;
    const { key } = buildSupplierMetaKey(
      supplier.name,
      supplier.cnpj !== 'Sem CNPJ' ? supplier.cnpj : undefined
    );
    if (key) {
      clearManualMetaOverride(key);
      setMetasStore(getMetasStore());
    }
    setIsEditingMeta(false);
  };

  const renderDocRow = (item: SupplierDossierItem) => {
    const docKey = item.nlNumero || item.documentoPrincipal;
    const cnpjForPub = resolveCnpj(summary.supplierName, docKey, summary.cnpj);
    const isSelectedPub =
      item.canMarkParaPublicar && paraPublicarService.isSelected(docKey, cnpjForPub);

    const statusText = item.isIncompleteAO
      ? item.incompleteAOReason || 'PP incompleta'
      : item.situacaoDescricao || item.status || '—';

    const statusTooltip = item.situacaoSigla
      ? `${item.situacaoSigla} — ${item.situacaoDescricao || item.status || ''}`
      : statusText;

    return (
      <tr key={item.id} className={DATA_TABLE_CLASSES.tr}>
        <td className="py-3 px-3 text-xs text-slate-600 tabular-nums whitespace-nowrap">
          {item.dateDisplay || '—'}
        </td>

        <td className="py-3 px-3 text-xs text-slate-800">
          <div className="flex flex-col gap-0.5">
            <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 font-mono text-xs">
              {item.nlNumero && (
                <span className="font-semibold text-slate-900">{item.nlNumero}</span>
              )}
              {item.ppNumero && (
                <span className="text-slate-700">{item.ppNumero}</span>
              )}
              {item.obNumero && (
                <span className="text-slate-600" title="Ordem Bancária">
                  {item.obNumero}
                </span>
              )}
              {!item.nlNumero && !item.ppNumero && !item.obNumero && (
                <span className="text-slate-500">{item.documentoPrincipal || 'Sem número'}</span>
              )}
            </div>
            {(item.semNl ||
              item.vinculoPorNome ||
              item.isPpncAntiga ||
              item.isPpncSemData ||
              (item.warnings && item.warnings.length > 0)) && (
              <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs text-slate-500">
                {item.semNl && <span>Sem NL</span>}
                {item.vinculoPorNome && (
                  <span
                    className="underline decoration-dotted cursor-help"
                    title="o documento de origem não tem CNPJ"
                  >
                    Identificado pelo nome
                  </span>
                )}
                {item.isPpncAntiga && typeof item.ppncIdadeDias === 'number' && (
                  <span className="text-amber-700 font-medium">
                    Aguardando confirmação há {item.ppncIdadeDias} dias
                  </span>
                )}
                {item.isPpncSemData && (
                  <span className="text-amber-700">Aguardando confirmação (sem data de OB)</span>
                )}
                {(item.warnings || []).map((w, idx) => (
                  <span key={`${item.id}_w_${idx}`} className="text-amber-700">
                    {w}
                  </span>
                ))}
              </div>
            )}
            {(item.contrato ||
              item.arp ||
              item.recursosFederais === 'Sim' ||
              item.motivoCancelamentoOb ||
              item.descricaoOb) && (
              <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 text-[11px] text-slate-500 mt-0.5">
                {item.contrato && (
                  <span className="text-slate-700 font-medium">Ctr. {item.contrato}</span>
                )}
                {item.arp && (
                  <span className="text-slate-700">ARP {item.arp}</span>
                )}
                {item.recursosFederais === 'Sim' && (
                  <span className="text-sky-700 font-medium">Federal</span>
                )}
                {item.motivoCancelamentoOb && (
                  <span
                    className="text-rose-700 truncate max-w-[260px]"
                    title={`Motivo cancelamento OB: ${item.motivoCancelamentoOb}`}
                  >
                    Cancelada: {item.motivoCancelamentoOb}
                  </span>
                )}
                {!showMoreCols && item.descricaoOb && (
                  <span
                    className="text-slate-500 truncate max-w-[300px]"
                    title={item.descricaoOb}
                  >
                    {item.descricaoOb}
                  </span>
                )}
              </div>
            )}
          </div>
        </td>

        <td className="py-3 px-3 text-xs text-slate-700">
          <StatusDot
            tone={getDocumentStatusTone(item)}
            label={statusText}
            title={statusTooltip}
            className={
              item.isIncompleteAO
                ? 'text-amber-800'
                : item.situacaoGrupo === 'problema_banco'
                ? 'text-rose-700'
                : item.situacaoGrupo === 'pago_aguardando_pp'
                ? 'text-violet-800'
                : ''
            }
          />
        </td>

        <td className="py-3 px-3 text-sm text-right font-semibold text-slate-900 tabular-nums whitespace-nowrap">
          {formatBRL(item.valor)}
        </td>

        {visibleColumns.competencia && (
          <td className="py-2.5 px-3 text-xs text-slate-700 whitespace-nowrap">
            {item.competenciaLabel || item.competencia || '—'}
          </td>
        )}

        {visibleColumns.processoSei && (
          <td className="py-2.5 px-3 text-xs font-mono text-slate-700 whitespace-nowrap">
            {item.processoSei || '—'}
          </td>
        )}

        {visibleColumns.ce && (
          <td className="py-2.5 px-3 text-xs font-mono text-slate-700 whitespace-nowrap">
            {item.despesaCertificada || '—'}
          </td>
        )}

        {visibleColumns.nf && (
          <td className="py-2.5 px-3 text-xs font-mono text-slate-700">
            {item.nfs.length > 0 ? item.nfs.join(', ') : '—'}
          </td>
        )}

        {visibleColumns.notaEmpenho && (
          <td className="py-2.5 px-3 text-xs font-mono text-slate-700 whitespace-nowrap">
            {item.notaEmpenho || '—'}
          </td>
        )}

        {visibleColumns.fonte && (
          <td className="py-2.5 px-3 text-xs font-mono text-slate-700 whitespace-nowrap">
            {item.fonteRecurso || '—'}
          </td>
        )}

        {visibleColumns.categorizacao && (
          <td className="py-2.5 px-3 text-xs text-slate-700">
            {item.categorizacao || '—'}
          </td>
        )}

        {visibleColumns.idJustificativa && (
          <td className="py-2.5 px-3 text-xs font-mono text-slate-700 whitespace-nowrap">
            {item.idJustificativa || '—'}
          </td>
        )}

        {visibleColumns.dataAceite && (
          <td className="py-2.5 px-3 text-xs text-slate-600 tabular-nums whitespace-nowrap">
            {item.dataAceite || '—'}
          </td>
        )}

        {visibleColumns.dataVencimento && (
          <td className="py-2.5 px-3 text-xs text-slate-600 tabular-nums whitespace-nowrap">
            {item.dataVencimento || '—'}
          </td>
        )}

        {visibleColumns.contratoArp && (
          <td className="py-2.5 px-3 text-xs text-slate-700 whitespace-nowrap">
            <div className="flex flex-col gap-0.5">
              {item.contrato && <span className="font-medium">Ctr. {item.contrato}</span>}
              {item.arp && <span>ARP {item.arp}</span>}
              {item.vigenciaAte && (
                <span className="text-[11px] text-slate-500">Vig. {item.vigenciaAte}</span>
              )}
              {!item.contrato && !item.arp && '—'}
            </div>
          </td>
        )}

        {visibleColumns.recursosFederais && (
          <td className="py-2.5 px-3 text-xs whitespace-nowrap">
            {item.recursosFederais === 'Sim' ? (
              <Badge tone="sky">Federal</Badge>
            ) : item.recursosFederais === 'Não' ? (
              <Badge tone="slate">Estadual</Badge>
            ) : (
              '—'
            )}
          </td>
        )}

        {visibleColumns.descricaoOb && (
          <td
            className="py-2.5 px-3 text-xs text-slate-600 max-w-[260px] truncate"
            title={item.descricaoOb}
          >
            {item.descricaoOb || '—'}
          </td>
        )}

        {visibleColumns.origem && (
          <td className="py-2.5 px-3 text-xs text-slate-600">
            {item.origens.length > 0 ? item.origens.join(' · ') : '—'}
          </td>
        )}

        {visibleColumns.publicar && (
          <td className="py-2.5 px-3 text-center whitespace-nowrap">
            {item.canMarkParaPublicar ? (
              <label className="inline-flex items-center gap-1.5 cursor-pointer select-none text-xs text-slate-700">
                <input
                  type="checkbox"
                  checked={isSelectedPub}
                  onChange={() =>
                    paraPublicarService.toggleItem({
                      documentNumber: docKey,
                      supplierName: summary.supplierName,
                      cnpj: cnpjForPub,
                      value: item.valor,
                      fonteRecurso: item.fonteRecurso,
                      sourceType:
                        item.sourceStage === 'obedece' ||
                        item.sourceStage === 'nao_obedece' ||
                        item.sourceStage === 'publicacao'
                          ? item.sourceStage
                          : 'obedece',
                      sourceLabel: item.origens[0] || item.sourceStage,
                      status: item.status,
                      date: item.dateDisplay,
                    })
                  }
                  className="w-4 h-4 rounded border-slate-300 text-slate-900 focus:ring-slate-500 cursor-pointer"
                />
                <span>{isSelectedPub ? 'Sim' : 'Publicar'}</span>
              </label>
            ) : (
              <span className="text-slate-300">—</span>
            )}
          </td>
        )}

        <td className="py-2.5 px-3 text-right whitespace-nowrap">
          <button
            type="button"
            onClick={() => setRawInspectionItem(item)}
            className="inline-flex items-center gap-1 text-xs text-slate-600 hover:text-slate-900 px-2 py-1 rounded border border-slate-200 hover:bg-slate-100 transition cursor-pointer"
            title="Ver dados brutos das planilhas de origem"
          >
            <Code2 className="w-3.5 h-3.5" />
            <span>Ver dados brutos</span>
          </button>
        </td>
      </tr>
    );
  };

  const renderTableHeader = () => (
    <thead className={DATA_TABLE_CLASSES.thead}>
      <tr>
        <th className="py-3 px-3 text-left text-xs font-semibold text-slate-600 whitespace-nowrap">
          Data
        </th>
        <th className="py-3 px-3 text-left text-xs font-semibold text-slate-600 whitespace-nowrap">
          Documento (NL / PP / OB)
        </th>
        <th className="py-3 px-3 text-left text-xs font-semibold text-slate-600 whitespace-nowrap">
          Situação
        </th>
        <th className="py-3 px-3 text-right text-xs font-semibold text-slate-600 whitespace-nowrap">
          Valor
        </th>
        {visibleColumns.competencia && (
          <th className="py-3 px-3 text-left text-xs font-semibold text-slate-600 whitespace-nowrap">
            Competência
          </th>
        )}
        {visibleColumns.processoSei && (
          <th className="py-3 px-3 text-left text-xs font-semibold text-slate-600 whitespace-nowrap">
            Processo SEI
          </th>
        )}
        {visibleColumns.ce && (
          <th className="py-3 px-3 text-left text-xs font-semibold text-slate-600 whitespace-nowrap">
            CE
          </th>
        )}
        {visibleColumns.nf && (
          <th className="py-3 px-3 text-left text-xs font-semibold text-slate-600 whitespace-nowrap">
            NF
          </th>
        )}
        {visibleColumns.notaEmpenho && (
          <th className="py-3 px-3 text-left text-xs font-semibold text-slate-600 whitespace-nowrap">
            Nota de empenho
          </th>
        )}
        {visibleColumns.fonte && (
          <th className="py-3 px-3 text-left text-xs font-semibold text-slate-600 whitespace-nowrap">
            Fonte
          </th>
        )}
        {visibleColumns.categorizacao && (
          <th className="py-3 px-3 text-left text-xs font-semibold text-slate-600 whitespace-nowrap">
            Categorização
          </th>
        )}
        {visibleColumns.idJustificativa && (
          <th className="py-3 px-3 text-left text-xs font-semibold text-slate-600 whitespace-nowrap">
            Id. justificativa
          </th>
        )}
        {visibleColumns.dataAceite && (
          <th className="py-3 px-3 text-left text-xs font-semibold text-slate-600 whitespace-nowrap">
            Data aceite
          </th>
        )}
        {visibleColumns.dataVencimento && (
          <th className="py-3 px-3 text-left text-xs font-semibold text-slate-600 whitespace-nowrap">
            Data vencimento
          </th>
        )}
        {visibleColumns.contratoArp && (
          <th className="py-3 px-3 text-left text-xs font-semibold text-slate-600 whitespace-nowrap">
            Contrato / ARP
          </th>
        )}
        {visibleColumns.recursosFederais && (
          <th className="py-3 px-3 text-left text-xs font-semibold text-slate-600 whitespace-nowrap">
            Origem Recurso
          </th>
        )}
        {visibleColumns.descricaoOb && (
          <th className="py-3 px-3 text-left text-xs font-semibold text-slate-600 whitespace-nowrap">
            Descrição (SIGEF)
          </th>
        )}
        {visibleColumns.origem && (
          <th className="py-3 px-3 text-left text-xs font-semibold text-slate-600 whitespace-nowrap">
            Origem
          </th>
        )}
        {visibleColumns.publicar && (
          <th className="py-3 px-3 text-center text-xs font-semibold text-slate-600 whitespace-nowrap">
            Publicar
          </th>
        )}
        <th className="py-3 px-3 text-right text-xs font-semibold text-slate-600 whitespace-nowrap">
          Detalhes
        </th>
      </tr>
    </thead>
  );

  return (
    <div
      className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-[1px] flex items-center justify-center p-2 sm:p-4"
      onClick={onClose}
    >
      <div
        className="bg-slate-50 w-full max-w-[1320px] max-h-[94vh] rounded-xl border border-slate-200 shadow-2xl flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
      >
        {/* Cabeçalho neutro */}
        <header className="bg-white border-b border-slate-200 px-5 py-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3 shrink-0">
          <div className="min-w-0">
            <p className="text-xs text-slate-500">Extrato do fornecedor</p>
            <div className="flex items-center gap-2 flex-wrap">
              <h2 className="text-lg font-semibold text-slate-900 truncate" title={summary.supplierName}>
                {summary.supplierName}
              </h2>
              {histRow.isInstitutional && <Badge tone="violet">Repasse institucional</Badge>}
            </div>
            <div className="flex flex-wrap items-center gap-x-3 gap-y-1 mt-0.5 text-xs text-slate-600">
              <span className="font-mono">{formattedCnpj}</span>
              <span className="text-slate-300">·</span>
              <span>{histRow.categoryName}</span>
              {isRecurring && (
                <>
                  <span className="text-slate-300">·</span>
                  <span className="inline-flex items-center gap-1.5 text-slate-700">
                    <span className="w-2 h-2 rounded-full bg-emerald-500" />
                    Fornecedor recorrente
                  </span>
                </>
              )}
            </div>
            {sourcesFreshness.formattedLine && (
              <div className="mt-1 flex flex-wrap items-center gap-2 text-xs text-slate-500">
                <span>{sourcesFreshness.formattedLine}</span>
                {sourcesFreshness.hasStaleSource && (
                  <Badge tone="amber">dados desatualizados</Badge>
                )}
              </div>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            {onOpenConsultaObs && (
              <UiButton
                variant="secondary"
                size="sm"
                onClick={() => {
                  onOpenConsultaObs({
                    cnpj: formattedCnpj && formattedCnpj !== 'N/I' ? formattedCnpj : undefined,
                    supplierName: summary.supplierName,
                  });
                  onClose();
                }}
                title="Abrir Consulta de OBs filtrada por este fornecedor"
              >
                <Search className="w-3.5 h-3.5" />
                <span>Ver OBs</span>
              </UiButton>
            )}
            <UiButton
              variant="secondary"
              size="sm"
              onClick={() => void exportCompanyAuditToExcel(summary)}
            >
              <Download className="w-3.5 h-3.5" />
              <span>Exportar Excel</span>
            </UiButton>
            <UiButton
              variant="secondary"
              size="sm"
              onClick={() => void exportCompanyAuditToPdf(baseSummary, activePeriodSelection)}
            >
              <Printer className="w-3.5 h-3.5" />
              <span>Exportar PDF</span>
            </UiButton>
            <button
              type="button"
              onClick={onClose}
              className="p-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-100 text-slate-600 hover:text-slate-900 transition-colors cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600/40"
              aria-label="Fechar extrato"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        </header>

        {/* Barra de navegação (3 abas) + seletor de período */}
        <div className="bg-white border-b border-slate-200 px-5 py-2.5 flex flex-col md:flex-row md:items-center justify-between gap-3 shrink-0">
          <nav className="flex flex-wrap items-center gap-1.5" aria-label="Seções do extrato">
            {(
              [
                { id: 'resumo', label: 'Resumo' },
                { id: 'documentos', label: 'Documentos', count: visiblePeriodDossierItems.length },
                { id: 'historico', label: 'Histórico e meta' },
              ] as Array<{ id: ModalTab; label: string; count?: number }>
            ).map((tab) => {
              const active = activeTab === tab.id;
              return (
                <button
                  key={tab.id}
                  type="button"
                  onClick={() => setActiveTab(tab.id)}
                  className={`px-3.5 py-1.5 rounded-lg text-xs font-semibold transition-colors inline-flex items-center gap-2 cursor-pointer ${
                    active
                      ? 'bg-emerald-700 text-white shadow-2xs'
                      : 'text-slate-600 hover:text-slate-900 hover:bg-slate-100'
                  }`}
                >
                  <span>{tab.label}</span>
                  {tab.count !== undefined && (
                    <span
                      className={`px-1.5 py-0.5 rounded-md text-xs tabular-nums leading-none ${
                        active
                          ? 'bg-emerald-800 text-emerald-50'
                          : 'bg-slate-100 text-slate-700'
                      }`}
                    >
                      {tab.count}
                    </span>
                  )}
                </button>
              );
            })}
          </nav>

          {activeTab !== 'historico' && (
            <div className="flex flex-wrap items-center gap-2">
              <span className="text-xs text-slate-500">Período:</span>
              <div className="inline-flex rounded-lg border border-slate-200 bg-slate-50 p-0.5">
                {(
                  [
                    { id: 'completo', label: 'Completo' },
                    { id: 'anual', label: 'Anual' },
                    { id: 'mensal', label: 'Mensal' },
                  ] as Array<{ id: AuditPeriodMode; label: string }>
                ).map((opt) => (
                  <button
                    key={opt.id}
                    type="button"
                    onClick={() => setPeriodMode(opt.id)}
                    className={`px-2.5 py-1 rounded-md text-xs font-medium transition cursor-pointer ${
                      periodMode === opt.id
                        ? 'bg-white text-slate-900 shadow-2xs border border-slate-200'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    {opt.label}
                  </button>
                ))}
              </div>

              {periodMode === 'anual' && (
                <select
                  value={selectedYear}
                  onChange={(e) => setSelectedYear(e.target.value)}
                  className="text-xs border border-slate-200 rounded-lg px-2.5 py-1.5 bg-white text-slate-800"
                >
                  {availableYears.map((y) => (
                    <option key={y} value={y}>
                      {y}
                    </option>
                  ))}
                </select>
              )}

              {periodMode === 'mensal' && availableMonths.length > 0 && (
                <select
                  value={selectedMonth}
                  onChange={(e) => setSelectedMonth(e.target.value)}
                  className="text-xs border border-slate-200 rounded-lg px-2.5 py-1.5 bg-white text-slate-800"
                >
                  {availableMonths.map((m) => (
                    <option key={m.key} value={m.key}>
                      {m.label}
                    </option>
                  ))}
                </select>
              )}
            </div>
          )}
        </div>

        {/* Conteúdo da aba ativa */}
        <div className="flex-1 overflow-y-auto p-5 space-y-5">
          {/* ============================================================== */}
          {/* ABA 1: RESUMO                                                   */}
          {/* ============================================================== */}
          {activeTab === 'resumo' && (
            <div className="space-y-4">
              {sourceSituacaoFiltro && (
                <InlineAlert
                  tipo="info"
                  action={
                    <UiButton
                      variant="secondary"
                      size="sm"
                      onClick={() => setSourceSituacaoFiltro(undefined)}
                    >
                      Usar visão padrão
                    </UiButton>
                  }
                >
                  Aberto de Pagamentos por Fonte com o filtro{' '}
                  <strong className="font-semibold text-slate-900">
                    {PAGAMENTOS_FONTE_SITUACAO_OPTIONS.find((o) => o.value === sourceSituacaoFiltro)
                      ?.label || sourceSituacaoFiltro}
                  </strong>
                  {sourceSituacaoFiltro === 'somente_pp_confirmada'
                    ? ' (excluindo PPNC e CBNC do total pago).'
                    : sourceSituacaoFiltro === 'pago_e_em_andamento'
                    ? ' (somando pago + em andamento).'
                    : '.'}
                </InlineAlert>
              )}

              {/* 3 cartões de resumo com cores semânticas */}
              <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
                {/* Card 1: Em andamento */}
                <KpiCard
                  label={`Em andamento · ${pluralize(activeInProgressCount, 'registro', 'registros')}`}
                  value={formatBRL(summary.totalConsolidatedValue)}
                  tone="emerald"
                  icon={<Clock className="w-4 h-4" />}
                  support={
                    <div className="space-y-1">
                      <p>
                        AO {formatBRL(summary.ppProntasAOValue)} · Obedece{' '}
                        {formatBRL(summary.liqObedeceValue)} · Não obedece{' '}
                        {formatBRL(summary.liqNaoObedeceValue)}
                      </p>
                      {((summary.outrasObsEmTransitoValue || 0) > 0 ||
                        (summary.aPagarSemObValue || 0) > 0) && (
                        <p
                          className="text-[11px] text-slate-500 cursor-help"
                          title={`Outras OBs em trânsito incluídas: ${OUTRAS_OBS_EM_TRANSITO_SIGLAS.join(', ')}`}
                        >
                          Fora do total: outras OBs em trânsito{' '}
                          {formatBRL(summary.outrasObsEmTransitoValue || 0)} · A pagar, sem OB{' '}
                          {formatBRL(summary.aPagarSemObValue || 0)}
                        </p>
                      )}
                    </div>
                  }
                />

                {/* Card 2: Pago no período */}
                {(() => {
                  const excludeAguardando = sourceSituacaoFiltro === 'somente_pp_confirmada';
                  const displayedPago = excludeAguardando
                    ? Math.max(
                        0,
                        paymentsBreakdown.totalPago - (paymentsBreakdown.pagoAguardandoPpTotal || 0)
                      )
                    : sourceSituacaoFiltro === 'pago_e_em_andamento'
                    ? paymentsBreakdown.totalPago +
                      (summary.ppProntasAOValue || 0) +
                      (summary.outrasObsEmTransitoValue || 0)
                    : paymentsBreakdown.totalPago;
                  const displayedOrdersCount = excludeAguardando
                    ? Math.max(
                        0,
                        confirmedOrdersCount - (paymentsBreakdown.pagoAguardandoPpCount || 0)
                      )
                    : confirmedOrdersCount;

                  const labelBase =
                    sourceSituacaoFiltro === 'somente_pp_confirmada'
                      ? 'Pago (somente PP confirmada)'
                      : sourceSituacaoFiltro === 'pago_e_em_andamento'
                      ? 'Pago + PPs em andamento'
                      : 'Pago no período';

                  return (
                    <KpiCard
                      label={`${labelBase} · ${activePeriodSelection.label}`}
                      value={formatBRL(displayedPago)}
                      tone="teal"
                      icon={<CheckCircle2 className="w-4 h-4" />}
                      support={
                        <div className="space-y-1">
                          <p>
                            {displayedOrdersCount === 0
                              ? 'Nenhum pagamento confirmado no período'
                              : pluralize(
                                  displayedOrdersCount,
                                  'pagamento confirmado',
                                  'pagamentos confirmados'
                                )}
                          </p>
                          {!excludeAguardando && (paymentsBreakdown.pagoAguardandoPpCount || 0) > 0 && (
                            <p className="text-violet-800">
                              inclui {formatBRL(paymentsBreakdown.pagoAguardandoPpTotal || 0)} (
                              {pluralize(
                                paymentsBreakdown.pagoAguardandoPpCount || 0,
                                'PP',
                                'PPs'
                              )}
                              ) aguardando confirmação da PP
                            </p>
                          )}
                          {(paymentsBreakdown.semDataCount || 0) > 0 && (
                            <p className="text-amber-700">
                              Sem data:{' '}
                              {pluralize(
                                paymentsBreakdown.semDataCount || 0,
                                'registro',
                                'registros'
                              )}{' '}
                              ({formatBRL(paymentsBreakdown.semDataTotal || 0)})
                            </p>
                          )}
                        </div>
                      }
                    />
                  );
                })()}

                {/* Card 3: Meta do mês */}
                <KpiCard
                  label={`Meta do mês (${currentMonthMeta.shortLabel})`}
                  value={histRow.metaMensal !== null ? formatBRL(histRow.metaMensal) : 'Sem meta'}
                  tone={getMetaStatusTone(histRow.statusMeta)}
                  icon={<Target className="w-4 h-4" />}
                  support={
                    <div className="space-y-1">
                      <StatusDot
                        tone={getMetaStatusTone(histRow.statusMeta)}
                        label={histRow.statusMetaLabel}
                      />
                      <p>
                        Pago no mês:{' '}
                        <span className="font-semibold text-slate-800">
                          {formatBRL(histRow.valorMesAtual)}
                        </span>
                        {histRow.faltaMeta !== null && (
                          <>
                            {' '}
                            · Falta:{' '}
                            <span className="font-semibold text-slate-800">
                              {formatBRL(histRow.faltaMeta)}
                            </span>
                          </>
                        )}
                      </p>
                      <p className="text-slate-500">
                        {histRow.metaOrigin === 'definida'
                          ? 'Meta definida'
                          : histRow.metaOrigin === 'sugerida'
                          ? `Sugerida: média dos últimos ${pluralize(
                              histRow.suggestedBaseMonthsCount,
                              'mês',
                              'meses'
                            )}`
                          : 'Sem meta definida'}
                        {histRow.isCurrentMonthRef && histRow.esperadoAteHoje !== null && (
                          <> · Esperado até hoje: {formatBRL(histRow.esperadoAteHoje)}</>
                        )}
                      </p>
                    </div>
                  }
                />
              </div>

              {/* Aviso de reimportação quando planilhas de liquidação antigas não têm CE/Competência */}
              {dossier.needsReimportForCeOrComp && (
                <InlineAlert tipo="aviso">
                  Reimporte as planilhas de liquidação para trazer CE e competência.
                </InlineAlert>
              )}

              {/* Contratos e ARPs identificados nas OBs detalhadas (SIGEF) */}
              {supplierContracts.length > 0 && (
                <div className="bg-white border border-slate-200 rounded-xl shadow-2xs overflow-hidden">
                  <div className="px-4 py-3 border-b border-slate-100 flex items-center justify-between gap-2">
                    <div className="flex items-center gap-2">
                      <FileText className="w-4 h-4 text-teal-700" />
                      <h4 className="text-xs font-semibold text-slate-800">
                        Contratos e ARPs identificados (SIGEF)
                      </h4>
                      <Badge tone="teal">{supplierContracts.length}</Badge>
                    </div>
                    <span className="text-[11px] text-slate-500">
                      Clique para filtrar os documentos
                    </span>
                  </div>
                  <div className="divide-y divide-slate-100">
                    {supplierContracts.slice(0, 8).map((c) => (
                      <div
                        key={c.key}
                        className="px-4 py-2.5 flex flex-col sm:flex-row sm:items-center justify-between gap-2 text-xs hover:bg-slate-50/70"
                      >
                        <div className="flex flex-wrap items-center gap-2 min-w-0">
                          <Badge tone={c.tipo === 'Contrato' ? 'sky' : 'violet'}>
                            {c.tipo} {c.numero}
                          </Badge>
                          {c.vigenciaAte && (
                            <Badge tone={c.isVencido ? 'rose' : 'slate'}>
                              Vigência: {c.vigenciaAte}
                              {c.isVencido ? ' (vencida)' : ''}
                            </Badge>
                          )}
                          <span className="text-slate-500 tabular-nums">
                            {pluralize(c.obCount, 'OB', 'OBs')}
                          </span>
                        </div>
                        <div className="flex items-center gap-3 self-end sm:self-center">
                          <span className="font-semibold text-slate-900 tabular-nums">
                            {formatBRL(c.totalValor)}
                          </span>
                          <UiButton
                            variant="secondary"
                            size="sm"
                            onClick={() => {
                              setDocSearch(c.numero);
                              setActiveTab('documentos');
                            }}
                          >
                            Ver docs
                          </UiButton>
                        </div>
                      </div>
                    ))}
                  </div>
                </div>
              )}

              {/* Linha única recolhida: Observações sobre os dados */}
              {observations.count > 0 && (
                <div className="bg-white border border-slate-200 rounded-xl shadow-2xs">
                  <button
                    type="button"
                    onClick={() => setObsExpanded((v) => !v)}
                    className="w-full px-4 py-3 flex items-center justify-between text-left text-xs font-semibold text-slate-800 hover:bg-slate-50 rounded-xl transition-colors cursor-pointer"
                  >
                    <span className="inline-flex items-center gap-2">
                      <span>Observações sobre os dados</span>
                      <Badge tone="slate">{observations.count}</Badge>
                    </span>
                    {obsExpanded ? (
                      <ChevronUp className="w-4 h-4 text-slate-400" />
                    ) : (
                      <ChevronDown className="w-4 h-4 text-slate-400" />
                    )}
                  </button>

                  {obsExpanded && (
                    <div className="border-t border-slate-100 divide-y divide-slate-100">
                      {observations.entries.map((obs) => (
                        <div
                          key={obs.key}
                          className="px-4 py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2 text-xs"
                        >
                          <div className="text-slate-700">
                            <span
                              className={
                                obs.tooltip ? 'underline decoration-dotted cursor-help' : ''
                              }
                              title={obs.tooltip}
                            >
                              {obs.label}
                            </span>
                            {obs.detail && (
                              <span className="block text-xs text-slate-500 mt-0.5">
                                {obs.detail}
                              </span>
                            )}
                          </div>

                          {obs.filterKey && (
                            <UiButton
                              variant="secondary"
                              size="sm"
                              onClick={() => openDocumentsWithObservation(obs.filterKey!)}
                              className="self-start sm:self-auto"
                            >
                              Filtrar
                            </UiButton>
                          )}
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              )}
            </div>
          )}

          {/* ============================================================== */}
          {/* ABA 2: DOCUMENTOS                                               */}
          {/* ============================================================== */}
          {activeTab === 'documentos' && (
            <div className="space-y-4">
              {dossier.needsReimportForCeOrComp && (
                <InlineAlert tipo="aviso">
                  Reimporte as planilhas de liquidação para trazer CE e competência.
                </InlineAlert>
              )}

              {/* Barra de filtros e controles */}
              <div className="bg-white border border-slate-200 rounded-lg p-3.5 space-y-3">
                <div className="flex flex-col lg:flex-row lg:items-center gap-2.5">
                  <div className="relative flex-1 min-w-[220px]">
                    <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                    <input
                      type="text"
                      value={docSearch}
                      onChange={(e) => setDocSearch(e.target.value)}
                      placeholder="Buscar por NL, PP, OB, CE, NF, processo SEI, contrato, ARP ou descrição..."
                      className="w-full pl-9 pr-3 py-1.5 text-xs border border-slate-200 rounded-lg bg-white text-slate-800 placeholder:text-slate-400 focus:outline-none focus:border-slate-400"
                    />
                  </div>

                  <div className="flex flex-wrap items-center gap-2">
                    <select
                      value={docFilterStatus}
                      onChange={(e) => setDocFilterStatus(e.target.value)}
                      className="text-xs border border-slate-200 rounded-lg px-2.5 py-1.5 bg-white text-slate-700"
                    >
                      <option value="all">Todas as situações</option>
                      {docFilterOptions.hasAguardandoPp && (
                        <option value="__aguardando_pp__">Aguardando confirmação da PP</option>
                      )}
                      {docFilterOptions.hasProblemaBanco && (
                        <option value="__problema_banco__">Com problema no banco (RJ)</option>
                      )}
                      {docFilterOptions.statuses.map((s) => (
                        <option key={s} value={s}>
                          {s}
                        </option>
                      ))}
                    </select>

                    {docFilterOptions.competencias.length > 0 && (
                      <select
                        value={docFilterComp}
                        onChange={(e) => setDocFilterComp(e.target.value)}
                        className="text-xs border border-slate-200 rounded-lg px-2.5 py-1.5 bg-white text-slate-700"
                      >
                        <option value="all">Todas as competências</option>
                        {docFilterOptions.competencias.map((c) => (
                          <option key={c} value={c}>
                            {c}
                          </option>
                        ))}
                      </select>
                    )}

                    {docFilterOptions.processos.length > 0 && (
                      <select
                        value={docFilterProc}
                        onChange={(e) => setDocFilterProc(e.target.value)}
                        className="text-xs border border-slate-200 rounded-lg px-2.5 py-1.5 bg-white text-slate-700 max-w-[200px]"
                      >
                        <option value="all">Todos os processos SEI</option>
                        {docFilterOptions.processos.map((p) => (
                          <option key={p} value={p}>
                            {p}
                          </option>
                        ))}
                      </select>
                    )}

                    {docFilterOptions.ces.length > 0 && (
                      <select
                        value={docFilterCe}
                        onChange={(e) => setDocFilterCe(e.target.value)}
                        className="text-xs border border-slate-200 rounded-lg px-2.5 py-1.5 bg-white text-slate-700 max-w-[180px]"
                      >
                        <option value="all">Todas as CEs</option>
                        {docFilterOptions.ces.map((ce) => (
                          <option key={ce} value={ce}>
                            {ce}
                          </option>
                        ))}
                      </select>
                    )}

                    <select
                      value={docObsFilter}
                      onChange={(e) => setDocObsFilter(e.target.value as ObsFilterKey)}
                      className="text-xs border border-slate-200 rounded-lg px-2.5 py-1.5 bg-white text-slate-700"
                    >
                      <option value="all">Todas as observações</option>
                      <option value="aguardando_pp">Aguardando confirmação da PP (PPNC/CBNC)</option>
                      <option value="ppnc_antigas">Aguardando confirmação &gt; 15 dias / sem data</option>
                      <option value="problema_banco">Com problema no banco (RJ)</option>
                      <option value="stale_nl">Fila desatualizada (NL com PP)</option>
                      <option value="sem_ne">Sem nota de empenho</option>
                      <option value="ao_incompleta">PP incompleta</option>
                      <option value="sem_nl">Sem NL</option>
                      <option value="por_nome">Identificado pelo nome</option>
                      <option value="sem_ce">Sem CE</option>
                    </select>
                  </div>
                </div>

                <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-100">
                  <div className="flex flex-wrap items-center gap-3 text-xs text-slate-600">
                    <span>
                      <strong className="font-semibold text-slate-900">
                        {pluralize(filteredDossierItems.length, 'documento', 'documentos')}
                      </strong>{' '}
                      · Soma exibida:{' '}
                      <strong className="font-semibold text-slate-900 tabular-nums">
                        {formatBRL(filteredDossierSubtotal)}
                      </strong>
                    </span>
                    {encerradasCount > 0 && (
                      <label className="inline-flex items-center gap-1.5 text-xs text-slate-600 cursor-pointer select-none">
                        <input
                          type="checkbox"
                          checked={showEncerradas}
                          onChange={(e) => setShowEncerradas(e.target.checked)}
                          className="w-3.5 h-3.5 rounded border-slate-300 text-slate-900 cursor-pointer"
                        />
                        <span>Mostrar encerradas ({encerradasCount})</span>
                      </label>
                    )}
                    {hasActiveDocFilters && (
                      <button
                        type="button"
                        onClick={clearDocFilters}
                        className="text-xs text-slate-600 hover:text-slate-900 underline cursor-pointer"
                      >
                        Limpar filtros
                      </button>
                    )}
                  </div>

                  <div className="flex flex-wrap items-center gap-2">
                    <div className="inline-flex rounded-lg border border-slate-200 bg-slate-50 p-0.5 text-xs">
                      {(
                        [
                          { id: 'none', label: 'Lista' },
                          { id: 'ob', label: 'Por OB' },
                          { id: 'ce', label: 'Por CE' },
                          { id: 'processo', label: 'Por processo SEI' },
                        ] as Array<{ id: 'none' | 'ob' | 'ce' | 'processo'; label: string }>
                      ).map((g) => (
                        <button
                          key={g.id}
                          type="button"
                          onClick={() => setDocGroupBy(g.id)}
                          className={`px-2.5 py-1 rounded-md font-medium transition cursor-pointer ${
                            docGroupBy === g.id
                              ? 'bg-white text-slate-900 border border-slate-200'
                              : 'text-slate-600 hover:text-slate-900'
                          }`}
                        >
                          {g.label}
                        </button>
                      ))}
                    </div>

                    <button
                      type="button"
                      onClick={() => setShowMoreCols((v) => !v)}
                      className={`inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg border text-xs font-medium transition-colors cursor-pointer ${
                        showMoreCols
                          ? 'bg-emerald-700 text-white border-emerald-700'
                          : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
                      }`}
                    >
                      <Columns className="w-3.5 h-3.5" />
                      <span>{showMoreCols ? 'Menos colunas' : 'Mais colunas'}</span>
                    </button>

                    <UiButton
                      variant="secondary"
                      size="sm"
                      onClick={() => void exportDossierToExcel(dossier, filteredDossierItems)}
                    >
                      <Download className="w-3.5 h-3.5" />
                      <span>Exportar Excel</span>
                    </UiButton>
                  </div>
                </div>
              </div>

              {/* Tabela única de documentos */}
              {filteredDossierItems.length === 0 ? (
                <EmptyState
                  icon={<FileText className="w-6 h-6" />}
                  title="Nenhum documento encontrado"
                  description="Ajuste ou limpe os filtros acima para visualizar os documentos deste fornecedor."
                />
              ) : docGroupBy === 'none' ? (
                <div className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-2xs">
                  <div className={DATA_TABLE_CLASSES.container}>
                    <table className={DATA_TABLE_CLASSES.table}>
                      {renderTableHeader()}
                      <tbody className={DATA_TABLE_CLASSES.tbody}>
                        {paginatedDossierItems.map((it) => renderDocRow(it))}
                      </tbody>
                    </table>
                  </div>

                  {totalDocPages > 1 && (
                    <div className="px-4 py-2.5 bg-slate-50 border-t border-slate-200 flex items-center justify-between text-xs text-slate-600">
                      <span>
                        Página {docPage} de {totalDocPages}
                      </span>
                      <div className="flex items-center gap-1.5">
                        <button
                          type="button"
                          disabled={docPage <= 1}
                          onClick={() => setDocPage((p) => Math.max(1, p - 1))}
                          className="p-1.5 rounded border border-slate-200 bg-white disabled:opacity-40 cursor-pointer"
                        >
                          <ChevronLeft className="w-4 h-4" />
                        </button>
                        <button
                          type="button"
                          disabled={docPage >= totalDocPages}
                          onClick={() => setDocPage((p) => Math.min(totalDocPages, p + 1))}
                          className="p-1.5 rounded border border-slate-200 bg-white disabled:opacity-40 cursor-pointer"
                        >
                          <ChevronRight className="w-4 h-4" />
                        </button>
                      </div>
                    </div>
                  )}
                </div>
              ) : (
                <div className="space-y-3">
                  {groupedDossier.map((group) => (
                    <div
                      key={group.groupKey}
                      className="bg-white border border-slate-200 rounded-lg overflow-hidden"
                    >
                      <div className="px-4 py-2.5 bg-slate-50 border-b border-slate-200 flex items-center justify-between text-xs">
                        <div className="font-semibold text-slate-800">
                          {group.groupLabel}{' '}
                          <span className="font-normal text-slate-500">
                            ({pluralize(group.itemsCount, 'documento', 'documentos')})
                          </span>
                        </div>
                        <div className="font-semibold text-slate-900 tabular-nums">
                          {formatBRL(group.totalValue)}
                        </div>
                      </div>
                      <div className="overflow-x-auto">
                        <table className="w-full border-collapse">
                          {renderTableHeader()}
                          <tbody>{group.items.map((it) => renderDocRow(it))}</tbody>
                        </table>
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}

          {/* ============================================================== */}
          {/* ABA 3: HISTÓRICO E META                                         */}
          {/* ============================================================== */}
          {activeTab === 'historico' && (
            <div className="space-y-4">
              {/* Controles de cálculo */}
              <div className="bg-white border border-slate-200 rounded-lg p-3.5 flex flex-wrap items-center justify-between gap-3">
                <div className="flex flex-wrap items-center gap-3 text-xs">
                  <div className="flex items-center gap-1.5">
                    <span className="text-slate-500">Base:</span>
                    <div className="inline-flex rounded-lg border border-slate-200 bg-slate-50 p-0.5">
                      <button
                        type="button"
                        onClick={() => setHistoryPaymentBasis('pago_confirmado')}
                        className={`px-2.5 py-1 rounded-md font-medium transition cursor-pointer ${
                          historyPaymentBasis === 'pago_confirmado'
                            ? 'bg-white text-slate-900 border border-slate-200'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        OBs confirmadas
                      </button>
                      <button
                        type="button"
                        onClick={() => setHistoryPaymentBasis('enviado')}
                        className={`px-2.5 py-1 rounded-md font-medium transition cursor-pointer ${
                          historyPaymentBasis === 'enviado'
                            ? 'bg-white text-slate-900 border border-slate-200'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Todas emitidas
                      </button>
                    </div>
                  </div>

                  <div className="flex items-center gap-1.5">
                    <span className="text-slate-500">Data:</span>
                    <div className="inline-flex rounded-lg border border-slate-200 bg-slate-50 p-0.5">
                      <button
                        type="button"
                        onClick={() => setHistoryDateBasis('pagamento')}
                        className={`px-2.5 py-1 rounded-md font-medium transition cursor-pointer ${
                          historyDateBasis === 'pagamento'
                            ? 'bg-white text-slate-900 border border-slate-200'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Mês de pagamento
                      </button>
                      <button
                        type="button"
                        onClick={() => setHistoryDateBasis('competencia')}
                        className={`px-2.5 py-1 rounded-md font-medium transition cursor-pointer ${
                          historyDateBasis === 'competencia'
                            ? 'bg-white text-slate-900 border border-slate-200'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Competência
                      </button>
                    </div>
                  </div>

                  <div className="flex items-center gap-1.5">
                    <span className="text-slate-500">Contar meses sem pagamento:</span>
                    <div className="inline-flex rounded-lg border border-slate-200 bg-slate-50 p-0.5">
                      <button
                        type="button"
                        onClick={() => setCountZeroMonths(true)}
                        className={`px-2.5 py-1 rounded-md font-medium transition cursor-pointer ${
                          countZeroMonths
                            ? 'bg-white text-slate-900 border border-slate-200'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Sim
                      </button>
                      <button
                        type="button"
                        onClick={() => setCountZeroMonths(false)}
                        className={`px-2.5 py-1 rounded-md font-medium transition cursor-pointer ${
                          !countZeroMonths
                            ? 'bg-white text-slate-900 border border-slate-200'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Não
                      </button>
                    </div>
                  </div>
                </div>

                {userIsAdmin && (
                  <div className="flex flex-wrap items-center gap-2">
                    {!histRow.isInstitutional &&
                      histRow.metaOrigin !== 'definida' &&
                      histRow.suggestedMeta !== null &&
                      histRow.suggestedMeta > 0 && (
                        <UiButton variant="primary" size="sm" onClick={handleAcceptSuggestedMeta}>
                          <Check className="w-3.5 h-3.5" />
                          <span>Aceitar sugestão</span>
                        </UiButton>
                      )}
                    <UiButton variant="secondary" size="sm" onClick={startEditMeta}>
                      <Edit3 className="w-3.5 h-3.5" />
                      <span>
                        {histRow.isInstitutional && !histRow.hasManualMeta
                          ? 'Definir meta manual'
                          : 'Editar meta e categoria'}
                      </span>
                    </UiButton>
                  </div>
                )}
              </div>

              {/* Formulário inline de edição (somente Admin) */}
              {userIsAdmin && isEditingMeta && (
                <div className="bg-white border border-emerald-200 rounded-xl p-4 space-y-3 shadow-2xs">
                  <div className="flex items-center justify-between">
                    <h3 className="text-sm font-semibold text-slate-900">
                      Definir meta mensal e categoria
                    </h3>
                    <button
                      type="button"
                      onClick={() => setIsEditingMeta(false)}
                      className="text-slate-400 hover:text-slate-700 cursor-pointer"
                      aria-label="Fechar edição de meta"
                    >
                      <X className="w-4 h-4" />
                    </button>
                  </div>

                  <div className="grid grid-cols-1 sm:grid-cols-3 gap-3 items-end">
                    <div>
                      <label className="block text-xs font-medium text-slate-700 mb-1">
                        Meta mensal (R$)
                      </label>
                      <input
                        type="text"
                        disabled={editMetaSemMeta}
                        value={editMetaVal}
                        onChange={(e) => setEditMetaVal(e.target.value)}
                        placeholder="Ex.: 150.000,00"
                        className="w-full px-3 py-1.5 text-xs border border-slate-200 rounded-lg bg-white text-slate-900 disabled:bg-slate-100 disabled:text-slate-400 tabular-nums focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600"
                      />
                    </div>

                    <div>
                      <label className="block text-xs font-medium text-slate-700 mb-1">
                        Categoria
                      </label>
                      <select
                        value={editCategoryId}
                        onChange={(e) => setEditCategoryId(e.target.value)}
                        className="w-full px-3 py-1.5 text-xs border border-slate-200 rounded-lg bg-white text-slate-900 focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600"
                      >
                        {categories.map((cat) => (
                          <option key={cat.id} value={cat.id}>
                            {cat.name}
                          </option>
                        ))}
                      </select>
                    </div>

                    <div className="flex items-center h-8">
                      <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer select-none">
                        <input
                          type="checkbox"
                          checked={editMetaSemMeta}
                          onChange={(e) => setEditMetaSemMeta(e.target.checked)}
                          className="w-4 h-4 rounded border-slate-300 text-emerald-700 focus:ring-emerald-600"
                        />
                        <span>Sem meta</span>
                      </label>
                    </div>
                  </div>

                  <div className="flex flex-wrap items-center justify-between gap-2 pt-2 border-t border-slate-100">
                    <div>
                      {histRow.isManualOverride && (
                        <button
                          type="button"
                          onClick={handleRevertToSuggested}
                          className="inline-flex items-center gap-1.5 text-xs text-slate-600 hover:text-slate-900 cursor-pointer"
                        >
                          <RotateCcw className="w-3.5 h-3.5" />
                          <span>Voltar à sugestão</span>
                        </button>
                      )}
                    </div>
                    <div className="flex items-center gap-2">
                      <UiButton
                        variant="secondary"
                        size="sm"
                        onClick={() => setIsEditingMeta(false)}
                      >
                        Cancelar
                      </UiButton>
                      <UiButton variant="primary" size="sm" onClick={handleSaveMetaAndCategory}>
                        Salvar
                      </UiButton>
                    </div>
                  </div>
                </div>
              )}

              {/* 4 cards de resumo da meta */}
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
                <KpiCard
                  label="Meta mensal"
                  value={
                    histRow.metaMensal !== null
                      ? formatBRL(histRow.metaMensal)
                      : histRow.isInstitutional
                      ? 'Sem meta'
                      : 'Sem meta'
                  }
                  tone={histRow.isInstitutional && !histRow.hasManualMeta ? 'violet' : 'slate'}
                  icon={<Target className="w-4 h-4" />}
                  support={
                    histRow.isInstitutional && !histRow.hasManualMeta
                      ? 'Sem meta (repasse institucional)'
                      : histRow.metaOrigin === 'definida'
                      ? 'Definida'
                      : histRow.metaOrigin === 'sugerida'
                      ? `Sugerida: média dos últimos ${pluralize(
                          histRow.suggestedBaseMonthsCount,
                          'mês',
                          'meses'
                        )}`
                      : 'Sem histórico fechado para sugerir'
                  }
                />

                <KpiCard
                  label={`Pago em ${currentMonthMeta.shortLabel}`}
                  value={formatBRL(histRow.valorMesAtual)}
                  tone="teal"
                  icon={<CheckCircle2 className="w-4 h-4" />}
                  support={
                    histRow.percentualAtingido !== null
                      ? `${histRow.percentualAtingido.toFixed(1).replace('.', ',')}% da meta`
                      : 'Sem meta definida'
                  }
                />

                <KpiCard
                  label="Situação no mês"
                  value={
                    <span className="text-lg font-semibold text-slate-900">
                      <StatusDot
                        tone={getMetaStatusTone(histRow.statusMeta)}
                        label={histRow.statusMetaLabel}
                        className="text-base font-semibold text-slate-900"
                      />
                    </span>
                  }
                  tone={getMetaStatusTone(histRow.statusMeta)}
                  support={
                    <>
                      {histRow.faltaMeta !== null ? `Falta ${formatBRL(histRow.faltaMeta)}` : '—'}
                      {histRow.isCurrentMonthRef && histRow.esperadoAteHoje !== null
                        ? ` · Esperado até hoje: ${formatBRL(histRow.esperadoAteHoje)}`
                        : ''}
                    </>
                  }
                />

                <KpiCard
                  label="Média 6 meses fechados"
                  value={formatBRL(histRow.media6Meses)}
                  tone="sky"
                  icon={<TrendingUp className="w-4 h-4" />}
                  support={
                    histRow.mediaBaseMesesCount > 0
                      ? `Base: ${pluralize(
                          histRow.mediaBaseMesesCount,
                          'mês fechado',
                          'meses fechados'
                        )}`
                      : 'Sem pagamentos fechados na janela'
                  }
                />
              </div>

              {historyDateBasis === 'competencia' && histRow.unmappedCompetenciaCount > 0 && (
                <InlineAlert tipo="info">
                  {pluralize(histRow.unmappedCompetenciaCount, 'pagamento', 'pagamentos')} (
                  {formatBRL(histRow.unmappedCompetenciaValue)}) sem competência informada não
                  entram na coluna por competência.
                </InlineAlert>
              )}

              {(histRow.semDataCount || 0) > 0 && (
                <InlineAlert tipo="aviso">
                  Sem data:{' '}
                  {pluralize(
                    histRow.semDataCount || 0,
                    'pagamento confirmado',
                    'pagamentos confirmados'
                  )}{' '}
                  (
                  <strong className="font-semibold tabular-nums">
                    {formatBRL(histRow.semDataTotal || 0)}
                  </strong>
                  ) sem data no relatório de OB — exibidos fora das colunas mensais.
                </InlineAlert>
              )}

              {/* Tabela dos últimos 6 meses */}
              <div className="bg-white border border-slate-200 rounded-xl overflow-hidden shadow-2xs">
                <div className={DATA_TABLE_CLASSES.container}>
                  <table className={DATA_TABLE_CLASSES.table}>
                    <thead className={DATA_TABLE_CLASSES.thead}>
                      <tr>
                        <th className={DATA_TABLE_CLASSES.th}>Mês</th>
                        <th className={DATA_TABLE_CLASSES.thRight}>
                          {historyPaymentBasis === 'pago_confirmado'
                            ? 'OBs confirmadas'
                            : 'Todas emitidas'}
                        </th>
                        <th className={DATA_TABLE_CLASSES.thRight}>Meta mensal</th>
                        <th className={DATA_TABLE_CLASSES.thRight}>Falta</th>
                        <th className={DATA_TABLE_CLASSES.th}>Situação</th>
                      </tr>
                    </thead>
                    <tbody className={DATA_TABLE_CLASSES.tbody}>
                      {sixMonthHistory.months.map((m) => {
                        const val = histRow.valoresPorMes[m.key] ?? 0;
                        const prop = computeProportionalMetaStatus({
                          metaMensal: histRow.metaMensal,
                          valorPagoMes: val,
                          monthKey: m.key,
                        });
                        return (
                          <tr key={m.key} className={DATA_TABLE_CLASSES.tr}>
                            <td className={`${DATA_TABLE_CLASSES.td} font-medium text-slate-900 whitespace-nowrap`}>
                              {m.fullLabel}
                              {m.isCurrentMonth && (
                                <span className="ml-2 text-xs font-normal text-slate-500">
                                  (mês atual)
                                </span>
                              )}
                            </td>
                            <td className={`${DATA_TABLE_CLASSES.tdNum} font-semibold text-slate-900`}>
                              {formatBRL(val)}
                            </td>
                            <td className={`${DATA_TABLE_CLASSES.tdNum} text-slate-600`}>
                              {histRow.metaMensal !== null
                                ? formatBRL(histRow.metaMensal)
                                : 'Sem meta'}
                            </td>
                            <td className={`${DATA_TABLE_CLASSES.tdNum} text-slate-700`}>
                              {prop.faltaMeta !== null ? formatBRL(prop.faltaMeta) : '—'}
                            </td>
                            <td className={`${DATA_TABLE_CLASSES.td} whitespace-nowrap`}>
                              <StatusDot
                                tone={getMetaStatusTone(prop.status)}
                                label={prop.statusLabel}
                              />
                            </td>
                          </tr>
                        );
                      })}
                    </tbody>
                  </table>
                </div>
              </div>
            </div>
          )}
        </div>
      </div>

      {/* Modal secundário: Ver dados brutos */}
      {rawInspectionItem && (
        <div
          className="fixed inset-0 z-60 bg-slate-900/50 flex items-center justify-center p-4"
          onClick={() => setRawInspectionItem(null)}
        >
          <div
            className="bg-white w-full max-w-3xl max-h-[85vh] rounded-xl border border-slate-200 shadow-2xl flex flex-col overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-5 py-3.5 border-b border-slate-200 flex items-center justify-between">
              <div>
                <h3 className="text-sm font-semibold text-slate-900">
                  Dados brutos do documento
                </h3>
                <p className="text-xs text-slate-500 font-mono">
                  {rawInspectionItem.documentoPrincipal} · {formatBRL(rawInspectionItem.valor)}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setRawInspectionItem(null)}
                className="p-1.5 rounded-lg border border-slate-200 hover:bg-slate-100 text-slate-600 cursor-pointer"
                aria-label="Fechar dados brutos"
              >
                <X className="w-4 h-4" />
              </button>
            </div>
            <div className="flex-1 overflow-y-auto p-5 space-y-4">
              {rawInspectionItem.rawSources.length === 0 ? (
                <p className="text-xs text-slate-500">
                  Nenhuma linha bruta associada a este registro.
                </p>
              ) : (
                rawInspectionItem.rawSources.map((src, idx) => (
                  <div
                    key={`${src.fileName}-${idx}`}
                    className="border border-slate-200 rounded-lg overflow-hidden"
                  >
                    <div className="px-3.5 py-2 bg-slate-50 border-b border-slate-200 flex items-center justify-between text-xs">
                      <span className="font-medium text-slate-800">{src.origem}</span>
                      <span className="text-slate-500 truncate max-w-[60%]" title={src.fileName}>
                        {src.fileName}
                      </span>
                    </div>
                    <pre className="p-3.5 text-xs font-mono text-slate-700 bg-white overflow-x-auto whitespace-pre-wrap break-all">
                      {JSON.stringify(src.rawData, null, 2)}
                    </pre>
                  </div>
                ))
              )}
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
