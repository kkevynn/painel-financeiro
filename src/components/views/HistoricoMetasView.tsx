import React, { useState, useMemo, useEffect, useRef } from 'react';
import {
  Search,
  Download,
  Edit3,
  Check,
  X,
  ArrowUpDown,
  Eye,
  RotateCcw,
  ChevronLeft,
  ChevronRight,
  ChevronDown,
  ChevronUp,
  Upload,
  Sparkles,
} from 'lucide-react';
import { ConsolidatedSupplier, DashboardMetrics, FileData } from '../../types';
import { OrdemBancariaItem } from '../../utils/ordemBancariaParser';
import { formatBRL, parseCurrencyValue } from '../../utils/excelParser';
import { isAdmin } from '../../utils/authService';
import {
  MetasMensaisStore,
  MetaImportPreview,
  getMetasStore,
  upsertManualMetaForSupplier,
  batchUpsertManualMetas,
  clearManualMetaOverride,
  parseMetasSpreadsheetFile,
  applyImportedMetasPreview,
  selectDuplicateMetaCandidate,
  buildSupplierMetaKey,
} from '../../utils/metasMensaisService';
import {
  PaymentBasis,
  DateBasis,
  SupplierSixMonthRow,
  SixMonthOverviewResult,
  buildAllSuppliersSixMonthOverview,
  exportSixMonthOverviewToExcel,
} from '../../utils/supplierDossierService';
import { ProportionalMetaStatus } from '../../utils/metaCalculation';
import {
  COLOR_MAP,
  getCategories,
  saveSupplierOverride,
  subscribeToCategories,
} from '../../utils/categoryService';
import { formatCpfCnpj } from '../../utils/documentNormalization';
import { cloudSyncService } from '../../utils/cloudSyncService';

interface HistoricoMetasViewProps {
  metrics: DashboardMetrics;
  files: FileData[];
  ordensBancariasList?: OrdemBancariaItem[] | null;
  onOpenCompanyAudit: (supplier: ConsolidatedSupplier) => void;
  onNavigateToTab?: (tab: string) => void;
}

type SortField =
  | 'faltaMeta'
  | 'metaMensal'
  | 'media6Meses'
  | 'valorMesAtual'
  | 'supplierName';

type MetaStatusFilter =
  | 'todos'
  | 'atingida'
  | 'no_ritmo'
  | 'atrasada'
  | 'atingiu'
  | 'nao_atingiu'
  | 'sem_meta'
  | 'definida'
  | 'sugerida';

function pluralize(count: number, singular: string, plural: string): string {
  return count === 1 ? `1 ${singular}` : `${count} ${plural}`;
}

function getStatusDotClass(status: ProportionalMetaStatus): string {
  switch (status) {
    case 'atingida':
    case 'atingiu':
      return 'bg-emerald-500';
    case 'no_ritmo':
      return 'bg-sky-500';
    case 'atrasada':
    case 'nao_atingiu':
      return 'bg-amber-500';
    default:
      return 'bg-slate-300';
  }
}

export const HistoricoMetasView: React.FC<HistoricoMetasViewProps> = ({
  metrics,
  files,
  ordensBancariasList,
  onOpenCompanyAudit,
}) => {
  const userIsAdmin = isAdmin();
  const [metasStore, setMetasStore] = useState<MetasMensaisStore>(() => getMetasStore());
  const [categoriesTick, setCategoriesTick] = useState(0);

  // Controles de cálculo
  const [paymentBasis, setPaymentBasis] = useState<PaymentBasis>('pago_confirmado');
  const [dateBasis, setDateBasis] = useState<DateBasis>('pagamento');
  const [referenceMonthKey, setReferenceMonthKey] = useState<string>('');
  const [countZeroMonths, setCountZeroMonths] = useState<boolean>(true);

  // Filtros e ordenação
  const [searchTerm, setSearchTerm] = useState('');
  const [selectedCategoryId, setSelectedCategoryId] = useState<string>('todos');
  const [statusFilter, setStatusFilter] = useState<MetaStatusFilter>('todos');
  const [sortField, setSortField] = useState<SortField>('faltaMeta');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');
  const [page, setPage] = useState(1);
  const pageSize = 50;

  // Modal de edição individual (somente Admin)
  const [editingRow, setEditingRow] = useState<SupplierSixMonthRow | null>(null);
  const [editMetaText, setEditMetaText] = useState('');
  const [editSemMeta, setEditSemMeta] = useState(false);
  const [editCategoryId, setEditCategoryId] = useState('');

  // Modal de ação em lote: aplicar sugestão aos fornecedores sem meta definida
  const [showBulkModal, setShowBulkModal] = useState(false);

  // Seção secundária recolhida: importar metas de planilha (somente Admin)
  const [importExpanded, setImportExpanded] = useState(false);
  const [importPreview, setImportPreview] = useState<MetaImportPreview | null>(null);
  const [importError, setImportError] = useState<string | null>(null);
  const [isParsingImport, setIsParsingImport] = useState(false);
  const [importSuccessMsg, setImportSuccessMsg] = useState<string | null>(null);
  const fileInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    const refreshMetas = () => setMetasStore(getMetasStore());
    const unsubCat = subscribeToCategories(() => setCategoriesTick((t) => t + 1));
    window.addEventListener('finance_metas_mensais_changed', refreshMetas);
    return () => {
      window.removeEventListener('finance_metas_mensais_changed', refreshMetas);
      unsubCat();
    };
  }, []);

  const categories = useMemo(() => {
    void categoriesTick;
    return getCategories();
  }, [categoriesTick]);

  const [overview, setOverview] = useState<SixMonthOverviewResult | null>(null);
  const [isCalculatingOverview, setIsCalculatingOverview] = useState<boolean>(true);
  const [isLegacyAggregatedObState, setIsLegacyAggregatedObState] = useState<boolean>(
    () => Boolean(cloudSyncService.getState().isLegacyAggregatedObState)
  );

  useEffect(() => {
    const unsubCloud = cloudSyncService.subscribe((st) => {
      setIsLegacyAggregatedObState(Boolean(st.isLegacyAggregatedObState));
    });
    return () => unsubCloud();
  }, []);

  useEffect(() => {
    void categoriesTick;
    let cancelled = false;
    setIsCalculatingOverview(true);

    const timer = window.setTimeout(() => {
      if (cancelled) return;
      const result = buildAllSuppliersSixMonthOverview({
        metrics,
        files,
        ordensBancariasList,
        paymentBasis,
        dateBasis,
        metasStore,
        referenceMonthKey: referenceMonthKey || undefined,
        countZeroMonths,
      });
      if (!cancelled) {
        setOverview(result);
        setIsCalculatingOverview(false);
      }
    }, 0);

    return () => {
      cancelled = true;
      window.clearTimeout(timer);
    };
  }, [
    metrics,
    files,
    ordensBancariasList,
    paymentBasis,
    dateBasis,
    metasStore,
    referenceMonthKey,
    countZeroMonths,
    categoriesTick,
  ]);

  const safeOverviewRows = overview?.rows || [];
  const safeOverviewMonths = overview?.months || [];
  const currentRefMonth = safeOverviewMonths[safeOverviewMonths.length - 1] || {
    key: '',
    shortLabel: '—',
    fullLabel: '—',
    isCurrentMonth: true,
  };

  // Fornecedores elegíveis para "Aplicar sugestão aos fornecedores sem meta"
  const bulkSuggestedCandidates = useMemo(() => {
    return safeOverviewRows.filter(
      (r) => r.metaOrigin === 'sugerida' && r.suggestedMeta !== null && r.suggestedMeta > 0
    );
  }, [safeOverviewRows]);

  const filteredRows = useMemo(() => {
    const term = searchTerm
      .trim()
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '');
    const termDigits = term.replace(/\D/g, '');

    const list = safeOverviewRows.filter((r) => {
      if (selectedCategoryId !== 'todos' && r.categoryId !== selectedCategoryId) return false;

      if (statusFilter === 'definida' && r.metaOrigin !== 'definida') return false;
      if (statusFilter === 'sugerida' && r.metaOrigin !== 'sugerida') return false;
      if (
        statusFilter !== 'todos' &&
        statusFilter !== 'definida' &&
        statusFilter !== 'sugerida' &&
        r.statusMeta !== statusFilter
      ) {
        return false;
      }

      if (!term) return true;
      const normName = r.supplierName
        .toLowerCase()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '');
      const normCat = r.categoryName
        .toLowerCase()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '');

      if (normName.includes(term) || normCat.includes(term)) return true;
      if (termDigits.length >= 3 && r.cnpj14.includes(termDigits)) return true;
      return false;
    });

    list.sort((a, b) => {
      let cmp = 0;
      switch (sortField) {
        case 'supplierName':
          cmp = a.supplierName.localeCompare(b.supplierName, 'pt-BR');
          break;
        case 'metaMensal':
          cmp = (a.metaMensal ?? -1) - (b.metaMensal ?? -1);
          break;
        case 'media6Meses':
          cmp = a.media6Meses - b.media6Meses;
          break;
        case 'valorMesAtual':
          cmp = a.valorMesAtual - b.valorMesAtual;
          break;
        case 'faltaMeta':
        default:
          cmp = (a.faltaMeta ?? -1) - (b.faltaMeta ?? -1);
          break;
      }
      return sortDir === 'asc' ? cmp : -cmp;
    });

    return list;
  }, [safeOverviewRows, searchTerm, selectedCategoryId, statusFilter, sortField, sortDir]);

  useEffect(() => {
    setPage(1);
  }, [searchTerm, selectedCategoryId, statusFilter, sortField, sortDir, paymentBasis, dateBasis, referenceMonthKey]);

  const totalPages = Math.max(1, Math.ceil(filteredRows.length / pageSize));
  const paginatedRows = useMemo(() => {
    const start = (page - 1) * pageSize;
    return filteredRows.slice(start, start + pageSize);
  }, [filteredRows, page]);

  const handleSort = (field: SortField) => {
    if (sortField === field) {
      setSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
    } else {
      setSortField(field);
      setSortDir(field === 'supplierName' ? 'asc' : 'desc');
    }
  };

  const handleAcceptSuggestion = (row: SupplierSixMonthRow) => {
    if (!userIsAdmin || row.suggestedMeta === null || row.suggestedMeta <= 0) return;
    upsertManualMetaForSupplier({
      empresa: row.supplierName,
      cnpj: row.cnpj !== 'Sem CNPJ' ? row.cnpj : undefined,
      metaMensal: row.suggestedMeta,
      categoria: row.categoryName,
    });
    setMetasStore(getMetasStore());
  };

  const handleApplyBulkSuggestions = () => {
    if (!userIsAdmin || bulkSuggestedCandidates.length === 0) return;
    batchUpsertManualMetas(
      bulkSuggestedCandidates.map((r) => ({
        empresa: r.supplierName,
        cnpj: r.cnpj !== 'Sem CNPJ' ? r.cnpj : undefined,
        metaMensal: r.suggestedMeta,
        categoria: r.categoryName,
      }))
    );
    setMetasStore(getMetasStore());
    setShowBulkModal(false);
  };

  const openEditModal = (row: SupplierSixMonthRow) => {
    setEditingRow(row);
    setEditMetaText(
      row.metaMensal !== null ? row.metaMensal.toFixed(2).replace('.', ',') : ''
    );
    setEditSemMeta(row.metaMensal === null);
    setEditCategoryId(row.categoryId || (categories[0]?.id ?? ''));
  };

  const handleSaveEditModal = () => {
    if (!userIsAdmin || !editingRow) return;
    const parsedVal = editSemMeta ? null : parseCurrencyValue(editMetaText);
    const chosenCat = categories.find((c) => c.id === editCategoryId);

    upsertManualMetaForSupplier({
      empresa: editingRow.supplierName,
      cnpj: editingRow.cnpj !== 'Sem CNPJ' ? editingRow.cnpj : undefined,
      metaMensal: parsedVal && parsedVal > 0 ? parsedVal : null,
      categoria: chosenCat?.name || editingRow.categoryName,
    });

    if (editCategoryId && editCategoryId !== editingRow.categoryId) {
      const catKey =
        editingRow.cnpj && editingRow.cnpj !== 'Sem CNPJ'
          ? editingRow.cnpj
          : editingRow.supplierName;
      saveSupplierOverride(catKey, editCategoryId);
    }

    setMetasStore(getMetasStore());
    setEditingRow(null);
  };

  const handleRevertEditToSuggested = () => {
    if (!userIsAdmin || !editingRow) return;
    const { key } = buildSupplierMetaKey(
      editingRow.supplierName,
      editingRow.cnpj !== 'Sem CNPJ' ? editingRow.cnpj : undefined
    );
    if (key) {
      clearManualMetaOverride(key);
      setMetasStore(getMetasStore());
    }
    setEditingRow(null);
  };

  const handleSelectImportFile = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    setImportError(null);
    setImportSuccessMsg(null);
    setIsParsingImport(true);
    try {
      const preview = await parseMetasSpreadsheetFile(file);
      if (preview.entries.length === 0) {
        setImportError(
          'Nenhuma linha válida encontrada. Verifique se a planilha possui colunas de Empresa, CNPJ e Meta mensal.'
        );
        setImportPreview(null);
      } else {
        setImportPreview(preview);
      }
    } catch (err: any) {
      setImportError(err?.message || 'Não foi possível ler a planilha selecionada.');
      setImportPreview(null);
    } finally {
      setIsParsingImport(false);
    }
  };

  const handlePreviewDuplicateSelect = (cnpj14: string, candidateId: string) => {
    if (!importPreview) return;
    const updatedDups = importPreview.duplicidades.map((d) =>
      d.cnpj14 === cnpj14 ? { ...d, selectedCandidateId: candidateId } : d
    );
    const dupGroup = updatedDups.find((d) => d.cnpj14 === cnpj14);
    const chosen = dupGroup?.candidates.find((c) => c.id === candidateId);
    if (!chosen) return;

    const updatedEntries = importPreview.entries.map((ent) =>
      ent.cnpj14 === cnpj14
        ? {
            ...ent,
            empresa: chosen.empresa,
            categoria: chosen.categoria,
            metaMensal: chosen.metaMensal,
            origemValor: chosen.metaMensal !== null && chosen.metaMensal > 0 ? 'Definida' : 'Sem meta',
            selectedCandidateId: chosen.id,
          }
        : ent
    );

    setImportPreview({
      ...importPreview,
      entries: updatedEntries,
      duplicidades: updatedDups,
      withMetaCount: updatedEntries.filter((e) => e.metaMensal !== null && e.metaMensal > 0).length,
      semMetaCount: updatedEntries.filter((e) => e.metaMensal === null || e.metaMensal <= 0).length,
    });
  };

  const handleConfirmImport = () => {
    if (!userIsAdmin || !importPreview) return;
    applyImportedMetasPreview(importPreview, { clearManualOverrides: false });
    setMetasStore(getMetasStore());
    setImportSuccessMsg(
      `${pluralize(importPreview.entries.length, 'fornecedor importado', 'fornecedores importados')} de ${importPreview.fileName}.`
    );
    setImportPreview(null);
  };

  const handleOpenSupplierAudit = (row: SupplierSixMonthRow) => {
    const supplierObj: ConsolidatedSupplier = row.supplierRef || {
      name: row.supplierName,
      cnpj: row.cnpj,
      totalValue: row.valorMesAtual,
      basePpsValue: 0,
      ppProntasValue: 0,
      liqObedeceValue: 0,
      liqNaoObedeceValue: 0,
      outrosValue: 0,
      totalCount: 0,
    };
    onOpenCompanyAudit(supplierObj);
  };

  if (!overview) {
    return (
      <div className="bg-white border border-slate-200 rounded-lg p-10 text-center space-y-2">
        <div className="w-6 h-6 border-2 border-slate-300 border-t-slate-800 rounded-full animate-spin mx-auto" />
        <p className="text-xs font-medium text-slate-700">
          Calculando histórico de 6 meses e metas mensais...
        </p>
      </div>
    );
  }

  return (
    <div className="space-y-5">
      {isLegacyAggregatedObState && (
        <div className="bg-white border border-amber-300 rounded-lg px-4 py-2.5 text-xs text-slate-700">
          Os dados carregados da nuvem estão no formato legado de OBs agregadas. Peça a um administrador para sincronizar novamente o painel para habilitar o histórico mensal detalhado por OB em qualquer navegador.
        </div>
      )}

      {(overview.semDataCount || 0) > 0 && (
        <div className="bg-white border border-amber-300 rounded-lg px-4 py-2.5 text-xs text-slate-700">
          Sem data: {pluralize(overview.semDataCount || 0, 'pagamento confirmado', 'pagamentos confirmados')} (
          <strong className="font-semibold tabular-nums">{formatBRL(overview.semDataTotal || 0)}</strong>) sem data no relatório de OB ficam fora das colunas mensais.
        </div>
      )}

      {/* Cabeçalho plano */}
      <div className="bg-white border border-slate-200 rounded-lg p-5 space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div>
            <div className="flex items-center gap-2">
              <h2 className="text-lg font-semibold text-slate-900">
                Histórico dos últimos 6 meses e metas mensais
              </h2>
              {isCalculatingOverview && (
                <span className="text-[11px] text-slate-500">Atualizando...</span>
              )}
            </div>
            <p className="text-xs text-slate-500 mt-0.5">
              Acompanhamento mensal por fornecedor com meta definida ou sugerida pela média dos últimos 6 meses fechados.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {userIsAdmin && bulkSuggestedCandidates.length > 0 && (
              <button
                type="button"
                onClick={() => setShowBulkModal(true)}
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-slate-900 hover:bg-slate-800 text-white text-xs font-medium transition cursor-pointer"
              >
                <Sparkles className="w-3.5 h-3.5" />
                <span>
                  Aplicar sugestão aos fornecedores sem meta ({bulkSuggestedCandidates.length})
                </span>
              </button>
            )}

            <button
              type="button"
              onClick={() => void exportSixMonthOverviewToExcel(overview, filteredRows)}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-xs font-medium text-slate-700 transition cursor-pointer"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Exportar Excel</span>
            </button>
          </div>
        </div>

        {/* Controles de cálculo */}
        <div className="flex flex-wrap items-center gap-x-4 gap-y-2.5 pt-3 border-t border-slate-100 text-xs">
          <div className="flex items-center gap-1.5">
            <span className="text-slate-500">Mês de referência:</span>
            <select
              value={referenceMonthKey || overview.currentMonthKey}
              onChange={(e) => setReferenceMonthKey(e.target.value)}
              className="text-xs border border-slate-200 rounded-lg px-2.5 py-1.5 bg-white text-slate-800 font-medium"
            >
              {overview.availableReferenceMonths.map((m) => (
                <option key={m.key} value={m.key}>
                  {m.fullLabel}
                </option>
              ))}
            </select>
          </div>

          <div className="flex items-center gap-1.5">
            <span className="text-slate-500">Base:</span>
            <div className="inline-flex rounded-lg border border-slate-200 bg-slate-50 p-0.5">
              <button
                type="button"
                onClick={() => setPaymentBasis('pago_confirmado')}
                className={`px-2.5 py-1 rounded-md font-medium transition cursor-pointer ${
                  paymentBasis === 'pago_confirmado'
                    ? 'bg-white text-slate-900 border border-slate-200'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                OBs confirmadas
              </button>
              <button
                type="button"
                onClick={() => setPaymentBasis('enviado')}
                className={`px-2.5 py-1 rounded-md font-medium transition cursor-pointer ${
                  paymentBasis === 'enviado'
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
                onClick={() => setDateBasis('pagamento')}
                className={`px-2.5 py-1 rounded-md font-medium transition cursor-pointer ${
                  dateBasis === 'pagamento'
                    ? 'bg-white text-slate-900 border border-slate-200'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Mês de pagamento
              </button>
              <button
                type="button"
                onClick={() => setDateBasis('competencia')}
                className={`px-2.5 py-1 rounded-md font-medium transition cursor-pointer ${
                  dateBasis === 'competencia'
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
      </div>

      {/* 4 cards de resumo geral */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-1">
          <p className="text-xs text-slate-500">Fornecedores</p>
          <p className="text-2xl font-semibold text-slate-900 tabular-nums">
            {overview.rows.length}
          </p>
          <p className="text-[11px] text-slate-500">
            {overview.totalComMetaCount} com meta · {overview.totalSemMetaCount} sem meta
          </p>
        </div>

        <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-1">
          <p className="text-xs text-slate-500">Soma das metas mensais</p>
          <p className="text-2xl font-semibold text-slate-900 tabular-nums">
            {formatBRL(overview.grandTotalMetas)}
          </p>
          <p className="text-[11px] text-slate-500">Definidas e sugeridas</p>
        </div>

        <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-1">
          <p className="text-xs text-slate-500">
            Pago em {currentRefMonth.shortLabel}
          </p>
          <p className="text-2xl font-semibold text-slate-900 tabular-nums">
            {formatBRL(overview.grandTotalEnviadoMesAtual)}
          </p>
          <p className="text-[11px] text-slate-500">
            {paymentBasis === 'pago_confirmado' ? 'OBs confirmadas' : 'Todas emitidas'}
          </p>
        </div>

        <div className="bg-white border border-slate-200 rounded-lg p-4 space-y-1">
          <p className="text-xs text-slate-500">Falta para atingir as metas</p>
          <p className="text-2xl font-semibold text-slate-900 tabular-nums">
            {formatBRL(overview.grandTotalFalta)}
          </p>
          <p className="text-[11px] text-slate-500">
            Referência: {currentRefMonth.fullLabel}
          </p>
        </div>
      </div>

      {/* Totais por Categoria */}
      {overview.categoryTotals.length > 0 && (
        <div className="space-y-2.5">
          <div className="flex items-center justify-between">
            <h3 className="text-sm font-semibold text-slate-800">Totais por categoria</h3>
            {selectedCategoryId !== 'todos' && (
              <button
                type="button"
                onClick={() => setSelectedCategoryId('todos')}
                className="text-xs text-slate-600 hover:text-slate-900 underline cursor-pointer"
              >
                Mostrar todas as categorias
              </button>
            )}
          </div>

          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-4 gap-3">
            {overview.categoryTotals.map((cat) => {
              const isSelected = selectedCategoryId === cat.categoryId;
              const dotClass = COLOR_MAP[cat.categoryColor]?.badge || 'bg-slate-400';
              return (
                <button
                  key={cat.categoryId}
                  type="button"
                  onClick={() =>
                    setSelectedCategoryId(isSelected ? 'todos' : cat.categoryId)
                  }
                  className={`text-left bg-white rounded-lg p-3.5 border transition cursor-pointer space-y-2 ${
                    isSelected
                      ? 'border-slate-900 ring-1 ring-slate-900'
                      : 'border-slate-200 hover:border-slate-300'
                  }`}
                >
                  <div className="flex items-center justify-between gap-2">
                    <span className="inline-flex items-center gap-2 min-w-0">
                      <span className={`w-2.5 h-2.5 rounded-full shrink-0 ${dotClass}`} />
                      <span
                        className="text-xs font-semibold text-slate-900 truncate"
                        title={cat.categoryName}
                      >
                        {cat.categoryName}
                      </span>
                    </span>
                    <span className="text-[11px] text-slate-500 shrink-0">
                      {pluralize(cat.fornecedoresCount, 'fornecedor', 'fornecedores')}
                    </span>
                  </div>

                  <div className="grid grid-cols-2 gap-x-2 gap-y-1 text-xs">
                    <div>
                      <span className="block text-[11px] text-slate-500">Meta</span>
                      <span className="font-medium text-slate-900 tabular-nums">
                        {formatBRL(cat.somaMetas)}
                      </span>
                    </div>
                    <div className="text-right">
                      <span className="block text-[11px] text-slate-500">Pago</span>
                      <span className="font-medium text-slate-900 tabular-nums">
                        {formatBRL(cat.somaEnviadoMesAtual)}
                      </span>
                    </div>
                  </div>

                  <div className="flex items-center justify-between pt-1.5 border-t border-slate-100 text-[11px] text-slate-600 tabular-nums">
                    <span>Falta {formatBRL(cat.somaFalta)}</span>
                    <span>
                      {cat.percentualMedio !== null
                        ? `${cat.percentualMedio.toFixed(0)}%`
                        : 'Sem meta'}
                    </span>
                  </div>
                </button>
              );
            })}
          </div>
        </div>
      )}

      {/* Filtros e tabela principal */}
      <div className="bg-white border border-slate-200 rounded-lg overflow-hidden">
        <div className="p-3.5 border-b border-slate-200 flex flex-col md:flex-row md:items-center gap-2.5">
          <div className="relative flex-1 min-w-[220px]">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
            <input
              type="text"
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              placeholder="Buscar por fornecedor, CNPJ/CPF ou categoria..."
              className="w-full pl-9 pr-3 py-1.5 text-xs border border-slate-200 rounded-lg bg-white text-slate-800 placeholder:text-slate-400 focus:outline-none focus:border-slate-400"
            />
          </div>

          <select
            value={selectedCategoryId}
            onChange={(e) => setSelectedCategoryId(e.target.value)}
            className="text-xs border border-slate-200 rounded-lg px-2.5 py-1.5 bg-white text-slate-700"
          >
            <option value="todos">Todas as categorias</option>
            {overview.categoryTotals.map((c) => (
              <option key={c.categoryId} value={c.categoryId}>
                {c.categoryName} ({c.fornecedoresCount})
              </option>
            ))}
          </select>

          <select
            value={statusFilter}
            onChange={(e) => setStatusFilter(e.target.value as MetaStatusFilter)}
            className="text-xs border border-slate-200 rounded-lg px-2.5 py-1.5 bg-white text-slate-700"
          >
            <option value="todos">Todas as situações</option>
            <option value="atingida">Atingida (mês atual)</option>
            <option value="no_ritmo">No ritmo (mês atual)</option>
            <option value="atrasada">Atrasada (mês atual)</option>
            <option value="atingiu">Atingiu (mês fechado)</option>
            <option value="nao_atingiu">Não atingiu (mês fechado)</option>
            <option value="sem_meta">Sem meta</option>
            <option value="definida">Meta definida</option>
            <option value="sugerida">Meta sugerida</option>
          </select>

          <span className="text-xs text-slate-500 whitespace-nowrap">
            {pluralize(filteredRows.length, 'fornecedor', 'fornecedores')}
          </span>
        </div>

        <div className="overflow-x-auto">
          <table className="w-full border-collapse">
            <thead className="bg-slate-50 border-b border-slate-200">
              <tr>
                <th className="py-2.5 px-3 text-left text-xs font-semibold text-slate-700 whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => handleSort('supplierName')}
                    className="inline-flex items-center gap-1 hover:text-slate-900 cursor-pointer"
                  >
                    <span>Fornecedor</span>
                    <ArrowUpDown className="w-3 h-3 text-slate-400" />
                  </button>
                </th>
                <th className="py-2.5 px-3 text-left text-xs font-semibold text-slate-700 whitespace-nowrap">
                  Categoria
                </th>
                <th className="py-2.5 px-3 text-right text-xs font-semibold text-slate-700 whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => handleSort('metaMensal')}
                    className="inline-flex items-center gap-1 hover:text-slate-900 cursor-pointer"
                  >
                    <span>Meta mensal</span>
                    <ArrowUpDown className="w-3 h-3 text-slate-400" />
                  </button>
                </th>
                {overview.months.map((m) => (
                  <th
                    key={m.key}
                    className="py-2.5 px-3 text-right text-xs font-semibold text-slate-700 whitespace-nowrap"
                  >
                    {m.shortLabel}
                  </th>
                ))}
                <th className="py-2.5 px-3 text-right text-xs font-semibold text-slate-700 whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => handleSort('media6Meses')}
                    className="inline-flex items-center gap-1 hover:text-slate-900 cursor-pointer"
                  >
                    <span>Média 6m</span>
                    <ArrowUpDown className="w-3 h-3 text-slate-400" />
                  </button>
                </th>
                <th className="py-2.5 px-3 text-right text-xs font-semibold text-slate-700 whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => handleSort('faltaMeta')}
                    className="inline-flex items-center gap-1 hover:text-slate-900 cursor-pointer"
                  >
                    <span>Situação / Falta</span>
                    <ArrowUpDown className="w-3 h-3 text-slate-400" />
                  </button>
                </th>
                <th className="py-2.5 px-3 text-right text-xs font-semibold text-slate-700 whitespace-nowrap">
                  Ações
                </th>
              </tr>
            </thead>
            <tbody>
              {paginatedRows.length === 0 ? (
                <tr>
                  <td
                    colSpan={overview.months.length + 6}
                    className="py-8 px-4 text-center text-xs text-slate-500"
                  >
                    Nenhum fornecedor encontrado com os filtros atuais.
                  </td>
                </tr>
              ) : (
                paginatedRows.map((row) => {
                  const catDot = COLOR_MAP[row.categoryColor]?.badge || 'bg-slate-400';
                  const formattedDoc =
                    row.cnpj && row.cnpj !== 'Sem CNPJ'
                      ? formatCpfCnpj(row.cnpj) || row.cnpj
                      : 'Sem CNPJ/CPF';

                  return (
                    <tr
                      key={`${row.cnpj14 || row.supplierName}`}
                      className="bg-white hover:bg-slate-50 border-b border-slate-100"
                    >
                      <td className="py-2.5 px-3 text-xs max-w-[260px]">
                        <button
                          type="button"
                          onClick={() => handleOpenSupplierAudit(row)}
                          className="text-left font-medium text-slate-900 hover:underline block truncate max-w-full cursor-pointer"
                          title={row.supplierName}
                        >
                          {row.supplierName}
                        </button>
                        <div className="flex flex-wrap items-center gap-x-2 text-[11px] text-slate-500 mt-0.5">
                          <span className="font-mono">{formattedDoc}</span>
                          {row.vinculoPorNome && (
                            <span
                              className="underline decoration-dotted cursor-help"
                              title="o documento de origem não tem CNPJ"
                            >
                              Identificado pelo nome
                            </span>
                          )}
                          {row.matchedFiliais.length > 1 && (
                            <span
                              className="underline decoration-dotted cursor-help"
                              title={row.matchedFiliais
                                .map((c) => formatCpfCnpj(c) || c)
                                .join(', ')}
                            >
                              {row.matchedFiliais.length} filiais
                            </span>
                          )}
                        </div>
                      </td>

                      <td className="py-2.5 px-3 text-xs text-slate-700 whitespace-nowrap">
                        <span className="inline-flex items-center gap-2">
                          <span className={`w-2 h-2 rounded-full shrink-0 ${catDot}`} />
                          <span>{row.categoryName}</span>
                        </span>
                      </td>

                      <td className="py-2.5 px-3 text-xs text-right whitespace-nowrap">
                        <div className="font-medium text-slate-900 tabular-nums">
                          {row.metaMensal !== null ? formatBRL(row.metaMensal) : 'Sem meta'}
                        </div>
                        <div className="flex items-center justify-end gap-2 mt-0.5 text-[11px] text-slate-500">
                          <span>
                            {row.metaOrigin === 'definida'
                              ? 'Definida'
                              : row.metaOrigin === 'sugerida'
                              ? `Sugerida (${pluralize(row.suggestedBaseMonthsCount, 'mês', 'meses')})`
                              : 'Sem meta'}
                          </span>
                          {userIsAdmin &&
                            row.metaOrigin === 'sugerida' &&
                            row.suggestedMeta !== null &&
                            row.suggestedMeta > 0 && (
                              <button
                                type="button"
                                onClick={() => handleAcceptSuggestion(row)}
                                className="text-slate-700 hover:text-slate-900 font-medium underline cursor-pointer"
                                title="Confirmar sugestão como meta definida"
                              >
                                Aceitar
                              </button>
                            )}
                        </div>
                      </td>

                      {overview.months.map((m) => {
                        const val = row.valoresPorMes[m.key] ?? 0;
                        return (
                          <td
                            key={m.key}
                            className={`py-2.5 px-3 text-xs text-right tabular-nums whitespace-nowrap ${
                              val > 0 ? 'text-slate-800' : 'text-slate-400'
                            }`}
                          >
                            {val > 0 ? formatBRL(val) : '—'}
                          </td>
                        );
                      })}

                      <td className="py-2.5 px-3 text-xs text-right font-medium text-slate-800 tabular-nums whitespace-nowrap">
                        {row.media6Meses > 0 ? formatBRL(row.media6Meses) : '—'}
                      </td>

                      <td className="py-2.5 px-3 text-xs text-right whitespace-nowrap">
                        <div className="inline-flex items-center justify-end gap-1.5 text-slate-800 font-medium">
                          <span
                            className={`w-2 h-2 rounded-full shrink-0 ${getStatusDotClass(row.statusMeta)}`}
                          />
                          <span>{row.statusMetaLabel}</span>
                        </div>
                        {row.faltaMeta !== null && (
                          <div className="text-[11px] text-slate-500 tabular-nums mt-0.5">
                            {row.faltaMeta > 0 ? `Falta ${formatBRL(row.faltaMeta)}` : 'Meta atingida'}
                            {row.isCurrentMonthRef && row.esperadoAteHoje !== null
                              ? ` · Esp. ${formatBRL(row.esperadoAteHoje)}`
                              : ''}
                          </div>
                        )}
                      </td>

                      <td className="py-2.5 px-3 text-right whitespace-nowrap">
                        <div className="inline-flex items-center gap-1.5">
                          <button
                            type="button"
                            onClick={() => handleOpenSupplierAudit(row)}
                            className="inline-flex items-center gap-1 px-2 py-1 rounded border border-slate-200 bg-white hover:bg-slate-100 text-xs text-slate-700 cursor-pointer"
                            title="Abrir extrato do fornecedor"
                          >
                            <Eye className="w-3.5 h-3.5" />
                            <span>Extrato</span>
                          </button>

                          {userIsAdmin && (
                            <button
                              type="button"
                              onClick={() => openEditModal(row)}
                              className="inline-flex items-center gap-1 px-2 py-1 rounded border border-slate-200 bg-white hover:bg-slate-100 text-xs text-slate-700 cursor-pointer"
                              title="Editar meta e categoria"
                            >
                              <Edit3 className="w-3.5 h-3.5" />
                              <span>Editar</span>
                            </button>
                          )}
                        </div>
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>

        {totalPages > 1 && (
          <div className="px-4 py-2.5 bg-slate-50 border-t border-slate-200 flex items-center justify-between text-xs text-slate-600">
            <span>
              Página {page} de {totalPages}
            </span>
            <div className="flex items-center gap-1.5">
              <button
                type="button"
                disabled={page <= 1}
                onClick={() => setPage((p) => Math.max(1, p - 1))}
                className="p-1.5 rounded border border-slate-200 bg-white disabled:opacity-40 cursor-pointer"
              >
                <ChevronLeft className="w-4 h-4" />
              </button>
              <button
                type="button"
                disabled={page >= totalPages}
                onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                className="p-1.5 rounded border border-slate-200 bg-white disabled:opacity-40 cursor-pointer"
              >
                <ChevronRight className="w-4 h-4" />
              </button>
            </div>
          </div>
        )}
      </div>

      {/* Seção secundária recolhida: Importar metas de uma planilha (somente Admin) */}
      {userIsAdmin && (
        <div className="bg-white border border-slate-200 rounded-lg">
          <button
            type="button"
            onClick={() => setImportExpanded((v) => !v)}
            className="w-full px-4 py-3 flex items-center justify-between text-left text-xs font-medium text-slate-700 hover:bg-slate-50 rounded-lg transition cursor-pointer"
          >
            <span>Importar metas de uma planilha</span>
            {importExpanded ? (
              <ChevronUp className="w-4 h-4 text-slate-400" />
            ) : (
              <ChevronDown className="w-4 h-4 text-slate-400" />
            )}
          </button>

          {importExpanded && (
            <div className="p-4 border-t border-slate-200 space-y-4 text-xs">
              <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                <p className="text-slate-600">
                  Envie um arquivo Excel ou CSV com colunas de Empresa, CNPJ (ou CPF), Meta mensal e, opcionalmente, Categoria.
                </p>
                <div>
                  <input
                    ref={fileInputRef}
                    type="file"
                    accept=".xlsx,.xls,.csv"
                    className="hidden"
                    onChange={handleSelectImportFile}
                  />
                  <button
                    type="button"
                    disabled={isParsingImport}
                    onClick={() => fileInputRef.current?.click()}
                    className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-xs font-medium text-slate-800 cursor-pointer"
                  >
                    <Upload className="w-3.5 h-3.5" />
                    <span>{isParsingImport ? 'Lendo planilha...' : 'Escolher arquivo'}</span>
                  </button>
                </div>
              </div>

              {importError && (
                <div className="border border-rose-200 bg-rose-50/40 rounded-lg px-3.5 py-2.5 text-rose-800">
                  {importError}
                </div>
              )}

              {importSuccessMsg && (
                <div className="border border-emerald-200 bg-emerald-50/40 rounded-lg px-3.5 py-2.5 text-emerald-900">
                  {importSuccessMsg}
                </div>
              )}

              {/* Prévia da planilha antes de aplicar */}
              {importPreview && (
                <div className="border border-slate-200 rounded-lg p-4 space-y-3 bg-slate-50/50">
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="font-semibold text-slate-900">
                      Prévia: {importPreview.fileName}
                    </div>
                    <div className="text-slate-600">
                      {pluralize(importPreview.withMetaCount, 'com meta', 'com meta')} ·{' '}
                      {importPreview.semMetaCount} sem meta
                      {importPreview.semCnpjCount > 0 &&
                        ` · ${pluralize(importPreview.semCnpjCount, 'linha', 'linhas')} sem CNPJ`}
                      {importPreview.duplicidadesCount > 0 &&
                        ` · ${pluralize(importPreview.duplicidadesCount, 'CNPJ duplicado', 'CNPJs duplicados')}`}
                    </div>
                  </div>

                  {importPreview.semCnpjCount > 0 && (
                    <p className="text-[11px] text-slate-600">
                      Linhas sem CNPJ serão vinculadas pelo nome normalizado do fornecedor.
                    </p>
                  )}

                  {importPreview.duplicidades.length > 0 && (
                    <div className="space-y-2.5">
                      <p className="font-medium text-slate-800">
                        CNPJs duplicados na planilha (escolha qual linha vale):
                      </p>
                      {importPreview.duplicidades.map((dup) => (
                        <div
                          key={dup.cnpj14}
                          className="bg-white border border-slate-200 rounded-lg p-3 space-y-1.5"
                        >
                          <div className="font-mono font-medium text-slate-800">
                            {dup.cnpjFormatted}
                          </div>
                          <div className="space-y-1">
                            {dup.candidates.map((cand) => (
                              <label
                                key={cand.id}
                                className="flex items-center justify-between gap-2 text-xs text-slate-700 cursor-pointer"
                              >
                                <span className="inline-flex items-center gap-2">
                                  <input
                                    type="radio"
                                    name={`preview-dup-${dup.cnpj14}`}
                                    checked={dup.selectedCandidateId === cand.id}
                                    onChange={() =>
                                      handlePreviewDuplicateSelect(dup.cnpj14, cand.id)
                                    }
                                  />
                                  <span>
                                    {cand.empresa} (linha {cand.rowIndex})
                                  </span>
                                </span>
                                <span className="font-medium tabular-nums">
                                  {cand.metaMensal !== null
                                    ? formatBRL(cand.metaMensal)
                                    : 'Sem meta'}
                                </span>
                              </label>
                            ))}
                          </div>
                        </div>
                      ))}
                    </div>
                  )}

                  <div className="flex items-center justify-end gap-2 pt-2 border-t border-slate-200">
                    <button
                      type="button"
                      onClick={() => setImportPreview(null)}
                      className="px-3 py-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-slate-700 font-medium cursor-pointer"
                    >
                      Cancelar
                    </button>
                    <button
                      type="button"
                      onClick={handleConfirmImport}
                      className="px-3 py-1.5 rounded-lg bg-slate-900 hover:bg-slate-800 text-white font-medium cursor-pointer"
                    >
                      Aplicar metas importadas
                    </button>
                  </div>
                </div>
              )}

              {/* Duplicidades já salvas no armazenamento (permite trocar a linha escolhida) */}
              {!importPreview && metasStore.duplicidades.length > 0 && (
                <div className="space-y-2">
                  <p className="font-medium text-slate-800">
                    CNPJs duplicados da última importação ({metasStore.importedFileName || 'planilha'}):
                  </p>
                  {metasStore.duplicidades.map((dup) => (
                    <div
                      key={dup.cnpj14}
                      className="bg-slate-50 border border-slate-200 rounded-lg p-3 space-y-1.5"
                    >
                      <div className="font-mono font-medium text-slate-800">
                        {dup.cnpjFormatted}
                      </div>
                      {dup.candidates.map((cand) => (
                        <label
                          key={cand.id}
                          className="flex items-center justify-between gap-2 text-xs text-slate-700 cursor-pointer"
                        >
                          <span className="inline-flex items-center gap-2">
                            <input
                              type="radio"
                              name={`stored-dup-${dup.cnpj14}`}
                              checked={dup.selectedCandidateId === cand.id}
                              onChange={() => {
                                selectDuplicateMetaCandidate(dup.cnpj14, cand.id);
                                setMetasStore(getMetasStore());
                              }}
                            />
                            <span>
                              {cand.empresa} (linha {cand.rowIndex})
                            </span>
                          </span>
                          <span className="font-medium tabular-nums">
                            {cand.metaMensal !== null ? formatBRL(cand.metaMensal) : 'Sem meta'}
                          </span>
                        </label>
                      ))}
                    </div>
                  ))}
                </div>
              )}
            </div>
          )}
        </div>
      )}

      {/* Modal de edição individual (somente Admin) */}
      {userIsAdmin && editingRow && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/50 flex items-center justify-center p-4"
          onClick={() => setEditingRow(null)}
        >
          <div
            className="bg-white w-full max-w-md rounded-xl border border-slate-200 shadow-2xl p-5 space-y-4"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="flex items-start justify-between gap-2">
              <div className="min-w-0">
                <h3 className="text-sm font-semibold text-slate-900">
                  Editar meta e categoria
                </h3>
                <p className="text-xs text-slate-500 truncate mt-0.5" title={editingRow.supplierName}>
                  {editingRow.supplierName}
                </p>
              </div>
              <button
                type="button"
                onClick={() => setEditingRow(null)}
                className="p-1 rounded hover:bg-slate-100 text-slate-500 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="space-y-3">
              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Meta mensal (R$)
                </label>
                <input
                  type="text"
                  disabled={editSemMeta}
                  value={editMetaText}
                  onChange={(e) => setEditMetaText(e.target.value)}
                  placeholder="Ex.: 120.000,00"
                  className="w-full px-3 py-2 text-xs border border-slate-200 rounded-lg bg-white text-slate-900 disabled:bg-slate-100 disabled:text-slate-400 tabular-nums"
                />
                {editingRow.suggestedMeta !== null && editingRow.suggestedMeta > 0 && (
                  <p className="text-[11px] text-slate-500 mt-1">
                    Sugestão pelos últimos {pluralize(editingRow.suggestedBaseMonthsCount, 'mês fechado', 'meses fechados')}:{' '}
                    <button
                      type="button"
                      onClick={() => {
                        setEditSemMeta(false);
                        setEditMetaText(editingRow.suggestedMeta!.toFixed(2).replace('.', ','));
                      }}
                      className="text-slate-800 underline font-medium cursor-pointer"
                    >
                      {formatBRL(editingRow.suggestedMeta)}
                    </button>
                  </p>
                )}
              </div>

              <label className="inline-flex items-center gap-2 text-xs text-slate-700 cursor-pointer select-none">
                <input
                  type="checkbox"
                  checked={editSemMeta}
                  onChange={(e) => setEditSemMeta(e.target.checked)}
                  className="w-4 h-4 rounded border-slate-300 text-slate-900"
                />
                <span>Sem meta</span>
              </label>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Categoria
                </label>
                <select
                  value={editCategoryId}
                  onChange={(e) => setEditCategoryId(e.target.value)}
                  className="w-full px-3 py-2 text-xs border border-slate-200 rounded-lg bg-white text-slate-900"
                >
                  {categories.map((cat) => (
                    <option key={cat.id} value={cat.id}>
                      {cat.name}
                    </option>
                  ))}
                </select>
              </div>
            </div>

            <div className="flex items-center justify-between pt-3 border-t border-slate-100">
              <div>
                {editingRow.isManualOverride && (
                  <button
                    type="button"
                    onClick={handleRevertEditToSuggested}
                    className="inline-flex items-center gap-1.5 text-xs text-slate-600 hover:text-slate-900 cursor-pointer"
                  >
                    <RotateCcw className="w-3.5 h-3.5" />
                    <span>Voltar à sugestão</span>
                  </button>
                )}
              </div>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => setEditingRow(null)}
                  className="px-3 py-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 text-xs font-medium text-slate-700 cursor-pointer"
                >
                  Cancelar
                </button>
                <button
                  type="button"
                  onClick={handleSaveEditModal}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg bg-slate-900 hover:bg-slate-800 text-white text-xs font-medium cursor-pointer"
                >
                  <Check className="w-3.5 h-3.5" />
                  <span>Salvar</span>
                </button>
              </div>
            </div>
          </div>
        </div>
      )}

      {/* Modal de confirmação em lote: Aplicar sugestão aos fornecedores sem meta */}
      {userIsAdmin && showBulkModal && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/50 flex items-center justify-center p-4"
          onClick={() => setShowBulkModal(false)}
        >
          <div
            className="bg-white w-full max-w-2xl max-h-[85vh] rounded-xl border border-slate-200 shadow-2xl flex flex-col overflow-hidden"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between">
              <div>
                <h3 className="text-sm font-semibold text-slate-900">
                  Aplicar sugestão aos fornecedores sem meta definida
                </h3>
                <p className="text-xs text-slate-500 mt-0.5">
                  {pluralize(
                    bulkSuggestedCandidates.length,
                    'fornecedor receberá',
                    'fornecedores receberão'
                  )}{' '}
                  a meta sugerida como meta definida. Metas já definidas não serão alteradas.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setShowBulkModal(false)}
                className="p-1 rounded hover:bg-slate-100 text-slate-500 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="flex-1 overflow-y-auto">
              <table className="w-full border-collapse">
                <thead className="bg-slate-50 border-b border-slate-200 sticky top-0">
                  <tr>
                    <th className="py-2 px-4 text-left text-xs font-semibold text-slate-700">
                      Fornecedor
                    </th>
                    <th className="py-2 px-4 text-left text-xs font-semibold text-slate-700">
                      Base
                    </th>
                    <th className="py-2 px-4 text-right text-xs font-semibold text-slate-700">
                      Meta a definir
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {bulkSuggestedCandidates.map((cand) => (
                    <tr
                      key={cand.cnpj14 || cand.supplierName}
                      className="border-b border-slate-100 bg-white"
                    >
                      <td className="py-2 px-4 text-xs text-slate-800">{cand.supplierName}</td>
                      <td className="py-2 px-4 text-xs text-slate-500 whitespace-nowrap">
                        {pluralize(cand.suggestedBaseMonthsCount, 'mês fechado', 'meses fechados')}
                      </td>
                      <td className="py-2 px-4 text-xs text-right font-medium text-slate-900 tabular-nums whitespace-nowrap">
                        {cand.suggestedMeta !== null ? formatBRL(cand.suggestedMeta) : '—'}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>

            <div className="px-5 py-3.5 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-2">
              <button
                type="button"
                onClick={() => setShowBulkModal(false)}
                className="px-3 py-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-100 text-xs font-medium text-slate-700 cursor-pointer"
              >
                Cancelar
              </button>
              <button
                type="button"
                onClick={handleApplyBulkSuggestions}
                className="px-3.5 py-1.5 rounded-lg bg-slate-900 hover:bg-slate-800 text-white text-xs font-medium cursor-pointer"
              >
                Confirmar e salvar ({bulkSuggestedCandidates.length})
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
