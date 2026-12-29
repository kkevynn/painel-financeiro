import React, { useState, useEffect, useMemo, useDeferredValue } from 'react';
import {
  CheckCircle2,
  Search,
  Building,
  Repeat,
  ExternalLink,
  ChevronLeft,
  ChevronRight,
  TrendingUp,
  FileCheck,
  Edit3,
  Check,
  X,
  ArrowRight,
  Undo2,
  Loader2,
  FileSpreadsheet,
  FileText,
} from 'lucide-react';
import { DashboardMetrics, FileData, ConsolidatedSupplier, CategoryDefinition } from '../../types';
import { formatBRL } from '../../utils/excelParser';
import { OrdemBancariaItem } from '../../utils/ordemBancariaParser';
import {
  collectAttendedSuppliersOBs,
  exportAttendedSuppliersOBsToExcel,
  exportAttendedSuppliersOBsToPdf,
} from '../../utils/fornecedoresAtendidosObService';
import { getManualRecurringSuppliers } from '../../utils/recorrenciaService';
import {
  getCurrentMonthKey,
  formatMonthFull,
  getAvailableMonthKeys,
  getAllAtendimentos,
  getSupplierStorageKey,
  toggleSupplierAtendimento,
  updateSupplierAtendimentoObs,
  subscribeToAtendimentos,
  AtendimentoMensalRecord,
} from '../../utils/atendimentoMensalService';
import {
  getCategories,
  getSupplierOverrides,
  subscribeToCategories,
  categorizeSupplier,
  COLOR_MAP,
} from '../../utils/categoryService';
import {
  PageHeader,
  KpiCard,
  SectionCard,
  DATA_TABLE_CLASSES,
  StatusDot,
  EmptyState,
  InlineAlert,
  UiButton,
  formatCompactBRL,
} from '../common/ui';

interface FornecedoresMesViewProps {
  metrics: DashboardMetrics;
  files: FileData[];
  ordensBancariasList?: OrdemBancariaItem[] | null;
  onOpenCompanyAudit?: (supplier: { name: string; cnpj: string }) => void;
  onNavigateToTab?: (tab: string) => void;
}

export const FornecedoresMesView: React.FC<FornecedoresMesViewProps> = ({
  metrics,
  files,
  ordensBancariasList,
  onOpenCompanyAudit,
  onNavigateToTab,
}) => {
  // Current month vs selected month
  const currentMonthKey = useMemo(() => getCurrentMonthKey(), []);
  const [selectedMonthKey, setSelectedMonthKey] = useState<string>(currentMonthKey);
  const availableMonths = useMemo(() => getAvailableMonthKeys(14), []);

  // Filter & Search states
  const [searchTerm, setSearchTerm] = useState('');
  const deferredSearchTerm = useDeferredValue(searchTerm);
  const [filterType, setFilterType] = useState<'all' | 'recorrentes' | 'com_obs' | 'sem_obs'>('all');
  const [editingObsKey, setEditingObsKey] = useState<string | null>(null);
  const [obsText, setObsText] = useState('');

  // Pagination for fluid table rendering
  const [currentPage, setCurrentPage] = useState(1);
  const pageSize = 50;

  // Live attendance data
  const [allRecords, setAllRecords] = useState<Record<string, AtendimentoMensalRecord>>(() => getAllAtendimentos());

  // Recurring suppliers set
  const [recurringKeysSet, setRecurringKeysSet] = useState<Set<string>>(new Set());
  const [categoryOverrides, setCategoryOverrides] = useState<Record<string, string>>(() => getSupplierOverrides());
  const [allCategories, setAllCategories] = useState<CategoryDefinition[]>(() => getCategories());

  useEffect(() => {
    // Load recurring set
    const recList = getManualRecurringSuppliers();
    const set = new Set<string>();
    recList.forEach((r) => {
      if (r.cnpj && r.cnpj !== 'N/I') set.add(r.cnpj.replace(/\D/g, ''));
      if (r.name) set.add(r.name.trim().toUpperCase());
    });
    setRecurringKeysSet(set);

    // Subscribe to live monthly attendance changes
    const unsubscribeAtendimentos = subscribeToAtendimentos(() => {
      setAllRecords({ ...getAllAtendimentos() });
    });

    const unsubscribeCategories = subscribeToCategories(() => {
      setCategoryOverrides(getSupplierOverrides());
      setAllCategories(getCategories());
    });

    return () => {
      unsubscribeAtendimentos();
      unsubscribeCategories();
    };
  }, []);

  const isSupplierRecurring = (name: string, cnpj?: string) => {
    const cnpjDigits = (cnpj || '').replace(/\D/g, '');
    if (cnpjDigits.length === 14 && recurringKeysSet.has(cnpjDigits)) return true;
    if (name && recurringKeysSet.has(name.trim().toUpperCase())) return true;
    return false;
  };

  // Build the list of ONLY suppliers marked as attended in selectedMonthKey
  const attendedSuppliers = useMemo(() => {
    // Map of currently consolidated suppliers for quick metric lookup
    const metricsMap = new Map<string, ConsolidatedSupplier>();
    (metrics.consolidatedSuppliers || []).forEach((sup) => {
      const key = getSupplierStorageKey(sup.name, sup.cnpj);
      metricsMap.set(key, sup);
    });

    const attendedList: {
      name: string;
      cnpj: string;
      totalValue: number;
      ppProntasValue: number;
      liqObedeceValue: number;
      liqNaoObedeceValue: number;
      enviadasBancoValue: number;
      totalCount: number;
      isRec: boolean;
      recordId: string;
      record: AtendimentoMensalRecord;
      observacao: string;
      dataAtendimento: string | null;
    }[] = [];

    const seenKeys = new Set<string>();

    // 1. Iterate over attendance records stored for selectedMonthKey
    Object.values(allRecords).forEach((rec) => {
      if (rec.monthKey === selectedMonthKey && rec.atendido) {
        const supKey = getSupplierStorageKey(rec.supplierName, rec.cnpj);
        seenKeys.add(supKey);
        const metricData = metricsMap.get(supKey);
        const isRec = rec.isRecurring || (metricData ? isSupplierRecurring(metricData.name, metricData.cnpj) : isSupplierRecurring(rec.supplierName, rec.cnpj));

        attendedList.push({
          name: metricData?.name || rec.supplierName,
          cnpj: metricData?.cnpj || rec.cnpj || 'N/I',
          totalValue: metricData?.totalValue || 0,
          ppProntasValue: metricData?.ppProntasValue || 0,
          liqObedeceValue: metricData?.liqObedeceValue || 0,
          liqNaoObedeceValue: metricData?.liqNaoObedeceValue || 0,
          enviadasBancoValue: metricData?.enviadasBancoValue || 0,
          totalCount: metricData?.totalCount || 0,
          isRec,
          recordId: rec.id,
          record: rec,
          observacao: rec.observacao || '',
          dataAtendimento: rec.dataAtendimento || null,
        });
      }
    });

    // 2. Also check consolidated suppliers from active metrics if they have a matching attended record
    (metrics.consolidatedSuppliers || []).forEach((sup) => {
      const supKey = getSupplierStorageKey(sup.name, sup.cnpj);
      if (!seenKeys.has(supKey)) {
        const recordId = `${selectedMonthKey}_${supKey}`;
        const rec = allRecords[recordId];
        if (rec?.atendido) {
          seenKeys.add(supKey);
          attendedList.push({
            name: sup.name,
            cnpj: sup.cnpj || 'N/I',
            totalValue: sup.totalValue || 0,
            ppProntasValue: sup.ppProntasValue || 0,
            liqObedeceValue: sup.liqObedeceValue || 0,
            liqNaoObedeceValue: sup.liqNaoObedeceValue || 0,
            enviadasBancoValue: sup.enviadasBancoValue || 0,
            totalCount: sup.totalCount || 0,
            isRec: isSupplierRecurring(sup.name, sup.cnpj),
            recordId,
            record: rec,
            observacao: rec.observacao || '',
            dataAtendimento: rec.dataAtendimento || null,
          });
        }
      }
    });

    // Ordenar alfabeticamente por fornecedor (A → Z)
    return attendedList.sort((a, b) =>
      a.name.localeCompare(b.name, 'pt-BR', { sensitivity: 'base' })
    );
  }, [metrics.consolidatedSuppliers, allRecords, selectedMonthKey, recurringKeysSet]);

  // Filtered attended suppliers by search and type
  const filteredSuppliers = useMemo(() => {
    return attendedSuppliers.filter((sup) => {
      // Search term
      if (deferredSearchTerm.trim()) {
        const query = deferredSearchTerm.toLowerCase().trim();
        const matchesName = sup.name.toLowerCase().includes(query);
        const matchesCnpj = (sup.cnpj || '').includes(query);
        const matchesObs = (sup.observacao || '').toLowerCase().includes(query);
        if (!matchesName && !matchesCnpj && !matchesObs) return false;
      }

      // Filter classification
      if (filterType === 'recorrentes' && !sup.isRec) return false;
      if (filterType === 'com_obs' && !sup.observacao.trim()) return false;
      if (filterType === 'sem_obs' && sup.observacao.trim()) return false;

      return true;
    });
  }, [attendedSuppliers, deferredSearchTerm, filterType]);

  // Reset page on filter or month change
  useEffect(() => {
    setCurrentPage(1);
  }, [deferredSearchTerm, filterType, selectedMonthKey]);

  // Paginated slice
  const totalPages = Math.ceil(filteredSuppliers.length / pageSize) || 1;
  const paginatedSuppliers = useMemo(() => {
    const start = (currentPage - 1) * pageSize;
    return filteredSuppliers.slice(start, start + pageSize);
  }, [filteredSuppliers, currentPage, pageSize]);

  // Statistics for selected month (exclusively for attended suppliers)
  const stats = useMemo(() => {
    const totalAtendidos = attendedSuppliers.length;
    const recorrentesAtendidos = attendedSuppliers.filter((s) => s.isRec).length;
    const comObservacao = attendedSuppliers.filter((s) => s.observacao.trim()).length;
    const valorTotalAtendido = attendedSuppliers.reduce((acc, s) => acc + s.totalValue, 0);

    return {
      totalAtendidos,
      recorrentesAtendidos,
      comObservacao,
      valorTotalAtendido,
    };
  }, [attendedSuppliers]);

  // Navigation handlers for months
  const handlePrevMonth = () => {
    const idx = availableMonths.findIndex((m) => m.key === selectedMonthKey);
    if (idx > 0) {
      setSelectedMonthKey(availableMonths[idx - 1].key);
    }
  };

  const handleNextMonth = () => {
    const idx = availableMonths.findIndex((m) => m.key === selectedMonthKey);
    if (idx !== -1 && idx < availableMonths.length - 1) {
      setSelectedMonthKey(availableMonths[idx + 1].key);
    }
  };

  // Toggle/unmark attendance
  const handleUnmarkAttendance = (supplier: typeof attendedSuppliers[0]) => {
    toggleSupplierAtendimento(
      supplier.name,
      supplier.cnpj,
      supplier.isRec,
      selectedMonthKey
    );
    setAllRecords({ ...getAllAtendimentos() });
  };

  // Observations inline editing
  const handleStartEditObs = (supplier: typeof attendedSuppliers[0]) => {
    setEditingObsKey(supplier.recordId);
    setObsText(supplier.observacao || '');
  };

  const handleSaveObs = (supplier: typeof attendedSuppliers[0]) => {
    updateSupplierAtendimentoObs(
      supplier.name,
      supplier.cnpj,
      selectedMonthKey,
      obsText.trim()
    );
    setEditingObsKey(null);
    setAllRecords({ ...getAllAtendimentos() });
  };

  const [exportingFormat, setExportingFormat] = useState<'excel' | 'pdf' | null>(null);
  const [exportNotice, setExportNotice] = useState<string | null>(null);

  // Ordens Bancárias pertencentes EXCLUSIVAMENTE aos fornecedores selecionados como atendidos
  const attendedSuppliersOBs = useMemo(
    () => collectAttendedSuppliersOBs(filteredSuppliers, files, ordensBancariasList, metrics),
    [filteredSuppliers, files, ordensBancariasList, metrics]
  );

  // Exportar Excel contendo apenas as Ordens Bancárias em situação AO dos fornecedores atendidos (organizado por fornecedor A-Z)
  const handleExportExcelOBs = () => {
    if (filteredSuppliers.length === 0 || exportingFormat) return;
    if (attendedSuppliersOBs.length === 0) {
      setExportNotice('Nenhuma Ordem Bancária na situação AO localizada para os fornecedores atendidos selecionados.');
      setTimeout(() => setExportNotice(null), 5000);
      return;
    }

    setExportNotice(null);
    setExportingFormat('excel');
    setTimeout(() => {
      try {
        exportAttendedSuppliersOBsToExcel(
          attendedSuppliersOBs,
          formatMonthFull(selectedMonthKey),
          selectedMonthKey
        );
      } finally {
        setExportingFormat(null);
      }
    }, 150);
  };

  // Exportar PDF contendo apenas as Ordens Bancárias em situação AO dos fornecedores atendidos (organizado por fornecedor A-Z)
  const handleExportPdfOBs = () => {
    if (filteredSuppliers.length === 0 || exportingFormat) return;
    if (attendedSuppliersOBs.length === 0) {
      setExportNotice('Nenhuma Ordem Bancária na situação AO localizada para os fornecedores atendidos selecionados.');
      setTimeout(() => setExportNotice(null), 5000);
      return;
    }

    setExportNotice(null);
    setExportingFormat('pdf');
    setTimeout(() => {
      try {
        exportAttendedSuppliersOBsToPdf(
          attendedSuppliersOBs,
          formatMonthFull(selectedMonthKey),
          selectedMonthKey,
          filteredSuppliers.length
        );
      } finally {
        setExportingFormat(null);
      }
    }, 150);
  };

  return (
    <div className="space-y-6 pb-16">
      <PageHeader
        title="Fornecedores Atendidos no Mês"
        subtitle={`Acompanhamento mensal de credores atendidos em ${formatMonthFull(selectedMonthKey)}.`}
        actions={
          <div className="flex items-center gap-1 bg-white p-1 rounded-lg border border-slate-200 shadow-2xs">
            <button
              type="button"
              onClick={handlePrevMonth}
              aria-label="Mês anterior"
              className="p-1.5 rounded-md hover:bg-slate-100 text-slate-600 hover:text-slate-900 transition cursor-pointer"
              title="Mês anterior"
            >
              <ChevronLeft className="w-4 h-4" />
            </button>

            <select
              value={selectedMonthKey}
              onChange={(e) => setSelectedMonthKey(e.target.value)}
              aria-label="Selecionar mês de referência"
              className="bg-transparent font-medium text-xs text-slate-800 py-1 px-2 focus:outline-none cursor-pointer"
            >
              {availableMonths.map((m) => (
                <option key={m.key} value={m.key}>
                  {m.label} {m.isCurrent ? '• Mês atual' : ''}
                </option>
              ))}
            </select>

            <button
              type="button"
              onClick={handleNextMonth}
              aria-label="Próximo mês"
              className="p-1.5 rounded-md hover:bg-slate-100 text-slate-600 hover:text-slate-900 transition cursor-pointer"
              title="Próximo mês"
            >
              <ChevronRight className="w-4 h-4" />
            </button>

            {selectedMonthKey !== currentMonthKey && (
              <UiButton
                variant="ghost"
                size="sm"
                onClick={() => setSelectedMonthKey(currentMonthKey)}
                className="text-emerald-700 hover:text-emerald-800 hover:bg-emerald-50"
                title="Voltar para o mês corrente"
              >
                Mês atual
              </UiButton>
            )}
          </div>
        }
      />

      {/* KPI Cards for the selected month */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <KpiCard
          label="Fornecedores atendidos"
          value={stats.totalAtendidos.toLocaleString('pt-BR')}
          support={formatMonthFull(selectedMonthKey)}
          tone="emerald"
          icon={<CheckCircle2 className="w-4 h-4" />}
        />

        <KpiCard
          label="Recorrentes atendidos"
          value={stats.recorrentesAtendidos.toLocaleString('pt-BR')}
          support="Marcados na lista de recorrentes"
          tone="sky"
          icon={<Repeat className="w-4 h-4" />}
        />

        <KpiCard
          label="Valor total atendido"
          value={formatCompactBRL(stats.valorTotalAtendido, 100_000_000)}
          fullValue={formatBRL(stats.valorTotalAtendido)}
          support="Soma no painel atual"
          tone="teal"
          icon={<TrendingUp className="w-4 h-4" />}
        />

        <KpiCard
          label="Com anotação / PP"
          value={stats.comObservacao.toLocaleString('pt-BR')}
          support={`${Math.max(0, stats.totalAtendidos - stats.comObservacao)} sem anotação`}
          tone="slate"
          icon={<FileCheck className="w-4 h-4" />}
        />
      </div>

      {/* Main Content: Table or Empty State */}
      {attendedSuppliers.length === 0 ? (
        <EmptyState
          icon={<CheckCircle2 className="w-6 h-6 text-emerald-700" />}
          title={`Nenhum fornecedor marcado como atendido em ${formatMonthFull(selectedMonthKey)}`}
          description='Nesta aba são exibidos apenas os credores marcados como atendidos. Para marcar um fornecedor, vá ao Painel Geral e clique em "Atendido" na tabela principal.'
          action={
            onNavigateToTab ? (
              <UiButton variant="primary" onClick={() => onNavigateToTab('painel')}>
                <span>Ir para o Painel Geral</span>
                <ArrowRight className="w-4 h-4" />
              </UiButton>
            ) : undefined
          }
        />
      ) : (
        <SectionCard
          noPadding
          title="Credores atendidos"
          subtitle={`${filteredSuppliers.length} de ${attendedSuppliers.length} fornecedores exibidos`}
          actions={
            <div className="flex flex-wrap items-center gap-2">
              <UiButton
                variant="secondary"
                size="sm"
                onClick={handleExportPdfOBs}
                disabled={exportingFormat !== null}
                title="Gerar PDF apenas com as Ordens Bancárias em situação AO dos fornecedores atendidos"
              >
                {exportingFormat === 'pdf' ? (
                  <>
                    <Loader2 className="w-3.5 h-3.5 animate-spin text-rose-600" />
                    <span>Gerando...</span>
                  </>
                ) : (
                  <>
                    <FileText className="w-3.5 h-3.5 text-rose-600" />
                    <span>PDF OBs AO ({attendedSuppliersOBs.length})</span>
                  </>
                )}
              </UiButton>
              <UiButton
                variant="primary"
                size="sm"
                onClick={handleExportExcelOBs}
                disabled={exportingFormat !== null}
                title="Gerar Excel apenas com as Ordens Bancárias em situação AO dos fornecedores atendidos"
              >
                {exportingFormat === 'excel' ? (
                  <>
                    <Loader2 className="w-3.5 h-3.5 animate-spin" />
                    <span>Gerando...</span>
                  </>
                ) : (
                  <>
                    <FileSpreadsheet className="w-3.5 h-3.5" />
                    <span>Excel OBs AO ({attendedSuppliersOBs.length})</span>
                  </>
                )}
              </UiButton>
            </div>
          }
        >
          {/* Search & Filter bar */}
          <div className="px-4 sm:px-5 py-3.5 border-b border-slate-100 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
            <div className="relative flex-1 max-w-md">
              <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                placeholder="Buscar por favorecido, CNPJ ou anotação..."
                aria-label="Buscar fornecedor atendido"
                className="w-full pl-9 pr-3 py-1.5 text-sm bg-white border border-slate-200 rounded-lg text-slate-800 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600"
              />
            </div>

            <div className="flex flex-wrap items-center gap-1 bg-slate-100 p-1 rounded-lg">
              <button
                type="button"
                onClick={() => setFilterType('all')}
                className={`px-2.5 py-1 text-xs font-medium rounded-md transition cursor-pointer ${
                  filterType === 'all'
                    ? 'bg-white text-slate-900 shadow-2xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Todos ({attendedSuppliers.length})
              </button>
              <button
                type="button"
                onClick={() => setFilterType('recorrentes')}
                className={`px-2.5 py-1 text-xs font-medium rounded-md transition cursor-pointer ${
                  filterType === 'recorrentes'
                    ? 'bg-white text-sky-800 shadow-2xs'
                    : 'text-slate-600 hover:text-sky-700'
                }`}
              >
                Recorrentes ({stats.recorrentesAtendidos})
              </button>
              <button
                type="button"
                onClick={() => setFilterType('com_obs')}
                className={`px-2.5 py-1 text-xs font-medium rounded-md transition cursor-pointer ${
                  filterType === 'com_obs'
                    ? 'bg-white text-emerald-800 shadow-2xs'
                    : 'text-slate-600 hover:text-emerald-700'
                }`}
              >
                Com anotação ({stats.comObservacao})
              </button>
              <button
                type="button"
                onClick={() => setFilterType('sem_obs')}
                className={`px-2.5 py-1 text-xs font-medium rounded-md transition cursor-pointer ${
                  filterType === 'sem_obs'
                    ? 'bg-white text-slate-900 shadow-2xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Sem anotação ({attendedSuppliers.length - stats.comObservacao})
              </button>
            </div>
          </div>

          {exportNotice && (
            <div className="px-4 sm:px-5 pt-3">
              <InlineAlert
                tipo="aviso"
                action={
                  <button
                    type="button"
                    onClick={() => setExportNotice(null)}
                    aria-label="Fechar aviso"
                    className="p-1 text-amber-800 hover:bg-amber-100 rounded-md cursor-pointer"
                  >
                    <X className="w-4 h-4" />
                  </button>
                }
              >
                {exportNotice}
              </InlineAlert>
            </div>
          )}

          {/* Table */}
          <div className={DATA_TABLE_CLASSES.container}>
            <table className={DATA_TABLE_CLASSES.table}>
              <thead className={DATA_TABLE_CLASSES.thead}>
                <tr>
                  <th className={`${DATA_TABLE_CLASSES.th} w-12 text-center`}>#</th>
                  <th className={`${DATA_TABLE_CLASSES.th} min-w-[260px]`}>Favorecido</th>
                  <th className={`${DATA_TABLE_CLASSES.th} w-40`}>CNPJ</th>
                  <th className={`${DATA_TABLE_CLASSES.th} w-32`}>Classificação</th>
                  <th className={`${DATA_TABLE_CLASSES.th} w-36 text-center`}>Data do atendimento</th>
                  <th className={`${DATA_TABLE_CLASSES.thRight} w-40`}>Valor no painel</th>
                  <th className={`${DATA_TABLE_CLASSES.th} min-w-[220px]`}>Anotação / PP emitida</th>
                  <th className={`${DATA_TABLE_CLASSES.th} w-36 text-center`}>Ações</th>
                </tr>
              </thead>
              <tbody className={DATA_TABLE_CLASSES.tbody}>
                {filteredSuppliers.length === 0 ? (
                  <tr>
                    <td colSpan={8} className="py-12 text-center text-sm text-slate-500">
                      Nenhum fornecedor atende aos critérios da busca.
                    </td>
                  </tr>
                ) : (
                  paginatedSuppliers.map((sup, idx) => {
                    const isEditingObs = editingObsKey === sup.recordId;
                    const realIndex = (currentPage - 1) * pageSize + idx + 1;
                    const cat = categorizeSupplier(sup.name, sup.cnpj, allCategories, categoryOverrides);
                    const isCategorized = cat && cat.id !== 'cat_outros';
                    const catTheme = isCategorized ? (COLOR_MAP[cat.color] || COLOR_MAP.slate) : null;

                    return (
                      <tr
                        key={`atendido_row_${sup.cnpj || 'NI'}_${sup.name}_${selectedMonthKey}_${idx}`}
                        className={`${DATA_TABLE_CLASSES.tr} ${
                          catTheme ? `border-l-4 ${catTheme.borderLeft}` : 'border-l-4 border-l-transparent'
                        }`}
                      >
                        <td className={`${DATA_TABLE_CLASSES.td} text-center text-xs text-slate-500 tabular-nums`}>
                          {realIndex}
                        </td>

                        <td className={DATA_TABLE_CLASSES.td}>
                          <div className="flex flex-col gap-1 items-start">
                            <button
                              type="button"
                              onClick={() => onOpenCompanyAudit && onOpenCompanyAudit({ name: sup.name, cnpj: sup.cnpj })}
                              className="flex items-center gap-2 text-left font-medium text-slate-900 hover:text-emerald-700 transition cursor-pointer group"
                              title="Clique para auditar todas as ocorrências desta empresa"
                            >
                              <Building className="w-4 h-4 text-slate-400 group-hover:text-emerald-600 shrink-0 transition-colors" />
                              <span className="truncate max-w-xs sm:max-w-md group-hover:underline">
                                {sup.name}
                              </span>
                            </button>
                            {catTheme && (
                              <span
                                className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-600 whitespace-nowrap"
                                title={`Categoria: ${cat.name}`}
                              >
                                <span className={`w-2 h-2 rounded-full ${catTheme.badge} shrink-0`} />
                                <span>{cat.name}</span>
                              </span>
                            )}
                          </div>
                        </td>

                        <td className={`${DATA_TABLE_CLASSES.td} font-mono text-xs text-slate-700 whitespace-nowrap`}>
                          {sup.cnpj || 'N/I'}
                        </td>

                        <td className={DATA_TABLE_CLASSES.td}>
                          {sup.isRec ? (
                            <StatusDot tone="sky" label="Recorrente" />
                          ) : (
                            <StatusDot tone="slate" label="Comum" />
                          )}
                        </td>

                        <td className={`${DATA_TABLE_CLASSES.td} text-center font-mono text-xs text-slate-700 tabular-nums`}>
                          {sup.dataAtendimento ? (
                            <span className="inline-flex items-center gap-1 text-emerald-800 font-medium">
                              <CheckCircle2 className="w-3.5 h-3.5 text-emerald-600 shrink-0" />
                              <span>{new Date(sup.dataAtendimento).toLocaleDateString('pt-BR')}</span>
                            </span>
                          ) : (
                            <span className="text-slate-400">—</span>
                          )}
                        </td>

                        <td className={`${DATA_TABLE_CLASSES.tdNum} font-medium text-slate-900`}>
                          {formatBRL(sup.totalValue)}
                        </td>

                        <td className={DATA_TABLE_CLASSES.td}>
                          {isEditingObs ? (
                            <div className="flex items-center gap-1.5">
                              <input
                                type="text"
                                value={obsText}
                                onChange={(e) => setObsText(e.target.value)}
                                placeholder="Ex: PP nº 1234 emitida / Pago"
                                className="w-full px-2.5 py-1 text-xs bg-white border border-emerald-600 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600/30"
                                autoFocus
                                onKeyDown={(e) => {
                                  if (e.key === 'Enter') handleSaveObs(sup);
                                  if (e.key === 'Escape') setEditingObsKey(null);
                                }}
                              />
                              <button
                                type="button"
                                onClick={() => handleSaveObs(sup)}
                                aria-label="Salvar anotação"
                                className="p-1.5 text-emerald-700 hover:bg-emerald-50 rounded-lg transition cursor-pointer"
                                title="Salvar"
                              >
                                <Check className="w-4 h-4" />
                              </button>
                              <button
                                type="button"
                                onClick={() => setEditingObsKey(null)}
                                aria-label="Cancelar edição"
                                className="p-1.5 text-slate-500 hover:bg-slate-100 rounded-lg transition cursor-pointer"
                                title="Cancelar"
                              >
                                <X className="w-4 h-4" />
                              </button>
                            </div>
                          ) : (
                            <button
                              type="button"
                              onClick={() => handleStartEditObs(sup)}
                              className="w-full group flex items-center justify-between gap-2 text-left text-slate-700 hover:text-slate-900 cursor-pointer px-2 py-1 rounded-lg hover:bg-slate-100 transition"
                              title="Clique para editar anotação deste mês"
                            >
                              <span className="truncate text-xs">
                                {sup.observacao || <span className="text-slate-400">+ Adicionar anotação/PP</span>}
                              </span>
                              <Edit3 className="w-3.5 h-3.5 text-slate-400 group-hover:text-slate-700 shrink-0" />
                            </button>
                          )}
                        </td>

                        <td className={`${DATA_TABLE_CLASSES.td} text-center`}>
                          <div className="flex items-center justify-center gap-1.5">
                            <button
                              type="button"
                              onClick={() => handleUnmarkAttendance(sup)}
                              aria-label={`Desmarcar atendimento de ${sup.name}`}
                              className="p-1.5 text-slate-500 hover:text-amber-700 hover:bg-amber-50 rounded-lg transition cursor-pointer"
                              title="Desmarcar atendimento deste fornecedor"
                            >
                              <Undo2 className="w-4 h-4" />
                            </button>
                            <UiButton
                              variant="secondary"
                              size="sm"
                              onClick={() => onOpenCompanyAudit && onOpenCompanyAudit({ name: sup.name, cnpj: sup.cnpj })}
                              title="Extrato de auditoria da empresa"
                            >
                              <span>Extrato</span>
                              <ExternalLink className="w-3.5 h-3.5 text-slate-500" />
                            </UiButton>
                          </div>
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>

          {/* Pagination Controls */}
          {totalPages > 1 && (
            <div className="px-4 sm:px-5 py-3 border-t border-slate-100 flex items-center justify-between text-xs text-slate-600 bg-slate-50/60">
              <span className="tabular-nums">
                Página {currentPage} de {totalPages} ({filteredSuppliers.length} fornecedores atendidos)
              </span>
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  disabled={currentPage === 1}
                  onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                  aria-label="Página anterior"
                  className="p-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-40 disabled:cursor-not-allowed transition cursor-pointer"
                >
                  <ChevronLeft className="w-4 h-4" />
                </button>
                <button
                  type="button"
                  disabled={currentPage === totalPages}
                  onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
                  aria-label="Próxima página"
                  className="p-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-40 disabled:cursor-not-allowed transition cursor-pointer"
                >
                  <ChevronRight className="w-4 h-4" />
                </button>
              </div>
            </div>
          )}
        </SectionCard>
      )}
    </div>
  );
};
