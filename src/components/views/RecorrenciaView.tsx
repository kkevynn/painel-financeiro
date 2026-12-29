import React, { useState, useMemo, useEffect, useDeferredValue } from 'react';
import {
  Repeat,
  Plus,
  Trash2,
  Search,
  Download,
  ArrowUpDown,
  X,
  Pencil,
  RotateCcw,
  AlertTriangle,
  CheckCircle2,
  CheckSquare,
  Square,
  Check,
  Building2,
  UserPlus,
  ChevronLeft,
  ChevronRight,
  Loader2,
  TrendingUp,
} from 'lucide-react';
import { loadXlsx } from '../../utils/lazyLibs';
import {
  FileData,
  DashboardMetrics,
  RecurringSupplier,
  ManualRecurringSupplierEntry,
} from '../../types';
import {
  getManualRecurringSuppliers,
  addManualRecurringSupplier,
  addMultipleManualRecurringSuppliers,
  updateManualRecurringSupplier,
  removeManualRecurringSupplier,
  clearAllManualRecurringSuppliers,
  calculateManualRecurringMetrics,
} from '../../utils/recorrenciaService';
import { formatBRL } from '../../utils/excelParser';
import { LABEL_OB_AO, LABEL_OB_AO_UPPER } from '../../utils/situacoesSigef';
import {
  PageHeader,
  KpiCard,
  SectionCard,
  DATA_TABLE_CLASSES,
  Badge,
  InlineAlert,
  UiButton,
  formatCompactBRL,
} from '../common/ui';

interface RecorrenciaViewProps {
  metrics: DashboardMetrics;
  files: FileData[];
}

type SortField =
  | 'name'
  | 'totalValue'
  | 'ppProntasValue'
  | 'liqObedeceValue'
  | 'liqNaoObedeceValue';

export const RecorrenciaView: React.FC<RecorrenciaViewProps> = ({ metrics, files }) => {
  const [manualList, setManualList] = useState<ManualRecurringSupplierEntry[]>([]);
  const [searchTerm, setSearchTerm] = useState('');
  const deferredSearchTerm = useDeferredValue(searchTerm);
  const [filterActiveOnly, setFilterActiveOnly] = useState<boolean>(false);
  const [sortField, setSortField] = useState<SortField>('totalValue');
  const [sortOrder, setSortOrder] = useState<'desc' | 'asc'>('desc');

  // Pagination state for fluid table rendering
  const [currentPage, setCurrentPage] = useState(1);
  const [pageSize, setPageSize] = useState<number>(50);

  // Modal state for adding supplier
  const [isAddModalOpen, setIsAddModalOpen] = useState(false);
  const [addMode, setAddMode] = useState<'multi' | 'manual'>('multi');
  const [selectedCreditorKeys, setSelectedCreditorKeys] = useState<Set<string>>(new Set());
  const [supplierInputName, setSupplierInputName] = useState('');
  const [supplierInputCnpj, setSupplierInputCnpj] = useState('');
  const [supplierInputNotes, setSupplierInputNotes] = useState('');
  const [modalSearchFilter, setModalSearchFilter] = useState('');
  const deferredModalSearchFilter = useDeferredValue(modalSearchFilter);
  const [formError, setFormError] = useState<string | null>(null);

  // Modal state for editing supplier
  const [editingSupplier, setEditingSupplier] = useState<ManualRecurringSupplierEntry | null>(null);
  const [editName, setEditName] = useState('');
  const [editCnpj, setEditCnpj] = useState('');
  const [editNotes, setEditNotes] = useState('');
  const [editError, setEditError] = useState<string | null>(null);

  // Modal state for deleting confirmation
  const [supplierToDelete, setSupplierToDelete] = useState<{ id: string; name: string; cnpj: string } | null>(null);

  // Modal state for reset confirmation
  const [isResetConfirmOpen, setIsResetConfirmOpen] = useState(false);

  // Toast notification
  const [toastMessage, setToastMessage] = useState<string | null>(null);

  const showToast = (msg: string) => {
    setToastMessage(msg);
    setTimeout(() => {
      setToastMessage((current) => (current === msg ? null : current));
    }, 3000);
  };

  // Load manual list on mount and listen to cloud sync updates
  useEffect(() => {
    const syncList = () => {
      setManualList(getManualRecurringSuppliers());
    };
    syncList();
    window.addEventListener('finance_recurring_changed', syncList);
    return () => {
      window.removeEventListener('finance_recurring_changed', syncList);
    };
  }, []);

  // Compute calculated metrics
  const summary = useMemo(() => {
    return calculateManualRecurringMetrics(files, manualList, metrics.consolidatedSuppliers);
  }, [files, manualList, metrics.consolidatedSuppliers]);

  // List of all suppliers found in files for easy selection in Add modal
  const availableCreditorsFromFiles = useMemo(() => {
    if (!metrics.consolidatedSuppliers) return [];
    return metrics.consolidatedSuppliers;
  }, [metrics.consolidatedSuppliers]);

  // Filtered available suppliers for modal selection
  const filteredModalCreditors = useMemo(() => {
    if (!deferredModalSearchFilter.trim()) {
      return availableCreditorsFromFiles;
    }
    const q = deferredModalSearchFilter.toLowerCase().trim();
    return availableCreditorsFromFiles.filter(
      (s) => s.name.toLowerCase().includes(q) || s.cnpj.toLowerCase().includes(q)
    );
  }, [availableCreditorsFromFiles, deferredModalSearchFilter]);

  // Filter and sort display list
  const displaySuppliers = useMemo(() => {
    return summary.suppliers
      .filter((s) => {
        if (filterActiveOnly && s.totalCount === 0) return false;
        if (!deferredSearchTerm.trim()) return true;
        const q = deferredSearchTerm.toLowerCase().trim();
        return (
          s.name.toLowerCase().includes(q) ||
          s.cnpj.toLowerCase().includes(q) ||
          (s.notes && s.notes.toLowerCase().includes(q))
        );
      })
      .sort((a, b) => {
        let valA: any = a[sortField] || 0;
        let valB: any = b[sortField] || 0;

        if (typeof valA === 'string') {
          valA = (valA as string).toLowerCase();
          valB = (valB as string).toLowerCase();
        }

        if (valA < valB) return sortOrder === 'asc' ? -1 : 1;
        if (valA > valB) return sortOrder === 'asc' ? 1 : -1;
        return 0;
      });
  }, [summary.suppliers, filterActiveOnly, deferredSearchTerm, sortField, sortOrder]);

  // Reset page when filter or sorting changes
  useEffect(() => {
    setCurrentPage(1);
  }, [deferredSearchTerm, filterActiveOnly, sortField, sortOrder, pageSize]);

  // Pagination calculation
  const totalPages = pageSize === 0 ? 1 : Math.ceil(displaySuppliers.length / pageSize) || 1;
  const paginatedSuppliers = useMemo(() => {
    if (pageSize === 0) return displaySuppliers;
    const start = (currentPage - 1) * pageSize;
    return displaySuppliers.slice(start, start + pageSize);
  }, [displaySuppliers, currentPage, pageSize]);

  const toggleSort = (field: SortField) => {
    if (sortField === field) {
      setSortOrder(sortOrder === 'asc' ? 'desc' : 'asc');
    } else {
      setSortField(field);
      setSortOrder('desc');
    }
  };

  // Toggle multi-selection for a creditor
  const toggleSelectCreditor = (creditor: { name: string; cnpj: string }) => {
    const key = `${creditor.cnpj || 'NI'}__${creditor.name}`;
    setSelectedCreditorKeys((prev) => {
      const next = new Set(prev);
      if (next.has(key)) {
        next.delete(key);
      } else {
        next.add(key);
      }
      return next;
    });
  };

  // Select/Deselect all filtered
  const handleToggleSelectAllFiltered = () => {
    const next = new Set(selectedCreditorKeys);
    const allFilteredSelected =
      filteredModalCreditors.length > 0 &&
      filteredModalCreditors.every((c) => next.has(`${c.cnpj || 'NI'}__${c.name}`));

    if (allFilteredSelected) {
      filteredModalCreditors.forEach((c) => next.delete(`${c.cnpj || 'NI'}__${c.name}`));
    } else {
      filteredModalCreditors.forEach((c) => next.add(`${c.cnpj || 'NI'}__${c.name}`));
    }
    setSelectedCreditorKeys(next);
  };

  // Add multiple selected creditors
  const handleAddMultipleSelected = () => {
    if (selectedCreditorKeys.size === 0) return;

    const creditorsToAdd: { name: string; cnpj: string; notes?: string }[] = [];
    availableCreditorsFromFiles.forEach((c) => {
      const key = `${c.cnpj || 'NI'}__${c.name}`;
      if (selectedCreditorKeys.has(key)) {
        creditorsToAdd.push({
          name: c.name,
          cnpj: c.cnpj || 'N/I',
          notes: '',
        });
      }
    });

    if (creditorsToAdd.length > 0) {
      const { updatedList, addedCount } = addMultipleManualRecurringSuppliers(creditorsToAdd);
      setManualList(updatedList);
      setSelectedCreditorKeys(new Set());
      setIsAddModalOpen(false);
      showToast(
        addedCount === 1
          ? '1 fornecedor adicionado aos recorrentes com sucesso!'
          : `${addedCount} fornecedores adicionados aos recorrentes com sucesso!`
      );
    }
  };

  // Handle Add Single Supplier Manually
  const handleSaveNewSupplier = (e: React.FormEvent) => {
    e.preventDefault();
    if (!supplierInputName.trim() && !supplierInputCnpj.trim()) {
      setFormError('Informe o Nome ou CNPJ do fornecedor.');
      return;
    }

    const updated = addManualRecurringSupplier({
      name: supplierInputName.trim() || 'FORNECEDOR SEM NOME',
      cnpj: supplierInputCnpj.trim() || 'N/I',
      notes: supplierInputNotes.trim(),
    });

    setManualList(updated);
    setSupplierInputName('');
    setSupplierInputCnpj('');
    setSupplierInputNotes('');
    setModalSearchFilter('');
    setFormError(null);
    setIsAddModalOpen(false);
    showToast('Fornecedor adicionado aos recorrentes com sucesso!');
  };

  // Open Edit Modal
  const handleOpenEditModal = (supplier: RecurringSupplier) => {
    const entry = manualList.find((m) => m.id === supplier.id) || {
      id: supplier.id || '',
      name: supplier.name,
      cnpj: supplier.cnpj,
      notes: supplier.notes || '',
      createdAt: new Date().toISOString(),
    };
    setEditingSupplier(entry);
    setEditName(entry.name);
    setEditCnpj(entry.cnpj !== 'N/I' ? entry.cnpj : '');
    setEditNotes(entry.notes || '');
    setEditError(null);
  };

  // Save Edit
  const handleSaveEdit = (e: React.FormEvent) => {
    e.preventDefault();
    if (!editingSupplier) return;
    if (!editName.trim() && !editCnpj.trim()) {
      setEditError('Informe o Nome ou CNPJ do fornecedor.');
      return;
    }

    const updated = updateManualRecurringSupplier(editingSupplier.id, {
      name: editName.trim() || 'FORNECEDOR SEM NOME',
      cnpj: editCnpj.trim() || 'N/I',
      notes: editNotes.trim(),
    });

    setManualList(updated);
    setEditingSupplier(null);
    setEditError(null);
    showToast('Fornecedor atualizado com sucesso!');
  };

  // Quick select from modal list for manual form
  const handleSelectFromExisting = (item: { name: string; cnpj: string }) => {
    setSupplierInputName(item.name);
    setSupplierInputCnpj(item.cnpj !== 'N/I' ? item.cnpj : '');
    setAddMode('manual');
  };

  // Confirm and execute delete
  const handleConfirmDelete = () => {
    if (!supplierToDelete) return;
    const targetKey = supplierToDelete.id || supplierToDelete.cnpj || supplierToDelete.name;
    const updated = removeManualRecurringSupplier(targetKey);
    setManualList(updated);
    setSupplierToDelete(null);
    showToast(`"${supplierToDelete.name}" foi removido da lista.`);
  };

  // Reset list
  const handleConfirmReset = () => {
    const reset = clearAllManualRecurringSuppliers(true);
    setManualList(reset);
    setIsResetConfirmOpen(false);
    showToast('Lista restaurada para o padrão inicial.');
  };

  const [isExporting, setIsExporting] = useState(false);

  // Export to Excel
  const handleExportExcel = async () => {
    if (!displaySuppliers.length || isExporting) return;

    setIsExporting(true);
    try {
      const XLSX = await loadXlsx();
      const dataToExport = displaySuppliers.map((s) => ({
        FORNECEDOR: s.name,
        CNPJ: s.cnpj,
        OBSERVAÇÕES: s.notes || '-',
        [`${LABEL_OB_AO_UPPER} (R$)`]: (s.basePpsValue || s.ppProntasValue || 0),
        'LIQUIDAÇÃO OBEDECE (R$)': s.liqObedeceValue || 0,
        'LIQUIDAÇÃO NÃO OBEDECE (R$)': s.liqNaoObedeceValue || 0,
        'VALOR TOTAL (R$)': s.totalValue,
      }));

      const worksheet = XLSX.utils.json_to_sheet(dataToExport);
      const workbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(workbook, worksheet, 'Fornecedores_Recorrentes');
      XLSX.writeFile(
        workbook,
        `Fornecedores_Recorrentes_${new Date().toISOString().slice(0, 10)}.xlsx`
      );
    } finally {
      setIsExporting(false);
    }
  };

  const isAllFilteredSelected =
    filteredModalCreditors.length > 0 &&
    filteredModalCreditors.every((c) => selectedCreditorKeys.has(`${c.cnpj || 'NI'}__${c.name}`));

  return (
    <div className="space-y-6">
      {/* Toast Notification */}
      {toastMessage && (
        <div
          role="status"
          className="fixed bottom-6 right-6 z-50 bg-white text-slate-900 border border-emerald-200 px-4 py-3 rounded-xl shadow-lg flex items-center gap-2.5 text-xs font-medium animate-in fade-in slide-in-from-bottom-2"
        >
          <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0" />
          <span>{toastMessage}</span>
        </div>
      )}

      <PageHeader
        title="Fornecedores Recorrentes"
        subtitle="Gestão e acompanhamento contínuo de prestadores, concessionárias e contratos permanentes da SESAP/FES."
        actions={
          <>
            <UiButton
              variant="secondary"
              size="sm"
              onClick={handleExportExcel}
              disabled={isExporting || displaySuppliers.length === 0}
              title="Exportar para Excel"
            >
              {isExporting ? (
                <>
                  <Loader2 className="w-4 h-4 animate-spin text-emerald-700" />
                  <span>Exportando...</span>
                </>
              ) : (
                <>
                  <Download className="w-4 h-4 text-emerald-700" />
                  <span>Exportar Excel</span>
                </>
              )}
            </UiButton>
            <UiButton
              variant="primary"
              size="sm"
              onClick={() => {
                setFormError(null);
                setSelectedCreditorKeys(new Set());
                setAddMode(availableCreditorsFromFiles.length > 0 ? 'multi' : 'manual');
                setIsAddModalOpen(true);
              }}
            >
              <Plus className="w-4 h-4" />
              <span>Adicionar fornecedor</span>
            </UiButton>
          </>
        }
        moreActions={[
          {
            id: 'restore-defaults',
            label: 'Restaurar lista padrão',
            description: 'Reinicia os recorrentes para a configuração inicial',
            icon: <RotateCcw className="w-4 h-4" />,
            onClick: () => setIsResetConfirmOpen(true),
          },
        ]}
      />

      {/* 1. Top Summary Metrics */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 gap-4">
        <KpiCard
          label="Fornecedores cadastrados"
          value={summary.totalRegistered.toLocaleString('pt-BR')}
          support="Contratos permanentes monitorados"
          tone="slate"
          icon={<Repeat className="w-4 h-4" />}
        />

        <KpiCard
          label="Com movimentação nos arquivos"
          value={summary.totalWithTransactions.toLocaleString('pt-BR')}
          support={`de ${summary.totalRegistered} cadastrados`}
          tone="emerald"
          icon={<CheckCircle2 className="w-4 h-4" />}
        />

        <KpiCard
          label="Valor total recorrente"
          value={formatCompactBRL(summary.totalRecurringValue, 100_000_000)}
          fullValue={formatBRL(summary.totalRecurringValue)}
          support="Soma consolidada nas etapas ativas"
          tone="teal"
          icon={<TrendingUp className="w-4 h-4" />}
        />
      </div>

      {/* 2. Main Table Card */}
      <SectionCard
        noPadding
        title="Lista de fornecedores recorrentes"
        subtitle={`${displaySuppliers.length} de ${manualList.length} fornecedores exibidos`}
        footer={
          totalPages > 1 && pageSize > 0 ? (
            <div className="flex flex-col sm:flex-row items-center justify-between gap-3">
              <span className="tabular-nums">
                Exibindo <strong className="font-semibold text-slate-900">{paginatedSuppliers.length}</strong> de{' '}
                <strong className="font-semibold text-slate-900">{displaySuppliers.length}</strong> fornecedores (cadastrados: {manualList.length})
              </span>
              <div className="flex items-center gap-1.5">
                <button
                  type="button"
                  onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                  disabled={currentPage === 1}
                  aria-label="Página anterior"
                  className="p-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-40 disabled:cursor-not-allowed transition cursor-pointer"
                  title="Página anterior"
                >
                  <ChevronLeft className="w-4 h-4" />
                </button>
                <span className="px-2.5 py-1 font-medium text-slate-700 tabular-nums">
                  Página {currentPage} de {totalPages}
                </span>
                <button
                  type="button"
                  onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
                  disabled={currentPage === totalPages}
                  aria-label="Próxima página"
                  className="p-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-40 disabled:cursor-not-allowed transition cursor-pointer"
                  title="Próxima página"
                >
                  <ChevronRight className="w-4 h-4" />
                </button>
              </div>
            </div>
          ) : undefined
        }
      >
        {/* Controls Bar */}
        <div className="px-4 sm:px-5 py-3.5 border-b border-slate-100 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div className="relative flex-1 max-w-md">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              placeholder="Pesquisar fornecedor cadastrado ou CNPJ..."
              aria-label="Pesquisar fornecedor recorrente"
              className="w-full pl-9 pr-3 py-1.5 bg-white border border-slate-200 rounded-lg text-sm text-slate-800 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600"
            />
          </div>

          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => setFilterActiveOnly(!filterActiveOnly)}
              className={`px-3 py-1.5 text-xs font-medium rounded-lg border transition cursor-pointer ${
                filterActiveOnly
                  ? 'bg-emerald-50 text-emerald-800 border-emerald-300'
                  : 'bg-white text-slate-700 border-slate-200 hover:bg-slate-50'
              }`}
            >
              {filterActiveOnly ? 'Apenas com movimentação' : 'Todos os cadastrados'}
            </button>

            <div className="flex items-center gap-1.5 text-xs text-slate-600 bg-white px-2.5 py-1.5 rounded-lg border border-slate-200">
              <span>Exibir:</span>
              <select
                value={pageSize}
                onChange={(e) => setPageSize(Number(e.target.value))}
                aria-label="Quantidade por página"
                className="bg-transparent border-none font-medium text-slate-800 text-xs cursor-pointer focus:outline-none"
              >
                <option value={25}>25</option>
                <option value={50}>50</option>
                <option value={100}>100</option>
                <option value={0}>Todos</option>
              </select>
            </div>
          </div>
        </div>

        {/* Recurrence Table */}
        <div className={`${DATA_TABLE_CLASSES.container} max-h-[600px] overflow-y-auto`}>
          <table className={DATA_TABLE_CLASSES.table}>
            <thead className={DATA_TABLE_CLASSES.thead}>
              <tr>
                <th className={`${DATA_TABLE_CLASSES.th} w-12 text-center`}>#</th>
                <th className={`${DATA_TABLE_CLASSES.th} min-w-[260px]`}>
                  <button
                    type="button"
                    onClick={() => toggleSort('name')}
                    className="inline-flex items-center gap-1 hover:text-emerald-700 cursor-pointer"
                  >
                    <span>Fornecedor / CNPJ</span>
                    <ArrowUpDown className="w-3.5 h-3.5 text-slate-400" />
                  </button>
                </th>
                <th className={`${DATA_TABLE_CLASSES.th} min-w-[190px]`}>Observação / Contrato</th>
                <th className={`${DATA_TABLE_CLASSES.thRight} min-w-[140px]`}>
                  <button
                    type="button"
                    onClick={() => toggleSort('ppProntasValue')}
                    className="inline-flex items-center justify-end gap-1 w-full hover:text-emerald-700 cursor-pointer"
                  >
                    <span>{LABEL_OB_AO}</span>
                    <ArrowUpDown className="w-3.5 h-3.5 text-slate-400" />
                  </button>
                </th>
                <th className={`${DATA_TABLE_CLASSES.thRight} min-w-[155px]`}>
                  <button
                    type="button"
                    onClick={() => toggleSort('liqObedeceValue')}
                    className="inline-flex items-center justify-end gap-1 w-full hover:text-emerald-700 cursor-pointer"
                  >
                    <span>Liquidado - Obedece</span>
                    <ArrowUpDown className="w-3.5 h-3.5 text-slate-400" />
                  </button>
                </th>
                <th className={`${DATA_TABLE_CLASSES.thRight} min-w-[165px]`}>
                  <button
                    type="button"
                    onClick={() => toggleSort('liqNaoObedeceValue')}
                    className="inline-flex items-center justify-end gap-1 w-full hover:text-emerald-700 cursor-pointer"
                  >
                    <span>Liquidado - Não Obedece</span>
                    <ArrowUpDown className="w-3.5 h-3.5 text-slate-400" />
                  </button>
                </th>
                <th className={`${DATA_TABLE_CLASSES.thRight} min-w-[150px]`}>
                  <button
                    type="button"
                    onClick={() => toggleSort('totalValue')}
                    className="inline-flex items-center justify-end gap-1 w-full hover:text-emerald-700 cursor-pointer text-slate-900"
                  >
                    <span>Valor total</span>
                    <ArrowUpDown className="w-3.5 h-3.5 text-slate-400" />
                  </button>
                </th>
                <th className={`${DATA_TABLE_CLASSES.th} text-center min-w-[100px]`}>Ações</th>
              </tr>
            </thead>

            <tbody className={DATA_TABLE_CLASSES.tbody}>
              {paginatedSuppliers.length === 0 ? (
                <tr>
                  <td colSpan={8} className="py-12 text-center text-sm text-slate-500">
                    Nenhum fornecedor recorrente cadastrado ou localizado. Clique em &ldquo;Adicionar fornecedor&rdquo; para cadastrar.
                  </td>
                </tr>
              ) : (
                paginatedSuppliers.map((supplier, idx) => {
                  const realIndex = pageSize === 0 ? idx + 1 : (currentPage - 1) * pageSize + idx + 1;
                  const basePpsVal = supplier.basePpsValue || supplier.ppProntasValue || 0;
                  return (
                    <tr
                      key={`rec_row_${supplier.id || `${supplier.cnpj || 'NI'}_${supplier.name}_${idx}`}`}
                      className={DATA_TABLE_CLASSES.tr}
                    >
                      <td className={`${DATA_TABLE_CLASSES.td} text-center font-mono text-xs text-slate-500 tabular-nums`}>
                        {realIndex}
                      </td>

                      <td className={DATA_TABLE_CLASSES.td}>
                        <div className="space-y-0.5">
                          <span
                            className="font-medium text-slate-900 block truncate max-w-xs sm:max-w-md text-sm"
                            title={supplier.name}
                          >
                            {supplier.name}
                          </span>
                          <span className="text-xs font-mono text-slate-500 whitespace-nowrap block">
                            {supplier.cnpj !== 'N/I' ? supplier.cnpj : 'CNPJ não informado'}
                          </span>
                        </div>
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.td} text-xs text-slate-600`}>
                        {supplier.notes ? (
                          <span className="line-clamp-2" title={supplier.notes}>
                            {supplier.notes}
                          </span>
                        ) : (
                          <span className="text-slate-400">—</span>
                        )}
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.tdNum} ${basePpsVal > 0 ? 'text-emerald-800' : 'text-slate-400'}`}>
                        {basePpsVal > 0 ? formatBRL(basePpsVal) : '—'}
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.tdNum} ${supplier.liqObedeceValue > 0 ? 'text-sky-800' : 'text-slate-400'}`}>
                        {supplier.liqObedeceValue > 0 ? formatBRL(supplier.liqObedeceValue) : '—'}
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.tdNum} ${supplier.liqNaoObedeceValue > 0 ? 'text-amber-800' : 'text-slate-400'}`}>
                        {supplier.liqNaoObedeceValue > 0 ? formatBRL(supplier.liqNaoObedeceValue) : '—'}
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.tdNum} font-semibold text-slate-900`}>
                        {formatBRL(supplier.totalValue)}
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.td} text-center whitespace-nowrap`}>
                        <div className="flex items-center justify-center gap-1">
                          <button
                            type="button"
                            onClick={() => handleOpenEditModal(supplier)}
                            aria-label={`Editar ${supplier.name}`}
                            className="p-1.5 text-slate-500 hover:text-emerald-700 hover:bg-emerald-50 rounded-lg transition cursor-pointer"
                            title="Editar dados e observações do fornecedor"
                          >
                            <Pencil className="w-4 h-4 shrink-0" />
                          </button>

                          <button
                            type="button"
                            onClick={() => {
                              setSupplierToDelete({
                                id: supplier.id || '',
                                name: supplier.name,
                                cnpj: supplier.cnpj,
                              });
                            }}
                            aria-label={`Excluir ${supplier.name}`}
                            className="p-1.5 text-slate-500 hover:text-rose-700 hover:bg-rose-50 rounded-lg transition cursor-pointer"
                            title="Excluir da lista de fornecedores recorrentes"
                          >
                            <Trash2 className="w-4 h-4 shrink-0" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>
      </SectionCard>

      {/* 3. Modal: Adicionar Fornecedor */}
      {isAddModalOpen && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="modal-add-rec-title"
        >
          <div className="bg-white rounded-xl max-w-3xl w-full p-5 sm:p-6 shadow-xl border border-slate-200 space-y-5 max-h-[90vh] flex flex-col">
            <div className="flex items-center justify-between border-b border-slate-100 pb-3.5">
              <div className="flex items-center gap-3">
                <div className="w-9 h-9 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-700 flex items-center justify-center shrink-0">
                  <Plus className="w-4 h-4" />
                </div>
                <div>
                  <h3 id="modal-add-rec-title" className="text-base font-semibold text-slate-900">
                    Adicionar fornecedores recorrentes
                  </h3>
                  <p className="text-xs text-slate-500">
                    Selecione múltiplos favorecidos das planilhas ou cadastre manualmente.
                  </p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setIsAddModalOpen(false)}
                aria-label="Fechar modal"
                className="p-1.5 text-slate-400 hover:text-slate-700 hover:bg-slate-100 rounded-lg transition cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            {/* Mode Switcher Tabs */}
            <div className="flex flex-wrap items-center gap-1.5 bg-slate-100 p-1 rounded-lg self-start">
              <button
                type="button"
                onClick={() => setAddMode('multi')}
                className={`px-3 py-1.5 text-xs font-medium rounded-md transition inline-flex items-center gap-1.5 cursor-pointer ${
                  addMode === 'multi'
                    ? 'bg-white text-emerald-800 shadow-2xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <CheckSquare className="w-3.5 h-3.5" />
                <span>Seleção múltipla ({availableCreditorsFromFiles.length})</span>
              </button>

              <button
                type="button"
                onClick={() => setAddMode('manual')}
                className={`px-3 py-1.5 text-xs font-medium rounded-md transition inline-flex items-center gap-1.5 cursor-pointer ${
                  addMode === 'manual'
                    ? 'bg-white text-emerald-800 shadow-2xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <UserPlus className="w-3.5 h-3.5" />
                <span>Cadastro manual individual</span>
              </button>
            </div>

            {/* Multi-select mode */}
            {addMode === 'multi' && (
              <div className="space-y-4 flex-1 flex flex-col min-h-0">
                {availableCreditorsFromFiles.length === 0 ? (
                  <div className="p-8 text-center bg-slate-50 rounded-xl border border-dashed border-slate-200 space-y-1.5">
                    <Building2 className="w-8 h-8 text-slate-400 mx-auto" />
                    <p className="text-sm font-medium text-slate-700">
                      Nenhuma planilha importada no momento.
                    </p>
                    <p className="text-xs text-slate-500">
                      Use a aba &ldquo;Cadastro manual individual&rdquo; para adicionar fornecedores.
                    </p>
                  </div>
                ) : (
                  <>
                    <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
                      <div className="relative flex-1">
                        <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                        <input
                          type="text"
                          value={modalSearchFilter}
                          onChange={(e) => setModalSearchFilter(e.target.value)}
                          placeholder="Buscar por favorecido ou CNPJ..."
                          className="w-full pl-9 pr-3 py-1.5 bg-white border border-slate-200 rounded-lg text-sm focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600"
                        />
                      </div>

                      <div className="flex items-center gap-2 shrink-0">
                        <UiButton
                          variant="secondary"
                          size="sm"
                          onClick={handleToggleSelectAllFiltered}
                        >
                          {isAllFilteredSelected ? (
                            <>
                              <Square className="w-3.5 h-3.5 text-slate-600" />
                              <span>Desmarcar filtrados</span>
                            </>
                          ) : (
                            <>
                              <CheckSquare className="w-3.5 h-3.5 text-emerald-700" />
                              <span>Selecionar todos ({filteredModalCreditors.length})</span>
                            </>
                          )}
                        </UiButton>

                        {selectedCreditorKeys.size > 0 && (
                          <UiButton
                            variant="danger"
                            size="sm"
                            onClick={() => setSelectedCreditorKeys(new Set())}
                          >
                            Limpar ({selectedCreditorKeys.size})
                          </UiButton>
                        )}
                      </div>
                    </div>

                    <div className="flex-1 overflow-y-auto max-h-72 border border-slate-200 rounded-xl divide-y divide-slate-100 bg-white">
                      {filteredModalCreditors.length === 0 ? (
                        <div className="p-6 text-center text-sm text-slate-500">
                          Nenhum favorecido encontrado com o filtro &ldquo;{modalSearchFilter}&rdquo;.
                        </div>
                      ) : (
                        filteredModalCreditors.map((c, i) => {
                          const key = `${c.cnpj || 'NI'}__${c.name}`;
                          const isSelected = selectedCreditorKeys.has(key);
                          const isAlreadyRecurring = manualList.some(
                            (m) =>
                              (m.cnpj !== 'N/I' && m.cnpj === c.cnpj) ||
                              m.name.trim().toLowerCase() === c.name.trim().toLowerCase()
                          );

                          return (
                            <div
                              key={`modal_cred_${i}`}
                              onClick={() => toggleSelectCreditor(c)}
                              className={`px-3.5 py-2.5 flex items-center justify-between gap-2 text-xs transition cursor-pointer select-none ${
                                isSelected
                                  ? 'bg-emerald-50/80 border-l-4 border-emerald-600'
                                  : 'hover:bg-slate-50'
                              }`}
                            >
                              <div className="flex items-center gap-3 min-w-0 flex-1">
                                <input
                                  type="checkbox"
                                  checked={isSelected}
                                  onChange={() => {}}
                                  className="w-4 h-4 rounded text-emerald-600 focus:ring-emerald-500 cursor-pointer shrink-0 accent-emerald-600"
                                />

                                <div className="min-w-0 flex-1">
                                  <div className="flex items-center gap-2">
                                    <span className="font-medium text-slate-900 truncate block text-sm">
                                      {c.name}
                                    </span>
                                    {isAlreadyRecurring && (
                                      <Badge tone="amber">Já cadastrado</Badge>
                                    )}
                                  </div>
                                  <div className="flex items-center gap-3 text-xs text-slate-500 font-mono mt-0.5">
                                    <span>{c.cnpj || 'CNPJ não informado'}</span>
                                    {c.totalValue > 0 && (
                                      <span className="text-slate-700 font-medium tabular-nums">
                                        {formatBRL(c.totalValue)}
                                      </span>
                                    )}
                                  </div>
                                </div>
                              </div>

                              <button
                                type="button"
                                onClick={(e) => {
                                  e.stopPropagation();
                                  handleSelectFromExisting(c);
                                }}
                                className="text-xs font-medium text-slate-500 hover:text-emerald-700 px-2 py-1 rounded-lg hover:bg-slate-100 shrink-0 transition cursor-pointer"
                                title="Preencher no formulário manual"
                              >
                                Editar manual &rarr;
                              </button>
                            </div>
                          );
                        })
                      )}
                    </div>

                    <div className="flex items-center justify-between pt-3 border-t border-slate-100">
                      <span className="text-xs text-slate-600 tabular-nums">
                        <strong className="font-semibold text-slate-900">{selectedCreditorKeys.size}</strong>{' '}
                        {selectedCreditorKeys.size === 1 ? 'fornecedor selecionado' : 'fornecedores selecionados'}
                      </span>

                      <div className="flex items-center gap-2">
                        <UiButton variant="secondary" size="sm" onClick={() => setIsAddModalOpen(false)}>
                          Cancelar
                        </UiButton>
                        <UiButton
                          variant="primary"
                          size="sm"
                          onClick={handleAddMultipleSelected}
                          disabled={selectedCreditorKeys.size === 0}
                        >
                          <Check className="w-4 h-4" />
                          <span>
                            Adicionar {selectedCreditorKeys.size > 0 ? `(${selectedCreditorKeys.size}) ` : ''}aos recorrentes
                          </span>
                        </UiButton>
                      </div>
                    </div>
                  </>
                )}
              </div>
            )}

            {/* Manual single entry mode */}
            {addMode === 'manual' && (
              <form onSubmit={handleSaveNewSupplier} className="space-y-4">
                {formError && <InlineAlert tipo="erro">{formError}</InlineAlert>}

                <div className="space-y-1.5">
                  <label className="text-xs font-medium text-slate-700 block">
                    Nome / Razão Social do fornecedor *
                  </label>
                  <input
                    type="text"
                    value={supplierInputName}
                    onChange={(e) => setSupplierInputName(e.target.value)}
                    placeholder="Ex: WHITE MARTINS GASES INDUSTRIAIS"
                    className="w-full px-3.5 py-2 bg-white border border-slate-200 rounded-lg text-sm text-slate-900 focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600"
                  />
                </div>

                <div className="space-y-1.5">
                  <label className="text-xs font-medium text-slate-700 block">
                    CNPJ (opcional, recomendado para cruzamento exato)
                  </label>
                  <input
                    type="text"
                    value={supplierInputCnpj}
                    onChange={(e) => setSupplierInputCnpj(e.target.value)}
                    placeholder="Ex: 35.820.448/0001-30"
                    className="w-full px-3.5 py-2 bg-white border border-slate-200 rounded-lg text-sm text-slate-900 focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600 font-mono"
                  />
                </div>

                <div className="space-y-1.5">
                  <label className="text-xs font-medium text-slate-700 block">
                    Observações / Tipo de contrato (opcional)
                  </label>
                  <input
                    type="text"
                    value={supplierInputNotes}
                    onChange={(e) => setSupplierInputNotes(e.target.value)}
                    placeholder="Ex: Contrato continuado de oxigênio / locação"
                    className="w-full px-3.5 py-2 bg-white border border-slate-200 rounded-lg text-sm text-slate-900 focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600"
                  />
                </div>

                <div className="flex items-center justify-end gap-2 pt-3 border-t border-slate-100">
                  <UiButton variant="secondary" size="sm" onClick={() => setIsAddModalOpen(false)}>
                    Cancelar
                  </UiButton>
                  <UiButton type="submit" variant="primary" size="sm">
                    Salvar fornecedor
                  </UiButton>
                </div>
              </form>
            )}
          </div>
        </div>
      )}

      {/* 4. Modal: Editar Fornecedor Recorrente */}
      {editingSupplier && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4"
          role="dialog"
          aria-modal="true"
          aria-labelledby="modal-edit-rec-title"
        >
          <div className="bg-white rounded-xl max-w-lg w-full p-5 sm:p-6 shadow-xl border border-slate-200 space-y-5 flex flex-col">
            <div className="flex items-center justify-between border-b border-slate-100 pb-3.5">
              <div className="flex items-center gap-2.5">
                <div className="w-8 h-8 rounded-lg bg-sky-50 border border-sky-200 text-sky-700 flex items-center justify-center">
                  <Pencil className="w-4 h-4" />
                </div>
                <h3 id="modal-edit-rec-title" className="text-base font-semibold text-slate-900">
                  Editar fornecedor recorrente
                </h3>
              </div>
              <button
                type="button"
                onClick={() => setEditingSupplier(null)}
                aria-label="Fechar modal"
                className="p-1.5 text-slate-400 hover:text-slate-700 hover:bg-slate-100 rounded-lg transition cursor-pointer"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            <form onSubmit={handleSaveEdit} className="space-y-4">
              {editError && <InlineAlert tipo="erro">{editError}</InlineAlert>}

              <div className="space-y-1.5">
                <label className="text-xs font-medium text-slate-700 block">
                  Nome / Razão Social <span className="text-rose-600">*</span>
                </label>
                <input
                  type="text"
                  value={editName}
                  onChange={(e) => setEditName(e.target.value)}
                  className="w-full px-3.5 py-2 bg-white border border-slate-200 rounded-lg text-sm text-slate-900 focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600"
                  required
                />
              </div>

              <div className="space-y-1.5">
                <label className="text-xs font-medium text-slate-700 block">CNPJ</label>
                <input
                  type="text"
                  value={editCnpj}
                  onChange={(e) => setEditCnpj(e.target.value)}
                  placeholder="00.000.000/0000-00"
                  className="w-full px-3.5 py-2 bg-white border border-slate-200 rounded-lg text-sm font-mono text-slate-900 focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600"
                />
              </div>

              <div className="space-y-1.5">
                <label className="text-xs font-medium text-slate-700 block">
                  Observações / Tipo de contrato
                </label>
                <input
                  type="text"
                  value={editNotes}
                  onChange={(e) => setEditNotes(e.target.value)}
                  placeholder="Ex: Fornecimento contínuo de gases"
                  className="w-full px-3.5 py-2 bg-white border border-slate-200 rounded-lg text-sm text-slate-900 focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600"
                />
              </div>

              <div className="flex items-center justify-end gap-2 pt-3 border-t border-slate-100">
                <UiButton variant="secondary" size="sm" onClick={() => setEditingSupplier(null)}>
                  Cancelar
                </UiButton>
                <UiButton type="submit" variant="primary" size="sm">
                  Salvar alterações
                </UiButton>
              </div>
            </form>
          </div>
        </div>
      )}

      {/* 5. Modal: Confirmação de Exclusão */}
      {supplierToDelete && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="bg-white rounded-xl max-w-md w-full p-5 sm:p-6 shadow-xl border border-slate-200 space-y-4">
            <div className="flex items-start gap-3">
              <div className="w-10 h-10 rounded-lg bg-rose-50 border border-rose-200 text-rose-700 flex items-center justify-center shrink-0">
                <AlertTriangle className="w-5 h-5" />
              </div>
              <div>
                <h3 className="text-base font-semibold text-slate-900">Excluir fornecedor</h3>
                <p className="text-xs text-slate-600 mt-0.5">
                  Deseja remover este fornecedor da lista de recorrentes?
                </p>
              </div>
            </div>

            <div className="bg-slate-50 p-3.5 rounded-xl border border-slate-200 text-xs space-y-1">
              <div className="font-medium text-slate-900 text-sm">{supplierToDelete.name}</div>
              <div className="text-slate-500 font-mono">{supplierToDelete.cnpj}</div>
            </div>

            <div className="flex items-center justify-end gap-2 pt-2">
              <UiButton variant="secondary" size="sm" onClick={() => setSupplierToDelete(null)}>
                Cancelar
              </UiButton>
              <UiButton variant="danger" size="sm" onClick={handleConfirmDelete}>
                Confirmar exclusão
              </UiButton>
            </div>
          </div>
        </div>
      )}

      {/* 6. Modal: Confirmação de Restauração */}
      {isResetConfirmOpen && (
        <div
          className="fixed inset-0 z-50 bg-slate-900/50 backdrop-blur-xs flex items-center justify-center p-4"
          role="dialog"
          aria-modal="true"
        >
          <div className="bg-white rounded-xl max-w-md w-full p-5 sm:p-6 shadow-xl border border-slate-200 space-y-4">
            <div className="flex items-start gap-3">
              <div className="w-10 h-10 rounded-lg bg-amber-50 border border-amber-200 text-amber-700 flex items-center justify-center shrink-0">
                <RotateCcw className="w-5 h-5" />
              </div>
              <div>
                <h3 className="text-base font-semibold text-slate-900">Restaurar lista padrão</h3>
                <p className="text-xs text-slate-600 mt-0.5">
                  Isso irá redefinir os fornecedores recorrentes para a configuração inicial.
                </p>
              </div>
            </div>

            <div className="flex items-center justify-end gap-2 pt-2">
              <UiButton variant="secondary" size="sm" onClick={() => setIsResetConfirmOpen(false)}>
                Cancelar
              </UiButton>
              <UiButton variant="primary" size="sm" onClick={handleConfirmReset}>
                Confirmar restauração
              </UiButton>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
