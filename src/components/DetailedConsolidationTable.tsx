import React, { useState, useMemo, useEffect, useDeferredValue, Suspense } from 'react';
import {
  Search,
  Download,
  ArrowUpDown,
  Building2,
  Building,
  Repeat,
  Check,
  Plus,
  ChevronLeft,
  ChevronRight,
  FileSpreadsheet,
  ExternalLink,
  Loader2,
} from 'lucide-react';
import { loadXlsx } from '../utils/lazyLibs';
import { DashboardMetrics, ConsolidatedSupplier, FileData, QuebraOrdemItem, CategoryDefinition } from '../types';
import { formatBRL, parseFavorecidoField, isFonteHeader, resolveEffectiveFavorecidoCol } from '../utils/excelParser';
import { extractFullFonteRecurso, isValidSigefFonteCode } from '../utils/sigefUtils';
import { LABEL_OB_AO, LABEL_OB_AO_UPPER } from '../utils/situacoesSigef';
import { Badge, DATA_TABLE_CLASSES, SectionCard, UiButton } from './common/ui';
import {
  getManualRecurringSuppliers,
  addManualRecurringSupplier,
  removeManualRecurringSupplier,
} from '../utils/recorrenciaService';
import {
  getCurrentMonthKey,
  formatMonthShort,
  formatMonthFull,
  getAllAtendimentos,
  getSupplierStorageKey,
  toggleSupplierAtendimento,
  subscribeToAtendimentos,
  AtendimentoMensalRecord,
} from '../utils/atendimentoMensalService';
import {
  getCategories,
  getSupplierOverrides,
  subscribeToCategories,
  categorizeSupplier,
  COLOR_MAP,
  hasActiveInstitutionalCategory,
  isInstitutionalCategory,
} from '../utils/categoryService';
import { InstitutionalGroupFilter } from '../utils/institutionalTransfersService';
const ExtratoAuditoriaEmpresaModal = React.lazy(() =>
  import('./ExtratoAuditoriaEmpresaModal').then((m) => ({ default: m.ExtratoAuditoriaEmpresaModal }))
);
import { BankAuditRecord } from '../utils/auditCompanyService';
import { OrdemBancariaItem } from '../utils/ordemBancariaParser';
import { CheckCircle2, Clock } from 'lucide-react';
import { InfoHelpButton } from './InfoHelpButton';
import { analyzeNlQueueAging, getSupplierFlagLookupKeys } from '../utils/nlAgingService';
import {
  resolveOfficialSupplierDisplayName,
  subscribeSupplierAliases,
} from '../utils/supplierAliasService';

interface DetailedConsolidationTableProps {
  metrics: DashboardMetrics;
  files?: FileData[];
  quebraOrdemItems?: QuebraOrdemItem[];
  bankRecords?: BankAuditRecord[];
  ordensBancariasList?: OrdemBancariaItem[] | null;
  onOpenCompanyAudit?: (supplier: { name: string; cnpj: string }) => void;
}

type SortField = 'totalValue' | 'ppProntasValue' | 'liqObedeceValue' | 'liqNaoObedeceValue' | 'name' | 'cnpj';

export const DetailedConsolidationTable: React.FC<DetailedConsolidationTableProps> = ({
  metrics,
  files = [],
  quebraOrdemItems = [],
  bankRecords = [],
  ordensBancariasList,
  onOpenCompanyAudit,
}) => {
  const { consolidatedSuppliers, isProcessed } = metrics;

  const [searchTerm, setSearchTerm] = useState('');
  const deferredSearchTerm = useDeferredValue(searchTerm);
  const [sortField, setSortField] = useState<SortField>('totalValue');
  const [sortOrder, setSortOrder] = useState<'desc' | 'asc'>('desc');
  const [filterMode, setFilterMode] = useState<'all' | 'recurring_only' | 'attended_only' | 'pending_only'>('all');
  const [groupFilter, setGroupFilter] = useState<InstitutionalGroupFilter>('all');
  const [fiscalYearFilter, setFiscalYearFilter] = useState<'all' | 'current_year_only' | 'has_prior_year'>('all');
  const [aliasTick, setAliasTick] = useState(0);
  const [recurringKeysSet, setRecurringKeysSet] = useState<Set<string>>(new Set());
  const [attendanceTrigger, setAttendanceTrigger] = useState(0);
  const [allAtendimentosMap, setAllAtendimentosMap] = useState<Record<string, AtendimentoMensalRecord>>(() => getAllAtendimentos());

  const nlAging = useMemo(() => analyzeNlQueueAging(files), [files]);

  // Month reference
  const currentMonthKey = useMemo(() => getCurrentMonthKey(), []);
  const monthShortLabel = useMemo(() => formatMonthShort(currentMonthKey), [currentMonthKey]);
  const monthFullLabel = useMemo(() => formatMonthFull(currentMonthKey), [currentMonthKey]);

  // Modal for internal company audit
  const [internalAuditedSupplier, setInternalAuditedSupplier] = useState<{ name: string; cnpj: string } | null>(null);

  // Pagination state for ultra fluid rendering
  const [currentPage, setCurrentPage] = useState(1);
  const [pageSize, setPageSize] = useState<number>(50);
  const [categoryOverrides, setCategoryOverrides] = useState<Record<string, string>>(() => getSupplierOverrides());
  const [allCategories, setAllCategories] = useState<CategoryDefinition[]>(() => getCategories());

  const handleAuditClick = (supplier: { name: string; cnpj: string }) => {
    if (onOpenCompanyAudit) {
      onOpenCompanyAudit(supplier);
    } else {
      setInternalAuditedSupplier(supplier);
    }
  };

  // Load recurring suppliers and subscribe to attendance and category changes
  useEffect(() => {
    const recList = getManualRecurringSuppliers();
    const set = new Set<string>();
    recList.forEach((r) => {
      if (r.cnpj && r.cnpj !== 'N/I') set.add(r.cnpj.replace(/\D/g, ''));
      if (r.name) set.add(r.name.trim().toUpperCase());
    });
    setRecurringKeysSet(set);

    const unsubscribeAtendimentos = subscribeToAtendimentos(() => {
      setAllAtendimentosMap({ ...getAllAtendimentos() });
      setAttendanceTrigger((prev) => prev + 1);
    });

    const unsubscribeCategories = subscribeToCategories(() => {
      setCategoryOverrides(getSupplierOverrides());
      setAllCategories(getCategories());
    });

    const unsubscribeAliases = subscribeSupplierAliases(() => {
      setAliasTick((t) => t + 1);
    });

    return () => {
      unsubscribeAtendimentos();
      unsubscribeCategories();
      unsubscribeAliases();
    };
  }, []);

  const isSupplierRecurring = (supplier: ConsolidatedSupplier) => {
    const cnpjDigits = (supplier.cnpj || '').replace(/\D/g, '');
    if (cnpjDigits.length === 14 && recurringKeysSet.has(cnpjDigits)) return true;
    if (supplier.name && recurringKeysSet.has(supplier.name.trim().toUpperCase())) return true;
    return false;
  };

  const isSupplierAttendedThisMonth = (supplier: ConsolidatedSupplier) => {
    const supKey = getSupplierStorageKey(supplier.name, supplier.cnpj);
    const recordId = `${currentMonthKey}_${supKey}`;
    return !!allAtendimentosMap[recordId]?.atendido;
  };

  const toggleSupplierAttendance = (supplier: ConsolidatedSupplier) => {
    const isRec = isSupplierRecurring(supplier);
    toggleSupplierAtendimento(supplier.name, supplier.cnpj, isRec, currentMonthKey);
    setAllAtendimentosMap({ ...getAllAtendimentos() });
    setAttendanceTrigger((prev) => prev + 1);
  };

  const toggleSupplierRecurrence = (supplier: ConsolidatedSupplier) => {
    const isCurrently = isSupplierRecurring(supplier);
    const recList = getManualRecurringSuppliers();

    if (isCurrently) {
      // Find matching item and remove
      const match = recList.find(
        (r) =>
          (r.cnpj !== 'N/I' && r.cnpj.replace(/\D/g, '') === (supplier.cnpj || '').replace(/\D/g, '')) ||
          r.name.trim().toUpperCase() === supplier.name.trim().toUpperCase()
      );
      if (match) {
        const updated = removeManualRecurringSupplier(match.id);
        const set = new Set<string>();
        updated.forEach((r) => {
          if (r.cnpj && r.cnpj !== 'N/I') set.add(r.cnpj.replace(/\D/g, ''));
          if (r.name) set.add(r.name.trim().toUpperCase());
        });
        setRecurringKeysSet(set);
      }
    } else {
      // Add
      const updated = addManualRecurringSupplier({
        name: supplier.name,
        cnpj: supplier.cnpj || 'N/I',
        notes: '',
      });
      const set = new Set<string>();
      updated.forEach((r) => {
        if (r.cnpj && r.cnpj !== 'N/I') set.add(r.cnpj.replace(/\D/g, ''));
        if (r.name) set.add(r.name.trim().toUpperCase());
      });
      setRecurringKeysSet(set);
    }
  };

  // Filter and Sort Logic with deferred search
  const filteredSuppliers = useMemo(() => {
    if (!consolidatedSuppliers || consolidatedSuppliers.length === 0) return [];

    const query = deferredSearchTerm.toLowerCase().trim();

    const filtered = consolidatedSuppliers.filter((supplier) => {
      if (filterMode === 'recurring_only' && !isSupplierRecurring(supplier)) {
        return false;
      }
      if (filterMode === 'attended_only' && !isSupplierAttendedThisMonth(supplier)) {
        return false;
      }
      if (filterMode === 'pending_only' && isSupplierAttendedThisMonth(supplier)) {
        return false;
      }

      if (groupFilter !== 'all' && hasActiveInstitutionalCategory(allCategories)) {
        const cat = categorizeSupplier(
          supplier.name,
          supplier.cnpj,
          allCategories,
          categoryOverrides,
          supplier.naturezasDespesa
        );
        const isInst = isInstitutionalCategory(cat);
        if (groupFilter === 'fornecedores' && isInst) return false;
        if (groupFilter === 'repasses' && !isInst) return false;
      }

      if (fiscalYearFilter !== 'all') {
        const flagKeys = getSupplierFlagLookupKeys(supplier.name, supplier.cnpj);
        let hasCurrent = false;
        let hasPrior = false;
        for (const k of flagKeys) {
          const f = nlAging.supplierYearFlags[k];
          if (f?.hasCurrentYearNl) hasCurrent = true;
          if (f?.hasPriorYearNl) hasPrior = true;
        }
        if (fiscalYearFilter === 'has_prior_year' && !hasPrior) {
          return false;
        }
        if (fiscalYearFilter === 'current_year_only' && (!hasCurrent || hasPrior)) {
          return false;
        }
      }

      if (!query) return true;
      const cleanQuery = query.replace(/\D/g, '');
      const cleanCnpj = (supplier.cnpj || '').replace(/\D/g, '');
      const displayName = resolveOfficialSupplierDisplayName(supplier.name, supplier.cnpj).displayName;
      return (
        supplier.name.toLowerCase().includes(query) ||
        displayName.toLowerCase().includes(query) ||
        (supplier.cnpj || '').toLowerCase().includes(query) ||
        (cleanQuery.length >= 3 && cleanCnpj.includes(cleanQuery))
      );
    });

    const isStringField = sortField === 'name' || sortField === 'cnpj';

    // Map each item to its sort key once O(N) instead of during every O(N log N) compare
    const mapped = filtered.map((s, idx) => {
      let key: any = s[sortField] ?? (isStringField ? '' : 0);
      if (isStringField && typeof key === 'string') {
        key = key.toLowerCase();
      }
      return { s, key, idx };
    });

    mapped.sort((a, b) => {
      if (a.key < b.key) return sortOrder === 'asc' ? -1 : 1;
      if (a.key > b.key) return sortOrder === 'asc' ? 1 : -1;
      return a.idx - b.idx;
    });

    return mapped.map((m) => m.s);
  }, [consolidatedSuppliers, filterMode, groupFilter, allCategories, categoryOverrides, fiscalYearFilter, nlAging.supplierYearFlags, aliasTick, recurringKeysSet, attendanceTrigger, deferredSearchTerm, sortField, sortOrder, allAtendimentosMap]);

  // Reset page to 1 when filters or sorting change
  useEffect(() => {
    setCurrentPage(1);
  }, [deferredSearchTerm, filterMode, groupFilter, fiscalYearFilter, sortField, sortOrder, pageSize]);

  // Total pages and paginated slice
  const totalPages = pageSize === 0 ? 1 : Math.ceil(filteredSuppliers.length / pageSize) || 1;
  const paginatedSuppliers = useMemo(() => {
    if (pageSize === 0) return filteredSuppliers;
    const start = (currentPage - 1) * pageSize;
    return filteredSuppliers.slice(start, start + pageSize);
  }, [filteredSuppliers, currentPage, pageSize]);

  const toggleSort = (field: SortField) => {
    if (sortField === field) {
      setSortOrder(sortOrder === 'asc' ? 'desc' : 'asc');
    } else {
      setSortField(field);
      setSortOrder('desc');
    }
  };

  const [isExporting, setIsExporting] = useState(false);

  // Mapa de TODAS as Fontes de Recursos completas por fornecedor (sem omitir nenhum dado das importações)
  const supplierFontesMap = useMemo(() => {
    const byCnpj = new Map<string, Set<string>>();
    const byName = new Map<string, Set<string>>();

    const addFonte = (name: string, cnpj: string, rawFonte: any) => {
      const code = extractFullFonteRecurso(rawFonte);
      if (!code || !isValidSigefFonteCode(code)) return;
      const digits = (cnpj || '').replace(/\D/g, '');
      if (digits.length >= 11) {
        if (!byCnpj.has(digits)) byCnpj.set(digits, new Set());
        byCnpj.get(digits)!.add(code);
        if (digits.length === 14) {
          const root8 = digits.slice(0, 8);
          if (!byCnpj.has(root8)) byCnpj.set(root8, new Set());
          byCnpj.get(root8)!.add(code);
        }
      }
      const normName = (name || '').trim().toUpperCase().replace(/\s+/g, ' ');
      if (normName && normName !== 'NÃO INFORMADO') {
        if (!byName.has(normName)) byName.set(normName, new Set());
        byName.get(normName)!.add(code);
      }
    };

    // 1. Fontes já vinculadas nas Ordens Bancárias
    if (ordensBancariasList && ordensBancariasList.length > 0) {
      ordensBancariasList.forEach((ob) => {
        addFonte(ob.favorecidoName || ob.favorecidoRaw || '', ob.favorecidoCnpj || '', ob.fonteRecurso);
      });
    }

    // 2. Fontes presentes em todas as planilhas importadas (Base de PPs, Obedece, Não Obedece, OBs, etc.)
    if (files && files.length > 0) {
      files.forEach((file) => {
        if (!file.rows || file.rows.length === 0) return;
        const headers = file.headers || Object.keys(file.rows[0] || {});
        const favCol = resolveEffectiveFavorecidoCol(file);
        const fonteCol =
          file.detectedFonteCol ||
          headers.find((h) => isFonteHeader(h)) ||
          '';
        const cnpjCol =
          file.detectedCnpjCol ||
          headers.find((h) => h.toLowerCase().includes('cnpj') || h.toLowerCase().includes('cpf')) ||
          '';

        if (!fonteCol) return;
        file.rows.forEach((row) => {
          const rawFonte = row[fonteCol];
          if (rawFonte === undefined || rawFonte === null || rawFonte === '') return;
          const rawFav = favCol ? String(row[favCol] || '').trim() : '';
          const parsed = parseFavorecidoField(rawFav);
          const rawCnpj = cnpjCol ? String(row[cnpjCol] || '').trim() : parsed.cnpj;
          addFonte(parsed.name || rawFav, rawCnpj || parsed.cnpj || '', rawFonte);
        });
      });
    }

    return { byCnpj, byName };
  }, [files, ordensBancariasList]);

  const getSupplierFullFontes = (supplier: ConsolidatedSupplier): string[] => {
    const found = new Set<string>();
    if (supplier.pagamentosDetalhePorFonte) {
      Object.keys(supplier.pagamentosDetalhePorFonte).forEach((f) => {
        const clean = extractFullFonteRecurso(f);
        if (clean) found.add(clean);
      });
    }
    const digits = (supplier.cnpj || '').replace(/\D/g, '');
    if (digits.length >= 11) {
      supplierFontesMap.byCnpj.get(digits)?.forEach((f) => found.add(f));
      if (digits.length === 14) {
        supplierFontesMap.byCnpj.get(digits.slice(0, 8))?.forEach((f) => found.add(f));
      }
    }
    const normName = (supplier.name || '').trim().toUpperCase().replace(/\s+/g, ' ');
    if (normName) {
      supplierFontesMap.byName.get(normName)?.forEach((f) => found.add(f));
    }
    return Array.from(found).sort();
  };

  const handleExportConsolidatedExcel = async () => {
    if (!filteredSuppliers || filteredSuppliers.length === 0 || isExporting) return;

    setIsExporting(true);
    try {
      const XLSX = await loadXlsx();
      const dataToExport = filteredSuppliers.map((s) => {
        const fontes = getSupplierFullFontes(s);
        return {
          'FAVORECIDO': s.name,
          'CNPJ': s.cnpj,
          'FONTES DE RECURSO': fontes.length > 0 ? fontes.join(', ') : '-',
          'NATUREZAS / SERVIÇOS': (s.naturezasDespesa || []).join('; '),
          [`${LABEL_OB_AO_UPPER} (R$)`]: s.basePpsValue ?? s.ppProntasValue ?? 0,
          'LIQUIDAÇÃO OBEDECE (R$)': s.liqObedeceValue || 0,
          'LIQUIDAÇÃO NÃO OBEDECE (R$)': s.liqNaoObedeceValue || 0,
          'VALOR TOTAL (R$)': s.totalValue,
          'QTD REGISTROS': s.totalCount,
        };
      });

      const worksheet = XLSX.utils.json_to_sheet(dataToExport);
      const workbook = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(workbook, worksheet, 'Tabela_Credores');

      XLSX.writeFile(workbook, `Tabela_Credores_${new Date().toISOString().slice(0, 10)}.xlsx`);
    } finally {
      setIsExporting(false);
    }
  };

  if (!isProcessed) return null;

  return (
    <SectionCard
      title="Credores consolidados"
      subtitle="Valores em andamento por favorecido — clique no nome ou em Extrato para auditar."
      actions={
        <UiButton
          variant="secondary"
          size="sm"
          onClick={handleExportConsolidatedExcel}
          disabled={isExporting}
        >
          {isExporting ? (
            <>
              <Loader2 className="w-4 h-4 animate-spin text-emerald-600" />
              <span>Exportando...</span>
            </>
          ) : (
            <>
              <Download className="w-4 h-4 text-slate-600" />
              <span>Exportar Excel</span>
            </>
          )}
        </UiButton>
      }
      className="space-y-0"
    >
      <div id="tabela-principal" className="space-y-4">
        {/* Barra de busca e filtros */}
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div className="relative w-full lg:w-96">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              placeholder="Buscar por favorecido ou CNPJ..."
              aria-label="Buscar por favorecido ou CNPJ"
              className="w-full pl-9 pr-3.5 py-2 bg-white border border-slate-300 rounded-lg text-sm text-slate-900 placeholder-slate-400 focus:outline-none focus:border-emerald-600 focus:ring-2 focus:ring-emerald-600/20 transition"
            />
          </div>

          <div className="flex flex-wrap items-center gap-2">
            {/* Filtro segmentado */}
            <div className="flex flex-wrap items-center bg-slate-100 p-1 rounded-lg border border-slate-200 gap-1">
              <button
                type="button"
                onClick={() => setFilterMode('all')}
                className={`px-3 py-1.5 rounded-md text-xs font-medium transition-colors cursor-pointer whitespace-nowrap ${
                  filterMode === 'all'
                    ? 'bg-white text-slate-900 shadow-2xs font-semibold'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Todos ({consolidatedSuppliers.length})
              </button>
              <button
                type="button"
                onClick={() => setFilterMode('recurring_only')}
                className={`px-3 py-1.5 rounded-md text-xs font-medium transition-colors flex items-center gap-1.5 cursor-pointer whitespace-nowrap ${
                  filterMode === 'recurring_only'
                    ? 'bg-sky-700 text-white shadow-2xs font-semibold'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <Repeat className="w-3.5 h-3.5" />
                <span>Recorrentes</span>
              </button>
              <button
                type="button"
                onClick={() => setFilterMode('attended_only')}
                className={`px-3 py-1.5 rounded-md text-xs font-medium transition-colors flex items-center gap-1.5 cursor-pointer whitespace-nowrap ${
                  filterMode === 'attended_only'
                    ? 'bg-emerald-700 text-white shadow-2xs font-semibold'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <CheckCircle2 className="w-3.5 h-3.5" />
                <span>Atendidos ({monthShortLabel})</span>
              </button>
              <button
                type="button"
                onClick={() => setFilterMode('pending_only')}
                className={`px-3 py-1.5 rounded-md text-xs font-medium transition-colors flex items-center gap-1.5 cursor-pointer whitespace-nowrap ${
                  filterMode === 'pending_only'
                    ? 'bg-amber-600 text-white shadow-2xs font-semibold'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                <Clock className="w-3.5 h-3.5" />
                <span>Pendentes ({monthShortLabel})</span>
              </button>
            </div>

            {/* Filtro por grupo (Fornecedores vs Repasses institucionais) */}
            {hasActiveInstitutionalCategory(allCategories) && (
              <div className="flex items-center gap-1.5 text-xs text-slate-600 bg-white px-2.5 py-1.5 rounded-lg border border-slate-200">
                <label htmlFor="table-group-filter" className="text-slate-500">
                  Grupo:
                </label>
                <select
                  id="table-group-filter"
                  value={groupFilter}
                  onChange={(e) => {
                    setGroupFilter(e.target.value as InstitutionalGroupFilter);
                    setCurrentPage(1);
                  }}
                  className="bg-transparent border-none font-medium text-slate-800 text-xs cursor-pointer focus:outline-none"
                >
                  <option value="all">Todos</option>
                  <option value="fornecedores">Fornecedores</option>
                  <option value="repasses">Repasses institucionais</option>
                </select>
              </div>
            )}

            {/* Filtro por exercício das NLs na fila */}
            {nlAging.totalQueueCount > 0 && (
              <div className="flex items-center gap-1.5 text-xs text-slate-600 bg-white px-2.5 py-1.5 rounded-lg border border-slate-200">
                <label htmlFor="table-nl-year-filter" className="text-slate-500">
                  Exercício NL:
                </label>
                <select
                  id="table-nl-year-filter"
                  value={fiscalYearFilter}
                  onChange={(e) => setFiscalYearFilter(e.target.value as any)}
                  className="bg-transparent border-none font-medium text-slate-800 text-xs cursor-pointer focus:outline-none"
                >
                  <option value="all">Todos</option>
                  <option value="current_year_only">Somente exercício atual</option>
                  <option value="has_prior_year">Tem NL de exercício anterior</option>
                </select>
              </div>
            )}

            {/* Itens por página */}
            <div className="flex items-center gap-1.5 text-xs text-slate-600 bg-white px-2.5 py-1.5 rounded-lg border border-slate-200">
              <label htmlFor="table-page-size" className="text-slate-500">
                Exibir:
              </label>
              <select
                id="table-page-size"
                value={pageSize}
                onChange={(e) => setPageSize(Number(e.target.value))}
                className="bg-transparent border-none font-medium text-slate-800 text-xs cursor-pointer focus:outline-none"
              >
                <option value={25}>25</option>
                <option value={50}>50</option>
                <option value={100}>100</option>
                <option value={0}>Todos</option>
              </select>
            </div>

            <Badge tone="slate">{filteredSuppliers.length} credores</Badge>
          </div>
        </div>

        {/* Tabela de dados */}
        <div className="border border-slate-200 rounded-xl overflow-hidden">
          <div className="overflow-x-auto overflow-y-auto max-h-[580px] cls-table-wrap">
            <table className={DATA_TABLE_CLASSES.table}>
              <thead className={DATA_TABLE_CLASSES.thead}>
                <tr>
                  <th className="px-3 py-3 w-12 text-center text-xs font-semibold text-slate-500">#</th>
                  <th className="px-4 py-3 min-w-[230px] text-xs font-semibold text-slate-600">
                    <button
                      type="button"
                      onClick={() => toggleSort('name')}
                      className="inline-flex items-center gap-1.5 hover:text-emerald-700 cursor-pointer font-semibold"
                    >
                      <span>Favorecido</span>
                      <ArrowUpDown className="w-3.5 h-3.5 text-slate-400" />
                    </button>
                  </th>
                  <th className="px-3 py-3 text-center min-w-[120px] text-xs font-semibold text-slate-600 whitespace-nowrap">
                    Recorrência
                  </th>
                  <th className="px-3 py-3 min-w-[180px] max-w-[220px] text-xs font-semibold text-slate-600 whitespace-nowrap">
                    Naturezas / Serviços
                  </th>
                  <th className="px-3 py-3 text-center min-w-[130px] text-xs font-semibold text-slate-600 whitespace-nowrap">
                    Mês atual ({monthShortLabel})
                  </th>
                  <th className="px-3 py-3 text-center min-w-[100px] text-xs font-semibold text-slate-600 whitespace-nowrap">
                    Auditoria
                  </th>
                  <th className="px-3 py-3 text-right min-w-[140px] bg-emerald-50/50 text-xs font-semibold text-emerald-800 whitespace-nowrap">
                    <button
                      type="button"
                      onClick={() => toggleSort('ppProntasValue')}
                      className="inline-flex items-center justify-end gap-1 w-full hover:text-emerald-950 cursor-pointer whitespace-nowrap"
                    >
                      <span>{LABEL_OB_AO}</span>
                      <ArrowUpDown className="w-3.5 h-3.5 text-emerald-600" />
                    </button>
                  </th>
                  <th className="px-3 py-3 text-right min-w-[150px] bg-sky-50/50 text-xs font-semibold text-sky-800 whitespace-nowrap">
                    <button
                      type="button"
                      onClick={() => toggleSort('liqObedeceValue')}
                      className="inline-flex items-center justify-end gap-1 w-full hover:text-sky-950 cursor-pointer whitespace-nowrap"
                    >
                      <span>Obedece</span>
                      <ArrowUpDown className="w-3.5 h-3.5 text-sky-600" />
                    </button>
                  </th>
                  <th className="px-3 py-3 text-right min-w-[160px] bg-amber-50/50 text-xs font-semibold text-amber-800 whitespace-nowrap">
                    <button
                      type="button"
                      onClick={() => toggleSort('liqNaoObedeceValue')}
                      className="inline-flex items-center justify-end gap-1 w-full hover:text-amber-950 cursor-pointer whitespace-nowrap"
                    >
                      <span>Não obedece</span>
                      <ArrowUpDown className="w-3.5 h-3.5 text-amber-600" />
                    </button>
                  </th>
                  <th className="px-4 py-3 text-right min-w-[150px] bg-slate-100/80 text-xs font-semibold text-slate-800 whitespace-nowrap">
                    <button
                      type="button"
                      onClick={() => toggleSort('totalValue')}
                      className="inline-flex items-center justify-end gap-1 w-full hover:text-emerald-700 cursor-pointer whitespace-nowrap"
                    >
                      <span>Valor total</span>
                      <ArrowUpDown className="w-3.5 h-3.5 text-slate-500" />
                    </button>
                  </th>
                </tr>
              </thead>
              <tbody className={DATA_TABLE_CLASSES.tbody}>
                {paginatedSuppliers.length === 0 ? (
                  <tr>
                    <td colSpan={10} className="py-12 text-center text-sm text-slate-500">
                      Nenhum favorecido localizado com o termo digitado.
                    </td>
                  </tr>
                ) : (
                  paginatedSuppliers.map((supplier, idx) => {
                    const isRec = isSupplierRecurring(supplier);
                    const isAttended = isSupplierAttendedThisMonth(supplier);
                    const realIndex = pageSize === 0 ? idx + 1 : (currentPage - 1) * pageSize + idx + 1;
                    const cat = categorizeSupplier(
                      supplier.name,
                      supplier.cnpj,
                      allCategories,
                      categoryOverrides,
                      supplier.naturezasDespesa
                    );
                    const isCategorized = cat && cat.id !== 'cat_outros';
                    const isInst = isInstitutionalCategory(cat);
                    const catTheme = isCategorized ? (COLOR_MAP[cat.color] || COLOR_MAP.slate) : null;

                    return (
                      <tr
                        key={`${supplier.cnpj}-${supplier.name}-${idx}`}
                        className={DATA_TABLE_CLASSES.tr}
                      >
                        <td className="py-3 px-3 text-center font-mono text-xs text-slate-500">
                          {realIndex}
                        </td>

                        <td className="py-3 px-4">
                          <div className="flex flex-col gap-1 items-start min-w-0">
                            <div className="flex items-center gap-2 flex-wrap min-w-0">
                              <button
                                type="button"
                                onClick={() => handleAuditClick({ name: supplier.name, cnpj: supplier.cnpj })}
                                className="flex items-center gap-2 text-left text-sm font-medium text-slate-900 hover:text-emerald-700 transition-colors cursor-pointer group min-w-0"
                                title="Abrir extrato de auditoria deste favorecido"
                              >
                                <Building className="w-4 h-4 text-slate-400 group-hover:text-emerald-600 shrink-0" />
                                <span className="truncate max-w-xs sm:max-w-md group-hover:underline">
                                  {resolveOfficialSupplierDisplayName(supplier.name, supplier.cnpj).displayName}
                                </span>
                              </button>
                              {isInst && <Badge tone="violet">Repasse</Badge>}
                            </div>
                            {catTheme && (
                              <span
                                className="inline-flex items-center gap-1.5 text-xs text-slate-600"
                                title={`Categoria: ${cat.name}`}
                              >
                                <span className={`w-2 h-2 rounded-full ${catTheme.badge} shrink-0`} />
                                <span>{cat.name}</span>
                              </span>
                            )}
                          </div>
                        </td>

                        <td className="py-3 px-3 text-center whitespace-nowrap">
                          <button
                            type="button"
                            onClick={() => toggleSupplierRecurrence(supplier)}
                            className={`inline-flex items-center justify-center gap-1.5 px-2.5 py-1 rounded-lg text-xs font-medium transition-colors cursor-pointer whitespace-nowrap ${
                              isRec
                                ? 'bg-emerald-50 text-emerald-800 border border-emerald-200 hover:bg-rose-50 hover:text-rose-700 hover:border-rose-200'
                                : 'bg-white text-slate-600 border border-slate-200 hover:bg-emerald-50 hover:text-emerald-800 hover:border-emerald-200'
                            }`}
                            title={
                              isRec
                                ? 'Desmarcar como fornecedor recorrente'
                                : 'Marcar como fornecedor recorrente'
                            }
                          >
                            <Repeat className="w-3.5 h-3.5 shrink-0" />
                            <span>{isRec ? 'Recorrente' : 'Marcar'}</span>
                          </button>
                        </td>

                        <td className="py-3 px-3">
                          <div className="max-w-[220px] text-xs text-slate-600">
                            {(() => {
                              const nats = supplier.naturezasDespesa || [];
                              if (nats.length === 0) {
                                return <span className="text-slate-400">—</span>;
                              }
                              const first = nats[0];
                              const remaining = nats.slice(1);
                              return (
                                <div className="flex items-center gap-1.5 min-w-0">
                                  <span className="truncate" title={nats.join('\n')}>
                                    {first}
                                  </span>
                                  {remaining.length > 0 && (
                                    <Badge tone="slate" title={remaining.join('\n')}>
                                      +{remaining.length}
                                    </Badge>
                                  )}
                                </div>
                              );
                            })()}
                          </div>
                        </td>

                        <td className="py-3 px-3 text-center whitespace-nowrap">
                          <button
                            type="button"
                            onClick={() => toggleSupplierAttendance(supplier)}
                            className={`inline-flex items-center justify-center gap-1.5 px-2.5 py-1 rounded-lg text-xs font-medium transition-colors cursor-pointer whitespace-nowrap ${
                              isAttended
                                ? 'bg-emerald-700 text-white hover:bg-emerald-800'
                                : 'bg-white text-slate-600 border border-slate-200 hover:bg-emerald-50 hover:text-emerald-800 hover:border-emerald-200'
                            }`}
                            title={
                              isAttended
                                ? `Atendido em ${monthFullLabel}. Clique para desmarcar.`
                                : `Marcar como atendido em ${monthFullLabel}.`
                            }
                          >
                            {isAttended ? (
                              <>
                                <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
                                <span>Atendido</span>
                              </>
                            ) : (
                              <>
                                <Clock className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                                <span>Atender</span>
                              </>
                            )}
                          </button>
                        </td>

                        <td className="py-3 px-3 text-center whitespace-nowrap">
                          <button
                            type="button"
                            onClick={() => handleAuditClick({ name: supplier.name, cnpj: supplier.cnpj })}
                            className="inline-flex items-center justify-center gap-1 px-2.5 py-1 bg-white hover:bg-emerald-50 text-slate-700 hover:text-emerald-800 rounded-lg text-xs font-medium border border-slate-200 hover:border-emerald-200 transition-colors cursor-pointer whitespace-nowrap"
                            title="Abrir extrato de auditoria do favorecido"
                          >
                            <span>Extrato</span>
                            <ExternalLink className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                          </button>
                        </td>

                        <td className="py-3 px-3 text-right tabular-nums whitespace-nowrap bg-emerald-50/15">
                          <span
                            className={`text-sm ${
                              (supplier.basePpsValue ?? supplier.ppProntasValue ?? 0) > 0
                                ? 'font-medium text-emerald-800'
                                : 'text-slate-400'
                            }`}
                          >
                            {formatBRL(supplier.basePpsValue ?? supplier.ppProntasValue ?? 0)}
                          </span>
                        </td>

                        <td className="py-3 px-3 text-right tabular-nums whitespace-nowrap bg-sky-50/15">
                          <span
                            className={`text-sm ${
                              supplier.liqObedeceValue > 0 ? 'font-medium text-sky-800' : 'text-slate-400'
                            }`}
                          >
                            {formatBRL(supplier.liqObedeceValue || 0)}
                          </span>
                        </td>

                        <td className="py-3 px-3 text-right tabular-nums whitespace-nowrap bg-amber-50/15">
                          <span
                            className={`text-sm ${
                              supplier.liqNaoObedeceValue > 0
                                ? 'font-medium text-amber-800'
                                : 'text-slate-400'
                            }`}
                          >
                            {formatBRL(supplier.liqNaoObedeceValue || 0)}
                          </span>
                        </td>

                        <td className="py-3 px-4 text-right tabular-nums whitespace-nowrap bg-slate-50/60">
                          <span className="text-sm font-semibold text-slate-900">
                            {formatBRL(supplier.totalValue)}
                          </span>
                        </td>
                      </tr>
                    );
                  })
                )}
              </tbody>
            </table>
          </div>
        </div>

        {/* Rodapé e paginação */}
        <div className="flex flex-col sm:flex-row items-center justify-between gap-3 text-xs text-slate-600 pt-1">
          <span>
            Exibindo <strong className="font-semibold text-slate-900">{filteredSuppliers.length}</strong> credores
          </span>

          {totalPages > 1 && pageSize > 0 && (
            <div className="flex items-center gap-1.5">
              <button
                type="button"
                onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                disabled={currentPage === 1}
                className="p-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-40 disabled:cursor-not-allowed transition-colors cursor-pointer"
                title="Página anterior"
                aria-label="Página anterior"
              >
                <ChevronLeft className="w-4 h-4" />
              </button>
              <span className="px-3 py-1 font-medium text-slate-700 bg-slate-100 rounded-lg text-xs tabular-nums">
                Página {currentPage} de {totalPages}
              </span>
              <button
                type="button"
                onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
                disabled={currentPage === totalPages}
                className="p-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-40 disabled:cursor-not-allowed transition-colors cursor-pointer"
                title="Próxima página"
                aria-label="Próxima página"
              >
                <ChevronRight className="w-4 h-4" />
              </button>
            </div>
          )}
        </div>

        {/* Modal de auditoria */}
        {internalAuditedSupplier && (
          <Suspense fallback={null}>
            <ExtratoAuditoriaEmpresaModal
              supplier={internalAuditedSupplier}
              onClose={() => setInternalAuditedSupplier(null)}
              files={files}
              quebraOrdemItems={quebraOrdemItems}
              bankRecords={bankRecords}
              ordensBancariasList={ordensBancariasList}
              isRecurring={
                recurringKeysSet.has((internalAuditedSupplier.cnpj || '').replace(/\D/g, '')) ||
                recurringKeysSet.has((internalAuditedSupplier.name || '').trim().toUpperCase())
              }
            />
          </Suspense>
        )}
      </div>
    </SectionCard>
  );
};

