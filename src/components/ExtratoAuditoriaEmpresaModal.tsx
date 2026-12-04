import React, { useState, useMemo, useEffect } from 'react';
import {
  X,
  Building,
  Download,
  FileText,
  Printer,
  Search,
  Repeat,
  ChevronLeft,
  ChevronRight,
  Calendar,
  Target,
  FolderOpen,
  Layers,
  Code2,
  Edit3,
  Check,
  Info,
} from 'lucide-react';
import { FileData, QuebraOrdemItem } from '../types';
import { formatBRL, parseCurrencyValue } from '../utils/excelParser';
import {
  buildCompanyAuditSummary,
  computeMonthlyPaymentsBreakdown,
  exportCompanyAuditToExcel,
  exportCompanyAuditToPdf,
  filterAuditSummaryByPeriod,
  formatCleanNL,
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
  GRUPOS_GERENCIAIS,
  ORIGENS_VALOR_OPCOES,
  MetasMensaisStore,
  getMetasStore,
  upsertManualMetaForSupplier,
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

interface ExtratoAuditoriaEmpresaModalProps {
  supplier: { name: string; cnpj: string } | null;
  onClose: () => void;
  files: FileData[];
  quebraOrdemItems?: QuebraOrdemItem[];
  bankRecords?: BankAuditRecord[];
  ordensBancariasList?: OrdemBancariaItem[] | null;
  isRecurring?: boolean;
}

export const ExtratoAuditoriaEmpresaModal: React.FC<ExtratoAuditoriaEmpresaModalProps> = ({
  supplier,
  onClose,
  files,
  quebraOrdemItems,
  bankRecords,
  ordensBancariasList,
  isRecurring,
}) => {
  const [activeModalTab, setActiveModalTab] = useState<'extrato' | 'historico' | 'ficha'>('extrato');
  const [activeFilterStage, setActiveFilterStage] = useState<string>('all');
  const [searchTerm, setSearchTerm] = useState('');
  const [periodMode, setPeriodMode] = useState<AuditPeriodMode>('completo');
  const [selectedYear, setSelectedYear] = useState<string>(String(new Date().getFullYear()));
  const [selectedMonth, setSelectedMonth] = useState<string>('');
  const [currentPage, setCurrentPage] = useState(1);
  const [pageSize] = useState(50);
  const [, setPublicarTick] = useState(0);

  // Estados — Aba "Histórico 6 meses e meta"
  const userIsAdmin = isAdmin();
  const [metasStore, setMetasStore] = useState<MetasMensaisStore>(() => getMetasStore());
  const [historyPaymentBasis, setHistoryPaymentBasis] = useState<PaymentBasis>('pago_confirmado');
  const [historyDateBasis, setHistoryDateBasis] = useState<DateBasis>('pagamento');
  const [isEditingMetaInline, setIsEditingMetaInline] = useState(false);
  const [editMetaVal, setEditMetaVal] = useState('');
  const [editMetaSemMeta, setEditMetaSemMeta] = useState(false);
  const [editMetaGrupo, setEditMetaGrupo] = useState<string>(GRUPOS_GERENCIAIS[0]);
  const [editMetaOrigem, setEditMetaOrigem] = useState<string>('Média gerencial (editada)');

  // Estados — Aba "Ficha completa"
  const [dossierSearch, setDossierSearch] = useState('');
  const [dossierFilterComp, setDossierFilterComp] = useState<string>('all');
  const [dossierFilterProc, setDossierFilterProc] = useState<string>('all');
  const [dossierFilterCe, setDossierFilterCe] = useState<string>('all');
  const [dossierFilterStatus, setDossierFilterStatus] = useState<string>('all');
  const [dossierGroupBy, setDossierGroupBy] = useState<'none' | 'ce' | 'processo'>('none');
  const [rawInspectionItem, setRawInspectionItem] = useState<SupplierDossierItem | null>(null);

  // Prevent background scrolling when modal is open
  useEffect(() => {
    const originalOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';
    return () => {
      document.body.style.overflow = originalOverflow;
    };
  }, []);

  // Subscribe to changes in paraPublicarService & metasMensais
  useEffect(() => {
    const unsub = paraPublicarService.subscribe(() => {
      setPublicarTick((t) => t + 1);
    });
    const onMetasChange = () => setMetasStore(getMetasStore());
    window.addEventListener('finance_metas_mensais_changed', onMetasChange);
    return () => {
      unsub();
      window.removeEventListener('finance_metas_mensais_changed', onMetasChange);
    };
  }, []);

  // Close on Escape key (first close raw data drawer if open)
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

  // Compute the full audit summary
  const baseSummary = useMemo(() => {
    if (!supplier) return null;
    return buildCompanyAuditSummary(supplier, files, quebraOrdemItems, bankRecords, ordensBancariasList);
  }, [supplier, files, quebraOrdemItems, bankRecords, ordensBancariasList]);

  // Discover available years and months from rows
  const { availableYears, availableMonths } = useMemo(() => {
    if (!baseSummary) {
      return { availableYears: [] as string[], availableMonths: [] as Array<{ key: string; label: string }> };
    }
    const yearSet = new Set<string>();
    const monthMap = new Map<string, string>();
    baseSummary.allRows.forEach((row) => {
      const info = getAuditRowPeriodInfo(row);
      if (info.year) yearSet.add(info.year);
      if (info.mesAnoKey) {
        monthMap.set(info.mesAnoKey, info.mesAnoLabel || info.mesAnoKey);
      }
    });
    const years = Array.from(yearSet).sort((a, b) => b.localeCompare(a));
    if (years.length === 0) years.push(String(new Date().getFullYear()));
    const months = Array.from(monthMap.entries())
      .map(([key, label]) => ({ key, label }))
      .sort((a, b) => b.key.localeCompare(a.key));
    return { availableYears: years, availableMonths: months };
  }, [baseSummary]);

  // Keep selectedYear and selectedMonth aligned with available options
  useEffect(() => {
    if (availableYears.length > 0 && !availableYears.includes(selectedYear)) {
      setSelectedYear(availableYears[0]);
    }
  }, [availableYears, selectedYear]);

  useEffect(() => {
    if (availableMonths.length > 0 && (!selectedMonth || !availableMonths.some((m) => m.key === selectedMonth))) {
      setSelectedMonth(availableMonths[0].key);
    }
  }, [availableMonths, selectedMonth]);

  // Active period selection object
  const activePeriodSelection: AuditPeriodSelection = useMemo(() => {
    if (periodMode === 'anual') {
      return {
        mode: 'anual',
        year: selectedYear,
        label: `Total Anual (${selectedYear})`,
      };
    }
    if (periodMode === 'mensal') {
      const mObj = availableMonths.find((m) => m.key === selectedMonth);
      return {
        mode: 'mensal',
        month: selectedMonth,
        label: mObj ? `Mensal — ${mObj.label}` : 'Mensal',
      };
    }
    return {
      mode: 'completo',
      label: 'Completo (Todos os Registros)',
    };
  }, [periodMode, selectedYear, selectedMonth, availableMonths]);

  // Recalculated summary for the chosen period
  const summary = useMemo(() => {
    if (!baseSummary) return null;
    return filterAuditSummaryByPeriod(baseSummary, activePeriodSelection);
  }, [baseSummary, activePeriodSelection]);

  // Deduplicated bank payment totals for the chosen period
  const paymentsBreakdown = useMemo(() => {
    if (!summary) return null;
    return computeMonthlyPaymentsBreakdown(summary);
  }, [summary]);

  // Active consolidated count (matches Valor Total card)
  const consolidatedActiveCount = useMemo(() => {
    if (!summary) return 0;
    return (summary.ppProntasAOCount || 0) + (summary.liqObedeceCount || 0) + (summary.liqNaoObedeceCount || 0);
  }, [summary]);

  // Filter rows by stage & search term
  const filteredRows = useMemo(() => {
    if (!summary) return [];

    return summary.allRows.filter((r) => {
      if (activeFilterStage === 'ordens_bancarias') {
        const isOB =
          r.sourceType === 'status_banco' ||
          r.sourceType === 'pagamentos_emitidos' ||
          r.sourceType === 'ordem_bancaria' ||
          (r.status && (r.status.includes('PPCB') || r.status.includes('PAGA') || r.status.includes('PAGO') || r.status.includes('CB')));
        if (!isOB) return false;
      } else if (activeFilterStage !== 'all' && r.sourceType !== activeFilterStage) {
        return false;
      }

      const q = searchTerm.toLowerCase().trim();
      if (!q) return true;

      const matchesDoc = (r.documentNumber || '').toLowerCase().includes(q);
      const matchesPp = (r.pp || '').toLowerCase().includes(q);
      const matchesOb = (r.ob || '').toLowerCase().includes(q);
      const matchesFile = (r.sourceFileName || '').toLowerCase().includes(q);
      const matchesStatus = (r.status || '').toLowerCase().includes(q);
      const matchesFonte = (r.fonteRecurso || '').toLowerCase().includes(q);
      const matchesDate = (r.date || '').toLowerCase().includes(q);
      const matchesDetails = (r.details || '').toLowerCase().includes(q);

      return (
        matchesDoc ||
        matchesPp ||
        matchesOb ||
        matchesFile ||
        matchesStatus ||
        matchesFonte ||
        matchesDate ||
        matchesDetails
      );
    });
  }, [summary, activeFilterStage, searchTerm]);

  const filteredSubtotal = useMemo(() => {
    return filteredRows.reduce((acc, r) => acc + (r.value || 0), 0);
  }, [filteredRows]);

  // Reset page when filter or period changes
  useEffect(() => {
    setCurrentPage(1);
  }, [activeFilterStage, searchTerm, periodMode, selectedYear, selectedMonth, pageSize]);

  // Paginated rows
  const totalPages = pageSize === 0 ? 1 : Math.ceil(filteredRows.length / pageSize) || 1;
  const paginatedRows = useMemo(() => {
    if (pageSize === 0) return filteredRows;
    const start = (currentPage - 1) * pageSize;
    return filteredRows.slice(start, start + pageSize);
  }, [filteredRows, currentPage, pageSize]);

  // Histórico 6 meses e meta para este fornecedor
  const sixMonthHistory = useMemo(() => {
    if (!supplier) return null;
    return buildSupplierSixMonthHistory({
      supplierName: supplier.name,
      supplierCnpj: supplier.cnpj,
      files,
      ordensBancariasList,
      paymentBasis: historyPaymentBasis,
      dateBasis: historyDateBasis,
      metasStore,
    });
  }, [supplier, files, ordensBancariasList, historyPaymentBasis, historyDateBasis, metasStore]);

  // Ficha completa (dossiê unificado) para este fornecedor
  const dossier = useMemo(() => {
    if (!supplier) return null;
    return buildSupplierCompleteDossier({
      supplierName: supplier.name,
      supplierCnpj: supplier.cnpj,
      files,
      ordensBancariasList,
      metasStore,
    });
  }, [supplier, files, ordensBancariasList, metasStore]);

  const dossierFilterOptions = useMemo(() => {
    if (!dossier) {
      return {
        competencias: [] as string[],
        processos: [] as string[],
        ces: [] as string[],
        statuses: [] as string[],
      };
    }
    const compSet = new Set<string>();
    const procSet = new Set<string>();
    const ceSet = new Set<string>();
    const statusSet = new Set<string>();
    dossier.items.forEach((it) => {
      if (it.competenciaLabel) compSet.add(it.competenciaLabel);
      if (it.processoSei) procSet.add(it.processoSei);
      if (it.despesaCertificada) ceSet.add(it.despesaCertificada);
      if (it.status) statusSet.add(it.status);
    });
    return {
      competencias: Array.from(compSet),
      processos: Array.from(procSet).sort(),
      ces: Array.from(ceSet).sort(),
      statuses: Array.from(statusSet).sort(),
    };
  }, [dossier]);

  // Ocultar automaticamente colunas que estiverem 100% vazias nas linhas deste fornecedor
  const visibleDossierCols = useMemo(() => {
    const items = dossier?.items || [];
    return {
      dataAceite: items.some((i) => Boolean(i.dataAceite)),
      dataVencimento: items.some((i) => Boolean(i.dataVencimento)),
      dataPagamento: items.some((i) => Boolean(i.dataPagamento)),
      competencia: items.some((i) => Boolean(i.competenciaLabel || i.competencia)),
      processoSei: items.some((i) => Boolean(i.processoSei)),
      idJustificativa: items.some((i) => Boolean(i.idJustificativa)),
      ce: items.some((i) => Boolean(i.despesaCertificada)),
      nf: items.some((i) => i.nfs.length > 0),
      notaEmpenho: items.some((i) => Boolean(i.notaEmpenho)),
      fonteRecurso: items.some((i) => Boolean(i.fonteRecurso)),
      categorizacao: items.some((i) => Boolean(i.categorizacao)),
    };
  }, [dossier]);

  const filteredDossierItems = useMemo(() => {
    if (!dossier) return [];
    const q = dossierSearch
      .trim()
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '');

    return dossier.items.filter((it) => {
      if (dossierFilterComp !== 'all' && it.competenciaLabel !== dossierFilterComp) return false;
      if (dossierFilterProc !== 'all' && it.processoSei !== dossierFilterProc) return false;
      if (dossierFilterCe !== 'all' && it.despesaCertificada !== dossierFilterCe) return false;
      if (dossierFilterStatus !== 'all' && it.status !== dossierFilterStatus) return false;
      if (!q) return true;
      const haystack = [
        it.documentoPrincipal,
        it.nlNumero,
        it.ppNumero,
        it.obNumero,
        it.processoSei,
        it.idJustificativa,
        it.despesaCertificada,
        it.nfs.join(' '),
        it.notaEmpenho,
        it.fonteRecurso,
        it.categorizacao,
        it.status,
        it.competenciaLabel,
        it.origens.join(' '),
      ]
        .join(' ')
        .toLowerCase()
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '');
      return haystack.includes(q);
    });
  }, [dossier, dossierSearch, dossierFilterComp, dossierFilterProc, dossierFilterCe, dossierFilterStatus]);

  const groupedDossier = useMemo(() => {
    if (dossierGroupBy === 'none') return null;
    return groupDossierItems(filteredDossierItems, dossierGroupBy);
  }, [filteredDossierItems, dossierGroupBy]);

  if (!supplier || !summary || !baseSummary || !paymentsBreakdown) return null;

  const handleExportExcel = () => {
    exportCompanyAuditToExcel(summary);
  };

  const handleExportPdf = () => {
    exportCompanyAuditToPdf(baseSummary, activePeriodSelection);
  };

  const handlePrint = () => {
    window.print();
  };

  const getSourceBadgeStyle = (sourceType: string) => {
    switch (sourceType) {
      case 'base_pps':
      case 'pp_prontas':
        return 'bg-emerald-50 text-emerald-900 border-emerald-300';
      case 'obedece':
        return 'bg-blue-50 text-blue-900 border-blue-300';
      case 'nao_obedece':
        return 'bg-amber-50 text-amber-900 border-amber-300';
      case 'pagamentos_emitidos':
        return 'bg-purple-50 text-purple-900 border-purple-300';
      case 'status_banco':
        return 'bg-teal-50 text-teal-900 border-teal-300';
      case 'publicacao':
        return 'bg-indigo-50 text-indigo-900 border-indigo-300';
      case 'natureza_despesa':
        return 'bg-violet-50 text-violet-900 border-violet-300';
      default:
        return 'bg-slate-100 text-slate-800 border-slate-200';
    }
  };

  const getStatusBadgeStyle = (status?: string) => {
    const up = (status || '').toUpperCase();
    if (up.includes('PPCB') || up.includes('CB') || up.includes('PAGA') || up.includes('PAGO') || up.includes('CONFIRMADA')) {
      return 'bg-teal-100 text-teal-950 border-teal-300';
    }
    if (up.includes('AO') || up.includes('PP PRONTA')) {
      return 'bg-emerald-100 text-emerald-950 border-emerald-300';
    }
    if (up.includes('CANCEL') || up.includes('REJEIT') || up.includes('RJ') || up.includes('ERRO')) {
      return 'bg-rose-100 text-rose-900 border-rose-300';
    }
    if (up.includes('OBEDECE') && !up.includes('NÃO')) {
      return 'bg-blue-100 text-blue-900 border-blue-300';
    }
    if (up.includes('NÃO OBEDECE') || up.includes('NAO OBEDECE') || up.includes('PENDENTE')) {
      return 'bg-amber-100 text-amber-950 border-amber-300';
    }
    return 'bg-slate-100 text-slate-700 border-slate-200';
  };

  const getRowHighlightClass = (status?: string) => {
    const up = (status || '').toUpperCase();
    if (up.includes('PPCB') || up.includes('CB') || up.includes('PAGA') || up.includes('PAGO')) {
      return 'bg-teal-50/25 hover:bg-teal-50/60';
    }
    if (up.includes('AO') || up.includes('PP PRONTA')) {
      return 'bg-emerald-50/25 hover:bg-emerald-50/60';
    }
    if (up.includes('CANCEL') || up.includes('REJEIT') || up.includes('RJ')) {
      return 'bg-rose-50/25 hover:bg-rose-50/50';
    }
    return 'hover:bg-slate-50';
  };

  const renderDocumentDisplay = (row: (typeof paginatedRows)[number]) => {
    const parts: Array<{ label: string; value: string; cls: string }> = [];
    const cleanMain = formatCleanNL(row.documentNumber);
    const hasMainNl = cleanMain && cleanMain !== 'NL Pendente' && !cleanMain.startsWith('OB:') && !cleanMain.startsWith('PP:');

    if (hasMainNl && cleanMain !== row.pp && cleanMain !== row.ob) {
      parts.push({ label: '', value: cleanMain, cls: 'bg-slate-100 text-slate-900 border-slate-200' });
    }
    if (row.pp) {
      parts.push({ label: 'PP', value: row.pp, cls: 'bg-emerald-50 text-emerald-900 border-emerald-200' });
    }
    if (row.ob) {
      parts.push({ label: 'OB', value: row.ob, cls: 'bg-teal-50 text-teal-900 border-teal-200' });
    }

    if (parts.length === 0) {
      return (
        <span className="bg-slate-100 px-2 py-0.5 rounded border border-slate-200 text-[11px] font-mono font-bold text-slate-800 inline-block">
          {cleanMain || '—'}
        </span>
      );
    }

    return (
      <div className="flex flex-wrap items-center gap-1">
        {parts.map((p, i) => (
          <span
            key={i}
            className={`px-1.5 py-0.5 rounded border text-[11px] font-mono font-bold inline-block ${p.cls}`}
          >
            {p.label ? `${p.label}: ${p.value}` : p.value}
          </span>
        ))}
      </div>
    );
  };

  return (
    <div className="fixed inset-0 z-50 overflow-y-auto overscroll-contain bg-black/60 backdrop-blur-xs flex items-center justify-center p-3 sm:p-6 animate-in fade-in-50 duration-200">
      <div
        className="bg-white rounded-3xl shadow-2xl border border-slate-200 w-full max-w-6xl max-h-[92vh] flex flex-col overflow-hidden overscroll-contain animate-in zoom-in-95 duration-200"
        role="dialog"
        aria-modal="true"
      >
        {/* Modal Header */}
        <div className="bg-[#061d15] text-white p-6 border-b border-emerald-900 flex items-start justify-between gap-4 shrink-0">
          <div className="flex items-start space-x-3.5">
            <div className="w-11 h-11 rounded-2xl bg-emerald-600/30 text-emerald-400 border border-emerald-500/30 flex items-center justify-center shrink-0 mt-0.5">
              <Building className="w-6 h-6" />
            </div>
            <div>
              <div className="flex items-center gap-2 flex-wrap">
                <span className="text-[10px] font-black uppercase tracking-wider px-2 py-0.5 rounded bg-emerald-500/20 text-emerald-300 border border-emerald-500/30">
                  Extrato Geral de Auditoria
                </span>
                {isRecurring && (
                  <span className="text-[10px] font-black uppercase tracking-wider px-2 py-0.5 rounded bg-amber-500/20 text-amber-300 border border-amber-500/30 flex items-center gap-1">
                    <Repeat className="w-2.5 h-2.5" />
                    <span>Fornecedor Recorrente</span>
                  </span>
                )}
              </div>
              <h2 className="text-xl sm:text-2xl font-black tracking-tight text-white mt-1">
                {summary.supplierName}
              </h2>
              <p className="text-xs text-emerald-200/80 font-mono mt-0.5">
                CNPJ/CPF:{' '}
                <strong className="text-white">
                  {summary.cnpj && summary.cnpj !== 'N/I'
                    ? summary.cnpj
                    : resolveCnpj(summary.supplierName) || 'Não informado'}
                </strong>
              </p>
            </div>
          </div>

          <div className="flex items-center gap-2 shrink-0">
            <button
              type="button"
              onClick={handleExportPdf}
              className="px-3.5 py-2 bg-red-600 hover:bg-red-500 text-white text-xs font-bold rounded-xl transition flex items-center gap-1.5 cursor-pointer shadow-md shadow-red-600/20 active:scale-95"
              title="Gerar Relatório em PDF conforme o período selecionado"
            >
              <FileText className="w-3.5 h-3.5" />
              <span className="hidden sm:inline">Exportar PDF</span>
            </button>
            <button
              type="button"
              onClick={handleExportExcel}
              className="px-3.5 py-2 bg-emerald-600 hover:bg-emerald-500 text-white text-xs font-bold rounded-xl transition flex items-center gap-1.5 cursor-pointer shadow-md shadow-emerald-600/20 active:scale-95"
              title="Exportar Extrato Geral para Excel"
            >
              <Download className="w-3.5 h-3.5" />
              <span className="hidden sm:inline">Exportar Excel</span>
            </button>
            <button
              type="button"
              onClick={handlePrint}
              className="p-2 bg-slate-800 hover:bg-slate-700 text-slate-300 hover:text-white rounded-xl transition cursor-pointer active:scale-95 hidden sm:flex"
              title="Imprimir extrato"
            >
              <Printer className="w-4 h-4" />
            </button>
            <button
              type="button"
              onClick={onClose}
              className="p-2 text-slate-400 hover:text-white hover:bg-slate-800 rounded-xl transition cursor-pointer active:scale-95"
              title="Fechar (Esc)"
            >
              <X className="w-5 h-5" />
            </button>
          </div>
        </div>

        {/* Modal Navigation Tabs */}
        <div className="bg-slate-900 px-6 border-b border-slate-800 flex items-center gap-2 overflow-x-auto shrink-0">
          <button
            type="button"
            onClick={() => setActiveModalTab('extrato')}
            className={`px-4 py-3 text-xs font-bold border-b-2 transition flex items-center gap-1.5 whitespace-nowrap cursor-pointer ${
              activeModalTab === 'extrato'
                ? 'border-emerald-400 text-white'
                : 'border-transparent text-slate-400 hover:text-slate-200'
            }`}
          >
            <FileText className="w-3.5 h-3.5" />
            <span>Extrato Geral ({summary.allRows.length})</span>
          </button>

          <button
            type="button"
            onClick={() => setActiveModalTab('historico')}
            className={`px-4 py-3 text-xs font-bold border-b-2 transition flex items-center gap-1.5 whitespace-nowrap cursor-pointer ${
              activeModalTab === 'historico'
                ? 'border-emerald-400 text-white'
                : 'border-transparent text-slate-400 hover:text-slate-200'
            }`}
          >
            <Target className="w-3.5 h-3.5" />
            <span>Histórico 6 meses e meta</span>
          </button>

          <button
            type="button"
            onClick={() => setActiveModalTab('ficha')}
            className={`px-4 py-3 text-xs font-bold border-b-2 transition flex items-center gap-1.5 whitespace-nowrap cursor-pointer ${
              activeModalTab === 'ficha'
                ? 'border-emerald-400 text-white'
                : 'border-transparent text-slate-400 hover:text-slate-200'
            }`}
          >
            <FolderOpen className="w-3.5 h-3.5" />
            <span>Ficha completa ({dossier?.totalRegistros || 0})</span>
          </button>
        </div>

        {/* Modal Scrollable Body */}
        <div className="overflow-y-auto flex-1 p-6 space-y-5">
          {activeModalTab === 'extrato' && (
            <>
          {/* Period Selector Bar */}
          <div className="bg-slate-50 border border-slate-200 rounded-2xl px-4 py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
            <div className="flex items-center gap-2 text-xs font-bold text-slate-700">
              <Calendar className="w-4 h-4 text-emerald-700 shrink-0" />
              <span>Período de Apuração:</span>
            </div>

            <div className="flex flex-wrap items-center gap-2">
              <div className="inline-flex items-center bg-white border border-slate-200 rounded-xl p-1 gap-1">
                <button
                  type="button"
                  onClick={() => setPeriodMode('completo')}
                  className={`px-3 py-1 rounded-lg text-xs font-bold transition cursor-pointer ${
                    periodMode === 'completo'
                      ? 'bg-slate-900 text-white shadow-xs'
                      : 'text-slate-600 hover:text-slate-900 hover:bg-slate-100'
                  }`}
                >
                  Completo
                </button>
                <button
                  type="button"
                  onClick={() => setPeriodMode('anual')}
                  className={`px-3 py-1 rounded-lg text-xs font-bold transition cursor-pointer ${
                    periodMode === 'anual'
                      ? 'bg-slate-900 text-white shadow-xs'
                      : 'text-slate-600 hover:text-slate-900 hover:bg-slate-100'
                  }`}
                >
                  Total Anual
                </button>
                <button
                  type="button"
                  onClick={() => setPeriodMode('mensal')}
                  className={`px-3 py-1 rounded-lg text-xs font-bold transition cursor-pointer ${
                    periodMode === 'mensal'
                      ? 'bg-slate-900 text-white shadow-xs'
                      : 'text-slate-600 hover:text-slate-900 hover:bg-slate-100'
                  }`}
                >
                  Mensal
                </button>
              </div>

              {periodMode === 'anual' && (
                <select
                  value={selectedYear}
                  onChange={(e) => setSelectedYear(e.target.value)}
                  className="px-3 py-1.5 bg-white border border-slate-300 rounded-xl text-xs font-bold text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500/20 focus:border-emerald-500 cursor-pointer"
                >
                  {availableYears.map((yr) => (
                    <option key={yr} value={yr}>
                      Ano {yr}
                    </option>
                  ))}
                </select>
              )}

              {periodMode === 'mensal' && (
                <select
                  value={selectedMonth}
                  onChange={(e) => setSelectedMonth(e.target.value)}
                  className="px-3 py-1.5 bg-white border border-slate-300 rounded-xl text-xs font-bold text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500/20 focus:border-emerald-500 cursor-pointer"
                  disabled={availableMonths.length === 0}
                >
                  {availableMonths.length === 0 ? (
                    <option value="">Sem datas mensais</option>
                  ) : (
                    availableMonths.map((m) => (
                      <option key={m.key} value={m.key}>
                        {m.label}
                      </option>
                    ))
                  )}
                </select>
              )}
            </div>
          </div>

          {/* 5 Aligned Financial Summary Cards (Matching Main Panel Columns) */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3">
            {/* 1. Valor Total */}
            <div className="bg-slate-900 text-white rounded-2xl p-3.5 space-y-1 shadow-xs border border-slate-800">
              <span className="text-[10px] font-bold text-slate-400 uppercase tracking-wider block">
                Valor Total
              </span>
              <span
                className="text-sm sm:text-base font-black tabular-nums block text-emerald-400 break-words leading-tight"
                title={formatBRL(summary.totalConsolidatedValue)}
              >
                {formatBRL(summary.totalConsolidatedValue)}
              </span>
              <span className="text-[10px] text-slate-400 tabular-nums block">
                {consolidatedActiveCount} registro(s) ativos
              </span>
            </div>

            {/* 2. Base de PPs */}
            <div className="bg-emerald-50/70 rounded-2xl p-3.5 space-y-1 border border-emerald-200">
              <span className="text-[10px] font-bold text-emerald-800 uppercase tracking-wider block">
                Base de PPs
              </span>
              <span
                className="text-sm sm:text-base font-black tabular-nums block text-emerald-950 break-words leading-tight"
                title={formatBRL(summary.ppProntasAOValue || 0)}
              >
                {formatBRL(summary.ppProntasAOValue || 0)}
              </span>
              <span className="text-[10px] text-emerald-700 tabular-nums block">
                {summary.ppProntasAOCount || 0} registro(s) AO
              </span>
            </div>

            {/* 3. Liquidado - Obedece */}
            <div className="bg-blue-50/70 rounded-2xl p-3.5 space-y-1 border border-blue-200">
              <span className="text-[10px] font-bold text-blue-800 uppercase tracking-wider block">
                Liquidado - Obedece
              </span>
              <span
                className="text-sm sm:text-base font-black tabular-nums block text-blue-950 break-words leading-tight"
                title={formatBRL(summary.liqObedeceValue)}
              >
                {formatBRL(summary.liqObedeceValue)}
              </span>
              <span className="text-[10px] text-blue-700 tabular-nums block">
                {summary.liqObedeceCount} registro(s)
              </span>
            </div>

            {/* 4. Liquidado - Não Obedece */}
            <div className="bg-amber-50/70 rounded-2xl p-3.5 space-y-1 border border-amber-200">
              <span className="text-[10px] font-bold text-amber-800 uppercase tracking-wider block">
                Liquidado - Não Obedece
              </span>
              <span
                className="text-sm sm:text-base font-black tabular-nums block text-amber-950 break-words leading-tight"
                title={formatBRL(summary.liqNaoObedeceValue)}
              >
                {formatBRL(summary.liqNaoObedeceValue)}
              </span>
              <span className="text-[10px] text-amber-700 tabular-nums block">
                {summary.liqNaoObedeceCount} registro(s)
              </span>
            </div>

            {/* 5. Pago no Banco (OBs) */}
            <div className="bg-teal-50/70 rounded-2xl p-3.5 space-y-1 border border-teal-200">
              <span className="text-[10px] font-bold text-teal-800 uppercase tracking-wider block">
                Pago no Banco (OBs)
              </span>
              <span
                className="text-sm sm:text-base font-black tabular-nums block text-teal-950 break-words leading-tight"
                title={formatBRL(paymentsBreakdown.totalPago)}
              >
                {formatBRL(paymentsBreakdown.totalPago)}
              </span>
              <span className="text-[10px] text-teal-700 tabular-nums block">
                {paymentsBreakdown.confirmedBankOrders.length} OB(s) confirmada(s)
              </span>
            </div>
          </div>

          {/* Filter Bar */}
          <div className="bg-slate-50 p-4 rounded-2xl border border-slate-200 flex flex-col sm:flex-row items-stretch sm:items-center justify-between gap-3">
            {/* Stage filter buttons */}
            <div className="flex items-center gap-1.5 overflow-x-auto pb-1 sm:pb-0">
              <button
                type="button"
                onClick={() => setActiveFilterStage('all')}
                className={`px-3 py-1.5 rounded-xl text-xs font-bold transition cursor-pointer shrink-0 ${
                  activeFilterStage === 'all'
                    ? 'bg-slate-900 text-white shadow-xs'
                    : 'bg-white text-slate-600 hover:text-slate-900 border border-slate-200'
                }`}
              >
                Todas ({summary.allRows.length})
              </button>

              <button
                type="button"
                onClick={() => setActiveFilterStage('obedece')}
                className={`px-3 py-1.5 rounded-xl text-xs font-bold transition cursor-pointer shrink-0 ${
                  activeFilterStage === 'obedece'
                    ? 'bg-blue-700 text-white shadow-xs'
                    : 'bg-white text-blue-800 hover:bg-blue-50 border border-blue-200'
                }`}
              >
                Obedece ({summary.liqObedeceCount})
              </button>

              <button
                type="button"
                onClick={() => setActiveFilterStage('nao_obedece')}
                className={`px-3 py-1.5 rounded-xl text-xs font-bold transition cursor-pointer shrink-0 ${
                  activeFilterStage === 'nao_obedece'
                    ? 'bg-amber-700 text-white shadow-xs'
                    : 'bg-white text-amber-800 hover:bg-amber-50 border border-amber-200'
                }`}
              >
                Não Obedece ({summary.liqNaoObedeceCount})
              </button>

              <button
                type="button"
                onClick={() => setActiveFilterStage('ordens_bancarias')}
                className={`px-3 py-1.5 rounded-xl text-xs font-bold transition cursor-pointer shrink-0 ${
                  activeFilterStage === 'ordens_bancarias'
                    ? 'bg-teal-700 text-white shadow-xs'
                    : 'bg-white text-teal-800 hover:bg-teal-50 border border-teal-200'
                }`}
              >
                Ordens Bancárias ({summary.bancoRecordsCount || 0})
              </button>

              {summary.ppProntasCount > 0 && (
                <button
                  type="button"
                  onClick={() => setActiveFilterStage('base_pps')}
                  className={`px-3 py-1.5 rounded-xl text-xs font-bold transition cursor-pointer shrink-0 ${
                    activeFilterStage === 'base_pps'
                      ? 'bg-emerald-700 text-white shadow-xs'
                      : 'bg-white text-emerald-800 hover:bg-emerald-50 border border-emerald-200'
                  }`}
                >
                  Base de PPs ({summary.ppProntasCount})
                </button>
              )}
            </div>

            {/* Quick search input */}
            <div className="relative w-full sm:w-64 shrink-0">
              <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
              <input
                type="text"
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                placeholder="Buscar NL, PP, OB, situação, fonte..."
                className="w-full pl-8 pr-3 py-1.5 bg-white border border-slate-200 rounded-xl text-xs text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500/20 focus:border-emerald-500"
              />
            </div>
          </div>

          {/* Occurrences Table */}
          {(() => {
            const hidePublicarColumn = activeFilterStage === 'base_pps';
            const isFromBasePps = (r: (typeof paginatedRows)[number]) =>
              r.sourceType === 'base_pps' ||
              r.sourceType === 'pp_prontas' ||
              (r.sourceLabel || '').toLowerCase().includes('base de pps') ||
              (r.sourceLabel || '').toLowerCase().includes('pp pronta');

            return (
              <div className="border border-slate-200 rounded-2xl overflow-hidden">
                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse text-xs">
                    <thead>
                      <tr className="bg-slate-100/90 text-slate-700 font-extrabold uppercase tracking-wider border-b border-slate-200 text-[11px]">
                        <th className="py-3 px-3 text-center w-10">#</th>
                        <th className="py-3 px-3 w-24 text-center">Data</th>
                        <th className="py-3 px-3 w-40">Etapa / Origem</th>
                        <th className="py-3 px-3 min-w-[180px]">Documento (NL / PP / OB)</th>
                        <th className="py-3 px-3 min-w-[140px]">Situação</th>
                        <th className="py-3 px-3 min-w-[120px] text-center">Fonte</th>
                        <th className="py-3 px-3 text-right w-32">Valor (R$)</th>
                        {!hidePublicarColumn && (
                          <th className="py-3 px-3 text-center w-28">Publicar</th>
                        )}
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 font-medium">
                      {paginatedRows.length === 0 ? (
                        <tr>
                          <td colSpan={hidePublicarColumn ? 7 : 8} className="py-10 text-center text-slate-400 italic">
                            Nenhuma ocorrência encontrada para o período e filtro selecionados.
                          </td>
                        </tr>
                      ) : (
                        paginatedRows.map((row, idx) => {
                          const realIndex = pageSize === 0 ? idx + 1 : (currentPage - 1) * pageSize + idx + 1;
                          const rowFromBasePps = isFromBasePps(row);
                          const isSelected = !rowFromBasePps && paraPublicarService.isSelected(row.documentNumber, summary.cnpj);
                          return (
                            <tr key={row.id} className={`transition-colors ${getRowHighlightClass(row.status)}`}>
                              <td className="py-2.5 px-3 text-center tabular-nums text-[11px] text-slate-400 border-r border-slate-100">
                                {realIndex}
                              </td>
                              <td className="py-2.5 px-3 text-center tabular-nums text-[11px] text-slate-600 border-r border-slate-100 whitespace-nowrap">
                                {row.date || '—'}
                              </td>
                              <td className="py-2.5 px-3 border-r border-slate-100">
                                <span
                                  className={`inline-block px-2 py-0.5 rounded-md text-[10px] font-bold border ${getSourceBadgeStyle(row.sourceType)}`}
                                  title={row.sourceFileName}
                                >
                                  {row.sourceLabel}
                                </span>
                              </td>
                              <td className="py-2.5 px-3 border-r border-slate-100">
                                {renderDocumentDisplay(row)}
                              </td>
                              <td className="py-2.5 px-3 border-r border-slate-100">
                                <span
                                  className={`inline-block px-2 py-0.5 rounded-md text-[10px] font-bold border ${getStatusBadgeStyle(row.status)}`}
                                >
                                  {row.status || '—'}
                                </span>
                              </td>
                              <td className="py-2.5 px-3 text-center text-slate-700 text-[11px] font-mono font-bold border-r border-slate-100 whitespace-nowrap">
                                {row.fonteRecurso || '—'}
                              </td>
                              <td className="py-2.5 px-3 text-right tabular-nums font-bold text-slate-900 border-r border-slate-100 whitespace-nowrap">
                                {formatBRL(row.value)}
                              </td>
                              {!hidePublicarColumn && (
                                <td className="py-2.5 px-3 text-center">
                                  {rowFromBasePps ? (
                                    <span className="text-slate-300 text-[11px]">—</span>
                                  ) : (
                                    <label className="inline-flex items-center gap-1.5 cursor-pointer select-none">
                                      <input
                                        type="checkbox"
                                        checked={isSelected}
                                        onChange={() =>
                                          paraPublicarService.toggleItem({
                                            documentNumber: row.documentNumber,
                                            supplierName: summary.supplierName,
                                            cnpj: resolveCnpj(summary.supplierName, row.documentNumber, summary.cnpj),
                                            value: row.value,
                                            fonteRecurso: row.fonteRecurso,
                                            sourceType: row.sourceType,
                                            sourceLabel: row.sourceLabel,
                                            status: row.status,
                                            date: row.date,
                                          })
                                        }
                                        className="w-4 h-4 rounded border-slate-300 text-emerald-600 focus:ring-emerald-500 cursor-pointer"
                                      />
                                      <span
                                        className={`text-[10px] font-bold px-1.5 py-0.5 rounded transition ${
                                          isSelected
                                            ? 'bg-emerald-100 text-emerald-800 border border-emerald-300'
                                            : 'text-slate-500 hover:text-slate-800'
                                        }`}
                                      >
                                        {isSelected ? 'Sim' : 'Publicar'}
                                      </span>
                                    </label>
                                  )}
                                </td>
                              )}
                            </tr>
                          );
                        })
                      )}
                    </tbody>
                    {filteredRows.length > 0 && (
                      <tfoot>
                        <tr className="bg-slate-100/90 border-t-2 border-slate-300 font-extrabold text-slate-900">
                          <td colSpan={6} className="py-3 px-3 text-right uppercase text-[11px] tracking-wider">
                            Subtotal Filtrado ({filteredRows.length} {filteredRows.length === 1 ? 'registro' : 'registros'}):
                          </td>
                          <td className="py-3 px-3 text-right tabular-nums text-xs text-emerald-900 whitespace-nowrap border-l border-slate-200">
                            {formatBRL(filteredSubtotal)}
                          </td>
                          {!hidePublicarColumn && <td className="py-3 px-3" />}
                        </tr>
                      </tfoot>
                    )}
                  </table>
                </div>
              </div>
            );
          })()}

          {/* Pagination */}
          {pageSize > 0 && totalPages > 1 && (
            <div className="flex items-center justify-between text-xs text-slate-500 pt-2">
              <div className="tabular-nums">
                Página <strong>{currentPage}</strong> de <strong>{totalPages}</strong> ({filteredRows.length} registros)
              </div>
              <div className="flex items-center gap-1.5">
                <button
                  onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                  disabled={currentPage === 1}
                  className="p-1.5 rounded-lg border border-slate-200 hover:bg-slate-100 disabled:opacity-40 disabled:pointer-events-none transition cursor-pointer"
                >
                  <ChevronLeft className="w-4 h-4" />
                </button>
                <span className="font-bold text-slate-800 px-2 tabular-nums">
                  {currentPage} / {totalPages}
                </span>
                <button
                  onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
                  disabled={currentPage === totalPages}
                  className="p-1.5 rounded-lg border border-slate-200 hover:bg-slate-100 disabled:opacity-40 disabled:pointer-events-none transition cursor-pointer"
                >
                  <ChevronRight className="w-4 h-4" />
                </button>
              </div>
            </div>
          )}
            </>
          )}

          {/* ABA 2: HISTÓRICO 6 MESES E META */}
          {activeModalTab === 'historico' && sixMonthHistory && (
            <div className="space-y-5">
              {/* Seletores de Base */}
              <div className="bg-slate-50 border border-slate-200 rounded-2xl p-3.5 flex flex-col lg:flex-row lg:items-center justify-between gap-3 text-xs">
                <div className="flex flex-wrap items-center gap-2">
                  <span className="font-bold text-slate-600">Base:</span>
                  <div className="inline-flex bg-white border border-slate-200 rounded-xl p-0.5 gap-0.5">
                    <button
                      type="button"
                      onClick={() => setHistoryPaymentBasis('pago_confirmado')}
                      className={`px-2.5 py-1 rounded-lg font-bold transition cursor-pointer ${
                        historyPaymentBasis === 'pago_confirmado'
                          ? 'bg-emerald-700 text-white'
                          : 'text-slate-600 hover:bg-slate-100'
                      }`}
                    >
                      OBs Confirmadas (PPs + OBs)
                    </button>
                    <button
                      type="button"
                      onClick={() => setHistoryPaymentBasis('enviado')}
                      className={`px-2.5 py-1 rounded-lg font-bold transition cursor-pointer ${
                        historyPaymentBasis === 'enviado'
                          ? 'bg-emerald-700 text-white'
                          : 'text-slate-600 hover:bg-slate-100'
                      }`}
                    >
                      Todas Emitidas (Conf. + AO)
                    </button>
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  <span className="font-bold text-slate-600">Data:</span>
                  <div className="inline-flex bg-white border border-slate-200 rounded-xl p-0.5 gap-0.5">
                    <button
                      type="button"
                      onClick={() => setHistoryDateBasis('pagamento')}
                      className={`px-2.5 py-1 rounded-lg font-bold transition cursor-pointer ${
                        historyDateBasis === 'pagamento'
                          ? 'bg-slate-900 text-white'
                          : 'text-slate-600 hover:bg-slate-100'
                      }`}
                    >
                      Mês de Pagamento
                    </button>
                    <button
                      type="button"
                      onClick={() => setHistoryDateBasis('competencia')}
                      className={`px-2.5 py-1 rounded-lg font-bold transition cursor-pointer ${
                        historyDateBasis === 'competencia'
                          ? 'bg-slate-900 text-white'
                          : 'text-slate-600 hover:bg-slate-100'
                      }`}
                    >
                      Competência
                    </button>
                  </div>
                </div>
              </div>

              {historyDateBasis === 'competencia' && sixMonthHistory.row.unmappedCompetenciaCount > 0 && (
                <div className="p-3 bg-blue-50 border border-blue-200 rounded-xl text-xs text-blue-900 flex items-center gap-2">
                  <Info className="w-4 h-4 text-blue-600 shrink-0" />
                  <span>
                    {sixMonthHistory.row.unmappedCompetenciaCount} ordem(ns) bancária(s) ({formatBRL(sixMonthHistory.row.unmappedCompetenciaValue)}) sem competência vinculada não foram alocadas em mês específico.
                  </span>
                </div>
              )}

              {/* Cards de Meta e Resumo */}
              <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-3">
                <div className="bg-white border border-slate-200 rounded-2xl p-4 space-y-1.5">
                  <div className="flex items-center justify-between gap-2">
                    <span className="text-[10px] font-bold uppercase text-slate-500">Meta Mensal</span>
                    {userIsAdmin && !isEditingMetaInline && (
                      <button
                        type="button"
                        onClick={() => {
                          const r = sixMonthHistory.row;
                          setEditMetaSemMeta(r.metaMensal === null || r.metaMensal <= 0);
                          setEditMetaVal(r.metaMensal ? r.metaMensal.toFixed(2).replace('.', ',') : '');
                          setEditMetaGrupo(
                            r.grupoGerencial !== 'Sem grupo definido'
                              ? r.grupoGerencial
                              : 'Outros fornecedores'
                          );
                          setEditMetaOrigem(
                            r.origemValor && r.origemValor !== 'Sem meta'
                              ? r.origemValor
                              : 'Média gerencial (editada)'
                          );
                          setIsEditingMetaInline(true);
                        }}
                        className="text-[11px] font-bold text-emerald-700 hover:text-emerald-900 inline-flex items-center gap-1 cursor-pointer"
                      >
                        <Edit3 className="w-3 h-3" /> Editar
                      </button>
                    )}
                  </div>
                  <div className="text-lg font-black text-slate-900">
                    {sixMonthHistory.row.metaMensal !== null && sixMonthHistory.row.metaMensal > 0
                      ? formatBRL(sixMonthHistory.row.metaMensal)
                      : 'Sem meta'}
                  </div>
                  <div className="text-[11px] text-slate-500">
                    Origem: <strong className="text-slate-700">{sixMonthHistory.row.origemValor}</strong>
                  </div>
                  <div className="text-[11px] text-slate-500 truncate" title={sixMonthHistory.row.grupoGerencial}>
                    Grupo: <strong className="text-slate-700">{sixMonthHistory.row.grupoGerencial}</strong>
                  </div>
                  <div className="flex flex-wrap gap-1 pt-0.5">
                    {sixMonthHistory.row.isAutoCalculatedMeta && (
                      <span className="px-1.5 py-0.5 bg-emerald-100 text-emerald-800 text-[10px] font-bold rounded">
                        calculada (OBs confirmadas)
                      </span>
                    )}
                    {sixMonthHistory.row.vinculoPorNome && (
                      <span className="px-1.5 py-0.5 bg-blue-100 text-blue-800 text-[10px] font-bold rounded">
                        vínculo por nome
                      </span>
                    )}
                    {sixMonthHistory.row.isManualOverride && (
                      <span className="px-1.5 py-0.5 bg-indigo-100 text-indigo-800 text-[10px] font-bold rounded">
                        editada manualmente
                      </span>
                    )}
                  </div>
                </div>

                <div className="bg-emerald-50/70 border border-emerald-200 rounded-2xl p-4 space-y-1">
                  <span className="text-[10px] font-bold uppercase text-emerald-800">
                    Mês Atual ({sixMonthHistory.months[5]?.shortLabel})
                  </span>
                  <div className="text-lg font-black text-emerald-950">
                    {formatBRL(sixMonthHistory.row.valorMesAtual)}
                  </div>
                  <div className="text-[11px] text-emerald-700">
                    {historyPaymentBasis === 'pago_confirmado'
                      ? 'OBs confirmadas (PPs + OBs)'
                      : 'Todas as OBs emitidas (Conf. + AO)'}
                  </div>
                </div>

                <div className="bg-amber-50/70 border border-amber-200 rounded-2xl p-4 space-y-1.5">
                  <span className="text-[10px] font-bold uppercase text-amber-800">
                    Falta para a Meta ({sixMonthHistory.months[5]?.shortLabel})
                  </span>
                  <div className="text-lg font-black text-amber-950">
                    {sixMonthHistory.row.faltaMeta !== null
                      ? sixMonthHistory.row.faltaMeta === 0
                        ? 'Meta Atingida!'
                        : formatBRL(sixMonthHistory.row.faltaMeta)
                      : 'Sem meta'}
                  </div>
                  {sixMonthHistory.row.percentualAtingido !== null && (
                    <div className="space-y-1">
                      <div className="w-full h-2 bg-slate-200 rounded-full overflow-hidden">
                        <div
                          className={`h-full rounded-full ${
                            sixMonthHistory.row.statusMeta === 'green'
                              ? 'bg-emerald-500'
                              : sixMonthHistory.row.statusMeta === 'yellow'
                              ? 'bg-amber-500'
                              : 'bg-rose-500'
                          }`}
                          style={{ width: `${Math.min(100, Math.max(0, sixMonthHistory.row.percentualAtingido))}%` }}
                        />
                      </div>
                      <span className="text-[11px] font-bold text-slate-700 block">
                        {sixMonthHistory.row.percentualAtingido.toFixed(1).replace('.', ',')}% atingido
                      </span>
                    </div>
                  )}
                </div>

                <div className="bg-slate-50 border border-slate-200 rounded-2xl p-4 space-y-1">
                  <span className="text-[10px] font-bold uppercase text-slate-500">
                    Média Mensal ({sixMonthHistory.row.mediaBaseMesesCount || 0}m)
                  </span>
                  <div className="text-lg font-black text-slate-900">
                    {formatBRL(sixMonthHistory.row.media6Meses)}
                  </div>
                  <div className="text-[11px] text-slate-500">
                    Total 6m: <strong className="text-slate-700">{formatBRL(sixMonthHistory.row.total6Meses)}</strong>
                  </div>
                </div>
              </div>

              {/* Edição rápida de meta (Admin) */}
              {isEditingMetaInline && userIsAdmin && (
                <div className="bg-emerald-50/60 border-2 border-emerald-300 rounded-2xl p-4 space-y-3 text-xs">
                  <div className="font-black text-slate-900">Editar Meta Mensal deste Fornecedor</div>
                  <label className="flex items-center gap-2 font-semibold text-slate-700 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={editMetaSemMeta}
                      onChange={(e) => setEditMetaSemMeta(e.target.checked)}
                      className="rounded border-slate-300 text-emerald-600"
                    />
                    <span>Marcar como &ldquo;Sem meta&rdquo;</span>
                  </label>
                  <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
                    {!editMetaSemMeta && (
                      <div>
                        <label className="block font-bold text-slate-700 mb-1">Meta Mensal (R$)</label>
                        <input
                          type="text"
                          value={editMetaVal}
                          onChange={(e) => setEditMetaVal(e.target.value)}
                          placeholder="Ex.: 120000,00"
                          className="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-xl font-bold text-slate-900"
                        />
                      </div>
                    )}
                    <div>
                      <label className="block font-bold text-slate-700 mb-1">Grupo Gerencial</label>
                      <select
                        value={editMetaGrupo}
                        onChange={(e) => setEditMetaGrupo(e.target.value)}
                        className="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-xl font-medium text-slate-900"
                      >
                        {GRUPOS_GERENCIAIS.map((g) => (
                          <option key={g} value={g}>
                            {g}
                          </option>
                        ))}
                      </select>
                    </div>
                    {!editMetaSemMeta && (
                      <div>
                        <label className="block font-bold text-slate-700 mb-1">Origem do Valor</label>
                        <select
                          value={editMetaOrigem}
                          onChange={(e) => setEditMetaOrigem(e.target.value)}
                          className="w-full px-3 py-1.5 bg-white border border-slate-300 rounded-xl font-medium text-slate-900"
                        >
                          {ORIGENS_VALOR_OPCOES.map((o) => (
                            <option key={o} value={o}>
                              {o}
                            </option>
                          ))}
                        </select>
                      </div>
                    )}
                  </div>
                  <div className="flex justify-end gap-2">
                    <button
                      type="button"
                      onClick={() => setIsEditingMetaInline(false)}
                      className="px-3 py-1.5 bg-white border border-slate-300 text-slate-700 font-bold rounded-xl cursor-pointer"
                    >
                      Cancelar
                    </button>
                    <button
                      type="button"
                      onClick={() => {
                        const parsed = editMetaSemMeta ? null : parseCurrencyValue(editMetaVal);
                        const saved = upsertManualMetaForSupplier({
                          empresa: supplier.name,
                          cnpj: supplier.cnpj,
                          metaMensal: parsed && parsed > 0 ? parsed : null,
                          grupoGerencial: editMetaGrupo,
                          origemValor: editMetaSemMeta ? 'Sem referência mensal' : editMetaOrigem,
                        });
                        setMetasStore(saved);
                        setIsEditingMetaInline(false);
                      }}
                      className="px-4 py-1.5 bg-emerald-700 hover:bg-emerald-800 text-white font-bold rounded-xl inline-flex items-center gap-1 cursor-pointer"
                    >
                      <Check className="w-3.5 h-3.5" /> Salvar
                    </button>
                  </div>
                </div>
              )}

              {/* Tabela dos Últimos 6 Meses */}
              <div className="border border-slate-200 rounded-2xl overflow-hidden">
                <table className="w-full text-left text-xs border-collapse">
                  <thead className="bg-slate-100 text-slate-700 font-extrabold uppercase text-[10px] border-b border-slate-200">
                    <tr>
                      <th className="py-3 px-4">Mês de Referência</th>
                      <th className="py-3 px-4 text-right">
                        {historyPaymentBasis === 'enviado' ? 'Valor Enviado (OBs)' : 'Valor Pago (Banco)'}
                      </th>
                      <th className="py-3 px-4 text-right">Meta Mensal</th>
                      <th className="py-3 px-4 text-right">Falta p/ Meta</th>
                      <th className="py-3 px-4 min-w-[160px]">Atingimento</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100">
                    {sixMonthHistory.months.map((m) => {
                      const val = sixMonthHistory.row.valoresPorMes[m.key] ?? 0;
                      const meta = sixMonthHistory.row.metaMensal;
                      const falta = meta && meta > 0 ? Math.max(0, meta - val) : null;
                      const pct = meta && meta > 0 ? (val / meta) * 100 : null;
                      const barCls =
                        pct === null
                          ? 'bg-slate-300'
                          : pct >= 100
                          ? 'bg-emerald-500'
                          : pct >= 50
                          ? 'bg-amber-500'
                          : 'bg-rose-500';
                      return (
                        <tr
                          key={m.key}
                          className={m.isCurrentMonth ? 'bg-emerald-50/50 font-semibold' : 'hover:bg-slate-50'}
                        >
                          <td className="py-3 px-4 text-slate-900">
                            <span className="font-bold">{m.fullLabel}</span>
                            {m.isCurrentMonth && (
                              <span className="ml-2 px-1.5 py-0.5 text-[10px] font-bold bg-emerald-100 text-emerald-800 rounded">
                                Mês atual
                              </span>
                            )}
                          </td>
                          <td className="py-3 px-4 text-right font-mono font-bold text-slate-900">
                            {formatBRL(val)}
                          </td>
                          <td className="py-3 px-4 text-right font-mono text-slate-600">
                            {meta && meta > 0 ? formatBRL(meta) : 'Sem meta'}
                          </td>
                          <td className="py-3 px-4 text-right font-mono font-bold text-slate-800">
                            {falta !== null ? (falta === 0 ? 'Atingida' : formatBRL(falta)) : '—'}
                          </td>
                          <td className="py-3 px-4">
                            {pct !== null ? (
                              <div className="flex items-center gap-2">
                                <div className="flex-1 h-2 bg-slate-200 rounded-full overflow-hidden">
                                  <div
                                    className={`h-full rounded-full ${barCls}`}
                                    style={{ width: `${Math.min(100, Math.max(0, pct))}%` }}
                                  />
                                </div>
                                <span className="font-mono font-bold text-[11px] text-slate-700 w-12 text-right">
                                  {pct.toFixed(0)}%
                                </span>
                              </div>
                            ) : (
                              <span className="text-slate-400">Sem meta</span>
                            )}
                          </td>
                        </tr>
                      );
                    })}
                  </tbody>
                  <tfoot>
                    <tr className="bg-slate-100 border-t-2 border-slate-300 font-black text-slate-900">
                      <td className="py-3 px-4">Total / Média nos 6 Meses</td>
                      <td className="py-3 px-4 text-right font-mono">
                        {formatBRL(sixMonthHistory.row.total6Meses)}
                      </td>
                      <td colSpan={3} className="py-3 px-4 text-right text-slate-700">
                        Média mensal (6m): <span className="font-mono text-emerald-900">{formatBRL(sixMonthHistory.row.media6Meses)}</span>
                      </td>
                    </tr>
                  </tfoot>
                </table>
              </div>
            </div>
          )}

          {/* ABA 3: FICHA COMPLETA (DOSSIÊ UNIFICADO DO FORNECEDOR) */}
          {activeModalTab === 'ficha' && dossier && (
            <div className="space-y-4">
              {/* Resumo no Topo */}
              <div className="grid grid-cols-2 sm:grid-cols-3 lg:grid-cols-6 gap-2.5 text-xs">
                <div className="bg-slate-900 text-white rounded-xl p-3">
                  <div className="text-[10px] font-bold uppercase text-slate-400">Despesas Unificadas</div>
                  <div className="text-base font-black text-emerald-400">{dossier.totalRegistros}</div>
                  <div className="text-[10px] text-slate-300 font-mono">{formatBRL(dossier.valorTotal)}</div>
                </div>
                <div className="bg-indigo-50 border border-indigo-200 rounded-xl p-3">
                  <div className="text-[10px] font-bold uppercase text-indigo-800">Processos SEI</div>
                  <div className="text-base font-black text-indigo-950">{dossier.processosDistintosCount}</div>
                  <div className="text-[10px] text-indigo-700">distinto(s)</div>
                </div>
                <div className="bg-emerald-50 border border-emerald-200 rounded-xl p-3">
                  <div className="text-[10px] font-bold uppercase text-emerald-800">Competências</div>
                  <div className="text-base font-black text-emerald-950">{dossier.competenciasEnvolvidas.length}</div>
                  <div className="text-[10px] text-emerald-700 truncate" title={dossier.competenciasEnvolvidas.join(', ')}>
                    {dossier.competenciasEnvolvidas.slice(0, 3).join(', ') || 'Não informadas'}
                  </div>
                </div>
                <div className="bg-blue-50 border border-blue-200 rounded-xl p-3">
                  <div className="text-[10px] font-bold uppercase text-blue-800">Com CE / Sem CE</div>
                  <div className="text-base font-black text-blue-950">
                    {dossier.comCeCount} <span className="text-xs font-semibold text-blue-600">/ {dossier.semCeCount}</span>
                  </div>
                  <div className="text-[10px] text-blue-700">Despesa Certificada</div>
                </div>
                <div className="bg-amber-50 border border-amber-200 rounded-xl p-3">
                  <div className="text-[10px] font-bold uppercase text-amber-800">Sem NL</div>
                  <div className="text-base font-black text-amber-950">{dossier.semNlCount}</div>
                  <div className="text-[10px] text-amber-700">registro(s) sem NL</div>
                </div>
                <div className="bg-sky-50 border border-sky-200 rounded-xl p-3">
                  <div className="text-[10px] font-bold uppercase text-sky-800">Vínculo por Nome</div>
                  <div className="text-base font-black text-sky-950">{dossier.vinculoPorNomeCount}</div>
                  <div className="text-[10px] text-sky-700">sem CNPJ na origem</div>
                </div>
              </div>

              {/* Barra de Filtros, Agrupamento e Exportação */}
              <div className="bg-slate-50 border border-slate-200 rounded-2xl p-3.5 space-y-3 text-xs">
                <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-2.5">
                  <div className="relative flex-1 max-w-md">
                    <Search className="w-3.5 h-3.5 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                    <input
                      type="text"
                      value={dossierSearch}
                      onChange={(e) => setDossierSearch(e.target.value)}
                      placeholder="Buscar NL, PP, OB, Processo SEI, CE, NF, Empenho..."
                      className="w-full pl-8 pr-3 py-1.5 bg-white border border-slate-300 rounded-xl text-xs text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500"
                    />
                  </div>

                  <div className="flex flex-wrap items-center gap-2">
                    <div className="inline-flex items-center bg-white border border-slate-300 rounded-xl p-0.5 gap-0.5">
                      <span className="px-2 text-[10px] font-bold uppercase text-slate-500 flex items-center gap-1">
                        <Layers className="w-3 h-3" /> Agrupar:
                      </span>
                      <button
                        type="button"
                        onClick={() => setDossierGroupBy('none')}
                        className={`px-2.5 py-1 rounded-lg font-bold transition cursor-pointer ${
                          dossierGroupBy === 'none'
                            ? 'bg-slate-900 text-white'
                            : 'text-slate-600 hover:bg-slate-100'
                        }`}
                      >
                        Nenhum
                      </button>
                      <button
                        type="button"
                        onClick={() => setDossierGroupBy('ce')}
                        className={`px-2.5 py-1 rounded-lg font-bold transition cursor-pointer ${
                          dossierGroupBy === 'ce'
                            ? 'bg-blue-700 text-white'
                            : 'text-slate-600 hover:bg-slate-100'
                        }`}
                      >
                        Por CE
                      </button>
                      <button
                        type="button"
                        onClick={() => setDossierGroupBy('processo')}
                        className={`px-2.5 py-1 rounded-lg font-bold transition cursor-pointer ${
                          dossierGroupBy === 'processo'
                            ? 'bg-indigo-700 text-white'
                            : 'text-slate-600 hover:bg-slate-100'
                        }`}
                      >
                        Por Processo SEI
                      </button>
                    </div>

                    <button
                      type="button"
                      onClick={() => exportDossierToExcel(dossier, filteredDossierItems)}
                      className="px-3 py-1.5 bg-emerald-700 hover:bg-emerald-800 text-white font-bold rounded-xl inline-flex items-center gap-1.5 cursor-pointer transition"
                    >
                      <Download className="w-3.5 h-3.5" />
                      <span>Exportar Ficha (Excel)</span>
                    </button>
                  </div>
                </div>

                <div className="flex flex-wrap items-center gap-2">
                  {dossierFilterOptions.competencias.length > 0 && (
                    <select
                      value={dossierFilterComp}
                      onChange={(e) => setDossierFilterComp(e.target.value)}
                      className="bg-white border border-slate-300 rounded-lg px-2.5 py-1 text-xs font-semibold text-slate-700 cursor-pointer"
                    >
                      <option value="all">Todas as Competências</option>
                      {dossierFilterOptions.competencias.map((c) => (
                        <option key={c} value={c}>
                          {c}
                        </option>
                      ))}
                    </select>
                  )}

                  {dossierFilterOptions.processos.length > 0 && (
                    <select
                      value={dossierFilterProc}
                      onChange={(e) => setDossierFilterProc(e.target.value)}
                      className="bg-white border border-slate-300 rounded-lg px-2.5 py-1 text-xs font-semibold text-slate-700 max-w-[230px] cursor-pointer"
                    >
                      <option value="all">Todos os Processos SEI</option>
                      {dossierFilterOptions.processos.map((p) => (
                        <option key={p} value={p}>
                          {p}
                        </option>
                      ))}
                    </select>
                  )}

                  {dossierFilterOptions.ces.length > 0 && (
                    <select
                      value={dossierFilterCe}
                      onChange={(e) => setDossierFilterCe(e.target.value)}
                      className="bg-white border border-slate-300 rounded-lg px-2.5 py-1 text-xs font-semibold text-slate-700 cursor-pointer"
                    >
                      <option value="all">Todas as CEs</option>
                      {dossierFilterOptions.ces.map((ce) => (
                        <option key={ce} value={ce}>
                          {ce}
                        </option>
                      ))}
                    </select>
                  )}

                  {dossierFilterOptions.statuses.length > 0 && (
                    <select
                      value={dossierFilterStatus}
                      onChange={(e) => setDossierFilterStatus(e.target.value)}
                      className="bg-white border border-slate-300 rounded-lg px-2.5 py-1 text-xs font-semibold text-slate-700 cursor-pointer"
                    >
                      <option value="all">Todos os Status</option>
                      {dossierFilterOptions.statuses.map((st) => (
                        <option key={st} value={st}>
                          {st}
                        </option>
                      ))}
                    </select>
                  )}

                  {(dossierSearch ||
                    dossierFilterComp !== 'all' ||
                    dossierFilterProc !== 'all' ||
                    dossierFilterCe !== 'all' ||
                    dossierFilterStatus !== 'all') && (
                    <button
                      type="button"
                      onClick={() => {
                        setDossierSearch('');
                        setDossierFilterComp('all');
                        setDossierFilterProc('all');
                        setDossierFilterCe('all');
                        setDossierFilterStatus('all');
                      }}
                      className="text-xs font-bold text-rose-700 hover:underline cursor-pointer"
                    >
                      Limpar filtros
                    </button>
                  )}
                </div>
              </div>

              {/* Tabela da Ficha Completa (com ocultação automática de colunas vazias) */}
              {(() => {
                const renderItemRow = (item: SupplierDossierItem) => (
                  <tr key={item.id} className="hover:bg-slate-50/90 transition-colors">
                    <td className="py-2.5 px-3 border-r border-slate-100">
                      <div className="flex flex-wrap items-center gap-1">
                        {item.nlNumero && (
                          <span className="px-1.5 py-0.5 bg-slate-100 text-slate-900 border border-slate-200 rounded font-mono text-[11px] font-bold">
                            {item.nlNumero}
                          </span>
                        )}
                        {item.ppNumero && (
                          <span className="px-1.5 py-0.5 bg-emerald-50 text-emerald-900 border border-emerald-200 rounded font-mono text-[11px] font-bold">
                            PP: {item.ppNumero}
                          </span>
                        )}
                        {item.obNumero && (
                          <span className="px-1.5 py-0.5 bg-teal-50 text-teal-900 border border-teal-200 rounded font-mono text-[11px] font-bold">
                            OB: {item.obNumero}
                          </span>
                        )}
                        {item.semNl && (
                          <span className="px-1.5 py-0.5 bg-amber-100 text-amber-900 border border-amber-300 rounded text-[10px] font-bold">
                            sem NL
                          </span>
                        )}
                        {item.vinculoPorNome && (
                          <span className="px-1.5 py-0.5 bg-sky-100 text-sky-900 border border-sky-200 rounded text-[10px] font-bold">
                            vínculo por nome
                          </span>
                        )}
                      </div>
                    </td>
                    <td className="py-2.5 px-3 text-right font-mono font-bold text-slate-900 border-r border-slate-100 whitespace-nowrap">
                      {formatBRL(item.valor)}
                    </td>
                    {visibleDossierCols.dataAceite && (
                      <td className="py-2.5 px-2.5 text-center font-mono text-[11px] text-slate-600 border-r border-slate-100 whitespace-nowrap">
                        {item.dataAceite || '—'}
                      </td>
                    )}
                    {visibleDossierCols.dataVencimento && (
                      <td className="py-2.5 px-2.5 text-center font-mono text-[11px] text-slate-600 border-r border-slate-100 whitespace-nowrap">
                        {item.dataVencimento || '—'}
                      </td>
                    )}
                    {visibleDossierCols.dataPagamento && (
                      <td className="py-2.5 px-2.5 text-center font-mono text-[11px] text-slate-600 border-r border-slate-100 whitespace-nowrap">
                        {item.dataPagamento || '—'}
                      </td>
                    )}
                    {visibleDossierCols.competencia && (
                      <td className="py-2.5 px-2.5 text-center text-[11px] font-bold text-emerald-800 border-r border-slate-100 whitespace-nowrap">
                        {item.competenciaLabel || '—'}
                      </td>
                    )}
                    {visibleDossierCols.processoSei && (
                      <td className="py-2.5 px-2.5 font-mono text-[11px] text-indigo-900 border-r border-slate-100 whitespace-nowrap">
                        {item.processoSei || '—'}
                      </td>
                    )}
                    {visibleDossierCols.idJustificativa && (
                      <td className="py-2.5 px-2.5 font-mono text-[11px] text-slate-700 border-r border-slate-100 whitespace-nowrap">
                        {item.idJustificativa || '—'}
                      </td>
                    )}
                    {visibleDossierCols.ce && (
                      <td className="py-2.5 px-2.5 font-mono text-[11px] font-bold text-blue-900 border-r border-slate-100 whitespace-nowrap">
                        {item.despesaCertificada || '—'}
                      </td>
                    )}
                    {visibleDossierCols.nf && (
                      <td className="py-2.5 px-2.5 text-[11px] text-slate-700 border-r border-slate-100 min-w-[130px]">
                        {item.nfs.length > 0 ? (
                          <div className="flex flex-wrap gap-1">
                            {item.nfs.map((nf) => (
                              <span
                                key={nf}
                                className="px-1.5 py-0.5 bg-slate-100 border border-slate-200 rounded font-mono text-[10px] font-bold text-slate-800"
                              >
                                NF {nf}
                              </span>
                            ))}
                          </div>
                        ) : (
                          '—'
                        )}
                      </td>
                    )}
                    {visibleDossierCols.notaEmpenho && (
                      <td className="py-2.5 px-2.5 font-mono text-[11px] text-slate-700 border-r border-slate-100 whitespace-nowrap">
                        {item.notaEmpenho || '—'}
                      </td>
                    )}
                    {visibleDossierCols.fonteRecurso && (
                      <td className="py-2.5 px-2.5 text-center font-mono text-[11px] font-bold text-slate-700 border-r border-slate-100 whitespace-nowrap">
                        {item.fonteRecurso || '—'}
                      </td>
                    )}
                    {visibleDossierCols.categorizacao && (
                      <td className="py-2.5 px-2.5 text-[11px] text-slate-700 border-r border-slate-100 max-w-[180px] truncate" title={item.categorizacao}>
                        {item.categorizacao || '—'}
                      </td>
                    )}
                    <td className="py-2.5 px-2.5 border-r border-slate-100 whitespace-nowrap">
                      <span className={`inline-block px-2 py-0.5 rounded-md text-[10px] font-bold border ${getStatusBadgeStyle(item.status)}`}>
                        {item.status || '—'}
                      </span>
                    </td>
                    <td className="py-2.5 px-2.5 border-r border-slate-100 max-w-[200px]">
                      <div className="flex flex-col gap-0.5">
                        {item.origens.map((orig, oIdx) => (
                          <span
                            key={oIdx}
                            className="text-[10px] font-semibold text-slate-600 truncate"
                            title={orig}
                          >
                            • {orig}
                          </span>
                        ))}
                      </div>
                    </td>
                    <td className="py-2.5 px-2.5 text-center whitespace-nowrap">
                      <button
                        type="button"
                        onClick={() => setRawInspectionItem(item)}
                        className="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 font-bold text-[10px] rounded-lg inline-flex items-center gap-1 cursor-pointer transition"
                        title="Inspecionar todas as colunas brutas das planilhas de origem"
                      >
                        <Code2 className="w-3 h-3" />
                        <span>Bruto</span>
                      </button>
                    </td>
                  </tr>
                );

                const totalVisibleColsCount =
                  5 +
                  Object.values(visibleDossierCols).filter(Boolean).length;

                return (
                  <div className="border border-slate-200 rounded-2xl overflow-hidden">
                    <div className="overflow-x-auto">
                      <table className="w-full text-left border-collapse text-xs">
                        <thead>
                          <tr className="bg-slate-100/90 text-slate-700 font-extrabold uppercase tracking-wider border-b border-slate-200 text-[10px]">
                            <th className="py-3 px-3 min-w-[175px]">Documento (NL / PP / OB)</th>
                            <th className="py-3 px-3 text-right whitespace-nowrap">Valor</th>
                            {visibleDossierCols.dataAceite && <th className="py-3 px-2.5 text-center whitespace-nowrap">Data Aceite</th>}
                            {visibleDossierCols.dataVencimento && <th className="py-3 px-2.5 text-center whitespace-nowrap">Data Venc.</th>}
                            {visibleDossierCols.dataPagamento && <th className="py-3 px-2.5 text-center whitespace-nowrap">Data Pagto.</th>}
                            {visibleDossierCols.competencia && <th className="py-3 px-2.5 text-center whitespace-nowrap">Competência</th>}
                            {visibleDossierCols.processoSei && <th className="py-3 px-2.5 whitespace-nowrap">Processo SEI</th>}
                            {visibleDossierCols.idJustificativa && <th className="py-3 px-2.5 whitespace-nowrap">id. Justificativa</th>}
                            {visibleDossierCols.ce && <th className="py-3 px-2.5 whitespace-nowrap">CE</th>}
                            {visibleDossierCols.nf && <th className="py-3 px-2.5 whitespace-nowrap">NF</th>}
                            {visibleDossierCols.notaEmpenho && <th className="py-3 px-2.5 whitespace-nowrap">Empenho</th>}
                            {visibleDossierCols.fonteRecurso && <th className="py-3 px-2.5 text-center whitespace-nowrap">Fonte</th>}
                            {visibleDossierCols.categorizacao && <th className="py-3 px-2.5 whitespace-nowrap">Categorização</th>}
                            <th className="py-3 px-2.5 whitespace-nowrap">Status</th>
                            <th className="py-3 px-2.5 whitespace-nowrap">Origem dos Dados</th>
                            <th className="py-3 px-2.5 text-center whitespace-nowrap">Dados Brutos</th>
                          </tr>
                        </thead>
                        <tbody className="divide-y divide-slate-100">
                          {filteredDossierItems.length === 0 ? (
                            <tr>
                              <td colSpan={totalVisibleColsCount} className="py-10 text-center text-slate-400 italic">
                                Nenhum registro encontrado na ficha completa com os filtros aplicados.
                              </td>
                            </tr>
                          ) : groupedDossier ? (
                            groupedDossier.map((grp) => (
                              <React.Fragment key={grp.groupKey}>
                                <tr className="bg-slate-800 text-white font-bold">
                                  <td colSpan={totalVisibleColsCount} className="py-2 px-3">
                                    <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
                                      <div className="flex items-center gap-2">
                                        <span className="px-2 py-0.5 bg-emerald-600/30 text-emerald-300 border border-emerald-500/40 rounded font-mono text-[11px]">
                                          {dossierGroupBy === 'ce' ? 'CE' : 'SEI'}
                                        </span>
                                        <span className="font-mono">{grp.groupLabel}</span>
                                        <span className="text-[11px] text-slate-300 font-normal">
                                          ({grp.itemsCount} {grp.itemsCount === 1 ? 'despesa' : 'despesas'})
                                        </span>
                                      </div>
                                      <span className="font-mono font-black text-emerald-300">
                                        Total do Grupo: {formatBRL(grp.totalValue)}
                                      </span>
                                    </div>
                                  </td>
                                </tr>
                                {grp.items.map((it) => renderItemRow(it))}
                              </React.Fragment>
                            ))
                          ) : (
                            filteredDossierItems.map((it) => renderItemRow(it))
                          )}
                        </tbody>
                        {filteredDossierItems.length > 0 && (
                          <tfoot>
                            <tr className="bg-slate-100 border-t-2 border-slate-300 font-black text-slate-900">
                              <td className="py-3 px-3 uppercase text-[11px]">
                                Total ({filteredDossierItems.length} registro(s)):
                              </td>
                              <td className="py-3 px-3 text-right font-mono text-emerald-900 whitespace-nowrap">
                                {formatBRL(
                                  filteredDossierItems.reduce((acc, i) => acc + (i.valor || 0), 0)
                                )}
                              </td>
                              <td colSpan={totalVisibleColsCount - 2} />
                            </tr>
                          </tfoot>
                        )}
                      </table>
                    </div>
                  </div>
                );
              })()}
            </div>
          )}
        </div>

        {/* Modal Footer */}
        <div className="bg-slate-50 px-6 py-4 border-t border-slate-200 flex items-center justify-between gap-3 shrink-0">
          <span className="text-[11px] text-slate-500 font-medium">
            {activeModalTab === 'extrato' && (
              <>
                Recorte ativo: <strong className="text-slate-700">{activePeriodSelection.label}</strong>
              </>
            )}
            {activeModalTab === 'historico' && sixMonthHistory && (
              <>
                Janela: <strong className="text-slate-700">{sixMonthHistory.months[0]?.shortLabel} a {sixMonthHistory.months[5]?.shortLabel}</strong>
              </>
            )}
            {activeModalTab === 'ficha' && dossier && (
              <>
                Dossiê unificado: <strong className="text-slate-700">{dossier.totalRegistros} despesa(s) • {dossier.processosDistintosCount} processo(s) SEI</strong>
              </>
            )}
          </span>
          <button
            type="button"
            onClick={onClose}
            className="w-full sm:w-auto px-6 py-2.5 bg-slate-800 hover:bg-slate-700 text-white font-bold text-xs rounded-xl transition cursor-pointer active:scale-95 shadow-xs"
          >
            Fechar Extrato
          </button>
        </div>
      </div>

      {/* Modal Secundário: Ver Dados Brutos de uma Despesa */}
      {rawInspectionItem && (
        <div
          className="fixed inset-0 z-[60] bg-slate-950/70 backdrop-blur-xs flex items-center justify-center p-4"
          onClick={() => setRawInspectionItem(null)}
        >
          <div
            className="bg-white rounded-2xl max-w-3xl w-full max-h-[85vh] shadow-2xl border border-slate-200 overflow-hidden flex flex-col"
            onClick={(e) => e.stopPropagation()}
          >
            <div className="p-4 bg-slate-900 text-white flex items-center justify-between gap-3">
              <div className="min-w-0">
                <div className="text-[10px] font-bold uppercase text-emerald-400">
                  Dados Brutos das Planilhas de Origem
                </div>
                <h4 className="text-sm font-black truncate">
                  {rawInspectionItem.documentoPrincipal} — {formatBRL(rawInspectionItem.valor)}
                </h4>
              </div>
              <button
                type="button"
                onClick={() => setRawInspectionItem(null)}
                className="p-1.5 text-slate-400 hover:text-white rounded-lg cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-5 overflow-y-auto space-y-4 text-xs">
              {rawInspectionItem.rawSources.map((src, sIdx) => (
                <div key={sIdx} className="border border-slate-200 rounded-xl overflow-hidden">
                  <div className="bg-slate-100 px-3.5 py-2 border-b border-slate-200 flex items-center justify-between gap-2">
                    <span className="font-black text-slate-800">{src.origem}</span>
                    <span className="text-[11px] font-mono text-slate-500 truncate">
                      {src.fileName}
                    </span>
                  </div>
                  <div className="divide-y divide-slate-100">
                    {Object.entries(src.rawData || {}).map(([col, val]) => {
                      const strVal =
                        val === null || val === undefined
                          ? ''
                          : typeof val === 'object'
                          ? JSON.stringify(val)
                          : String(val);
                      if (!strVal.trim()) return null;
                      return (
                        <div key={col} className="grid grid-cols-1 sm:grid-cols-3 gap-2 px-3.5 py-2">
                          <div className="font-bold text-slate-600 break-words">{col}</div>
                          <div className="sm:col-span-2 font-mono text-slate-900 break-words">
                            {strVal}
                          </div>
                        </div>
                      );
                    })}
                  </div>
                </div>
              ))}
            </div>

            <div className="p-3.5 bg-slate-50 border-t border-slate-200 flex justify-end">
              <button
                type="button"
                onClick={() => setRawInspectionItem(null)}
                className="px-4 py-2 bg-slate-800 hover:bg-slate-700 text-white font-bold text-xs rounded-xl cursor-pointer"
              >
                Fechar Dados Brutos
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
