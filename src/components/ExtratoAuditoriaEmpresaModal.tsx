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
} from 'lucide-react';
import { FileData, QuebraOrdemItem } from '../types';
import { formatBRL } from '../utils/excelParser';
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
  const [activeFilterStage, setActiveFilterStage] = useState<string>('all');
  const [searchTerm, setSearchTerm] = useState('');
  const [periodMode, setPeriodMode] = useState<AuditPeriodMode>('completo');
  const [selectedYear, setSelectedYear] = useState<string>(String(new Date().getFullYear()));
  const [selectedMonth, setSelectedMonth] = useState<string>('');
  const [currentPage, setCurrentPage] = useState(1);
  const [pageSize] = useState(50);
  const [, setPublicarTick] = useState(0);

  // Prevent background scrolling when modal is open
  useEffect(() => {
    const originalOverflow = document.body.style.overflow;
    document.body.style.overflow = 'hidden';
    return () => {
      document.body.style.overflow = originalOverflow;
    };
  }, []);

  // Subscribe to changes in paraPublicarService
  useEffect(() => {
    const unsub = paraPublicarService.subscribe(() => {
      setPublicarTick((t) => t + 1);
    });
    return () => unsub();
  }, []);

  // Close on Escape key
  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [onClose]);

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

        {/* Modal Scrollable Body */}
        <div className="overflow-y-auto flex-1 p-6 space-y-5">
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
        </div>

        {/* Modal Footer */}
        <div className="bg-slate-50 px-6 py-4 border-t border-slate-200 flex items-center justify-between gap-3 shrink-0">
          <span className="text-[11px] text-slate-500 font-medium">
            Recorte ativo: <strong className="text-slate-700">{activePeriodSelection.label}</strong>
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
    </div>
  );
};
