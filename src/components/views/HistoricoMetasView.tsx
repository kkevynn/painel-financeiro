import React, { useState, useMemo, useEffect } from 'react';
import {
  Target,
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
  Info,
  Calendar,
} from 'lucide-react';
import { ConsolidatedSupplier, DashboardMetrics, FileData } from '../../types';
import { OrdemBancariaItem } from '../../utils/ordemBancariaParser';
import { formatBRL, parseCurrencyValue } from '../../utils/excelParser';
import { isAdmin } from '../../utils/authService';
import {
  GRUPOS_GERENCIAIS,
  ORIGENS_VALOR_OPCOES,
  MetasMensaisStore,
  getMetasStore,
  upsertManualMetaForSupplier,
  clearManualMetaOverride,
} from '../../utils/metasMensaisService';
import {
  PaymentBasis,
  DateBasis,
  SupplierSixMonthRow,
  buildAllSuppliersSixMonthOverview,
  exportSixMonthOverviewToExcel,
} from '../../utils/supplierDossierService';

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
  | 'percentualAtingido'
  | 'supplierName';

type MetaStatusFilter = 'todos' | 'com_meta' | 'sem_meta' | 'green' | 'yellow' | 'red';

export const HistoricoMetasView: React.FC<HistoricoMetasViewProps> = ({
  metrics,
  files,
  ordensBancariasList,
  onOpenCompanyAudit,
}) => {
  const userIsAdmin = isAdmin();
  const [metasStore, setMetasStore] = useState<MetasMensaisStore>(() => getMetasStore());
  const [paymentBasis, setPaymentBasis] = useState<PaymentBasis>('pago_confirmado');
  const [dateBasis, setDateBasis] = useState<DateBasis>('pagamento');
  const [referenceMonthKey, setReferenceMonthKey] = useState<string>('');

  const [searchTerm, setSearchTerm] = useState('');
  const [selectedGroup, setSelectedGroup] = useState<string>('todos');
  const [statusFilter, setStatusFilter] = useState<MetaStatusFilter>('todos');
  const [sortField, setSortField] = useState<SortField>('faltaMeta');
  const [sortDir, setSortDir] = useState<'asc' | 'desc'>('desc');

  const [page, setPage] = useState(1);
  const [pageSize, setPageSize] = useState(50);

  // Modal de edição manual (somente Admin)
  const [editingRow, setEditingRow] = useState<SupplierSixMonthRow | null>(null);
  const [editMetaText, setEditMetaText] = useState('');
  const [editSemMeta, setEditSemMeta] = useState(false);
  const [editGrupo, setEditGrupo] = useState<string>(GRUPOS_GERENCIAIS[0]);
  const [editOrigem, setEditOrigem] = useState<string>('Média gerencial (editada)');

  useEffect(() => {
    const refresh = () => setMetasStore(getMetasStore());
    window.addEventListener('finance_metas_mensais_changed', refresh);
    return () => window.removeEventListener('finance_metas_mensais_changed', refresh);
  }, []);

  const overview = useMemo(() => {
    return buildAllSuppliersSixMonthOverview({
      metrics,
      files,
      ordensBancariasList,
      paymentBasis,
      dateBasis,
      metasStore,
      referenceMonthKey: referenceMonthKey || undefined,
    });
  }, [metrics, files, ordensBancariasList, paymentBasis, dateBasis, metasStore, referenceMonthKey]);

  const availableGroups = useMemo(() => {
    const set = new Set<string>(GRUPOS_GERENCIAIS);
    overview.groupTotals.forEach((g) => set.add(g.grupoGerencial));
    return Array.from(set);
  }, [overview.groupTotals]);

  const filteredRows = useMemo(() => {
    const term = searchTerm
      .trim()
      .toLowerCase()
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '');
    const termDigits = term.replace(/\D/g, '');

    const list = overview.rows.filter((r) => {
      if (selectedGroup !== 'todos' && r.grupoGerencial !== selectedGroup) return false;
      if (statusFilter === 'com_meta' && (r.metaMensal === null || r.metaMensal <= 0)) return false;
      if (statusFilter === 'sem_meta' && r.metaMensal !== null && r.metaMensal > 0) return false;
      if (statusFilter === 'green' && r.statusMeta !== 'green') return false;
      if (statusFilter === 'yellow' && r.statusMeta !== 'yellow') return false;
      if (statusFilter === 'red' && r.statusMeta !== 'red') return false;

      if (term) {
        const normName = r.supplierName
          .toLowerCase()
          .normalize('NFD')
          .replace(/[\u0300-\u036f]/g, '');
        const normGrp = r.grupoGerencial
          .toLowerCase()
          .normalize('NFD')
          .replace(/[\u0300-\u036f]/g, '');
        const matchesText = normName.includes(term) || normGrp.includes(term);
        const matchesCnpj = termDigits.length >= 3 && r.cnpj14.includes(termDigits);
        if (!matchesText && !matchesCnpj) return false;
      }
      return true;
    });

    const mult = sortDir === 'asc' ? 1 : -1;
    list.sort((a, b) => {
      if (sortField === 'supplierName') {
        return a.supplierName.localeCompare(b.supplierName, 'pt-BR') * mult;
      }
      const aVal = a[sortField] ?? -1;
      const bVal = b[sortField] ?? -1;
      if (aVal !== bVal) return (aVal - bVal) * mult;
      return a.supplierName.localeCompare(b.supplierName, 'pt-BR');
    });

    return list;
  }, [overview.rows, searchTerm, selectedGroup, statusFilter, sortField, sortDir]);

  const totalPages = Math.max(1, Math.ceil(filteredRows.length / pageSize));
  const safePage = Math.min(Math.max(1, page), totalPages);
  const paginatedRows = useMemo(() => {
    const start = (safePage - 1) * pageSize;
    return filteredRows.slice(start, start + pageSize);
  }, [filteredRows, safePage, pageSize]);

  const handleSort = (field: SortField) => {
    if (sortField === field) {
      setSortDir((d) => (d === 'asc' ? 'desc' : 'asc'));
    } else {
      setSortField(field);
      setSortDir(field === 'supplierName' ? 'asc' : 'desc');
    }
    setPage(1);
  };

  const openEditModal = (row: SupplierSixMonthRow) => {
    if (!userIsAdmin) return;
    setEditingRow(row);
    setEditSemMeta(row.metaMensal === null || row.metaMensal <= 0);
    setEditMetaText(
      row.metaMensal !== null && row.metaMensal > 0
        ? row.metaMensal.toFixed(2).replace('.', ',')
        : ''
    );
    setEditGrupo(
      row.grupoGerencial && row.grupoGerencial !== 'Sem grupo definido'
        ? row.grupoGerencial
        : 'Outros fornecedores'
    );
    setEditOrigem(
      row.origemValor && row.origemValor !== 'Sem meta'
        ? row.origemValor
        : 'Média gerencial (editada)'
    );
  };

  const handleSaveEditMeta = () => {
    if (!editingRow || !userIsAdmin) return;
    const parsedVal = editSemMeta ? null : parseCurrencyValue(editMetaText);
    const updated = upsertManualMetaForSupplier({
      empresa: editingRow.supplierName,
      cnpj: editingRow.cnpj14 || editingRow.cnpj,
      metaMensal: parsedVal && parsedVal > 0 ? parsedVal : null,
      grupoGerencial: editGrupo,
      origemValor: editSemMeta ? 'Sem referência mensal' : editOrigem,
      categoria: editingRow.categoriaMeta,
    });
    setMetasStore(updated);
    setEditingRow(null);
  };

  const handleResetManualOverride = () => {
    if (!editingRow || !userIsAdmin) return;
    const key =
      editingRow.cnpj14 ||
      `NAME:${editingRow.supplierName
        .normalize('NFD')
        .replace(/[\u0300-\u036f]/g, '')
        .toUpperCase()
        .replace(/[^A-Z0-9\s]/g, ' ')
        .replace(/\s+/g, ' ')
        .trim()}`;
    const updated = clearManualMetaOverride(key);
    setMetasStore(updated);
    setEditingRow(null);
  };

  const handleOpenSupplierDossier = (row: SupplierSixMonthRow) => {
    if (row.supplierRef) {
      onOpenCompanyAudit(row.supplierRef);
      return;
    }
    // Fornecedor presente nas metas mas sem movimentação no resumo principal ainda pode abrir auditoria
    const syntheticSupplier: ConsolidatedSupplier = {
      name: row.supplierName,
      cnpj: row.cnpj,
      totalValue: 0,
      totalCount: 0,
      ppProntasValue: 0,
      basePpsValue: 0,
      liqObedeceValue: 0,
      liqNaoObedeceValue: 0,
      outrosValue: 0,
      enviadasBancoValue: 0,
      countPpProntasAO: 0,
      countEnviadasBanco: 0,
      valorPagoAno: 0,
      countPagoAno: 0,
      naturezasDespesa: [],
      pagamentosPorMes: Object.fromEntries(
        Object.entries(row.valoresPorMes).map(([mk, val]) => [
          mk,
          { total: val, count: val > 0 ? 1 : 0, porFonte: {} },
        ])
      ),
    };
    onOpenCompanyAudit(syntheticSupplier);
  };

  const currentMonthMeta = overview.months[overview.months.length - 1];
  const unmappedTotalCount = useMemo(
    () => overview.rows.reduce((acc, r) => acc + r.unmappedCompetenciaCount, 0),
    [overview.rows]
  );

  return (
    <div className="space-y-6 pb-12">
      {/* Cabeçalho + Seletores de Base */}
      <div className="bg-gradient-to-r from-slate-900 via-emerald-950 to-slate-900 rounded-2xl p-6 text-white shadow-xl border border-slate-800 space-y-5">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-4">
          <div>
            <div className="flex items-center gap-2.5">
              <Target className="w-6 h-6 text-emerald-400" />
              <h2 className="text-xl md:text-2xl font-black tracking-tight">
                Histórico dos Últimos 6 Meses &amp; Metas Mensais
              </h2>
            </div>
            <p className="text-xs text-slate-300 mt-1">
              Média mensal e acompanhamento ({overview.months[0]?.shortLabel} a {currentMonthMeta?.shortLabel}) calculados automaticamente a partir das OBs confirmadas (priorizando as confirmações mais atualizadas da Base de PPs e complementando com a planilha de OBs).
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <div className="flex items-center gap-1.5 bg-white/10 border border-white/15 rounded-xl px-2.5 py-1.5 text-xs">
              <Calendar className="w-3.5 h-3.5 text-emerald-300 shrink-0" />
              <label htmlFor="ref-month-select" className="text-[11px] font-bold text-slate-200 whitespace-nowrap">
                Mês Ref.:
              </label>
              <select
                id="ref-month-select"
                value={referenceMonthKey || overview.currentMonthKey}
                onChange={(e) => {
                  setReferenceMonthKey(e.target.value);
                  setPage(1);
                }}
                className="bg-slate-900/90 text-white font-bold text-xs rounded-lg px-2 py-1 border border-white/15 focus:outline-none focus:ring-2 focus:ring-emerald-400 cursor-pointer"
              >
                {overview.availableReferenceMonths.map((m) => (
                  <option key={m.key} value={m.key} className="bg-slate-900 text-white">
                    {m.shortLabel}{m.isCurrentMonth ? ' (Atual)' : ''}
                  </option>
                ))}
              </select>
            </div>
            <button
              type="button"
              onClick={() => exportSixMonthOverviewToExcel(overview, filteredRows)}
              className="px-3.5 py-2 bg-white/10 hover:bg-white/20 text-white font-bold text-xs rounded-xl border border-white/15 transition flex items-center gap-1.5 cursor-pointer"
            >
              <Download className="w-3.5 h-3.5" />
              <span>Exportar Excel</span>
            </button>
          </div>
        </div>

        {/* Seletores: Base de Pagamento & Critério de Data */}
        <div className="grid grid-cols-1 md:grid-cols-2 gap-3 pt-2 border-t border-white/10">
          <div className="bg-white/5 border border-white/10 rounded-xl p-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <span className="text-[11px] font-bold uppercase tracking-wider text-emerald-300">
              Base de Valor:
            </span>
            <div className="flex items-center gap-1.5 bg-slate-950/60 p-1 rounded-lg">
              <button
                type="button"
                onClick={() => {
                  setPaymentBasis('pago_confirmado');
                  setPage(1);
                }}
                className={`px-2.5 py-1.5 rounded-md text-xs font-bold transition cursor-pointer ${
                  paymentBasis === 'pago_confirmado'
                    ? 'bg-emerald-600 text-white shadow-xs'
                    : 'text-slate-300 hover:text-white'
                }`}
              >
                OBs Confirmadas (PPs + OBs)
              </button>
              <button
                type="button"
                onClick={() => {
                  setPaymentBasis('enviado');
                  setPage(1);
                }}
                className={`px-2.5 py-1.5 rounded-md text-xs font-bold transition cursor-pointer ${
                  paymentBasis === 'enviado'
                    ? 'bg-emerald-600 text-white shadow-xs'
                    : 'text-slate-300 hover:text-white'
                }`}
              >
                Todas Emitidas (Conf. + AO)
              </button>
            </div>
          </div>

          <div className="bg-white/5 border border-white/10 rounded-xl p-3 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <span className="text-[11px] font-bold uppercase tracking-wider text-emerald-300">
              Agrupamento Temporal:
            </span>
            <div className="flex items-center gap-1.5 bg-slate-950/60 p-1 rounded-lg">
              <button
                type="button"
                onClick={() => {
                  setDateBasis('pagamento');
                  setPage(1);
                }}
                className={`px-2.5 py-1.5 rounded-md text-xs font-bold transition cursor-pointer ${
                  dateBasis === 'pagamento'
                    ? 'bg-emerald-600 text-white shadow-xs'
                    : 'text-slate-300 hover:text-white'
                }`}
              >
                Mês de Pagamento
              </button>
              <button
                type="button"
                onClick={() => {
                  setDateBasis('competencia');
                  setPage(1);
                }}
                className={`px-2.5 py-1.5 rounded-md text-xs font-bold transition cursor-pointer ${
                  dateBasis === 'competencia'
                    ? 'bg-emerald-600 text-white shadow-xs'
                    : 'text-slate-300 hover:text-white'
                }`}
              >
                Competência (Liq./Pub.)
              </button>
            </div>
          </div>
        </div>

        {/* KPIs Consolidados */}
        <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
          <div className="bg-white/10 border border-white/15 rounded-xl p-3.5">
            <div className="text-[10px] font-bold uppercase text-slate-300">
              Soma das Metas Mensais
            </div>
            <div className="text-lg md:text-xl font-black text-white mt-0.5">
              {formatBRL(overview.grandTotalMetas)}
            </div>
            <div className="text-[11px] text-emerald-200 mt-0.5">
              {overview.totalComMetaCount} com meta • {overview.totalSemMetaCount} sem meta (excluídos)
            </div>
          </div>

          <div className="bg-white/10 border border-white/15 rounded-xl p-3.5">
            <div className="text-[10px] font-bold uppercase text-slate-300">
              {paymentBasis === 'pago_confirmado' ? 'OBs Confirmadas' : 'Todas Emitidas'} ({currentMonthMeta?.shortLabel})
            </div>
            <div className="text-lg md:text-xl font-black text-emerald-300 mt-0.5">
              {formatBRL(overview.grandTotalEnviadoMesAtual)}
            </div>
            <div className="text-[11px] text-slate-300 mt-0.5">
              Mês atual ({currentMonthMeta?.fullLabel})
            </div>
          </div>

          <div className="bg-white/10 border border-white/15 rounded-xl p-3.5">
            <div className="text-[10px] font-bold uppercase text-slate-300">
              Falta p/ Atingir Metas ({currentMonthMeta?.shortLabel})
            </div>
            <div className="text-lg md:text-xl font-black text-amber-300 mt-0.5">
              {formatBRL(overview.grandTotalFalta)}
            </div>
            <div className="text-[11px] text-slate-300 mt-0.5">
              Soma individual de metas pendentes
            </div>
          </div>

          <div className="bg-white/10 border border-white/15 rounded-xl p-3.5">
            <div className="text-[10px] font-bold uppercase text-slate-300">
              Período Base (6 Meses)
            </div>
            <div className="text-lg md:text-xl font-black text-white mt-0.5">
              {overview.months[0]?.shortLabel} – {currentMonthMeta?.shortLabel}
            </div>
            <div className="text-[11px] text-emerald-200 mt-0.5">
              {overview.availableReferenceMonths.length} {overview.availableReferenceMonths.length === 1 ? 'mês detectado' : 'meses detectados'} nos arquivos
            </div>
          </div>
        </div>
      </div>

      {/* Aviso informativo quando no modo Competência */}
      {dateBasis === 'competencia' && unmappedTotalCount > 0 && (
        <div className="bg-blue-50 border border-blue-200 rounded-xl p-3.5 text-xs text-blue-900 flex items-center gap-2.5">
          <Info className="w-4 h-4 text-blue-600 shrink-0" />
          <span>
            No modo <strong>Competência</strong>, os pagamentos são vinculados pela NL às Liquidações/Publicação.{' '}
            <strong>{unmappedTotalCount}</strong> ordem(ns) bancária(s) não possuíam competência vinculada e não foram somadas nos meses acima.
          </span>
        </div>
      )}

      {/* Totais por Grupo Gerencial */}
      <div className="bg-white rounded-2xl p-5 shadow-xs border border-slate-200/90 space-y-3">
        <div className="flex flex-wrap items-center justify-between gap-2">
          <div>
            <h3 className="text-sm font-black text-slate-900 uppercase tracking-wide">
              Totais por Grupo Gerencial ({currentMonthMeta?.shortLabel})
            </h3>
            <p className="text-xs text-slate-500">
              Clique em um grupo para filtrar a tabela abaixo. Fornecedores &ldquo;Sem meta&rdquo; não entram na soma das metas.
            </p>
          </div>
          {selectedGroup !== 'todos' && (
            <button
              type="button"
              onClick={() => {
                setSelectedGroup('todos');
                setPage(1);
              }}
              className="text-xs font-bold text-emerald-700 hover:text-emerald-800 underline cursor-pointer"
            >
              Limpar filtro de grupo
            </button>
          )}
        </div>

        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-5 gap-3">
          {overview.groupTotals.map((grp) => {
            const isSelected = selectedGroup === grp.grupoGerencial;
            const pct = grp.percentualMedio;
            const barColor =
              pct === null
                ? 'bg-slate-300'
                : pct >= 100
                ? 'bg-emerald-500'
                : pct >= 50
                ? 'bg-amber-500'
                : 'bg-rose-500';

            return (
              <button
                key={grp.grupoGerencial}
                type="button"
                onClick={() => {
                  setSelectedGroup(isSelected ? 'todos' : grp.grupoGerencial);
                  setPage(1);
                }}
                className={`text-left p-3.5 rounded-xl border transition cursor-pointer space-y-2 ${
                  isSelected
                    ? 'border-emerald-600 bg-emerald-50/70 ring-2 ring-emerald-500/20'
                    : 'border-slate-200 bg-slate-50/60 hover:bg-slate-50 hover:border-slate-300'
                }`}
              >
                <div className="flex items-start justify-between gap-1.5">
                  <span className="text-xs font-bold text-slate-900 line-clamp-2 leading-tight">
                    {grp.grupoGerencial}
                  </span>
                  <span className="text-[10px] font-bold text-slate-500 shrink-0 bg-white px-1.5 py-0.5 rounded border border-slate-200">
                    {grp.fornecedoresCount}
                  </span>
                </div>

                <div className="space-y-1 text-[11px]">
                  <div className="flex justify-between gap-2">
                    <span className="text-slate-500">Metas:</span>
                    <span className="font-bold text-slate-800">
                      {grp.somaMetas > 0 ? formatBRL(grp.somaMetas) : 'Sem meta'}
                    </span>
                  </div>
                  <div className="flex justify-between gap-2">
                    <span className="text-slate-500">Mês atual:</span>
                    <span className="font-bold text-emerald-700">
                      {formatBRL(grp.somaEnviadoMesAtual)}
                    </span>
                  </div>
                  <div className="flex justify-between gap-2">
                    <span className="text-slate-500">Falta:</span>
                    <span className="font-bold text-amber-700">
                      {grp.somaMetas > 0 ? formatBRL(grp.somaFalta) : '—'}
                    </span>
                  </div>
                </div>

                <div className="space-y-1">
                  <div className="w-full h-1.5 bg-slate-200 rounded-full overflow-hidden">
                    <div
                      className={`h-full rounded-full transition-all ${barColor}`}
                      style={{ width: `${Math.min(100, Math.max(0, pct || 0))}%` }}
                    />
                  </div>
                  <div className="text-[10px] font-bold text-slate-500 text-right">
                    {pct !== null ? `${pct.toFixed(1).replace('.', ',')}%` : 'Sem meta'}
                  </div>
                </div>
              </button>
            );
          })}
        </div>
      </div>

      {/* Filtros e Tabela Principal */}
      <div className="bg-white rounded-2xl p-5 shadow-xs border border-slate-200/90 space-y-4">
        <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div className="relative flex-1 max-w-md">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchTerm}
              onChange={(e) => {
                setSearchTerm(e.target.value);
                setPage(1);
              }}
              placeholder="Buscar fornecedor, CNPJ ou grupo gerencial..."
              className="w-full pl-9 pr-8 py-2 text-xs bg-slate-50 border border-slate-300 rounded-xl focus:bg-white focus:outline-none focus:ring-2 focus:ring-emerald-500 text-slate-800 font-medium"
            />
            {searchTerm && (
              <button
                type="button"
                onClick={() => {
                  setSearchTerm('');
                  setPage(1);
                }}
                className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 cursor-pointer"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-2 text-xs">
            <select
              value={selectedGroup}
              onChange={(e) => {
                setSelectedGroup(e.target.value);
                setPage(1);
              }}
              className="bg-slate-50 border border-slate-300 rounded-xl px-3 py-2 text-xs font-semibold text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500 cursor-pointer"
            >
              <option value="todos">Todos os Grupos Gerenciais</option>
              {availableGroups.map((g) => (
                <option key={g} value={g}>
                  {g}
                </option>
              ))}
            </select>

            <select
              value={statusFilter}
              onChange={(e) => {
                setStatusFilter(e.target.value as MetaStatusFilter);
                setPage(1);
              }}
              className="bg-slate-50 border border-slate-300 rounded-xl px-3 py-2 text-xs font-semibold text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-500 cursor-pointer"
            >
              <option value="todos">Todas as Situações</option>
              <option value="com_meta">Com Meta Definida</option>
              <option value="red">Abaixo de 50% da Meta</option>
              <option value="yellow">Entre 50% e 99% da Meta</option>
              <option value="green">Meta Atingida (&ge; 100%)</option>
              <option value="sem_meta">Sem Meta</option>
            </select>
          </div>
        </div>

        {/* Tabela Responsiva com 6 colunas mensais */}
        <div className="overflow-x-auto border border-slate-200 rounded-xl">
          <table className="w-full text-left text-xs border-collapse min-w-[1180px]">
            <thead className="bg-slate-100 text-slate-700 font-bold uppercase text-[10px] tracking-wider border-b border-slate-200">
              <tr>
                <th className="py-3 px-3 sticky left-0 bg-slate-100 z-10 min-w-[230px]">
                  <button
                    type="button"
                    onClick={() => handleSort('supplierName')}
                    className="flex items-center gap-1 hover:text-emerald-700 cursor-pointer uppercase"
                  >
                    <span>Fornecedor / CNPJ</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="py-3 px-2.5 min-w-[140px]">Grupo Gerencial</th>
                <th className="py-3 px-2.5 text-right min-w-[135px]">
                  <button
                    type="button"
                    onClick={() => handleSort('metaMensal')}
                    className="inline-flex items-center gap-1 hover:text-emerald-700 cursor-pointer uppercase"
                  >
                    <span>Meta Mensal</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                {overview.months.map((m) => (
                  <th
                    key={m.key}
                    className={`py-3 px-2 text-right whitespace-nowrap ${
                      m.isCurrentMonth ? 'bg-emerald-100/80 text-emerald-950' : ''
                    }`}
                    title={m.fullLabel}
                  >
                    {m.shortLabel}
                    {m.isCurrentMonth && (
                      <span className="block text-[9px] font-black text-emerald-700">Atual</span>
                    )}
                  </th>
                ))}
                <th className="py-3 px-2.5 text-right whitespace-nowrap">
                  <button
                    type="button"
                    onClick={() => handleSort('media6Meses')}
                    className="inline-flex items-center gap-1 hover:text-emerald-700 cursor-pointer uppercase"
                  >
                    <span>Média 6m</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="py-3 px-3 text-right min-w-[165px]">
                  <button
                    type="button"
                    onClick={() => handleSort('faltaMeta')}
                    className="inline-flex items-center gap-1 hover:text-emerald-700 cursor-pointer uppercase"
                  >
                    <span>Falta p/ Meta ({currentMonthMeta?.shortLabel})</span>
                    <ArrowUpDown className="w-3 h-3" />
                  </button>
                </th>
                <th className="py-3 px-2 text-center w-20">Ações</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100">
              {paginatedRows.length === 0 ? (
                <tr>
                  <td colSpan={12} className="py-10 text-center text-slate-400">
                    Nenhum fornecedor encontrado com os filtros aplicados.
                  </td>
                </tr>
              ) : (
                paginatedRows.map((row) => {
                  const pct = row.percentualAtingido;
                  const barColor =
                    row.statusMeta === 'green'
                      ? 'bg-emerald-500'
                      : row.statusMeta === 'yellow'
                      ? 'bg-amber-500'
                      : row.statusMeta === 'red'
                      ? 'bg-rose-500'
                      : 'bg-slate-300';
                  const pctTextColor =
                    row.statusMeta === 'green'
                      ? 'text-emerald-700'
                      : row.statusMeta === 'yellow'
                      ? 'text-amber-700'
                      : row.statusMeta === 'red'
                      ? 'text-rose-700'
                      : 'text-slate-400';

                  return (
                    <tr
                      key={`${row.cnpj14 || row.supplierName}`}
                      className="hover:bg-slate-50/90 transition-colors"
                    >
                      <td className="py-2.5 px-3 sticky left-0 bg-white z-10 border-r border-slate-100">
                        <button
                          type="button"
                          onClick={() => handleOpenSupplierDossier(row)}
                          className="text-left group cursor-pointer block w-full"
                          title="Abrir Auditoria, Histórico 6m e Ficha Completa"
                        >
                          <div className="font-bold text-slate-900 group-hover:text-emerald-700 transition leading-snug line-clamp-2">
                            {row.supplierName}
                          </div>
                          <div className="flex flex-wrap items-center gap-1.5 mt-0.5">
                            <span className="font-mono text-[10px] text-slate-500">
                              {row.cnpj}
                            </span>
                            {row.vinculoPorNome && (
                              <span className="px-1.5 py-0.2 bg-blue-100 text-blue-800 text-[9px] font-bold rounded">
                                vínculo por nome
                              </span>
                            )}
                            {row.isManualOverride && (
                              <span className="px-1.5 py-0.2 bg-indigo-100 text-indigo-800 text-[9px] font-bold rounded">
                                editada
                              </span>
                            )}
                          </div>
                        </button>
                      </td>

                      <td className="py-2.5 px-2.5 text-slate-700">
                        <span className="line-clamp-2 text-[11px] font-medium">
                          {row.grupoGerencial}
                        </span>
                      </td>

                      <td className="py-2.5 px-2.5 text-right whitespace-nowrap">
                        {row.metaMensal !== null && row.metaMensal > 0 ? (
                          <div>
                            <div className="font-bold text-slate-900">
                              {formatBRL(row.metaMensal)}
                            </div>
                            <div
                              className={`text-[10px] truncate max-w-[145px] ml-auto ${
                                row.isAutoCalculatedMeta
                                  ? 'text-emerald-700 font-semibold'
                                  : 'text-slate-500'
                              }`}
                              title={row.origemValor}
                            >
                              {row.origemValor}
                            </div>
                          </div>
                        ) : (
                          <div>
                            <span className="text-[11px] font-semibold text-slate-400">
                              Sem meta
                            </span>
                            {row.origemValor && row.origemValor !== 'Sem meta' && (
                              <div className="text-[10px] text-slate-400 truncate max-w-[145px] ml-auto">
                                {row.origemValor}
                              </div>
                            )}
                          </div>
                        )}
                      </td>

                      {overview.months.map((m) => {
                        const val = row.valoresPorMes[m.key] ?? 0;
                        return (
                          <td
                            key={m.key}
                            className={`py-2.5 px-2 text-right font-mono text-[11px] whitespace-nowrap ${
                              m.isCurrentMonth ? 'bg-emerald-50/50 font-bold text-slate-900' : 'text-slate-700'
                            } ${val === 0 ? 'text-slate-400' : ''}`}
                          >
                            {formatBRL(val)}
                          </td>
                        );
                      })}

                      <td className="py-2.5 px-2.5 text-right font-mono text-[11px] font-bold text-slate-800 whitespace-nowrap bg-slate-50/70">
                        <div>{formatBRL(row.media6Meses)}</div>
                        {row.mediaBaseMesesCount > 0 && (
                          <div className="font-sans text-[9px] font-semibold text-slate-500">
                            base: {row.mediaBaseMesesCount} {row.mediaBaseMesesCount === 1 ? 'mês' : 'meses'}
                          </div>
                        )}
                      </td>

                      <td className="py-2.5 px-3 text-right">
                        {row.metaMensal !== null && row.metaMensal > 0 && row.faltaMeta !== null ? (
                          <div className="space-y-1">
                            <div className="flex items-center justify-between gap-2">
                              <span className={`text-[10px] font-black ${pctTextColor}`}>
                                {(pct || 0).toFixed(1).replace('.', ',')}%
                              </span>
                              <span
                                className={`font-mono font-bold text-[11px] ${
                                  row.faltaMeta === 0 ? 'text-emerald-700' : 'text-slate-900'
                                }`}
                              >
                                {row.faltaMeta === 0 ? 'Atingida' : formatBRL(row.faltaMeta)}
                              </span>
                            </div>
                            <div className="w-full h-1.5 bg-slate-200 rounded-full overflow-hidden">
                              <div
                                className={`h-full rounded-full ${barColor}`}
                                style={{ width: `${Math.min(100, Math.max(0, pct || 0))}%` }}
                              />
                            </div>
                          </div>
                        ) : (
                          <span className="text-[11px] font-medium text-slate-400">Sem meta</span>
                        )}
                      </td>

                      <td className="py-2.5 px-2 text-center">
                        <div className="inline-flex items-center gap-1">
                          <button
                            type="button"
                            onClick={() => handleOpenSupplierDossier(row)}
                            className="p-1.5 rounded-lg bg-slate-100 hover:bg-emerald-100 text-slate-600 hover:text-emerald-800 transition cursor-pointer"
                            title="Abrir Extrato e Ficha Completa"
                          >
                            <Eye className="w-3.5 h-3.5" />
                          </button>
                          {userIsAdmin && (
                            <button
                              type="button"
                              onClick={() => openEditModal(row)}
                              className="p-1.5 rounded-lg bg-slate-100 hover:bg-indigo-100 text-slate-600 hover:text-indigo-800 transition cursor-pointer"
                              title="Editar Meta Mensal (Admin)"
                            >
                              <Edit3 className="w-3.5 h-3.5" />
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

        {/* Paginação */}
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 text-xs text-slate-600">
          <div className="flex items-center gap-2">
            <span>
              Mostrando <strong>{filteredRows.length}</strong> fornecedor(es)
            </span>
            <select
              value={pageSize}
              onChange={(e) => {
                setPageSize(Number(e.target.value));
                setPage(1);
              }}
              className="bg-slate-50 border border-slate-300 rounded-lg px-2 py-1 text-xs font-bold text-slate-700 cursor-pointer"
            >
              <option value={25}>25 / pág.</option>
              <option value={50}>50 / pág.</option>
              <option value={100}>100 / pág.</option>
              <option value={250}>250 / pág.</option>
            </select>
          </div>

          {totalPages > 1 && (
            <div className="flex items-center gap-1.5">
              <button
                type="button"
                onClick={() => setPage((p) => Math.max(1, p - 1))}
                disabled={safePage <= 1}
                className="p-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 disabled:opacity-40 cursor-pointer"
              >
                <ChevronLeft className="w-4 h-4" />
              </button>
              <span className="px-2 font-mono font-bold text-slate-800">
                {safePage} / {totalPages}
              </span>
              <button
                type="button"
                onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                disabled={safePage >= totalPages}
                className="p-1.5 rounded-lg border border-slate-300 bg-white hover:bg-slate-100 disabled:opacity-40 cursor-pointer"
              >
                <ChevronRight className="w-4 h-4" />
              </button>
            </div>
          )}
        </div>
      </div>

      {/* Modal de Edição Manual de Meta (somente Admin) */}
      {editingRow && userIsAdmin && (
        <div className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/60 backdrop-blur-xs">
          <div className="bg-white rounded-2xl max-w-md w-full shadow-2xl border border-slate-200 overflow-hidden">
            <div className="p-4 bg-slate-50 border-b border-slate-200 flex items-center justify-between">
              <div className="min-w-0">
                <h4 className="text-sm font-black text-slate-900">Editar Meta Mensal</h4>
                <p className="text-xs text-slate-500 truncate">{editingRow.supplierName}</p>
              </div>
              <button
                type="button"
                onClick={() => setEditingRow(null)}
                className="p-1.5 text-slate-400 hover:text-slate-700 rounded-lg cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            </div>

            <div className="p-5 space-y-4 text-xs">
              <label className="flex items-center gap-2 font-bold text-slate-700 cursor-pointer">
                <input
                  type="checkbox"
                  checked={editSemMeta}
                  onChange={(e) => setEditSemMeta(e.target.checked)}
                  className="rounded border-slate-300 text-emerald-600 focus:ring-emerald-500"
                />
                <span>Marcar como &ldquo;Sem meta&rdquo; (excluir dos totais)</span>
              </label>

              {!editSemMeta && (
                <div className="space-y-1">
                  <label className="block font-bold text-slate-800">
                    Meta Mensal (R$)
                  </label>
                  <input
                    type="text"
                    value={editMetaText}
                    onChange={(e) => setEditMetaText(e.target.value)}
                    placeholder="Ex.: 150000,00"
                    className="w-full px-3 py-2 border border-slate-300 rounded-xl text-sm font-bold text-slate-900 focus:outline-none focus:ring-2 focus:ring-emerald-500"
                  />
                </div>
              )}

              <div className="space-y-1">
                <label className="block font-bold text-slate-800">Grupo Gerencial</label>
                <select
                  value={editGrupo}
                  onChange={(e) => setEditGrupo(e.target.value)}
                  className="w-full px-3 py-2 border border-slate-300 rounded-xl font-medium text-slate-900 focus:outline-none focus:ring-2 focus:ring-emerald-500"
                >
                  {GRUPOS_GERENCIAIS.map((g) => (
                    <option key={g} value={g}>
                      {g}
                    </option>
                  ))}
                </select>
              </div>

              {!editSemMeta && (
                <div className="space-y-1">
                  <label className="block font-bold text-slate-800">Origem do Valor</label>
                  <select
                    value={editOrigem}
                    onChange={(e) => setEditOrigem(e.target.value)}
                    className="w-full px-3 py-2 border border-slate-300 rounded-xl font-medium text-slate-900 focus:outline-none focus:ring-2 focus:ring-emerald-500"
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

            <div className="p-4 bg-slate-50 border-t border-slate-200 flex items-center justify-between gap-2">
              {editingRow.isManualOverride ? (
                <button
                  type="button"
                  onClick={handleResetManualOverride}
                  className="px-3 py-2 text-xs font-bold text-slate-600 hover:text-rose-700 flex items-center gap-1 cursor-pointer"
                >
                  <RotateCcw className="w-3.5 h-3.5" />
                  <span>Restaurar média calculada</span>
                </button>
              ) : (
                <span />
              )}

              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={() => setEditingRow(null)}
                  className="px-3.5 py-2 bg-slate-200 hover:bg-slate-300 text-slate-700 font-bold text-xs rounded-xl cursor-pointer"
                >
                  Cancelar
                </button>
                <button
                  type="button"
                  onClick={handleSaveEditMeta}
                  className="px-4 py-2 bg-emerald-700 hover:bg-emerald-800 text-white font-bold text-xs rounded-xl flex items-center gap-1.5 cursor-pointer"
                >
                  <Check className="w-4 h-4" />
                  <span>Salvar Meta</span>
                </button>
              </div>
            </div>
          </div>
        </div>
      )}
    </div>
  );
};
