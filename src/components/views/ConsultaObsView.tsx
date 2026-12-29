import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  ArrowRight,
  ChevronDown,
  ChevronRight,
  Download,
  FileSearch,
  Filter,
  Search,
  X,
} from 'lucide-react';
import { formatBRL } from '../../utils/excelParser';
import { loadXlsx } from '../../utils/lazyLibs';
import { normalizeCpfCnpj } from '../../utils/documentNormalization';
import {
  buildObDetalheLookup,
  formatEmissaoShort,
  formatObPeriodLabel,
  getObDetalheStore,
  isFinalObSituacao,
  isRetencaoOuRepassePp,
  ObDetalheSigefRecord,
  ObDetalheSigefStore,
  PpDetalheSigefRecord,
  subscribeObDetalheStore,
  summarizeObDetalheStore,
} from '../../utils/obDetalheSigefService';
import {
  getRuntimeAutoBestNameDict,
  getSupplierAliases,
  resolveOfficialSupplierDisplayName,
  subscribeSupplierAliases,
} from '../../utils/supplierAliasService';
import {
  ActionMenuItem,
  DATA_TABLE_CLASSES,
  EmptyState,
  PageHeader,
  SectionCard,
  SemanticTone,
  StatusDot,
  UiButton,
  formatCompactBRL,
} from '../common/ui';
import { ObDetalheRowDetail } from '../ObDetalheRowDetail';

export interface ConsultaObsInitialFilter {
  search?: string;
  cnpj?: string;
  supplierName?: string;
  fonte?: string;
}

interface ConsultaObsViewProps {
  isAdmin: boolean;
  initialFilter?: ConsultaObsInitialFilter | null;
  onClearInitialFilter?: () => void;
  onNavigateToImportacoes?: () => void;
}

type SituacaoFilterValue = 'all' | 'confirmadas' | 'CB' | 'CM' | 'C' | 'andamento';
type FederalFilterValue = 'all' | 'Sim' | 'Não';

const PAGE_STEP = 50;

function getObSituacaoTone(code: string): SemanticTone {
  switch ((code || '').toUpperCase()) {
    case 'CB':
      return 'teal';
    case 'CM':
      return 'emerald';
    case 'C':
      return 'rose';
    case 'ASS':
    case 'AO':
      return 'amber';
    default:
      return 'slate';
  }
}

function pickPrimaryPp(pps: PpDetalheSigefRecord[]): PpDetalheSigefRecord | null {
  if (!pps || pps.length === 0) return null;
  let bestMain: PpDetalheSigefRecord | null = null;
  let bestAny: PpDetalheSigefRecord | null = null;
  for (const pp of pps) {
    if (!bestAny || (pp.valor || 0) > (bestAny.valor || 0)) {
      bestAny = pp;
    }
    if (!isRetencaoOuRepassePp(pp.tipo)) {
      if (!bestMain || (pp.valor || 0) > (bestMain.valor || 0)) {
        bestMain = pp;
      }
    }
  }
  return bestMain || bestAny;
}

export const ConsultaObsView: React.FC<ConsultaObsViewProps> = ({
  isAdmin,
  initialFilter,
  onClearInitialFilter,
  onNavigateToImportacoes,
}) => {
  const [store, setStore] = useState<ObDetalheSigefStore>(() => getObDetalheStore());
  const [aliasesVersion, setAliasesVersion] = useState(0);

  // Filtros da tela
  const [searchTerm, setSearchTerm] = useState('');
  const [monthFilter, setMonthFilter] = useState<string>('all');
  const [situacaoFilter, setSituacaoFilter] = useState<SituacaoFilterValue>('all');
  const [federalFilter, setFederalFilter] = useState<FederalFilterValue>('all');
  const [tipoPpFilter, setTipoPpFilter] = useState<string>('all');
  const [ugFilter, setUgFilter] = useState<string>('all');
  const [filtersOpen, setFiltersOpen] = useState(false);

  // Filtro externo (vindo de "Ver OBs" em Pagamentos por Fonte ou Extrato)
  const [externalCnpjDigits, setExternalCnpjDigits] = useState<string>('');
  const [externalSupplierLabel, setExternalSupplierLabel] = useState<string>('');
  const [externalFonte, setExternalFonte] = useState<string>('');

  // Expansão de linhas e paginação incremental
  const [expandedObs, setExpandedObs] = useState<Set<string>>(new Set());
  const [visibleCount, setVisibleCount] = useState<number>(PAGE_STEP);

  const filtersRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    setStore(getObDetalheStore());
    const unsubStore = subscribeObDetalheStore((next) => setStore(next));
    const unsubAliases = subscribeSupplierAliases(() => setAliasesVersion((v) => v + 1));
    return () => {
      unsubStore();
      unsubAliases();
    };
  }, []);

  // Sincroniza filtro vindo da navegação ("Ver OBs")
  useEffect(() => {
    if (!initialFilter) return;
    const normDoc = initialFilter.cnpj ? normalizeCpfCnpj(initialFilter.cnpj) : null;
    const digits = normDoc?.digits || (initialFilter.cnpj || '').replace(/\D/g, '');
    if (digits) {
      setExternalCnpjDigits(digits);
      setExternalSupplierLabel(
        initialFilter.supplierName
          ? `${initialFilter.supplierName} (${normDoc?.formatted || initialFilter.cnpj})`
          : normDoc?.formatted || initialFilter.cnpj || ''
      );
      setSearchTerm(initialFilter.search || '');
    } else if (initialFilter.supplierName || initialFilter.search) {
      setExternalCnpjDigits('');
      setExternalSupplierLabel('');
      setSearchTerm(initialFilter.search || initialFilter.supplierName || '');
    }
    setExternalFonte(initialFilter.fonte || '');
    setMonthFilter('all');
    setSituacaoFilter('all');
    setFederalFilter('all');
    setTipoPpFilter('all');
    setUgFilter('all');
    setVisibleCount(PAGE_STEP);
  }, [initialFilter]);

  // Fecha painel de filtros ao clicar fora ou apertar Escape
  useEffect(() => {
    if (!filtersOpen) return;
    const onDown = (e: MouseEvent) => {
      if (filtersRef.current && !filtersRef.current.contains(e.target as Node)) {
        setFiltersOpen(false);
      }
    };
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setFiltersOpen(false);
    };
    document.addEventListener('mousedown', onDown);
    document.addEventListener('keydown', onKey);
    return () => {
      document.removeEventListener('mousedown', onDown);
      document.removeEventListener('keydown', onKey);
    };
  }, [filtersOpen]);

  const autoBestNameDict = useMemo(() => {
    void aliasesVersion;
    return getRuntimeAutoBestNameDict();
  }, [aliasesVersion]);

  const manualAliases = useMemo(() => {
    void aliasesVersion;
    return getSupplierAliases();
  }, [aliasesVersion]);

  const summary = useMemo(() => summarizeObDetalheStore(store), [store]);
  const lookup = useMemo(() => buildObDetalheLookup(store), [store]);

  const batchFileNameById = useMemo(() => {
    const map = new Map<string, string>();
    for (const b of store.batches) {
      map.set(b.id, b.fileName);
    }
    return map;
  }, [store.batches]);

  // Opções dinâmicas para os seletores no popover de filtros
  const { availableTiposPp, availableUgs } = useMemo(() => {
    const tipos = new Set<string>();
    const ugs = new Set<string>();
    for (const pp of store.pps) {
      if (pp.tipo) tipos.add(pp.tipo);
    }
    for (const ob of store.obs) {
      if (ob.unidadeGestora) ugs.add(ob.unidadeGestora);
    }
    return {
      availableTiposPp: Array.from(tipos).sort((a, b) => a.localeCompare(b, 'pt-BR')),
      availableUgs: Array.from(ugs).sort((a, b) => a.localeCompare(b, 'pt-BR')),
    };
  }, [store.obs, store.pps]);

  // Resolve o credor exibido em cada OB (observação ou favorecido da PP principal via dicionário de nomes)
  const resolvedCredorByOb = useMemo(() => {
    const map = new Map<string, string>();
    for (const r of store.obs) {
      if (r.credorObservacao) {
        map.set(r.ob, r.credorObservacao);
        continue;
      }
      const pps = lookup.ppsByOb.get(r.ob) || [];
      const mainPp = pickPrimaryPp(pps);
      if (mainPp && (mainPp.favorecido || mainPp.cnpj)) {
        const resolved = resolveOfficialSupplierDisplayName(
          mainPp.favorecido,
          mainPp.cnpj,
          autoBestNameDict,
          manualAliases
        );
        map.set(r.ob, resolved.displayName || mainPp.favorecido || mainPp.cnpj || '—');
      } else {
        map.set(r.ob, '—');
      }
    }
    return map;
  }, [store.obs, lookup, autoBestNameDict, manualAliases]);

  const advancedFiltersCount = useMemo(() => {
    let count = 0;
    if (situacaoFilter !== 'all') count++;
    if (federalFilter !== 'all') count++;
    if (tipoPpFilter !== 'all') count++;
    if (ugFilter !== 'all') count++;
    return count;
  }, [situacaoFilter, federalFilter, tipoPpFilter, ugFilter]);

  const hasAnyActiveFilter =
    Boolean(searchTerm.trim()) ||
    monthFilter !== 'all' ||
    advancedFiltersCount > 0 ||
    Boolean(externalCnpjDigits) ||
    Boolean(externalFonte);

  const handleClearAllFilters = () => {
    setSearchTerm('');
    setMonthFilter('all');
    setSituacaoFilter('all');
    setFederalFilter('all');
    setTipoPpFilter('all');
    setUgFilter('all');
    setExternalCnpjDigits('');
    setExternalSupplierLabel('');
    setExternalFonte('');
    setVisibleCount(PAGE_STEP);
    onClearInitialFilter?.();
  };

  // Filtragem completa
  const filteredObs = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    const qDigits = q.replace(/\D/g, '');
    const extFonteNorm = externalFonte.trim().toLowerCase();

    return store.obs.filter((r) => {
      if (monthFilter !== 'all' && r.mesAnoKey !== monthFilter) return false;

      if (situacaoFilter !== 'all') {
        const sit = (r.situacao || '').toUpperCase();
        if (situacaoFilter === 'confirmadas') {
          if (sit !== 'CB' && sit !== 'CM') return false;
        } else if (situacaoFilter === 'andamento') {
          if (isFinalObSituacao(sit)) return false;
        } else if (sit !== situacaoFilter) {
          return false;
        }
      }

      if (federalFilter !== 'all' && r.recursosFederais !== federalFilter) return false;
      if (ugFilter !== 'all' && r.unidadeGestora !== ugFilter) return false;

      const pps = lookup.ppsByOb.get(r.ob) || [];

      if (tipoPpFilter !== 'all') {
        if (!pps.some((p) => p.tipo === tipoPpFilter)) return false;
      }

      if (externalCnpjDigits) {
        const matchesCnpj = pps.some((p) => {
          const digits = (p.cnpj || '').replace(/\D/g, '');
          return digits && digits === externalCnpjDigits;
        });
        const matchesCredor =
          !matchesCnpj &&
          externalSupplierLabel &&
          (resolvedCredorByOb.get(r.ob) || '')
            .toLowerCase()
            .includes(externalSupplierLabel.split('(')[0].trim().toLowerCase());
        if (!matchesCnpj && !matchesCredor) return false;
      }

      if (extFonteNorm) {
        const matchesFonte = pps.some((p) =>
          (p.fonteRecurso || '').toLowerCase().includes(extFonteNorm)
        );
        if (!matchesFonte) return false;
      }

      if (!q) return true;

      const resolvedCredor = resolvedCredorByOb.get(r.ob) || '';
      const obHay = [
        r.ob,
        r.processoSei,
        r.nfs,
        resolvedCredor,
        r.credorObservacao,
        r.contrato,
        r.arp,
        r.descricao,
        r.motivoCancelamento,
        r.unidadeGestora,
      ]
        .join(' ')
        .toLowerCase();
      if (obHay.includes(q)) return true;

      for (const p of pps) {
        const ppHay = [p.pp, p.nl, p.ne, p.favorecido, p.cnpj, p.fonteRecurso, p.tipo]
          .join(' ')
          .toLowerCase();
        if (ppHay.includes(q)) return true;
        if (qDigits.length >= 6 && (p.cnpj || '').replace(/\D/g, '').includes(qDigits)) {
          return true;
        }
      }
      return false;
    });
  }, [
    store.obs,
    monthFilter,
    situacaoFilter,
    federalFilter,
    ugFilter,
    tipoPpFilter,
    externalCnpjDigits,
    externalSupplierLabel,
    externalFonte,
    searchTerm,
    lookup,
    resolvedCredorByOb,
  ]);

  useEffect(() => {
    setVisibleCount(PAGE_STEP);
  }, [searchTerm, monthFilter, situacaoFilter, federalFilter, tipoPpFilter, ugFilter, externalCnpjDigits, externalFonte]);

  const visibleObs = useMemo(
    () => filteredObs.slice(0, visibleCount),
    [filteredObs, visibleCount]
  );

  const toggleExpand = (ob: string) => {
    setExpandedObs((prev) => {
      const next = new Set(prev);
      if (next.has(ob)) next.delete(ob);
      else next.add(ob);
      return next;
    });
  };

  const handleExportExcel = async () => {
    if (filteredObs.length === 0) return;
    const XLSX = await loadXlsx();
    const wb = XLSX.utils.book_new();

    const obRows = filteredObs.map((r) => ({
      OB: r.ob,
      'Data Referência': r.dataReferencia,
      'Data Lançamento': r.dataLancamento,
      Situação: r.situacao,
      'Situação (texto)': r.situacaoTexto,
      'Data da situação': r.dataSituacao,
      'Valor Total (R$)': r.valorTotal,
      Credor: resolvedCredorByOb.get(r.ob) || '',
      'Unidade Gestora': r.unidadeGestora,
      'Recursos Federais': r.recursosFederais,
      'Processo SEI': r.processoSei,
      NFs: r.nfs,
      Contrato: r.contrato,
      ARP: r.arp,
      'Vigência até': r.vigenciaAte,
      Descrição: r.descricao,
      'Motivo do cancelamento': r.motivoCancelamento,
      'Qtd PPs': r.qtdPps,
    }));
    XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(obRows), 'OBs');

    const filteredObSet = new Set(filteredObs.map((r) => r.ob));
    const ppRows = store.pps
      .filter((p) => filteredObSet.has(p.ob))
      .map((p) => ({
        OB: p.ob,
        PP: p.pp,
        Tipo: p.tipo,
        Favorecido: resolveOfficialSupplierDisplayName(
          p.favorecido,
          p.cnpj,
          autoBestNameDict,
          manualAliases
        ).displayName,
        CNPJ: p.cnpj,
        NL: p.nl,
        NE: p.ne,
        Fonte: p.fonteRecurso,
        'Valor (R$)': p.valor,
      }));
    if (ppRows.length > 0) {
      XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(ppRows), 'PPs');
    }

    XLSX.writeFile(wb, `Consulta_OBs_SIGEF_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  // Linha de frescor abaixo do cabeçalho
  const freshnessLine = useMemo(() => {
    if (summary.totalObs === 0) return '';
    const parts: string[] = [`${summary.totalObs.toLocaleString('pt-BR')} OBs`];
    const period = formatObPeriodLabel(summary.minDateBr, summary.maxDateBr);
    if (period) parts.push(period);
    const emissao = formatEmissaoShort(summary.latestEmissaoRelatorio);
    if (emissao) parts.push(`relatório de ${emissao}`);
    return parts.join(' · ');
  }, [summary]);

  const confirmadasCount = summary.bySituacao.CB.count + summary.bySituacao.CM.count;
  const confirmadasValor = summary.bySituacao.CB.valor + summary.bySituacao.CM.valor;

  const moreActions: ActionMenuItem[] = useMemo(() => {
    if (store.obs.length === 0) return [];
    return [
      {
        id: 'export-excel',
        label: 'Exportar Excel',
        description: `${filteredObs.length.toLocaleString('pt-BR')} OBs filtradas`,
        icon: <Download className="w-4 h-4" />,
        disabled: filteredObs.length === 0,
        onClick: () => void handleExportExcel(),
      },
    ];
  }, [store.obs.length, filteredObs.length]);

  // Estado vazio quando não há detalhes de OBs importados (sem botão de importação aqui)
  if (store.obs.length === 0) {
    return (
      <div className="space-y-6 animate-in fade-in-50 duration-200">
        <PageHeader
          title="Consulta de OBs"
          subtitle="Detalhe das ordens bancárias do SIGEF: processo, NF, credor e descrição."
        />
        <EmptyState
          className="max-w-xl mx-auto"
          icon={<FileSearch className="w-6 h-6 text-slate-600" />}
          title="Nenhum detalhe de OBs importado"
          description={
            isAdmin
              ? 'Importe a planilha gerada pelo conversor (abas OBs e PPs) na Central de Importações.'
              : 'Aguardando importação da planilha detalhada de OBs pelo administrador.'
          }
          action={
            isAdmin && onNavigateToImportacoes ? (
              <UiButton variant="primary" onClick={onNavigateToImportacoes}>
                <span>Ir para Importações</span>
                <ArrowRight className="w-4 h-4" />
              </UiButton>
            ) : undefined
          }
        />
      </div>
    );
  }

  return (
    <div className="space-y-5 animate-in fade-in-50 duration-200">
      <div className="space-y-1.5">
        <PageHeader
          title="Consulta de OBs"
          subtitle="Detalhe das ordens bancárias do SIGEF: processo, NF, credor e descrição."
          moreActions={moreActions}
          moreLabel=""
        />
        {freshnessLine && (
          <p className="text-xs text-slate-500 tabular-nums">{freshnessLine}</p>
        )}
      </div>

      {/* Faixa compacta de 4 métricas clicáveis (substitui os 4 cartões grandes) */}
      <div className="bg-white border border-slate-200 rounded-xl grid grid-cols-2 lg:grid-cols-4 divide-y lg:divide-y-0 lg:divide-x divide-slate-200 overflow-hidden shadow-2xs">
        <button
          type="button"
          onClick={() => {
            setSituacaoFilter('all');
            setFederalFilter('all');
          }}
          title={`Total: ${formatBRL(summary.totalValorObs)}`}
          className={`px-4 py-3 text-left transition-colors cursor-pointer ${
            situacaoFilter === 'all' && federalFilter === 'all'
              ? 'bg-emerald-50/60'
              : 'hover:bg-slate-50'
          }`}
        >
          <span className="block text-xs text-slate-500 font-medium">OBs</span>
          <span className="block text-sm font-semibold text-slate-900 tabular-nums mt-0.5">
            {summary.totalObs.toLocaleString('pt-BR')} · {formatCompactBRL(summary.totalValorObs)}
          </span>
        </button>

        <button
          type="button"
          onClick={() =>
            setSituacaoFilter((prev) => (prev === 'confirmadas' ? 'all' : 'confirmadas'))
          }
          title={`Confirmadas (CB + CM): ${formatBRL(confirmadasValor)}`}
          className={`px-4 py-3 text-left transition-colors cursor-pointer ${
            situacaoFilter === 'confirmadas' ? 'bg-teal-50/70' : 'hover:bg-slate-50'
          }`}
        >
          <span className="block text-xs text-slate-500 font-medium">Confirmadas</span>
          <span className="block text-sm font-semibold text-slate-900 tabular-nums mt-0.5">
            {confirmadasCount.toLocaleString('pt-BR')}
          </span>
        </button>

        <button
          type="button"
          onClick={() => setSituacaoFilter((prev) => (prev === 'C' ? 'all' : 'C'))}
          title={`Canceladas: ${formatBRL(summary.bySituacao.C.valor)}`}
          className={`px-4 py-3 text-left transition-colors cursor-pointer ${
            situacaoFilter === 'C' ? 'bg-rose-50/70' : 'hover:bg-slate-50'
          }`}
        >
          <span className="block text-xs text-slate-500 font-medium">Canceladas</span>
          <span className="block text-sm font-semibold text-slate-900 tabular-nums mt-0.5">
            {summary.bySituacao.C.count.toLocaleString('pt-BR')} ·{' '}
            {formatCompactBRL(summary.bySituacao.C.valor)}
          </span>
        </button>

        <button
          type="button"
          onClick={() => setFederalFilter((prev) => (prev === 'Sim' ? 'all' : 'Sim'))}
          title={`Recursos federais: ${formatBRL(summary.recursosFederais.valor)}`}
          className={`px-4 py-3 text-left transition-colors cursor-pointer ${
            federalFilter === 'Sim' ? 'bg-sky-50/70' : 'hover:bg-slate-50'
          }`}
        >
          <span className="block text-xs text-slate-500 font-medium">Recursos federais</span>
          <span className="block text-sm font-semibold text-slate-900 tabular-nums mt-0.5">
            {summary.recursosFederais.count.toLocaleString('pt-BR')} ·{' '}
            {formatCompactBRL(summary.recursosFederais.valor)}
          </span>
        </button>
      </div>

      {/* Barra de busca + mês + botão Filtros com popover */}
      <div className="space-y-2.5">
        <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-2.5">
          <div className="relative flex-1">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              placeholder="Buscar OB, processo SEI, NF, credor, contrato, ARP e descrição..."
              aria-label="Buscar OBs"
              className="w-full pl-9 pr-8 py-2 bg-white border border-slate-300 rounded-lg text-sm text-slate-900 placeholder:text-slate-400 focus:outline-none focus:border-emerald-600 focus:ring-2 focus:ring-emerald-600/20"
            />
            {searchTerm && (
              <button
                type="button"
                onClick={() => setSearchTerm('')}
                aria-label="Limpar busca"
                className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700 cursor-pointer"
              >
                <X className="w-4 h-4" />
              </button>
            )}
          </div>

          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <select
              value={monthFilter}
              onChange={(e) => setMonthFilter(e.target.value)}
              aria-label="Filtrar por mês"
              className="px-3 py-2 bg-white border border-slate-300 rounded-lg text-xs font-medium text-slate-800 cursor-pointer focus:outline-none focus:border-emerald-600"
            >
              <option value="all">Todos os meses</option>
              {summary.months.map((m) => (
                <option key={m.key} value={m.key}>
                  {m.label} ({m.obCount.toLocaleString('pt-BR')})
                </option>
              ))}
            </select>

            <div ref={filtersRef} className="relative">
              <UiButton
                variant="secondary"
                size="md"
                onClick={() => setFiltersOpen((v) => !v)}
                aria-expanded={filtersOpen}
                className={advancedFiltersCount > 0 ? 'border-emerald-500 text-emerald-800 bg-emerald-50/40' : ''}
              >
                <Filter className="w-4 h-4" />
                <span>Filtros</span>
                {advancedFiltersCount > 0 && (
                  <span className="inline-flex items-center justify-center min-w-[18px] h-[18px] px-1 rounded-full bg-emerald-700 text-white text-xs font-semibold tabular-nums">
                    {advancedFiltersCount}
                  </span>
                )}
              </UiButton>

              {filtersOpen && (
                <div className="absolute right-0 mt-2 w-80 max-w-[calc(100vw-2rem)] bg-white border border-slate-200 rounded-xl shadow-lg p-4 z-30 space-y-3">
                  <div className="flex items-center justify-between">
                    <span className="text-xs font-semibold text-slate-800">Filtros adicionais</span>
                    {advancedFiltersCount > 0 && (
                      <button
                        type="button"
                        onClick={() => {
                          setSituacaoFilter('all');
                          setFederalFilter('all');
                          setTipoPpFilter('all');
                          setUgFilter('all');
                        }}
                        className="text-xs text-emerald-700 hover:underline cursor-pointer"
                      >
                        Limpar
                      </button>
                    )}
                  </div>

                  <div className="space-y-1">
                    <label htmlFor="cobs-sit" className="block text-xs font-medium text-slate-600">
                      Situação
                    </label>
                    <select
                      id="cobs-sit"
                      value={situacaoFilter}
                      onChange={(e) => setSituacaoFilter(e.target.value as SituacaoFilterValue)}
                      className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-lg text-slate-800 cursor-pointer"
                    >
                      <option value="all">Todas</option>
                      <option value="confirmadas">Confirmadas (CB + CM)</option>
                      <option value="CB">CB — Confirmada Banco</option>
                      <option value="CM">CM — Confirmada Manual</option>
                      <option value="C">C — Cancelada</option>
                      <option value="andamento">Em andamento (ASS / outras)</option>
                    </select>
                  </div>

                  <div className="space-y-1">
                    <label htmlFor="cobs-fed" className="block text-xs font-medium text-slate-600">
                      Recursos federais
                    </label>
                    <select
                      id="cobs-fed"
                      value={federalFilter}
                      onChange={(e) => setFederalFilter(e.target.value as FederalFilterValue)}
                      className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-lg text-slate-800 cursor-pointer"
                    >
                      <option value="all">Todos</option>
                      <option value="Sim">Sim (Federal)</option>
                      <option value="Não">Não (Estadual)</option>
                    </select>
                  </div>

                  {availableTiposPp.length > 0 && (
                    <div className="space-y-1">
                      <label htmlFor="cobs-tipo-pp" className="block text-xs font-medium text-slate-600">
                        Tipo da PP
                      </label>
                      <select
                        id="cobs-tipo-pp"
                        value={tipoPpFilter}
                        onChange={(e) => setTipoPpFilter(e.target.value)}
                        className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-lg text-slate-800 cursor-pointer"
                      >
                        <option value="all">Todos</option>
                        {availableTiposPp.map((tipo) => (
                          <option key={tipo} value={tipo}>
                            {tipo}
                          </option>
                        ))}
                      </select>
                    </div>
                  )}

                  {availableUgs.length > 0 && (
                    <div className="space-y-1">
                      <label htmlFor="cobs-ug" className="block text-xs font-medium text-slate-600">
                        Unidade gestora
                      </label>
                      <select
                        id="cobs-ug"
                        value={ugFilter}
                        onChange={(e) => setUgFilter(e.target.value)}
                        className="w-full px-2.5 py-1.5 text-xs bg-white border border-slate-300 rounded-lg text-slate-800 cursor-pointer"
                      >
                        <option value="all">Todas</option>
                        {availableUgs.map((ug) => (
                          <option key={ug} value={ug}>
                            {ug}
                          </option>
                        ))}
                      </select>
                    </div>
                  )}
                </div>
              )}
            </div>

            {hasAnyActiveFilter && (
              <button
                type="button"
                onClick={handleClearAllFilters}
                className="text-xs font-medium text-emerald-700 hover:text-emerald-900 hover:underline px-1.5 py-1 cursor-pointer"
              >
                Limpar filtros
              </button>
            )}
          </div>
        </div>

        {/* Contexto de navegação por fornecedor/fonte vindo de outra tela */}
        {(externalCnpjDigits || externalFonte) && (
          <div className="flex flex-wrap items-center justify-between gap-2 px-3.5 py-2 rounded-lg bg-emerald-50/70 border border-emerald-200 text-xs text-emerald-900">
            <span>
              Filtrado por{' '}
              {externalSupplierLabel && <strong>{externalSupplierLabel}</strong>}
              {externalSupplierLabel && externalFonte && ' · '}
              {externalFonte && (
                <span>
                  Fonte <strong className="font-mono">{externalFonte}</strong>
                </span>
              )}
            </span>
            <button
              type="button"
              onClick={handleClearAllFilters}
              className="text-emerald-800 hover:underline font-medium cursor-pointer"
            >
              Remover filtro
            </button>
          </div>
        )}
      </div>

      {/* Tabela enxuta de 5 colunas */}
      <SectionCard noPadding>
        <div className="overflow-x-auto max-h-[720px] overflow-y-auto cls-table-wrap rounded-xl">
          <table className={DATA_TABLE_CLASSES.table}>
            <thead className={DATA_TABLE_CLASSES.thead}>
              <tr>
                <th className="px-4 py-3 text-xs font-semibold text-slate-600 whitespace-nowrap">
                  OB e data
                </th>
                <th className="px-4 py-3 text-xs font-semibold text-slate-600 min-w-[260px]">
                  Credor e descrição
                </th>
                <th className="px-4 py-3 text-xs font-semibold text-slate-600 whitespace-nowrap">
                  Processo SEI
                </th>
                <th className="px-4 py-3 text-xs font-semibold text-slate-600 whitespace-nowrap">
                  Situação
                </th>
                <th className="px-4 py-3 text-xs font-semibold text-slate-600 text-right whitespace-nowrap">
                  Valor
                </th>
              </tr>
            </thead>
            <tbody className={DATA_TABLE_CLASSES.tbody}>
              {visibleObs.length === 0 ? (
                <tr>
                  <td colSpan={5} className="py-12 text-center text-sm text-slate-500">
                    Nenhuma ordem bancária encontrada com os filtros atuais.
                  </td>
                </tr>
              ) : (
                visibleObs.map((r: ObDetalheSigefRecord) => {
                  const isOpen = expandedObs.has(r.ob);
                  const credor = resolvedCredorByOb.get(r.ob) || '—';
                  const linkedPps = lookup.ppsByOb.get(r.ob) || [];

                  return (
                    <React.Fragment key={r.ob}>
                      <tr
                        onClick={() => toggleExpand(r.ob)}
                        className={`${DATA_TABLE_CLASSES.tr} cursor-pointer ${
                          isOpen ? 'bg-emerald-50/50' : ''
                        }`}
                      >
                        <td className="px-4 py-3 align-top whitespace-nowrap">
                          <div className="flex items-start gap-2">
                            <span className="mt-0.5 text-slate-400 shrink-0">
                              {isOpen ? (
                                <ChevronDown className="w-3.5 h-3.5" />
                              ) : (
                                <ChevronRight className="w-3.5 h-3.5" />
                              )}
                            </span>
                            <div>
                              <div className="font-mono text-xs font-medium text-slate-900">
                                {r.ob}
                              </div>
                              <div className="text-xs text-slate-500 tabular-nums mt-0.5">
                                {r.dataReferencia || '—'}
                              </div>
                            </div>
                          </div>
                        </td>

                        <td className="px-4 py-3 align-top max-w-md">
                          <div
                            className="text-sm font-medium text-slate-900 truncate"
                            title={credor}
                          >
                            {credor}
                          </div>
                          {r.descricao && (
                            <div
                              className="text-xs text-slate-500 truncate mt-0.5"
                              title={r.descricao}
                            >
                              {r.descricao}
                            </div>
                          )}
                        </td>

                        <td className="px-4 py-3 align-top font-mono text-xs text-slate-700 whitespace-nowrap">
                          {r.processoSei || '—'}
                        </td>

                        <td className="px-4 py-3 align-top whitespace-nowrap">
                          <StatusDot
                            tone={getObSituacaoTone(r.situacao)}
                            label={r.situacao || '—'}
                            title={r.situacaoTexto || r.situacao}
                          />
                        </td>

                        <td className="px-4 py-3 align-top text-right text-sm font-semibold text-slate-900 tabular-nums whitespace-nowrap">
                          {formatBRL(r.valorTotal)}
                        </td>
                      </tr>

                      {isOpen && (
                        <tr>
                          <td colSpan={5} className="p-0">
                            <ObDetalheRowDetail
                              record={r}
                              linkedPps={linkedPps}
                              batchFileName={batchFileNameById.get(r.batchId)}
                              autoBestNameDict={autoBestNameDict}
                              manualAliases={manualAliases}
                            />
                          </td>
                        </tr>
                      )}
                    </React.Fragment>
                  );
                })
              )}
            </tbody>
          </table>
        </div>

        {/* Rodapé com contagem e botão "Ver mais" (50 em 50) */}
        <div className="px-4 py-3 border-t border-slate-100 bg-slate-50/70 rounded-b-xl flex flex-col sm:flex-row items-center justify-between gap-3 text-xs text-slate-600">
          <span className="tabular-nums">
            Exibindo{' '}
            <strong className="font-semibold text-slate-900">
              {visibleObs.length.toLocaleString('pt-BR')}
            </strong>{' '}
            de{' '}
            <strong className="font-semibold text-slate-900">
              {filteredObs.length.toLocaleString('pt-BR')}
            </strong>{' '}
            {filteredObs.length === 1 ? 'OB' : 'OBs'}
          </span>

          {visibleObs.length < filteredObs.length && (
            <UiButton
              variant="secondary"
              size="sm"
              onClick={() => setVisibleCount((c) => c + PAGE_STEP)}
            >
              Ver mais ({Math.min(PAGE_STEP, filteredObs.length - visibleObs.length).toLocaleString('pt-BR')})
            </UiButton>
          )}
        </div>
      </SectionCard>
    </div>
  );
};
