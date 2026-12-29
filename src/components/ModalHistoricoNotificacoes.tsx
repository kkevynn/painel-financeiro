import React, { useState, useEffect, useMemo, useRef } from 'react';
import {
  X,
  Search,
  CheckCircle2,
  AlertCircle,
  ChevronDown,
  ChevronRight,
  Download,
  ExternalLink,
  Eye,
  Clock,
  Check,
  RotateCcw,
} from 'lucide-react';
import { ToastAlert, FileData } from '../types';
import { toastAlertService } from '../utils/toastAlertService';
import { formatBRL } from '../utils/excelParser';
import { loadXlsx } from '../utils/lazyLibs';
import { OrdemBancariaItem } from '../utils/ordemBancariaParser';
import { getCurrentSession, isAdmin } from '../utils/authService';
import {
  computePagamentosPainelReconciliation,
  computePendencias,
  groupEventsByDayAndType,
  groupPendenciasByType,
  PENDENCIAS_STATE_CHANGED_EVENT,
  setPendenciaState,
  summarizeHeaderAlertBadge,
} from '../utils/pendenciasService';
import {
  getCategories,
  getSupplierOverrides,
  hasActiveInstitutionalCategory,
  subscribeToCategories,
} from '../utils/categoryService';
import {
  PENDENCIAS_CONFIG,
  PENDENCIA_TIPOS_META,
  PendenciaGravidade,
  PendenciaItem,
  PendenciaTipo,
  PendenciaWorkflowStatus,
} from '../utils/pendenciasConfig';
import {
  Badge,
  EmptyState,
  InlineAlert,
  SemanticTone,
  StatusDot,
  UiButton,
} from './common/ui';
import { PagamentosReconciliationModal } from './PagamentosReconciliationModal';

export type ExtratoObsFilterParam =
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

interface ModalHistoricoNotificacoesProps {
  isOpen: boolean;
  onClose: () => void;
  onSelectToast: (toast: ToastAlert) => void;
  onOpenCompanyAudit?: (
    supplier: { name: string; cnpj: string },
    initialObsFilter?: ExtratoObsFilterParam,
    initialDocSearch?: string
  ) => void;
  files?: FileData[];
  ordensBancariasList?: OrdemBancariaItem[] | null;
  ordensBancariasFileName?: string | null;
  /** Pendências já pré-calculadas pelo App para abertura instantânea da central. */
  pendencias?: PendenciaItem[];
}

const INITIAL_RENDER_CHUNK = 100;
const INITIAL_GROUP_ITEMS = 20;
const GROUP_ITEMS_STEP = 40;

function gravidadeTone(g: PendenciaGravidade): SemanticTone {
  if (g === 'alta') return 'rose';
  if (g === 'media') return 'amber';
  return 'slate';
}

function gravidadeLabel(g: PendenciaGravidade): string {
  if (g === 'alta') return 'Alta';
  if (g === 'media') return 'Média';
  return 'Baixa';
}

function statusTone(s: PendenciaWorkflowStatus): SemanticTone {
  if (s === 'resolvida') return 'teal';
  if (s === 'em_analise') return 'sky';
  return 'amber';
}

function statusLabel(s: PendenciaWorkflowStatus): string {
  if (s === 'resolvida') return 'Resolvida';
  if (s === 'em_analise') return 'Em análise';
  return 'Aberta';
}

function mapPendenciaToObsFilter(p: PendenciaItem): ExtratoObsFilterParam {
  if (p.tipo === 'ppnc_antiga') return 'ppnc_antigas';
  if (p.tipo === 'repasses_aguardando_pp') return 'aguardando_pp';
  if (p.tipo === 'pp_rejeitada') return 'problema_banco';
  return 'all';
}

function formatDateTimeShort(iso?: string | Date | null): string {
  if (!iso) return '';
  const d = iso instanceof Date ? iso : new Date(iso);
  if (isNaN(d.getTime())) return '';
  return d.toLocaleString('pt-BR', {
    day: '2-digit',
    month: '2-digit',
    year: '2-digit',
    hour: '2-digit',
    minute: '2-digit',
  });
}

export const ModalHistoricoNotificacoes: React.FC<ModalHistoricoNotificacoesProps> = ({
  isOpen,
  onClose,
  onSelectToast,
  onOpenCompanyAudit,
  files = [],
  ordensBancariasList = [],
  ordensBancariasFileName = null,
  pendencias: precomputedPendencias,
}) => {
  const userIsAdmin = isAdmin();
  const [activeTab, setActiveTab] = useState<'pendencias' | 'historico'>('pendencias');
  const [pendenciaTick, setPendenciaTick] = useState(0);

  // Filtros — Pendências
  const [pendTipoFilter, setPendTipoFilter] = useState<'all' | PendenciaTipo>('all');
  const [pendGravFilter, setPendGravFilter] = useState<'all' | PendenciaGravidade>('all');
  const [pendStatusFilter, setPendStatusFilter] = useState<'ativas' | 'all' | PendenciaWorkflowStatus>('ativas');
  const [pendSearch, setPendSearch] = useState('');
  const [expandedGroups, setExpandedGroups] = useState<Record<string, boolean>>({});
  const [groupVisibleLimit, setGroupVisibleLimit] = useState<Record<string, number>>({});
  const [editingObsId, setEditingObsId] = useState<string | null>(null);
  const [editingObsText, setEditingObsText] = useState('');

  // Filtros — Histórico de Eventos
  const [eventFilter, setEventFilter] = useState<'all' | 'sucesso' | 'outras_alteracoes' | 'critico'>('all');
  const [eventPeriodDays, setEventPeriodDays] = useState<'all' | '7' | '30' | '90'>('90');
  const [eventSearch, setEventSearch] = useState('');
  const [expandedEventGroups, setExpandedEventGroups] = useState<Record<string, boolean>>({});
  const [visibleCount, setVisibleCount] = useState(INITIAL_RENDER_CHUNK);

  const [syncFeedback, setSyncFeedback] = useState<string | null>(null);
  const [confirmClear, setConfirmClear] = useState(false);
  const [allAlerts, setAllAlerts] = useState<ToastAlert[]>(() => toastAlertService.getAlertsHistory());
  const [showReconciliationModal, setShowReconciliationModal] = useState(false);
  const syncFeedbackTimerRef = useRef<number | null>(null);

  useEffect(() => {
    const handleUpdate = () => setAllAlerts(toastAlertService.getAlertsHistory());
    const unsub = toastAlertService.subscribe(handleUpdate);
    const onPendChange = () => setPendenciaTick((t) => t + 1);
    window.addEventListener(PENDENCIAS_STATE_CHANGED_EVENT, onPendChange);
    const unsubCats = subscribeToCategories(onPendChange);
    return () => {
      unsub();
      window.removeEventListener(PENDENCIAS_STATE_CHANGED_EVENT, onPendChange);
      unsubCats();
      if (syncFeedbackTimerRef.current !== null) {
        window.clearTimeout(syncFeedbackTimerRef.current);
      }
    };
  }, []);

  useEffect(() => {
    if (!isOpen) return;
    const orig = document.body.style.overflow;
    document.body.style.overflow = 'hidden';
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        if (showReconciliationModal) {
          setShowReconciliationModal(false);
        } else {
          onClose();
        }
      }
    };
    window.addEventListener('keydown', onKeyDown);
    return () => {
      document.body.style.overflow = orig;
      window.removeEventListener('keydown', onKeyDown);
    };
  }, [isOpen, onClose, showReconciliationModal]);

  useEffect(() => {
    if (isOpen) {
      setVisibleCount(INITIAL_RENDER_CHUNK);
    }
  }, [isOpen]);

  // Reaproveita pendências já calculadas pelo App (abertura instantânea); só recalcula localmente se não foram fornecidas
  const allPendencias = useMemo(() => {
    void pendenciaTick;
    if (!isOpen) return [];
    if (precomputedPendencias !== undefined) return precomputedPendencias;
    return computePendencias(files, ordensBancariasList, {
      ordensBancariasFileName: ordensBancariasFileName || undefined,
    });
  }, [isOpen, precomputedPendencias, files, ordensBancariasList, ordensBancariasFileName, pendenciaTick]);

  // Reconciliação detalhada calculada sob demanda apenas quando o usuário abre "Ver PPs da diferença"
  const pagamentosReconciliation = useMemo(() => {
    void pendenciaTick;
    if (!isOpen || !showReconciliationModal) return null;
    const categories = getCategories();
    const overrides = getSupplierOverrides();
    const excluirRepasses =
      PENDENCIAS_CONFIG.EXCLUIR_REPASSES_DA_LISTA &&
      hasActiveInstitutionalCategory(categories);
    return computePagamentosPainelReconciliation(files, ordensBancariasList, new Date(), {
      groupFilter: excluirRepasses ? 'fornecedores' : 'all',
      categories,
      overrides,
    });
  }, [isOpen, showReconciliationModal, files, ordensBancariasList, pendenciaTick]);

  const alertBadgeSummary = useMemo(
    () => summarizeHeaderAlertBadge(allPendencias),
    [allPendencias]
  );

  const openPendenciasCount = alertBadgeSummary.totalOpenItems;

  const filteredPendencias = useMemo(() => {
    if (!isOpen || activeTab !== 'pendencias') return [];
    const q = pendSearch.trim().toLowerCase();
    return allPendencias.filter((p) => {
      if (pendTipoFilter !== 'all' && p.tipo !== pendTipoFilter) return false;
      if (pendGravFilter !== 'all' && p.gravidade !== pendGravFilter) return false;
      if (pendStatusFilter === 'ativas') {
        if (p.status === 'resolvida') return false;
      } else if (pendStatusFilter !== 'all' && p.status !== pendStatusFilter) {
        return false;
      }
      if (q) {
        const hay = [
          p.titulo,
          p.descricao,
          p.fornecedor,
          p.cnpj,
          p.pp,
          p.ob,
          p.nlMaisAntiga,
          p.situacao,
          p.observacao,
        ]
          .filter(Boolean)
          .join(' ')
          .toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [isOpen, activeTab, allPendencias, pendTipoFilter, pendGravFilter, pendStatusFilter, pendSearch]);

  const pendenciaGroups = useMemo(
    () => (isOpen && activeTab === 'pendencias' ? groupPendenciasByType(filteredPendencias) : []),
    [isOpen, activeTab, filteredPendencias]
  );

  // Histórico de Eventos filtrado e agrupado somente quando a aba Histórico está ativa
  const unreadEventsCount = useMemo(
    () => (activeTab === 'historico' ? allAlerts.filter((a) => !a.read).length : 0),
    [activeTab, allAlerts]
  );

  const filteredEvents = useMemo(() => {
    if (!isOpen || activeTab !== 'historico') return [];
    const q = eventSearch.trim().toLowerCase();
    const nowMs = Date.now();
    const cutoffMs =
      eventPeriodDays === 'all'
        ? 0
        : nowMs - Number(eventPeriodDays) * 24 * 60 * 60 * 1000;

    return allAlerts.filter((a) => {
      if (eventFilter === 'critico' && a.tipo !== 'critico') return false;
      if (eventFilter === 'sucesso' && a.tipo !== 'sucesso') return false;
      if (eventFilter === 'outras_alteracoes' && a.tipo !== 'info' && a.tipo !== 'aviso') {
        return false;
      }
      if (cutoffMs > 0) {
        const dt = a.dataHora ? new Date(a.dataHora).getTime() : 0;
        if (dt > 0 && dt < cutoffMs) return false;
      }
      if (q) {
        const hay = [a.fornecedor, a.cnpj, a.pp, a.ob, a.nl, a.situacaoNova, a.titulo, a.observacao]
          .filter(Boolean)
          .join(' ')
          .toLowerCase();
        if (!hay.includes(q)) return false;
      }
      return true;
    });
  }, [isOpen, activeTab, allAlerts, eventFilter, eventPeriodDays, eventSearch]);

  const groupedEvents = useMemo(
    () => (isOpen && activeTab === 'historico' ? groupEventsByDayAndType(filteredEvents) : []),
    [isOpen, activeTab, filteredEvents]
  );

  if (!isOpen) return null;

  const currentUserName = getCurrentSession()?.displayName || (userIsAdmin ? 'Administrador' : 'Consulta');

  const handleChangePendenciaStatus = (
    item: PendenciaItem,
    nextStatus: PendenciaWorkflowStatus,
    observacao?: string
  ) => {
    if (!userIsAdmin) return;
    setPendenciaState(item.id, {
      status: nextStatus,
      updatedBy: currentUserName,
      observacao: observacao !== undefined ? observacao : item.observacao,
    });
    setEditingObsId(null);
    setEditingObsText('');
  };

  const handleExportPendenciasExcel = async () => {
    const XLSX = await loadXlsx();
    const rows = filteredPendencias.map((p) => ({
      Tipo: PENDENCIA_TIPOS_META[p.tipo].titulo,
      Gravidade: gravidadeLabel(p.gravidade),
      Status: statusLabel(p.status),
      Titulo: p.titulo,
      Fornecedor: p.fornecedor,
      CNPJ: p.cnpj || '',
      PP: p.pp || '',
      OB: p.ob || '',
      NL: p.nlMaisAntiga || '',
      Situacao: p.situacao || '',
      Valor: p.valor || 0,
      Idade_Dias: p.idadeDias ?? '',
      Data_Referencia: p.dataReferencia || '',
      Atualizado_Por: p.updatedBy || '',
      Atualizado_Em: formatDateTimeShort(p.updatedAtIso),
      Observacao: p.observacao || '',
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Pendencias');
    XLSX.writeFile(wb, `pendencias_fes_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  const handleExportEventsExcel = async () => {
    const XLSX = await loadXlsx();
    const rows = filteredEvents.map((a) => ({
      Data_Hora: formatDateTimeShort(a.dataHora),
      Tipo: a.tipo,
      Titulo: a.titulo,
      Fornecedor: a.fornecedor || '',
      CNPJ: a.cnpj || '',
      PP: a.pp || '',
      OB: a.ob || '',
      Situacao_Anterior: a.situacaoAnterior || '',
      Situacao_Nova: a.situacaoNova || '',
      Valor: a.valor || 0,
      Visto: a.read ? 'Sim' : 'Não',
      Resolvido: a.resolvido ? 'Sim' : 'Não',
      Observacao: a.observacao || '',
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Historico_Eventos');
    XLSX.writeFile(wb, `historico_eventos_fes_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  const handleResetBaseline = () => {
    if (!userIsAdmin) return;
    toastAlertService.resetBaseline();
    setAllAlerts([]);
    setSyncFeedback('Base de comparação redefinida. A próxima importação definirá um novo ponto de partida.');
    if (syncFeedbackTimerRef.current !== null) {
      window.clearTimeout(syncFeedbackTimerRef.current);
    }
    syncFeedbackTimerRef.current = window.setTimeout(() => {
      syncFeedbackTimerRef.current = null;
      setSyncFeedback(null);
    }, 3500);
  };

  const handleOpenSupplierExtract = (p: PendenciaItem) => {
    if (!onOpenCompanyAudit || !p.fornecedor) return;
    const obsFilter = mapPendenciaToObsFilter(p);
    const searchDoc = p.pp || p.nlMaisAntiga || p.ob || '';
    onClose();
    onOpenCompanyAudit({ name: p.fornecedor, cnpj: p.cnpj || '' }, obsFilter, obsFilter === 'all' ? searchDoc : '');
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/50 backdrop-blur-[1px] overscroll-contain animate-in fade-in duration-150"
      onClick={onClose}
    >
      <div
        className="bg-white rounded-xl shadow-2xl border border-slate-200 w-full max-w-4xl max-h-[88vh] flex flex-col overflow-hidden overscroll-contain animate-in zoom-in-95 duration-150"
        onClick={(e) => e.stopPropagation()}
        role="dialog"
        aria-modal="true"
        aria-label="Central de Pendências e Histórico"
      >
        {/* Header */}
        <div className="px-5 py-4 border-b border-slate-200 bg-white flex items-center justify-between gap-3">
          <div className="flex items-center gap-3 min-w-0">
            <h3 className="text-base font-semibold text-slate-900 truncate">
              Central de Pendências e Histórico
            </h3>
            <div className="flex items-center gap-1.5">
              <button
                type="button"
                onClick={() => setActiveTab('pendencias')}
                className={`px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors cursor-pointer inline-flex items-center gap-1.5 ${
                  activeTab === 'pendencias'
                    ? 'bg-emerald-700 text-white'
                    : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                }`}
              >
                <span>Pendências</span>
                <span
                  className={`px-1.5 py-0.5 rounded text-[11px] tabular-nums ${
                    activeTab === 'pendencias'
                      ? 'bg-white/20 text-white'
                      : 'bg-amber-100 text-amber-800'
                  }`}
                >
                  {openPendenciasCount}
                </span>
              </button>
              <button
                type="button"
                onClick={() => setActiveTab('historico')}
                className={`px-3 py-1.5 rounded-lg text-xs font-semibold transition-colors cursor-pointer inline-flex items-center gap-1.5 ${
                  activeTab === 'historico'
                    ? 'bg-emerald-700 text-white'
                    : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                }`}
              >
                <span>Histórico</span>
                <span
                  className={`px-1.5 py-0.5 rounded text-[11px] tabular-nums ${
                    activeTab === 'historico'
                      ? 'bg-white/20 text-white'
                      : 'bg-slate-200 text-slate-700'
                  }`}
                >
                  {allAlerts.length}
                </span>
              </button>
            </div>
          </div>

          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-lg border border-slate-200 text-slate-500 hover:text-slate-900 hover:bg-slate-50 transition-colors cursor-pointer"
            title="Fechar"
            aria-label="Fechar central"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {syncFeedback && (
          <div className="px-5 py-2.5 bg-slate-50 border-b border-slate-200">
            <InlineAlert tipo="sucesso">{syncFeedback}</InlineAlert>
          </div>
        )}

        {/* ABA 1: PENDÊNCIAS (EXIGEM AÇÃO) */}
        {activeTab === 'pendencias' && (
          <>
            <div className="px-5 py-3 bg-slate-50 border-b border-slate-200 space-y-2.5">
              <div className="flex flex-wrap items-center gap-2">
                <div className="relative flex-1 min-w-[220px]">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    value={pendSearch}
                    onChange={(e) => setPendSearch(e.target.value)}
                    placeholder="Buscar fornecedor, CNPJ, PP, OB ou NL..."
                    className="w-full pl-9 pr-3 py-1.5 text-sm bg-white border border-slate-200 rounded-lg text-slate-800 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-emerald-600/30"
                  />
                </div>

                <select
                  value={pendTipoFilter}
                  onChange={(e) => setPendTipoFilter(e.target.value as any)}
                  className="px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded-lg text-slate-700"
                  aria-label="Filtrar por tipo de pendência"
                >
                  <option value="all">Todos os tipos</option>
                  {(Object.keys(PENDENCIA_TIPOS_META) as PendenciaTipo[]).map((t) => (
                    <option key={t} value={t}>
                      {PENDENCIA_TIPOS_META[t].titulo}
                    </option>
                  ))}
                </select>

                <select
                  value={pendGravFilter}
                  onChange={(e) => setPendGravFilter(e.target.value as any)}
                  className="px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded-lg text-slate-700"
                  aria-label="Filtrar por gravidade"
                >
                  <option value="all">Todas gravidades</option>
                  <option value="alta">Gravidade Alta</option>
                  <option value="media">Gravidade Média</option>
                  <option value="baixa">Gravidade Baixa</option>
                </select>

                <select
                  value={pendStatusFilter}
                  onChange={(e) => setPendStatusFilter(e.target.value as any)}
                  className="px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded-lg text-slate-700"
                  aria-label="Filtrar por status"
                >
                  <option value="ativas">Ativas (abertas + em análise)</option>
                  <option value="aberta">Somente abertas</option>
                  <option value="em_analise">Em análise</option>
                  <option value="resolvida">Resolvidas</option>
                  <option value="all">Todos os status</option>
                </select>

                <UiButton
                  variant="secondary"
                  size="sm"
                  onClick={handleExportPendenciasExcel}
                  disabled={filteredPendencias.length === 0}
                >
                  <Download className="w-3.5 h-3.5" />
                  <span>Excel</span>
                </UiButton>
              </div>

              {alertBadgeSummary.totalOpenItems > 0 && (
                <div className="flex flex-wrap items-center gap-1.5 pt-1 text-xs">
                  <span className="font-medium text-slate-700">
                    Resumo aberto:{' '}
                    <strong className="text-slate-900">
                      {alertBadgeSummary.highMediumGroupCount}{' '}
                      {alertBadgeSummary.highMediumGroupCount === 1
                        ? 'grupo prioritário'
                        : 'grupos prioritários'}
                    </strong>{' '}
                    ({alertBadgeSummary.totalOpenItems.toLocaleString('pt-BR')}{' '}
                    {alertBadgeSummary.totalOpenItems === 1 ? 'item' : 'itens'} no total)
                  </span>
                  {alertBadgeSummary.breakdownByType.map((b) => (
                    <Badge key={b.tipo} tone={gravidadeTone(b.maxGravidade)}>
                      {b.titulo.split(' ')[0] === 'Repasses' ? 'Repasses PPNC' : b.titulo}:{' '}
                      {b.openCount.toLocaleString('pt-BR')}
                    </Badge>
                  ))}
                </div>
              )}

              <p className="text-xs text-slate-500">
                Calculadas sempre a partir dos dados atuais — somem automaticamente quando a situação é regularizada.
                {!userIsAdmin && ' (Modo consulta: alteração de status restrita a administradores.)'}
              </p>
            </div>

            <div className="p-4 overflow-y-auto space-y-3 flex-1">
              {pendenciaGroups.length === 0 ? (
                <EmptyState
                  icon={<CheckCircle2 className="w-6 h-6 text-teal-600" />}
                  title="Nenhuma pendência localizada com os filtros atuais."
                  description="Todas as verificações determinísticas estão em dia para o recorte selecionado."
                  className="border-0 shadow-none"
                />
              ) : (
                pendenciaGroups.map((group) => {
                  const isExpanded = expandedGroups[group.tipo] ?? true;
                  const limit = groupVisibleLimit[group.tipo] ?? INITIAL_GROUP_ITEMS;
                  const visibleItems = group.items.slice(0, limit);

                  return (
                    <div
                      key={group.tipo}
                      className="rounded-xl border border-slate-200 bg-white overflow-hidden"
                    >
                      <button
                        type="button"
                        onClick={() =>
                          setExpandedGroups((prev) => ({
                            ...prev,
                            [group.tipo]: !isExpanded,
                          }))
                        }
                        className="w-full px-4 py-3 bg-slate-50 hover:bg-slate-100/80 flex items-center justify-between gap-3 text-left transition-colors cursor-pointer"
                      >
                        <div className="flex items-center gap-2.5 min-w-0">
                          {isExpanded ? (
                            <ChevronDown className="w-4 h-4 text-slate-500 shrink-0" />
                          ) : (
                            <ChevronRight className="w-4 h-4 text-slate-500 shrink-0" />
                          )}
                          <div className="min-w-0">
                            <div className="flex flex-wrap items-center gap-2">
                              <span className="text-sm font-semibold text-slate-900">
                                {group.titulo}
                              </span>
                              <Badge tone={gravidadeTone(group.gravidadeMaxima)}>
                                {group.totalCount} {group.totalCount === 1 ? 'item' : 'itens'}
                              </Badge>
                              {group.openCount > 0 && (
                                <Badge tone="amber">{group.openCount} abertas</Badge>
                              )}
                            </div>
                            <p className="text-xs text-slate-500 truncate">{group.descricaoCurta}</p>
                          </div>
                        </div>

                        {group.totalValor > 0 && (
                          <span className="font-mono text-sm font-semibold text-slate-900 tabular-nums shrink-0">
                            {formatBRL(group.totalValor)}
                          </span>
                        )}
                      </button>

                      {isExpanded && (
                        <div className="divide-y divide-slate-100">
                          {visibleItems.map((item) => {
                            const canOpenExtract = Boolean(
                              onOpenCompanyAudit &&
                                item.fornecedor &&
                                item.tipo !== 'fonte_desatualizada' &&
                                item.tipo !== 'reconciliacao_ob_pp'
                            );
                            const isEditingObs = editingObsId === item.id;

                            return (
                              <div
                                key={item.id}
                                className="px-4 py-3 flex flex-col sm:flex-row sm:items-start justify-between gap-3 hover:bg-slate-50/70 transition-colors text-xs"
                              >
                                <div className="min-w-0 flex-1 space-y-1">
                                  <div className="flex flex-wrap items-center gap-2">
                                    <StatusDot
                                      tone={gravidadeTone(item.gravidade)}
                                      label={gravidadeLabel(item.gravidade)}
                                    />
                                    <Badge tone={statusTone(item.status)}>
                                      {statusLabel(item.status)}
                                    </Badge>
                                    <span className="font-semibold text-slate-900 text-sm">
                                      {item.titulo}
                                    </span>
                                    {item.idadeDias !== null && item.idadeDias >= 0 && (
                                      <span className="inline-flex items-center gap-1 text-slate-500 tabular-nums">
                                        <Clock className="w-3 h-3" />
                                        {item.idadeDias}d
                                      </span>
                                    )}
                                  </div>

                                  <p className="text-slate-700">{item.descricao}</p>

                                  <div className="flex flex-wrap items-center gap-x-3 gap-y-1 text-slate-500">
                                    {item.fornecedor && (
                                      <span className="font-medium text-slate-700">
                                        {item.fornecedor}
                                      </span>
                                    )}
                                    {item.cnpj && <span className="font-mono">{item.cnpj}</span>}
                                    {item.pp && <span className="font-mono">PP {item.pp}</span>}
                                    {item.ob && <span className="font-mono">OB {item.ob}</span>}
                                    {item.nlMaisAntiga && <span className="font-mono">NL {item.nlMaisAntiga}</span>}
                                    {item.dataReferencia && (
                                      <span>Ref.: {item.dataReferencia}</span>
                                    )}
                                  </div>

                                  {item.observacao && !isEditingObs && (
                                    <p className="text-slate-600 bg-slate-50 border border-slate-200 rounded-md px-2.5 py-1.5">
                                      Obs.: {item.observacao}
                                    </p>
                                  )}

                                  {item.updatedBy && item.updatedAtIso && (
                                    <p className="text-[11px] text-slate-400">
                                      Atualizado por {item.updatedBy} em{' '}
                                      {formatDateTimeShort(item.updatedAtIso)}
                                    </p>
                                  )}

                                  {isEditingObs && userIsAdmin && (
                                    <div className="flex flex-wrap items-center gap-2 pt-1">
                                      <input
                                        type="text"
                                        value={editingObsText}
                                        onChange={(e) => setEditingObsText(e.target.value)}
                                        placeholder="Observação opcional (ex.: cobrança ao banco aberta)"
                                        className="flex-1 min-w-[200px] px-2.5 py-1 text-xs border border-slate-300 rounded-md"
                                      />
                                      <button
                                        type="button"
                                        onClick={() =>
                                          handleChangePendenciaStatus(
                                            item,
                                            'resolvida',
                                            editingObsText.trim()
                                          )
                                        }
                                        className="px-2.5 py-1 bg-teal-700 hover:bg-teal-800 text-white rounded-md font-medium cursor-pointer"
                                      >
                                        Confirmar resolução
                                      </button>
                                      <button
                                        type="button"
                                        onClick={() => {
                                          setEditingObsId(null);
                                          setEditingObsText('');
                                        }}
                                        className="px-2 py-1 bg-slate-100 hover:bg-slate-200 text-slate-700 rounded-md cursor-pointer"
                                      >
                                        Cancelar
                                      </button>
                                    </div>
                                  )}
                                </div>

                                <div className="flex sm:flex-col items-end justify-between gap-2 shrink-0">
                                  {item.valor > 0 && (
                                    <span className="font-mono text-sm font-semibold text-slate-900 tabular-nums">
                                      {formatBRL(item.valor)}
                                    </span>
                                  )}

                                  <div className="flex flex-wrap items-center justify-end gap-1.5">
                                    {canOpenExtract && (
                                      <button
                                        type="button"
                                        onClick={() => handleOpenSupplierExtract(item)}
                                        className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md border border-slate-200 bg-white hover:bg-slate-100 text-slate-700 font-medium cursor-pointer"
                                      >
                                        <ExternalLink className="w-3 h-3" />
                                        <span>Abrir extrato</span>
                                      </button>
                                    )}

                                    {(item.id === 'reconciliacao::pps_pagas_sem_ob' ||
                                      item.id === 'reconciliacao::obs_sem_pp_na_base') && (
                                        <button
                                          type="button"
                                          onClick={() => setShowReconciliationModal(true)}
                                          className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md border border-emerald-200 bg-emerald-50 hover:bg-emerald-100 text-emerald-800 font-medium cursor-pointer"
                                        >
                                          <Eye className="w-3 h-3" />
                                          <span>Ver PPs da diferença</span>
                                        </button>
                                      )}

                                    {userIsAdmin && item.status !== 'em_analise' && item.status !== 'resolvida' && (
                                      <button
                                        type="button"
                                        onClick={() =>
                                          handleChangePendenciaStatus(item, 'em_analise')
                                        }
                                        className="px-2.5 py-1 rounded-md border border-sky-200 bg-sky-50 hover:bg-sky-100 text-sky-800 font-medium cursor-pointer"
                                      >
                                        Em análise
                                      </button>
                                    )}

                                    {userIsAdmin && item.status !== 'resolvida' && (
                                      <button
                                        type="button"
                                        onClick={() => {
                                          setEditingObsId(item.id);
                                          setEditingObsText(item.observacao || '');
                                        }}
                                        className="inline-flex items-center gap-1 px-2.5 py-1 rounded-md border border-teal-200 bg-teal-50 hover:bg-teal-100 text-teal-800 font-medium cursor-pointer"
                                      >
                                        <Check className="w-3 h-3" />
                                        <span>Resolver</span>
                                      </button>
                                    )}

                                    {userIsAdmin && item.status !== 'aberta' && (
                                      <button
                                        type="button"
                                        onClick={() => handleChangePendenciaStatus(item, 'aberta')}
                                        className="inline-flex items-center gap-1 px-2 py-1 rounded-md border border-slate-200 bg-white hover:bg-slate-100 text-slate-600 font-medium cursor-pointer"
                                        title="Reabrir pendência"
                                      >
                                        <RotateCcw className="w-3 h-3" />
                                        <span>Reabrir</span>
                                      </button>
                                    )}
                                  </div>
                                </div>
                              </div>
                            );
                          })}
                          {group.items.length > visibleItems.length && (
                            <div className="px-4 py-2.5 text-xs text-slate-600 bg-slate-50 flex flex-wrap items-center justify-between gap-2">
                              <span>
                                Exibindo {visibleItems.length} de {group.items.length.toLocaleString('pt-BR')} itens de maior prioridade.
                              </span>
                              <button
                                type="button"
                                onClick={() =>
                                  setGroupVisibleLimit((prev) => ({
                                    ...prev,
                                    [group.tipo]: (prev[group.tipo] ?? INITIAL_GROUP_ITEMS) + GROUP_ITEMS_STEP,
                                  }))
                                }
                                className="px-2.5 py-1 rounded-md border border-slate-200 bg-white hover:bg-slate-100 text-slate-700 font-medium cursor-pointer"
                              >
                                Mostrar mais ({Math.min(GROUP_ITEMS_STEP, group.items.length - visibleItems.length)})
                              </button>
                            </div>
                          )}
                        </div>
                      )}
                    </div>
                  );
                })
              )}
            </div>
          </>
        )}

        {/* ABA 2: HISTÓRICO DE EVENTOS (ROTINA AGRUPADA POR DIA + REJEIÇÕES INDIVIDUAIS) */}
        {activeTab === 'historico' && (
          <>
            <div className="px-5 py-3 bg-slate-50 border-b border-slate-200 space-y-2.5">
              <div className="flex flex-wrap items-center gap-2">
                <div className="relative flex-1 min-w-[200px]">
                  <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                  <input
                    type="text"
                    value={eventSearch}
                    onChange={(e) => setEventSearch(e.target.value)}
                    placeholder="Buscar credor, CNPJ, PP ou OB no histórico..."
                    className="w-full pl-9 pr-3 py-1.5 text-sm bg-white border border-slate-200 rounded-lg text-slate-800 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-emerald-600/30"
                  />
                </div>

                <select
                  value={eventPeriodDays}
                  onChange={(e) => setEventPeriodDays(e.target.value as any)}
                  className="px-2.5 py-1.5 text-xs bg-white border border-slate-200 rounded-lg text-slate-700"
                  aria-label="Período do histórico"
                >
                  <option value="7">Últimos 7 dias</option>
                  <option value="30">Últimos 30 dias</option>
                  <option value="90">Últimos 90 dias</option>
                  <option value="all">Todo o histórico local</option>
                </select>

                {unreadEventsCount > 0 && (
                  <UiButton
                    variant="secondary"
                    size="sm"
                    onClick={() => toastAlertService.markAllAsRead()}
                    title="Marca eventos como vistos sem marcar como resolvidos"
                  >
                    <Eye className="w-3.5 h-3.5" />
                    <span>Marcar vistos ({unreadEventsCount})</span>
                  </UiButton>
                )}

                <UiButton
                  variant="secondary"
                  size="sm"
                  onClick={handleExportEventsExcel}
                  disabled={filteredEvents.length === 0}
                >
                  <Download className="w-3.5 h-3.5" />
                  <span>Excel</span>
                </UiButton>
              </div>

              <div className="flex flex-wrap items-center justify-between gap-2 text-xs">
                <div className="flex flex-wrap items-center gap-1.5">
                  {(
                    [
                      ['all', `Todos (${allAlerts.length})`],
                      ['sucesso', 'Confirmadas'],
                      ['outras_alteracoes', 'Alterações de situação'],
                      ['critico', 'Rejeitadas / Canceladas'],
                    ] as const
                  ).map(([key, label]) => (
                    <button
                      key={key}
                      type="button"
                      onClick={() => setEventFilter(key)}
                      className={`px-3 py-1 rounded-lg font-medium transition-colors cursor-pointer ${
                        eventFilter === key
                          ? 'bg-emerald-700 text-white'
                          : 'bg-white border border-slate-200 text-slate-600 hover:bg-slate-100'
                      }`}
                    >
                      {label}
                    </button>
                  ))}
                </div>

                {userIsAdmin && allAlerts.length > 0 && (
                  <div className="flex items-center gap-2">
                    {confirmClear ? (
                      <>
                        <span className="text-rose-700 font-semibold">Limpar histórico?</span>
                        <button
                          type="button"
                          onClick={() => {
                            toastAlertService.clearAlertsHistory();
                            setConfirmClear(false);
                          }}
                          className="px-2 py-1 bg-rose-700 text-white rounded-md cursor-pointer"
                        >
                          Sim
                        </button>
                        <button
                          type="button"
                          onClick={() => setConfirmClear(false)}
                          className="px-2 py-1 bg-slate-200 text-slate-700 rounded-md cursor-pointer"
                        >
                          Não
                        </button>
                      </>
                    ) : (
                      <button
                        type="button"
                        onClick={() => setConfirmClear(true)}
                        className="text-slate-600 hover:text-rose-700 font-medium cursor-pointer"
                      >
                        Limpar histórico
                      </button>
                    )}
                  </div>
                )}
              </div>
            </div>

            <div className="p-4 overflow-y-auto space-y-2 flex-1">
              {groupedEvents.length === 0 ? (
                <EmptyState
                  icon={<AlertCircle className="w-6 h-6" />}
                  title="Nenhum evento no período selecionado."
                  description="Mudanças de situação detectadas entre importações aparecem aqui (últimos 90 dias sincronizados no Drive)."
                  className="border-0 shadow-none"
                />
              ) : (
                <>
                  {groupedEvents.slice(0, visibleCount).map((entry) => {
                    if (!entry.isGrouped) {
                      const item = entry.items[0];
                      return (
                        <div
                          key={entry.groupId}
                          className="p-3 rounded-xl border border-rose-200 bg-rose-50/40 flex flex-col sm:flex-row sm:items-center justify-between gap-2 text-xs"
                        >
                          <div
                            className="min-w-0 flex-1 space-y-1 cursor-pointer"
                            onClick={() => {
                              toastAlertService.markAlertAsRead(item.id);
                              onSelectToast(item);
                              onClose();
                            }}
                          >
                            <div className="flex flex-wrap items-center gap-2">
                              <StatusDot tone="rose" label={item.situacaoNova || 'Rejeitada'} />
                              <span className="font-mono font-semibold text-slate-900">
                                {item.ob ? `OB ${item.ob}` : item.pp ? `PP ${item.pp}` : 'Documento'}
                              </span>
                              {item.pp && item.ob && (
                                <span className="font-mono text-slate-500">(PP {item.pp})</span>
                              )}
                              {!item.read && <Badge tone="amber">Novo</Badge>}
                              {item.resolvido && <Badge tone="teal">Resolvido</Badge>}
                            </div>
                            <p className="text-slate-800 font-medium truncate">
                              {item.fornecedor || 'Credor não identificado'}{' '}
                              {item.cnpj && <span className="font-mono text-slate-500">({item.cnpj})</span>}
                            </p>
                            {item.observacao && (
                              <p className="text-slate-600">Obs.: {item.observacao}</p>
                            )}
                          </div>

                          <div className="flex sm:flex-col items-end gap-1.5 shrink-0">
                            {item.valor !== undefined && item.valor > 0 && (
                              <span className="font-mono font-semibold text-slate-900 text-sm tabular-nums">
                                {formatBRL(item.valor)}
                              </span>
                            )}
                            <span className="text-slate-500">{formatDateTimeShort(item.dataHora)}</span>
                            <div className="flex items-center gap-1.5">
                              {!item.read && (
                                <button
                                  type="button"
                                  onClick={() => toastAlertService.markAlertAsRead(item.id)}
                                  className="px-2 py-0.5 rounded border border-slate-200 bg-white hover:bg-slate-100 text-slate-700 cursor-pointer"
                                >
                                  Visto
                                </button>
                              )}
                              {userIsAdmin && (
                                <button
                                  type="button"
                                  onClick={() =>
                                    toastAlertService.markAlertResolved(item.id, !item.resolvido)
                                  }
                                  className="px-2 py-0.5 rounded border border-teal-200 bg-teal-50 hover:bg-teal-100 text-teal-800 cursor-pointer"
                                >
                                  {item.resolvido ? 'Reabrir' : 'Resolver'}
                                </button>
                              )}
                            </div>
                          </div>
                        </div>
                      );
                    }

                    const isExpanded = Boolean(expandedEventGroups[entry.groupId]);
                    const tone: SemanticTone =
                      entry.categoria === 'confirmacao' ? 'teal' : 'sky';

                    return (
                      <div
                        key={entry.groupId}
                        className="rounded-xl border border-slate-200 bg-white overflow-hidden"
                      >
                        <button
                          type="button"
                          onClick={() =>
                            setExpandedEventGroups((prev) => ({
                              ...prev,
                              [entry.groupId]: !isExpanded,
                            }))
                          }
                          className="w-full px-4 py-3 hover:bg-slate-50 flex items-center justify-between gap-3 text-left transition-colors cursor-pointer"
                        >
                          <div className="flex items-center gap-2.5 min-w-0">
                            {isExpanded ? (
                              <ChevronDown className="w-4 h-4 text-slate-500 shrink-0" />
                            ) : (
                              <ChevronRight className="w-4 h-4 text-slate-500 shrink-0" />
                            )}
                            <StatusDot
                              tone={tone}
                              label={
                                entry.categoria === 'confirmacao'
                                  ? 'Confirmação'
                                  : 'Situação'
                              }
                            />
                            <span className="text-sm font-medium text-slate-900 truncate">
                              {entry.titulo}
                            </span>
                            {entry.unreadCount > 0 && (
                              <Badge tone="amber">{entry.unreadCount} não vistos</Badge>
                            )}
                          </div>

                          <span className="text-xs text-slate-500 shrink-0">
                            {entry.dateLabel}
                          </span>
                        </button>

                        {isExpanded && (
                          <div className="border-t border-slate-100 divide-y divide-slate-100 bg-slate-50/40">
                            {entry.items.slice(0, 80).map((item) => (
                              <div
                                key={item.id}
                                onClick={() => {
                                  toastAlertService.markAlertAsRead(item.id);
                                  onSelectToast(item);
                                  onClose();
                                }}
                                className="px-4 py-2.5 hover:bg-slate-100/70 flex items-center justify-between gap-3 text-xs cursor-pointer"
                              >
                                <div className="min-w-0 flex-1">
                                  <div className="flex flex-wrap items-center gap-2">
                                    <span className="font-mono font-semibold text-slate-800">
                                      {item.ob ? `OB ${item.ob}` : item.pp ? `PP ${item.pp}` : 'Doc'}
                                    </span>
                                    {item.pp && item.ob && (
                                      <span className="font-mono text-slate-500">
                                        (PP {item.pp})
                                      </span>
                                    )}
                                    {item.situacaoAnterior && item.situacaoNova && (
                                      <span className="font-mono text-slate-500">
                                        {item.situacaoAnterior} → {item.situacaoNova}
                                      </span>
                                    )}
                                    {!item.read && <Badge tone="amber">Novo</Badge>}
                                  </div>
                                  <p className="text-slate-600 truncate">
                                    {item.fornecedor || 'Credor não identificado'}
                                    {item.cnpj ? ` (${item.cnpj})` : ''}
                                  </p>
                                </div>
                                <div className="text-right shrink-0">
                                  {item.valor !== undefined && item.valor > 0 && (
                                    <span className="font-mono font-semibold text-slate-900 tabular-nums block">
                                      {formatBRL(item.valor)}
                                    </span>
                                  )}
                                  <span className="text-[11px] text-slate-500">
                                    {formatDateTimeShort(item.dataHora)}
                                  </span>
                                </div>
                              </div>
                            ))}
                            {entry.items.length > 80 && (
                              <div className="px-4 py-2 text-xs text-slate-500">
                                Mostrando 80 de {entry.items.length} registros deste dia. Exporte o Excel para ver todos.
                              </div>
                            )}
                          </div>
                        )}
                      </div>
                    );
                  })}

                  {visibleCount < groupedEvents.length && (
                    <div className="pt-2 flex justify-center">
                      <UiButton
                        variant="secondary"
                        size="sm"
                        onClick={() => setVisibleCount((v) => v + INITIAL_RENDER_CHUNK)}
                      >
                        Mostrar mais ({groupedEvents.length - visibleCount} restantes)
                      </UiButton>
                    </div>
                  )}
                </>
              )}
            </div>
          </>
        )}

        {/* Footer */}
        <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-between text-xs text-slate-600">
          {userIsAdmin && activeTab === 'historico' ? (
            <button
              type="button"
              onClick={handleResetBaseline}
              className="text-xs text-slate-600 hover:text-rose-700 transition-colors underline cursor-pointer"
              title="Redefinir base comparativa para que o próximo upload sirva como nova referência"
            >
              Redefinir Base Comparativa
            </button>
          ) : (
            <span className="text-slate-500">
              {activeTab === 'pendencias'
                ? `${openPendenciasCount} ${openPendenciasCount === 1 ? 'pendência aberta' : 'pendências abertas'} no painel`
                : `Eventos dos últimos 90 dias sincronizados no Drive`}
            </span>
          )}
          <UiButton variant="secondary" size="sm" onClick={onClose}>
            Fechar
          </UiButton>
        </div>
      </div>

      {pagamentosReconciliation && (
        <PagamentosReconciliationModal
          isOpen={showReconciliationModal}
          onClose={() => setShowReconciliationModal(false)}
          reconciliation={pagamentosReconciliation}
        />
      )}
    </div>
  );
};
