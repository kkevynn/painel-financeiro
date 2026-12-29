import React, { useState, useMemo, useRef } from 'react';
import {
  FileText,
  Upload,
  Download,
  CheckCircle2,
  Clock,
  Search,
  Check,
  ArrowRight,
  TrendingUp,
  AlertCircle,
  FileSpreadsheet,
  Layers,
  Calendar,
  AlertTriangle,
  Link2,
  X,
} from 'lucide-react';
import { FileData, PublicacaoItem } from '../../types';
import { OrdemBancariaItem } from '../../utils/ordemBancariaParser';
import { analyzePublicacaoRecords, saveManualPublicacaoResolution } from '../../utils/publicacaoService';
import { exportPublicacaoToExcel, exportPublicacaoToPdf } from '../../utils/publicacaoExporter';
import { formatBRL, parseCurrencyValue } from '../../utils/excelParser';
import { isAdmin } from '../../utils/authService';
import { SuggestionInput } from '../common/SuggestionInput';
import { resolveCnpj } from '../../utils/appKnowledgeDirectory';
import {
  extractAvailableNls,
  extractAvailablePPs,
  extractAvailableOBs,
  searchNls,
  searchPPs,
  searchOBs,
  recordCustomPP,
  recordCustomOB,
  cleanDoc,
  NlSuggestionItem,
  PpSuggestionItem,
  ObSuggestionItem,
} from '../../utils/suggestionService';
import {
  PageHeader,
  KpiCard,
  SectionCard,
  DATA_TABLE_CLASSES,
  StatusDot,
  Badge,
  InlineAlert,
  EmptyState,
  UiButton,
  ActionMenuItem,
} from '../common/ui';

interface PublicacaoViewProps {
  files: FileData[];
  ordensBancariasList?: OrdemBancariaItem[] | null;
  onFileUpload: (file: File, stage?: string) => void;
  onNavigateToImportacoes: () => void;
}

export const PublicacaoView: React.FC<PublicacaoViewProps> = ({
  files,
  ordensBancariasList,
  onFileUpload,
  onNavigateToImportacoes,
}) => {
  const [searchTerm, setSearchTerm] = useState('');
  // Filter options:
  // 'todos': All items
  // 'pendentes_obedece': Specifically NLs that are STILL listed in Obedece and went to publication (actionable items)
  // 'concluido': Completed/resolved items (PP/OB emitted in AO)
  // 'todas_pendentes': All pending items
  const [statusFilter, setStatusFilter] = useState<'todos' | 'pendentes_obedece' | 'concluido' | 'todas_pendentes'>('todos');
  const [selectedDia, setSelectedDia] = useState<string>('todos');
  const [isExporting, setIsExporting] = useState(false);
  const fileInputRef = useRef<HTMLInputElement>(null);

  // Manual PP/OB binding modal state
  const [manualModalItem, setManualModalItem] = useState<PublicacaoItem | null>(null);
  const [manualNL, setManualNL] = useState('');
  const [manualCredor, setManualCredor] = useState('');
  const [manualCnpj, setManualCnpj] = useState('');
  const [manualPP, setManualPP] = useState('');
  const [manualOB, setManualOB] = useState('');
  const [manualSituacao, setManualSituacao] = useState<'AO' | 'PPCB' | 'CB'>('AO');
  const [manualValorNL, setManualValorNL] = useState<string>('');
  const [manualValor, setManualValor] = useState<string>('');
  const [manualFonte, setManualFonte] = useState<string>('0.600');
  const [fonteAutoDetected, setFonteAutoDetected] = useState<boolean>(false);
  const [refreshTrigger, setRefreshTrigger] = useState(0);

  // Analyze records from uploaded files (with persistent resolution caching)
  const publicacaoItems = useMemo(() => {
    return analyzePublicacaoRecords(files, ordensBancariasList);
  }, [files, ordensBancariasList, refreshTrigger]);

  // Extract all available suggestions across files and OB lists
  const allAvailableNls = useMemo(() => extractAvailableNls(files), [files]);
  const allAvailablePPs = useMemo(() => extractAvailablePPs(files, ordensBancariasList), [files, ordensBancariasList]);
  const allAvailableOBs = useMemo(() => extractAvailableOBs(files, ordensBancariasList), [files, ordensBancariasList]);

  // Search filtered suggestions in real-time as user types
  const nlSuggestions = useMemo(() => {
    return searchNls(manualNL, allAvailableNls, 10).map((it) => {
      const docCnpj = it.cnpj || resolveCnpj(it.fornecedor, it.nlNumero);
      return {
        id: `nl_${it.cleanDoc}`,
        title: it.nlNumero,
        badge: it.fonteLabel || (it.fonteRecurso ? `Fonte ${it.fonteRecurso}` : 'Sem Fonte'),
        badgeColor:
          it.fonteTipo === 'federal'
            ? 'bg-blue-50 text-blue-900 border-blue-200'
            : 'bg-emerald-50 text-emerald-900 border-emerald-200',
        subtitle: `${it.fornecedor}${docCnpj ? ` • CNPJ: ${docCnpj}` : ''} • ${
          it.stage === 'obedece' ? 'Fila Obedece' : 'Não Obedece'
        }`,
        extraInfo: formatBRL(it.valor),
        data: it,
      };
    });
  }, [manualNL, allAvailableNls]);

  const ppSuggestions = useMemo(() => {
    return searchPPs(manualPP, allAvailablePPs, 10).map((it) => ({
      id: `pp_${it.cleanNum}`,
      title: it.ppNumero,
      badge: it.situacao || 'AO',
      badgeColor: it.situacao?.includes('CB')
        ? 'bg-emerald-50 text-emerald-800 border-emerald-200'
        : 'bg-blue-50 text-blue-800 border-blue-200',
      subtitle: `${it.fornecedor || 'Credor'} • ${it.obNumero ? `OB: ${it.obNumero}` : 'Sem OB associada'}`,
      extraInfo: it.valor ? formatBRL(it.valor) : undefined,
      data: it,
    }));
  }, [manualPP, allAvailablePPs]);

  const obSuggestions = useMemo(() => {
    return searchOBs(manualOB, allAvailableOBs, 10).map((it) => ({
      id: `ob_${it.cleanNum}`,
      title: it.obNumero,
      badge: it.situacao || 'CB',
      badgeColor: 'bg-teal-50 text-teal-800 border-teal-200',
      subtitle: `${it.fornecedor || 'Credor'} • ${it.ppNumero ? `PP: ${it.ppNumero}` : 'Sem PP vinculada'}`,
      extraInfo: it.valor ? formatBRL(it.valor) : undefined,
      data: it,
    }));
  }, [manualOB, allAvailableOBs]);

  const handleOpenManualModal = (item: PublicacaoItem) => {
    setManualModalItem(item);
    setManualNL(item.nlNumero || '');
    setManualCredor(item.fornecedor || '');
    const resolvedCnpjVal = item.cnpj || resolveCnpj(item.fornecedor, item.nlNumero);
    setManualCnpj(resolvedCnpjVal || '');
    setManualPP(item.equivalentePP || '');
    setManualOB(item.equivalenteOB || '');
    const sitNorm = (item.situacaoEquivalente || '').toUpperCase();
    setManualSituacao(sitNorm.includes('CB') ? 'CB' : sitNorm.includes('PPCB') ? 'PPCB' : 'AO');
    setManualValorNL(item.valorNL ? String(item.valorNL) : '');
    setManualValor(item.valorEquivalente ? String(item.valorEquivalente) : String(item.valorNL || ''));

    // Check if imported Obedece/Não Obedece files contain this NL and pull its Fonte automatically
    let detectedFonte = item.fonteRecurso || '';
    let autoDet = false;
    const cleanItemNl = cleanDoc(item.nlNumero);
    const foundNl = allAvailableNls.find((n) => n.cleanDoc === cleanItemNl);
    if (foundNl && foundNl.fonteRecurso) {
      detectedFonte = foundNl.fonteRecurso;
      autoDet = true;
    }
    setManualFonte(detectedFonte || '');
    setFonteAutoDetected(autoDet || !!item.fonteRecurso);
  };

  const handleSelectNlSuggestion = (selected: NlSuggestionItem) => {
    setManualNL(selected.nlNumero);
    setManualCredor(selected.fornecedor);
    if (selected.cnpj) setManualCnpj(selected.cnpj);
    if (selected.valor > 0) {
      setManualValorNL(String(selected.valor));
      if (!manualValor || manualValor === '0') {
        setManualValor(String(selected.valor));
      }
    }
    // Auto-pull Fonte de Recursos without requiring manual selection
    if (selected.fonteRecurso) {
      setManualFonte(selected.fonteRecurso);
      setFonteAutoDetected(true);
    }
    // Auto-select OB or PP if detected in records
    if (selected.suggestedOB && !manualOB) {
      setManualOB(selected.suggestedOB);
    }
    if (selected.suggestedPP && !manualPP) {
      setManualPP(selected.suggestedPP);
    }
  };

  const handleSelectPpSuggestion = (selected: PpSuggestionItem) => {
    setManualPP(selected.ppNumero);
    // Auto-select linked OB if available
    if (selected.obNumero) {
      setManualOB(selected.obNumero);
    }
    if (selected.valor && selected.valor > 0) {
      setManualValor(String(selected.valor));
    }
    if (selected.situacao) {
      const sitNorm = selected.situacao.toUpperCase();
      setManualSituacao(sitNorm.includes('CB') ? 'CB' : sitNorm.includes('PPCB') ? 'PPCB' : 'AO');
    }
  };

  const handleSelectObSuggestion = (selected: ObSuggestionItem) => {
    setManualOB(selected.obNumero);
    // Auto-select linked PP if available
    if (selected.ppNumero && (!manualPP || manualPP === '-')) {
      setManualPP(selected.ppNumero);
    }
    if (selected.valor && selected.valor > 0 && (!manualValor || manualValor === '0')) {
      setManualValor(String(selected.valor));
    }
    if (selected.situacao) {
      const sitNorm = selected.situacao.toUpperCase();
      setManualSituacao(sitNorm.includes('AO') ? 'AO' : 'CB');
    }
  };

  const handleSaveManualBinding = (e: React.FormEvent) => {
    e.preventDefault();
    if (!manualModalItem) return;
    const rawValNL = parseCurrencyValue(manualValorNL);
    const parsedValorNL = rawValNL > 0 ? rawValNL : manualModalItem.valorNL;

    const rawVal = parseCurrencyValue(manualValor);
    const valorNum = rawVal > 0 ? rawVal : parsedValorNL;

    const finalNL = manualNL.trim() || manualModalItem.nlNumero;
    const finalCredor = manualCredor.trim() || manualModalItem.fornecedor;
    const finalCnpj = manualCnpj.trim() || manualModalItem.cnpj;

    saveManualPublicacaoResolution({
      nlNumero: finalNL,
      cnpj: finalCnpj,
      fornecedor: finalCredor,
      valorNL: parsedValorNL,
      ppNumero: manualPP,
      obNumero: manualOB,
      situacao: manualSituacao,
      valorPago: valorNum,
      fonteRecurso: manualFonte.trim(),
    });

    // Record user-entered PP and OB so the app remembers and auto-suggests them everywhere
    if (manualPP.trim()) {
      recordCustomPP({
        ppNumero: manualPP.trim(),
        obNumero: manualOB.trim() || undefined,
        valor: valorNum,
        fornecedor: finalCredor,
        cnpj: finalCnpj,
        situacao: manualSituacao,
      });
    }
    if (manualOB.trim()) {
      recordCustomOB({
        obNumero: manualOB.trim(),
        ppNumero: manualPP.trim() || undefined,
        valor: valorNum,
        fornecedor: finalCredor,
        cnpj: finalCnpj,
        situacao: manualSituacao,
      });
    }

    setRefreshTrigger((prev) => prev + 1);
    setManualModalItem(null);
  };

  // Publicacao files list
  const publicacaoFiles = useMemo(() => {
    return files.filter((f) => f.stage === 'publicacao');
  }, [files]);

  // Compute available days with statistics
  const availableDias = useMemo(() => {
    const map = new Map<
      string,
      {
        dia: string;
        total: number;
        pendentesObedece: number;
        concluidos: number;
        todasPendentes: number;
        valorTotal: number;
        valorPendenteObedece: number;
      }
    >();

    publicacaoItems.forEach((it) => {
      const d = it.diaPublicacao || 'Geral';
      const cur = map.get(d) || {
        dia: d,
        total: 0,
        pendentesObedece: 0,
        concluidos: 0,
        todasPendentes: 0,
        valorTotal: 0,
        valorPendenteObedece: 0,
      };

      cur.total += 1;
      cur.valorTotal += it.valorNL || 0;

      if (it.status === 'concluido') {
        cur.concluidos += 1;
      } else {
        cur.todasPendentes += 1;
        // Strictly check if it is STILL in Obedece (actionable pending)
        if (!it.sumiuObedece) {
          cur.pendentesObedece += 1;
          cur.valorPendenteObedece += it.valorNL || 0;
        }
      }

      map.set(d, cur);
    });

    return Array.from(map.values()).sort((a, b) => {
      if (a.dia === 'Geral') return 1;
      if (b.dia === 'Geral') return -1;
      return b.dia.localeCompare(a.dia);
    });
  }, [publicacaoItems]);

  // Items for the currently selected day (for day-level KPIs)
  const itemsForActiveDia = useMemo(() => {
    if (selectedDia === 'todos') return publicacaoItems;
    return publicacaoItems.filter((i) => (i.diaPublicacao || 'Geral') === selectedDia);
  }, [publicacaoItems, selectedDia]);

  // Filtered items based on day, status and search
  const filteredItems = useMemo(() => {
    return publicacaoItems.filter((item) => {
      // Day filter
      if (selectedDia !== 'todos') {
        const itemDia = item.diaPublicacao || 'Geral';
        if (itemDia !== selectedDia) return false;
      }

      // Status filter
      if (statusFilter === 'pendentes_obedece') {
        // User rule: "ajuste a busca se ha pendencias apenas das nls que ainda estao listadas em obedece e que tambem foram para publicação para que possamos ir nelas para resolver"
        if (item.status !== 'pendente' || item.sumiuObedece) {
          return false;
        }
      } else if (statusFilter === 'concluido') {
        if (item.status !== 'concluido') return false;
      } else if (statusFilter === 'todas_pendentes') {
        if (item.status !== 'pendente') return false;
      }

      // Search term
      if (searchTerm.trim()) {
        const term = searchTerm.toLowerCase().trim();
        const termDigits = term.replace(/\D/g, '');
        const matchesNL = item.nlNumero.toLowerCase().includes(term);
        const matchesName = item.fornecedor.toLowerCase().includes(term);
        const matchesCnpj =
          item.cnpj.toLowerCase().includes(term) ||
          (termDigits.length > 0 && item.cnpj.replace(/\D/g, '').includes(termDigits));
        const matchesPP = item.equivalentePP ? item.equivalentePP.toLowerCase().includes(term) : false;
        const matchesOB = item.equivalenteOB ? item.equivalenteOB.toLowerCase().includes(term) : false;
        const matchesDia = item.diaPublicacao ? item.diaPublicacao.toLowerCase().includes(term) : false;

        if (!matchesNL && !matchesName && !matchesCnpj && !matchesPP && !matchesOB && !matchesDia) {
          return false;
        }
      }

      return true;
    });
  }, [publicacaoItems, selectedDia, statusFilter, searchTerm]);

  // KPI calculations
  const totalCount = itemsForActiveDia.length;
  const concluidos = itemsForActiveDia.filter((i) => i.status === 'concluido');
  const pendentesObedece = itemsForActiveDia.filter((i) => i.status === 'pendente' && !i.sumiuObedece);
  const todasPendentes = itemsForActiveDia.filter((i) => i.status === 'pendente');

  const totalValorNL = itemsForActiveDia.reduce((acc, i) => acc + (i.valorNL || 0), 0);
  const valorConcluido = concluidos.reduce((acc, i) => acc + (i.valorNL || 0), 0);
  const valorPendenteObedece = pendentesObedece.reduce((acc, i) => acc + (i.valorNL || 0), 0);

  const taxaEfetivacao = totalCount > 0 ? (concluidos.length / totalCount) * 100 : 0;

  // Global pending counts across all days
  const totalGlobalPendentesObedece = useMemo(() => {
    return publicacaoItems.filter((i) => i.status === 'pendente' && !i.sumiuObedece).length;
  }, [publicacaoItems]);

  // Handle direct file upload for publicacao
  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files && e.target.files.length > 0) {
      Array.from(e.target.files).forEach((f) => onFileUpload(f, 'publicacao'));
      e.target.value = '';
    }
  };

  const handleExportPdf = () => {
    setIsExporting(true);
    try {
      const suffix = selectedDia !== 'todos' ? `_Dia_${selectedDia.replace(/\//g, '-')}` : '_Todos_Dias';
      exportPublicacaoToPdf(filteredItems, `Acompanhamento_NLs_Publicacao${suffix}`);
    } finally {
      setIsExporting(false);
    }
  };

  const handleExportExcel = () => {
    setIsExporting(true);
    try {
      const suffix = selectedDia !== 'todos' ? `_Dia_${selectedDia.replace(/\//g, '-')}` : '_Todos_Dias';
      exportPublicacaoToExcel(filteredItems, `Acompanhamento_NLs_Publicacao${suffix}`);
    } finally {
      setIsExporting(false);
    }
  };

  const adminUser = isAdmin();
  const headerMoreActions: ActionMenuItem[] = adminUser
    ? [
        {
          id: 'export-pdf-sigef',
          label: 'Exportar PDF (SIGEF)',
          description: 'Relatório no padrão institucional',
          icon: <FileText className="w-4 h-4 text-rose-600" />,
          disabled: filteredItems.length === 0 || isExporting,
          onClick: handleExportPdf,
        },
        {
          id: 'go-importacoes',
          label: 'Central de Importações',
          description: 'Gerenciar todas as planilhas',
          icon: <ArrowRight className="w-4 h-4" />,
          onClick: onNavigateToImportacoes,
        },
      ]
    : [];

  return (
    <div className="space-y-6 animate-in fade-in-50 duration-200">
      <input
        type="file"
        ref={fileInputRef}
        accept=".xlsx, .xls, .csv"
        multiple
        className="hidden"
        onChange={handleFileChange}
      />

      <PageHeader
        title="Publicação"
        subtitle="Separação diária das liquidações enviadas para publicação (DOE), monitorando a fila de Obedece e PPs/OBs emitidas no SIGEF."
        actions={
          adminUser ? (
            <>
              <UiButton
                variant="secondary"
                size="sm"
                onClick={handleExportExcel}
                disabled={filteredItems.length === 0 || isExporting}
                title="Exportar dados completos para planilha Excel"
              >
                <Download className="w-4 h-4 text-emerald-700" />
                <span>Exportar Excel</span>
              </UiButton>
              <UiButton
                variant="primary"
                size="sm"
                onClick={() => fileInputRef.current?.click()}
                title="Importar planilha de NLs para Publicação (ex: Publicação - 05/11.xlsx)"
              >
                <Upload className="w-4 h-4" />
                <span>Adicionar planilha</span>
              </UiButton>
            </>
          ) : (
            <>
              <UiButton
                variant="secondary"
                size="sm"
                onClick={handleExportPdf}
                disabled={filteredItems.length === 0 || isExporting}
                title="Exportar Relatório em PDF no padrão institucional SIGEF"
              >
                <FileText className="w-4 h-4 text-rose-600" />
                <span>Exportar PDF (SIGEF)</span>
              </UiButton>
              <UiButton
                variant="primary"
                size="sm"
                onClick={handleExportExcel}
                disabled={filteredItems.length === 0 || isExporting}
                title="Exportar dados completos para planilha Excel"
              >
                <Download className="w-4 h-4" />
                <span>Exportar Excel</span>
              </UiButton>
            </>
          )
        }
        moreActions={headerMoreActions.length > 0 ? headerMoreActions : undefined}
      />

      {/* Day Selector Navigation Bar */}
      {availableDias.length > 0 && (
        <SectionCard
          title={
            <span className="inline-flex items-center gap-2">
              <Calendar className="w-4 h-4 text-emerald-700" />
              <span>Separação por dia de publicação</span>
            </span>
          }
          subtitle="Selecione uma data para filtrar as NLs publicadas naquele dia."
          actions={
            totalGlobalPendentesObedece > 0 ? (
              <UiButton
                variant="secondary"
                size="sm"
                onClick={() => setStatusFilter('pendentes_obedece')}
                className="border-amber-300 bg-amber-50 hover:bg-amber-100 text-amber-900"
                title="Ver apenas as NLs que ainda estão listadas em Obedece para resolver"
              >
                <AlertTriangle className="w-3.5 h-3.5 text-amber-700" />
                <span>{totalGlobalPendentesObedece} pendentes em Obedece</span>
              </UiButton>
            ) : undefined
          }
        >
          <div className="flex flex-wrap items-center gap-2">
            <button
              type="button"
              onClick={() => setSelectedDia('todos')}
              className={`px-3 py-1.5 rounded-lg text-xs font-medium transition cursor-pointer inline-flex items-center gap-2 border ${
                selectedDia === 'todos'
                  ? 'bg-emerald-700 text-white border-emerald-700 shadow-2xs'
                  : 'bg-white hover:bg-slate-50 text-slate-700 border-slate-200'
              }`}
            >
              <span>Todos os dias</span>
              <span
                className={`px-1.5 py-0.5 rounded text-xs font-medium tabular-nums ${
                  selectedDia === 'todos' ? 'bg-emerald-800 text-emerald-50' : 'bg-slate-100 text-slate-700'
                }`}
              >
                {publicacaoItems.length}
              </span>
            </button>

            {availableDias.map((d) => {
              const isSelected = selectedDia === d.dia;
              const hasPendentesObedece = d.pendentesObedece > 0;

              return (
                <button
                  key={d.dia}
                  type="button"
                  onClick={() => setSelectedDia(d.dia)}
                  className={`px-3 py-1.5 rounded-lg text-xs font-medium transition cursor-pointer inline-flex items-center gap-2 border ${
                    isSelected
                      ? 'bg-emerald-700 text-white border-emerald-700 shadow-2xs'
                      : 'bg-white hover:bg-slate-50 border-slate-200 text-slate-800'
                  }`}
                >
                  <span className="font-mono">{d.dia}</span>
                  <span
                    className={`px-1.5 py-0.5 rounded text-xs tabular-nums ${
                      isSelected ? 'bg-emerald-800 text-emerald-50' : 'bg-slate-100 text-slate-700'
                    }`}
                  >
                    {d.total}
                  </span>
                  {hasPendentesObedece ? (
                    <span
                      className={`inline-flex items-center gap-1 px-1.5 py-0.5 rounded text-xs font-medium ${
                        isSelected ? 'bg-amber-300 text-amber-950' : 'bg-amber-50 text-amber-800 border border-amber-200'
                      }`}
                      title={
                        d.pendentesObedece === 1
                          ? '1 NL ainda listada em Obedece para resolver'
                          : `${d.pendentesObedece} NLs ainda listadas em Obedece para resolver`
                      }
                    >
                      <Clock className="w-3 h-3" />
                      <span>{d.pendentesObedece} em Obedece</span>
                    </span>
                  ) : (
                    <Check
                      className={`w-3.5 h-3.5 ${isSelected ? 'text-emerald-200' : 'text-emerald-600'}`}
                      aria-label="Sem pendências em Obedece"
                    />
                  )}
                </button>
              );
            })}
          </div>
        </SectionCard>
      )}

      {/* Selected Day Status Alert Banner */}
      {selectedDia !== 'todos' && (
        <InlineAlert
          tipo={pendentesObedece.length > 0 ? 'aviso' : 'sucesso'}
          title={
            pendentesObedece.length > 0
              ? pendentesObedece.length === 1
                ? `Dia ${selectedDia}: consta 1 NL ainda listada em Obedece a resolver`
                : `Dia ${selectedDia}: constam ${pendentesObedece.length} NLs ainda listadas em Obedece a resolver`
              : `Dia ${selectedDia}: nenhuma NL pendente na fila Obedece`
          }
          action={
            <div className="flex items-center gap-2">
              {pendentesObedece.length > 0 && statusFilter !== 'pendentes_obedece' && (
                <UiButton
                  variant="secondary"
                  size="sm"
                  onClick={() => setStatusFilter('pendentes_obedece')}
                >
                  Filtrar {pendentesObedece.length} a resolver
                </UiButton>
              )}
              <UiButton variant="ghost" size="sm" onClick={() => setSelectedDia('todos')}>
                Ver todos os dias
              </UiButton>
            </div>
          }
        >
          {pendentesObedece.length > 0
            ? `Valor a resolver neste dia: ${formatBRL(valorPendenteObedece)}. ${
                concluidos.length === 1
                  ? `A outra 1 NL (${formatBRL(valorConcluido)}) já teve PP e OB emitidas no SIGEF.`
                  : `As outras ${concluidos.length} NLs (${formatBRL(valorConcluido)}) já tiveram PP e OB emitidas no SIGEF.`
              }`
            : 'Todas as NLs enviadas nesta publicação já saíram de Obedece e foram processadas com PP/OB emitida no SIGEF.'}
        </InlineAlert>
      )}

      {/* KPI Cards */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <KpiCard
          label={selectedDia === 'todos' ? 'NLs na publicação' : `NLs (${selectedDia})`}
          value={totalCount.toLocaleString('pt-BR')}
          support={
            <span className="block space-y-0.5">
              <span className="font-medium text-slate-800 block">{formatBRL(totalValorNL)}</span>
              <span className="text-slate-500 block">
                {selectedDia === 'todos'
                  ? `${publicacaoFiles.length} ${publicacaoFiles.length === 1 ? 'planilha' : 'planilhas'} • ${availableDias.length} ${availableDias.length === 1 ? 'data' : 'datas'}`
                  : `Data selecionada: ${selectedDia}`}
              </span>
            </span>
          }
          tone="slate"
          icon={<Layers className="w-4 h-4" />}
        />

        <KpiCard
          label="A resolver em Obedece"
          value={pendentesObedece.length.toLocaleString('pt-BR')}
          support={
            <span className="block space-y-0.5">
              <span className="font-medium text-amber-800 block">{formatBRL(valorPendenteObedece)}</span>
              <span className="text-slate-600 block">Listadas em Obedece aguardando ação</span>
            </span>
          }
          tone="amber"
          icon={<Clock className="w-4 h-4" />}
        />

        <KpiCard
          label="Concluídas (Feito)"
          value={concluidos.length.toLocaleString('pt-BR')}
          support={
            <span className="block space-y-0.5">
              <span className="font-medium text-emerald-800 block">{formatBRL(valorConcluido)}</span>
              <span className="text-slate-600 block">PP/OB emitida em situação AO</span>
            </span>
          }
          tone="emerald"
          icon={<CheckCircle2 className="w-4 h-4" />}
        />

        <KpiCard
          label="Taxa de efetivação"
          value={`${taxaEfetivacao.toFixed(1).replace('.', ',')}%`}
          support={
            <div className="space-y-1.5">
              <span>{concluidos.length} de {totalCount} resolvidas</span>
              <div className="w-full bg-sky-100 rounded-full h-1.5 overflow-hidden">
                <div
                  className="bg-sky-600 h-1.5 rounded-full transition-all duration-500"
                  style={{ width: `${Math.min(100, Math.max(0, taxaEfetivacao))}%` }}
                />
              </div>
            </div>
          }
          tone="sky"
          icon={<TrendingUp className="w-4 h-4" />}
        />
      </div>

      {/* Main Table Card */}
      <SectionCard
        noPadding
        title="Acompanhamento de liquidações"
        subtitle={
          publicacaoItems.length > 0
            ? `Exibindo ${filteredItems.length} de ${totalCount} liquidações${selectedDia !== 'todos' ? ` do dia ${selectedDia}` : ' de todas as datas'}`
            : undefined
        }
        footer={
          publicacaoItems.length > 0 ? (
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
              <span className="tabular-nums">
                Exibindo <strong className="font-semibold text-slate-900">{filteredItems.length}</strong> de{' '}
                <strong className="font-semibold text-slate-900">{totalCount}</strong> liquidações
                {selectedDia !== 'todos' ? ` do dia ${selectedDia}` : ' de todas as datas'}.
              </span>
              <div className="flex items-center gap-3">
                <button
                  type="button"
                  onClick={handleExportPdf}
                  className="text-rose-700 hover:text-rose-900 font-medium inline-flex items-center gap-1 cursor-pointer"
                >
                  <FileText className="w-3.5 h-3.5" />
                  <span>Baixar PDF</span>
                </button>
                <span className="text-slate-300">•</span>
                <button
                  type="button"
                  onClick={handleExportExcel}
                  className="text-emerald-700 hover:text-emerald-900 font-medium inline-flex items-center gap-1 cursor-pointer"
                >
                  <Download className="w-3.5 h-3.5" />
                  <span>Baixar Excel</span>
                </button>
              </div>
            </div>
          ) : undefined
        }
      >
        {/* Table Filters Header */}
        <div className="px-4 sm:px-5 py-3.5 border-b border-slate-100 flex flex-col lg:flex-row lg:items-center justify-between gap-3">
          <div className="relative flex-1 max-w-md">
            <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
            <input
              type="text"
              value={searchTerm}
              onChange={(e) => setSearchTerm(e.target.value)}
              placeholder="Buscar por NL, credor, CNPJ, PP, OB ou dia..."
              aria-label="Buscar liquidações na publicação"
              className="w-full pl-9 pr-3 py-1.5 bg-white border border-slate-200 rounded-lg text-sm text-slate-800 placeholder:text-slate-400 focus:outline-none focus:border-emerald-600 focus:ring-2 focus:ring-emerald-600/30"
            />
          </div>

          <div className="flex flex-wrap items-center gap-1 bg-slate-100 p-1 rounded-lg">
            <button
              type="button"
              onClick={() => setStatusFilter('pendentes_obedece')}
              className={`px-2.5 py-1 rounded-md text-xs font-medium transition cursor-pointer inline-flex items-center gap-1.5 ${
                statusFilter === 'pendentes_obedece'
                  ? 'bg-white text-amber-800 shadow-2xs'
                  : 'text-slate-600 hover:text-amber-800'
              }`}
              title="Filtrar apenas as NLs que ainda estão listadas em Obedece e foram para publicação"
            >
              <AlertTriangle className="w-3.5 h-3.5 text-amber-600" />
              <span>A resolver em Obedece ({pendentesObedece.length})</span>
            </button>

            <button
              type="button"
              onClick={() => setStatusFilter('concluido')}
              className={`px-2.5 py-1 rounded-md text-xs font-medium transition cursor-pointer inline-flex items-center gap-1.5 ${
                statusFilter === 'concluido'
                  ? 'bg-white text-emerald-800 shadow-2xs'
                  : 'text-slate-600 hover:text-emerald-800'
              }`}
            >
              <Check className="w-3.5 h-3.5 text-emerald-600" />
              <span>Concluídos ({concluidos.length})</span>
            </button>

            <button
              type="button"
              onClick={() => setStatusFilter('todos')}
              className={`px-2.5 py-1 rounded-md text-xs font-medium transition cursor-pointer ${
                statusFilter === 'todos'
                  ? 'bg-white text-slate-900 shadow-2xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              Todos ({totalCount})
            </button>

            <button
              type="button"
              onClick={() => setStatusFilter('todas_pendentes')}
              className={`px-2.5 py-1 rounded-md text-xs font-medium transition cursor-pointer inline-flex items-center gap-1.5 ${
                statusFilter === 'todas_pendentes'
                  ? 'bg-white text-slate-900 shadow-2xs'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              <Clock className="w-3.5 h-3.5 text-slate-500" />
              <span>Todas pendências ({todasPendentes.length})</span>
            </button>
          </div>
        </div>

        {/* Records Table or Empty States */}
        {publicacaoItems.length === 0 ? (
          <div className="p-6">
            <EmptyState
              icon={<FileSpreadsheet className="w-6 h-6 text-emerald-700" />}
              title="Nenhuma planilha de Publicação carregada"
              description='Importe planilhas no padrão "Publicação - DD/MM" (ex: Publicação - 05/11.xlsx) para organizar as NLs por dia, monitorar a fila de Obedece e localizar PPs/OBs no SIGEF.'
              className="border-0 shadow-none"
              action={
                adminUser ? (
                  <div className="flex flex-wrap items-center justify-center gap-2">
                    <UiButton variant="primary" onClick={() => fileInputRef.current?.click()}>
                      <Upload className="w-4 h-4" />
                      <span>Carregar planilha de publicação</span>
                    </UiButton>
                    <UiButton variant="secondary" onClick={onNavigateToImportacoes}>
                      <span>Ir para Importações</span>
                      <ArrowRight className="w-4 h-4" />
                    </UiButton>
                  </div>
                ) : undefined
              }
            />
          </div>
        ) : filteredItems.length === 0 ? (
          <div className="p-6">
            <EmptyState
              icon={<AlertCircle className="w-6 h-6" />}
              title="Nenhum registro encontrado com os filtros aplicados"
              className="border-0 shadow-none"
              action={
                <UiButton
                  variant="secondary"
                  size="sm"
                  onClick={() => {
                    setSearchTerm('');
                    setStatusFilter('todos');
                    setSelectedDia('todos');
                  }}
                >
                  Limpar filtros de busca
                </UiButton>
              }
            />
          </div>
        ) : (
          <div className={DATA_TABLE_CLASSES.container}>
            <table className={DATA_TABLE_CLASSES.table}>
              <thead className={DATA_TABLE_CLASSES.thead}>
                <tr>
                  <th className={`${DATA_TABLE_CLASSES.th} text-center w-12`}>#</th>
                  <th className={`${DATA_TABLE_CLASSES.th} text-center`}>Dia</th>
                  <th className={DATA_TABLE_CLASSES.th}>Status</th>
                  <th className={DATA_TABLE_CLASSES.th}>NL (Publicação)</th>
                  <th className={DATA_TABLE_CLASSES.th}>Fornecedor / Favorecido</th>
                  <th className={DATA_TABLE_CLASSES.thRight}>Valor NL</th>
                  <th className={DATA_TABLE_CLASSES.th}>Fila Obedece</th>
                  <th className={DATA_TABLE_CLASSES.th}>PP emitida</th>
                  <th className={DATA_TABLE_CLASSES.th}>OB emitida</th>
                  <th className={DATA_TABLE_CLASSES.thRight}>Valor PP/OB</th>
                  <th className={`${DATA_TABLE_CLASSES.th} text-center`}>Situação</th>
                  <th className={DATA_TABLE_CLASSES.th}>Diagnóstico SIGEF</th>
                  <th className={`${DATA_TABLE_CLASSES.th} text-center w-28`}>Ações</th>
                </tr>
              </thead>
              <tbody className={DATA_TABLE_CLASSES.tbody}>
                {filteredItems.map((item, idx) => {
                  const isConcluido = item.status === 'concluido';
                  const isPendenteObedece = !isConcluido && !item.sumiuObedece;
                  const isAO = item.situacaoEquivalente?.includes('AO');

                  return (
                    <tr
                      key={item.id}
                      className={`${DATA_TABLE_CLASSES.tr} ${
                        isPendenteObedece ? 'bg-amber-50/40' : ''
                      }`}
                    >
                      <td className={`${DATA_TABLE_CLASSES.td} text-slate-500 font-mono text-xs text-center tabular-nums`}>
                        {idx + 1}
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.td} text-center whitespace-nowrap`}>
                        <Badge tone="slate">{item.diaPublicacao || 'Geral'}</Badge>
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.td} whitespace-nowrap`}>
                        {isConcluido ? (
                          <StatusDot tone="emerald" label="Feito" />
                        ) : isPendenteObedece ? (
                          <StatusDot tone="amber" label="A resolver" />
                        ) : (
                          <StatusDot tone="slate" label="Pendente" />
                        )}
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.td} font-mono text-xs font-medium text-slate-900 whitespace-nowrap`}>
                        {item.nlNumero}
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.td} max-w-xs`}>
                        <div className="font-medium text-slate-900 truncate" title={item.fornecedor}>
                          {item.fornecedor}
                        </div>
                        {(() => {
                          const c = item.cnpj || resolveCnpj(item.fornecedor, item.nlNumero);
                          return c ? (
                            <div className="text-xs text-slate-500 font-mono">
                              CNPJ: {c}
                            </div>
                          ) : null;
                        })()}
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.tdNum} whitespace-nowrap`}>
                        <div className="font-medium text-slate-900">
                          {formatBRL(item.valorNL)}
                        </div>
                        {item.valorPublicacao && Math.abs(item.valorPublicacao - item.valorNL) > 0.01 ? (
                          <div className="text-xs text-slate-500" title="Valor original do arquivo de publicação">
                            Pub: {formatBRL(item.valorPublicacao)}
                          </div>
                        ) : null}
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.td} whitespace-nowrap`}>
                        {!item.sumiuObedece ? (
                          <StatusDot
                            tone="amber"
                            label="Em fila Obedece"
                            title="A NL ainda consta na fila de Obedece e precisa ser liberada"
                          />
                        ) : (
                          <StatusDot tone="emerald" label="Saiu da fila" />
                        )}
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.td} font-mono text-xs text-slate-800 whitespace-nowrap`}>
                        {item.equivalentePP || <span className="text-slate-400">—</span>}
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.td} font-mono text-xs text-slate-800 whitespace-nowrap`}>
                        {item.equivalenteOB || <span className="text-slate-400">—</span>}
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.tdNum} whitespace-nowrap`}>
                        {item.valorEquivalente ? (
                          <div>
                            <span className="font-medium text-emerald-800">
                              {formatBRL(item.valorEquivalente)}
                            </span>
                            {item.percentualRetencao && item.percentualRetencao > 0 ? (
                              <div className="text-xs text-slate-500">
                                -{(item.percentualRetencao * 100).toFixed(1).replace('.', ',')}% trib.
                              </div>
                            ) : null}
                          </div>
                        ) : (
                          <span className="text-slate-400">—</span>
                        )}
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.td} text-center whitespace-nowrap`}>
                        {item.situacaoEquivalente ? (
                          <StatusDot
                            tone={isAO ? 'emerald' : 'slate'}
                            label={item.situacaoEquivalente}
                            title={isAO ? 'AO: Associada aos Ordenadores (Emitida no SIGEF)' : item.situacaoEquivalente}
                          />
                        ) : (
                          <span className="text-slate-400">—</span>
                        )}
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.td} max-w-sm text-xs text-slate-600 leading-relaxed`}>
                        {item.statusDetalhe}
                      </td>

                      <td className={`${DATA_TABLE_CLASSES.td} text-center whitespace-nowrap`}>
                        <UiButton
                          variant={isConcluido ? 'secondary' : 'primary'}
                          size="sm"
                          onClick={() => handleOpenManualModal(item)}
                          title="Vincular PP e OB manualmente para calcular e registrar padrão"
                        >
                          <Link2 className="w-3.5 h-3.5" />
                          <span>{isConcluido ? 'Editar' : 'Vincular'}</span>
                        </UiButton>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </SectionCard>

      {/* Modal de Vinculação Manual de PP e OB */}
      {manualModalItem && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/50 backdrop-blur-xs animate-in fade-in duration-150"
          role="dialog"
          aria-modal="true"
          aria-labelledby="modal-vincular-pp-ob-title"
        >
          <div className="bg-white rounded-xl shadow-xl border border-slate-200 w-full max-w-lg overflow-hidden flex flex-col max-h-[90vh]">
            {/* Light Modal Header */}
            <div className="px-5 py-4 bg-white border-b border-slate-200 flex items-center justify-between gap-3">
              <div className="flex items-center gap-3 min-w-0">
                <div className="w-9 h-9 rounded-lg bg-emerald-50 border border-emerald-200 flex items-center justify-center text-emerald-700 shrink-0">
                  <Link2 className="w-4 h-4" />
                </div>
                <div className="min-w-0">
                  <h3 id="modal-vincular-pp-ob-title" className="text-base font-semibold text-slate-900 truncate">
                    Vincular PP e OB manualmente
                  </h3>
                  <p className="text-xs text-slate-500">Regularização e registro de retenção</p>
                </div>
              </div>
              <button
                type="button"
                onClick={() => setManualModalItem(null)}
                aria-label="Fechar modal"
                className="p-1.5 text-slate-400 hover:text-slate-700 rounded-lg hover:bg-slate-100 transition cursor-pointer"
                title="Fechar"
              >
                <X className="w-5 h-5" />
              </button>
            </div>

            {/* Form */}
            <form onSubmit={handleSaveManualBinding} className="p-5 space-y-4 text-xs overflow-y-auto">
              {/* NL Selector */}
              <div className="bg-slate-50 p-3.5 rounded-xl border border-slate-200 space-y-2">
                <div className="flex items-center justify-between gap-2">
                  <span className="text-xs font-medium text-slate-700">Liquidação selecionada (NL)</span>
                  <span className="font-mono font-semibold text-slate-900 text-sm tabular-nums">
                    {formatBRL(parseCurrencyValue(manualValorNL) || manualModalItem.valorNL)}
                  </span>
                </div>
                <SuggestionInput
                  value={manualNL}
                  onChange={(val) => setManualNL(val)}
                  onSelect={handleSelectNlSuggestion}
                  suggestions={nlSuggestions}
                  placeholder="Digite o número da NL para buscar nas planilhas..."
                  helperText="Conforme você digita, o sistema sugere NLs das planilhas Obedece e Não Obedece e puxa a Fonte automaticamente."
                />
                <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600 pt-1">
                  <span className="font-medium text-slate-800 truncate max-w-[260px]" title={manualCredor || manualModalItem.fornecedor}>
                    {manualCredor || manualModalItem.fornecedor}
                  </span>
                  <span className="font-mono text-slate-500">
                    CNPJ: {manualCnpj || manualModalItem.cnpj || resolveCnpj(manualCredor || manualModalItem.fornecedor, manualNL || manualModalItem.nlNumero) || 'Não informado'}
                  </span>
                </div>
              </div>

              {/* Input Fields Grid */}
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div className="space-y-1">
                  <SuggestionInput
                    label="Número da PP"
                    required
                    value={manualPP}
                    onChange={(val) => setManualPP(val)}
                    onSelect={handleSelectPpSuggestion}
                    suggestions={ppSuggestions}
                    placeholder="Ex: 2026PP000123"
                    helperText="Selecione das PPs registradas ou digite uma nova para adicionar."
                  />
                </div>

                <div className="space-y-1">
                  <SuggestionInput
                    label="Número da OB"
                    value={manualOB}
                    onChange={(val) => setManualOB(val)}
                    onSelect={handleSelectObSuggestion}
                    suggestions={obSuggestions}
                    placeholder="Ex: 2026OB000456"
                    helperText="Selecione das OBs do app ou digite para cadastrar."
                  />
                </div>

                <div className="space-y-1">
                  <label className="text-xs font-medium text-slate-700 block">Situação no SIGEF</label>
                  <select
                    value={manualSituacao}
                    onChange={(e) => setManualSituacao(e.target.value as 'AO' | 'PPCB' | 'CB')}
                    className="w-full px-3 py-2 bg-white border border-slate-200 rounded-lg font-medium text-xs text-slate-800 focus:outline-none focus:border-emerald-600 focus:ring-2 focus:ring-emerald-600/30"
                  >
                    <option value="AO">AO (Associada aos Ordenadores / A Pagar)</option>
                    <option value="PPCB">PPCB (Paga Confirmada Banco)</option>
                    <option value="CB">CB (Confirmada Banco)</option>
                  </select>
                </div>

                <div className="space-y-1">
                  <div className="flex items-center justify-between gap-1">
                    <label className="text-xs font-medium text-slate-700">Fonte de recursos</label>
                    <div className="flex items-center gap-1">
                      <button
                        type="button"
                        onClick={() => {
                          setManualFonte('0.600');
                          setFonteAutoDetected(false);
                        }}
                        className={`px-2 py-0.5 rounded text-xs font-mono font-medium transition cursor-pointer ${
                          manualFonte.startsWith('0.600')
                            ? 'bg-sky-700 text-white'
                            : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                        }`}
                        title="Fonte Federal 0.600 (SUS / FNS)"
                      >
                        0.600
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setManualFonte('0.500');
                          setFonteAutoDetected(false);
                        }}
                        className={`px-2 py-0.5 rounded text-xs font-mono font-medium transition cursor-pointer ${
                          manualFonte.startsWith('0.500')
                            ? 'bg-emerald-700 text-white'
                            : 'bg-slate-100 text-slate-600 hover:bg-slate-200'
                        }`}
                        title="Fonte Estadual 0.500 (FES / Tesouro)"
                      >
                        0.500
                      </button>
                    </div>
                  </div>
                  <input
                    type="text"
                    value={manualFonte}
                    onChange={(e) => {
                      setManualFonte(e.target.value);
                      setFonteAutoDetected(false);
                    }}
                    placeholder="Ex: 0.600 ou 0.500"
                    className="w-full px-3 py-2 bg-white border border-slate-200 rounded-lg font-mono text-xs text-slate-800 focus:outline-none focus:border-emerald-600 focus:ring-2 focus:ring-emerald-600/30"
                  />
                  {fonteAutoDetected && (
                    <p className="text-xs text-emerald-700">Detectada automaticamente da planilha.</p>
                  )}
                </div>

                <div className="space-y-1">
                  <div className="flex items-center justify-between">
                    <label className="text-xs font-medium text-slate-700">Valor da parcela / NL (R$)</label>
                    <span className="text-xs text-slate-500">Rateio</span>
                  </div>
                  <input
                    type="text"
                    value={manualValorNL}
                    onChange={(e) => setManualValorNL(e.target.value)}
                    placeholder={String(manualModalItem.valorNL)}
                    className="w-full px-3 py-2 bg-white border border-slate-200 rounded-lg font-mono text-xs text-slate-900 focus:outline-none focus:border-emerald-600 focus:ring-2 focus:ring-emerald-600/30"
                  />
                </div>

                <div className="space-y-1">
                  <div className="flex items-center justify-between">
                    <label className="text-xs font-medium text-slate-700">Valor pago efetivo (R$)</label>
                    <span className="text-xs text-slate-500">Pós retenções</span>
                  </div>
                  <input
                    type="text"
                    value={manualValor}
                    onChange={(e) => setManualValor(e.target.value)}
                    placeholder={manualValorNL || String(manualModalItem.valorNL)}
                    className="w-full px-3 py-2 bg-white border border-slate-200 rounded-lg font-mono text-xs text-slate-900 focus:outline-none focus:border-emerald-600 focus:ring-2 focus:ring-emerald-600/30"
                  />
                </div>
              </div>

              <InlineAlert tipo="info" title="Divisão de recursos">
                Quando uma NF é paga com recursos federais (<strong>0.600</strong>) e estaduais (<strong>0.500</strong>), você pode ajustar o valor da parcela desta NL e a fonte correspondente para o cálculo correto.
              </InlineAlert>

              {/* Dynamic Retention Calculation */}
              {(() => {
                const rawValNL = parseCurrencyValue(manualValorNL);
                const parsedValNL = rawValNL > 0 ? rawValNL : manualModalItem.valorNL;
                const rawVal = parseCurrencyValue(manualValor);
                const parsedVal = rawVal > 0 ? rawVal : parsedValNL;
                const dif = parsedValNL - parsedVal;
                const retPct = dif > 0 && parsedValNL > 0 ? (dif / parsedValNL) * 100 : 0;

                if (dif > 0.01) {
                  return (
                    <InlineAlert
                      tipo="aviso"
                      title={`Retenção tributária calculada: ${formatBRL(dif)} (${retPct.toFixed(2).replace('.', ',')}%)`}
                    >
                      O sistema registrará esse percentual para o credor <strong>{manualModalItem.fornecedor}</strong> na Fonte <strong>{manualFonte}</strong>, salvando o parâmetro para associar automaticamente futuras liquidações semelhantes.
                    </InlineAlert>
                  );
                }

                return (
                  <div className="px-3.5 py-2.5 bg-slate-50 rounded-xl border border-slate-200 text-slate-600 text-xs">
                    Pagamento com valor integral ({formatBRL(parsedValNL)}) na Fonte <strong>{manualFonte || '—'}</strong>. Sem retenção de impostos.
                  </div>
                );
              })()}

              {/* Action Buttons */}
              <div className="pt-3 border-t border-slate-100 flex items-center justify-end gap-2">
                <UiButton variant="secondary" size="sm" onClick={() => setManualModalItem(null)}>
                  Cancelar
                </UiButton>
                <UiButton type="submit" variant="primary" size="sm">
                  <Check className="w-4 h-4" />
                  <span>Salvar e memorizar</span>
                </UiButton>
              </div>
            </form>
          </div>
        </div>
      )}
    </div>
  );
};
