import React, { useState, useMemo, useEffect, useRef } from 'react';
import {
  Upload,
  Download,
  Search,
  ArrowUpDown,
  Building,
  Calendar,
  Layers,
  CheckCircle2,
  Trash2,
  ArrowRight,
  Receipt,
  ChevronDown,
  ChevronRight,
  ChevronLeft,
  ChevronRight as ChevronRightIcon,
  ChevronsUpDown,
  Settings2,
  FileText,
  Filter,
  AlertTriangle,
  Clock,
} from 'lucide-react';
import { loadXlsx, loadJsPdf } from '../../utils/lazyLibs';
import {
  ActionMenuItem,
  Badge,
  DATA_TABLE_CLASSES,
  EmptyState,
  InlineAlert,
  KpiCard,
  PageHeader,
  SectionCard,
  SemanticTone,
  StatusDot,
  UiButton,
} from '../common/ui';
import {
  OrdemBancariaItem,
  parseListarOrdemBancariaMatrixAsync,
  isObFileName,
  extractOrdensBancariasFromFileData,
  isValidFonteRecursoCode,
} from '../../utils/ordemBancariaParser';
import { readSpreadsheetAsMatrix, formatBRL, parseCurrencyValue } from '../../utils/excelParser';
import {
  linkOrdensBancariasToBasePps,
  filterLinkedObsBySelector,
  LinkedOrdemBancariaItem,
  PAGAMENTOS_FONTE_SITUACAO_OPTIONS,
  PagamentosPorFonteSituacaoFiltro,
} from '../../utils/obPpStatus';
import { extractFileExtractionTimestamp } from '../../utils/sourceDateUtils';
import { computePagamentosPainelReconciliation } from '../../utils/pendenciasService';
import { PagamentosReconciliationModal } from '../PagamentosReconciliationModal';
import { FileData } from '../../types';
import { isAdmin } from '../../utils/authService';
import {
  getCategories,
  getSupplierOverrides,
  hasActiveInstitutionalCategory,
  isRepasseInstitucional,
  subscribeToCategories,
} from '../../utils/categoryService';
import {
  getInstitutionalGroupLabel,
  InstitutionalGroupFilter,
} from '../../utils/institutionalTransfersService';
import { normalizeCpfCnpj } from '../../utils/documentNormalization';
import {
  buildObDetalheLookup,
  formatNfsPreview,
  getObDetalheStore,
  lookupObDetalheForDocument,
  ObDetalheSigefStore,
  subscribeObDetalheStore,
} from '../../utils/obDetalheSigefService';

interface PagamentosPorFonteViewProps {
  files?: FileData[];
  ordensBancariasList?: OrdemBancariaItem[] | null;
  ordensBancariasFileName?: string;
  onUpdateOrdensBancariasList?: (list: OrdemBancariaItem[] | null, fileName?: string) => void;
  onOpenCompanyAudit?: (supplier: {
    name: string;
    cnpj: string;
    initialSituacaoFiltro?: PagamentosPorFonteSituacaoFiltro;
  }) => void;
  onOpenConsultaObs?: (filter: {
    cnpj?: string;
    supplierName?: string;
    fonte?: string;
  }) => void;
  onNavigateToImportacoes?: () => void;
  onOpenColumnMapModal?: (fileId: string) => void;
  onFileUpload?: (file: File) => void;
}

interface SupplierFonteRow {
  key: string;
  name: string;
  cnpj: string;
  isInstitutional: boolean;
  qtdOrdens: number;
  totalGeral: number;
  pagoNoMes: number;
  aguardandoPpValor: number;
  aguardandoPpCount: number;
  fontesValues: Record<string, number>;
  despesas: LinkedOrdemBancariaItem[];
}

interface FonteColorStyle {
  badgeBg: string;
  badgeBorder: string;
  badgeText: string;
  dot: string;
  headerBg: string;
  headerText: string;
}

const getFonteColorStyle = (fonte: string): FonteColorStyle => {
  const clean = (fonte || '').trim();
  let hash = 0;
  for (let i = 0; i < clean.length; i++) {
    hash = (hash * 31 + clean.charCodeAt(i)) & 0xffffffff;
  }
  const palettes: FonteColorStyle[] = [
    {
      badgeBg: 'bg-emerald-50',
      badgeBorder: 'border-emerald-200/90',
      badgeText: 'text-emerald-900',
      dot: 'bg-emerald-500',
      headerBg: 'bg-emerald-50/40',
      headerText: 'text-emerald-950',
    },
    {
      badgeBg: 'bg-blue-50',
      badgeBorder: 'border-blue-200/90',
      badgeText: 'text-blue-900',
      dot: 'bg-blue-500',
      headerBg: 'bg-blue-50/40',
      headerText: 'text-blue-950',
    },
    {
      badgeBg: 'bg-indigo-50',
      badgeBorder: 'border-indigo-200/90',
      badgeText: 'text-indigo-900',
      dot: 'bg-indigo-500',
      headerBg: 'bg-indigo-50/40',
      headerText: 'text-indigo-950',
    },
    {
      badgeBg: 'bg-purple-50',
      badgeBorder: 'border-purple-200/90',
      badgeText: 'text-purple-900',
      dot: 'bg-purple-500',
      headerBg: 'bg-purple-50/40',
      headerText: 'text-purple-950',
    },
    {
      badgeBg: 'bg-teal-50',
      badgeBorder: 'border-teal-200/90',
      badgeText: 'text-teal-900',
      dot: 'bg-teal-500',
      headerBg: 'bg-teal-50/40',
      headerText: 'text-teal-950',
    },
    {
      badgeBg: 'bg-amber-50',
      badgeBorder: 'border-amber-200/90',
      badgeText: 'text-amber-900',
      dot: 'bg-amber-500',
      headerBg: 'bg-amber-50/40',
      headerText: 'text-amber-950',
    },
    {
      badgeBg: 'bg-sky-50',
      badgeBorder: 'border-sky-200/90',
      badgeText: 'text-sky-900',
      dot: 'bg-sky-500',
      headerBg: 'bg-sky-50/40',
      headerText: 'text-sky-950',
    },
    {
      badgeBg: 'bg-rose-50',
      badgeBorder: 'border-rose-200/90',
      badgeText: 'text-rose-900',
      dot: 'bg-rose-500',
      headerBg: 'bg-rose-50/40',
      headerText: 'text-rose-950',
    },
  ];
  return palettes[Math.abs(hash) % palettes.length];
};

/**
 * Safely converts any value (number, string, currency string) into a finite positive number.
 */
function sanitizeNumericValue(val: unknown): number {
  if (val === null || val === undefined) return 0;
  if (typeof val === 'number') {
    return Number.isFinite(val) && !Number.isNaN(val) && val > 0 ? val : 0;
  }
  if (typeof val === 'string') {
    const trimmed = val.trim();
    if (!trimmed || trimmed === '-' || trimmed === '0' || trimmed === '0,00' || trimmed === 'R$ 0,00') {
      return 0;
    }
    const parsed = parseCurrencyValue(trimmed);
    if (typeof parsed === 'number' && Number.isFinite(parsed) && !Number.isNaN(parsed) && parsed > 0) {
      return parsed;
    }
    const cleaned = trimmed.replace(/[R$\s]/g, '').replace(/\./g, '').replace(',', '.');
    const direct = parseFloat(cleaned);
    if (typeof direct === 'number' && Number.isFinite(direct) && !Number.isNaN(direct) && direct > 0) {
      return direct;
    }
  }
  return 0;
}

export const PagamentosPorFonteView: React.FC<PagamentosPorFonteViewProps> = ({
  files = [],
  ordensBancariasList = [],
  ordensBancariasFileName = '',
  onUpdateOrdensBancariasList,
  onOpenCompanyAudit,
  onOpenConsultaObs,
  onNavigateToImportacoes,
  onOpenColumnMapModal,
  onFileUpload,
}) => {
  const [searchTerm, setSearchTerm] = useState('');
  const [selectedMes, setSelectedMes] = useState<string>('all');
  const [situacaoFiltro, setSituacaoFiltro] =
    useState<PagamentosPorFonteSituacaoFiltro>('pago_confirmado');
  const [groupFilter, setGroupFilter] = useState<InstitutionalGroupFilter>('all');
  const [catTick, setCatTick] = useState(0);
  const [sortField, setSortField] = useState<string>('pagoNoMes');
  const [sortOrder, setSortOrder] = useState<'asc' | 'desc'>('desc');
  const [isUploading, setIsUploading] = useState(false);
  const [expandedSuppliers, setExpandedSuppliers] = useState<Set<string>>(new Set());
  const [currentPage, setCurrentPage] = useState(1);
  const [pageSize, setPageSize] = useState(50);
  const [confirmClear, setConfirmClear] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [obDetalheStore, setObDetalheStore] = useState<ObDetalheSigefStore>(() => getObDetalheStore());

  useEffect(() => {
    setObDetalheStore(getObDetalheStore());
    const unsubCat = subscribeToCategories(() => setCatTick((t) => t + 1));
    const unsubObDet = subscribeObDetalheStore((next) => setObDetalheStore(next));
    return () => {
      unsubCat();
      unsubObDet();
    };
  }, []);

  const obDetalheLookup = useMemo(() => buildObDetalheLookup(obDetalheStore), [obDetalheStore]);

  const categories = useMemo(() => getCategories(), [catTick]);
  const categoryOverrides = useMemo(() => getSupplierOverrides(), [catTick]);
  const hasInstitutionalGroup = useMemo(
    () => hasActiveInstitutionalCategory(categories),
    [categories]
  );

  const userClearedRef = useRef(false);
  const autoHealedObRef = useRef<string | null>(null);

  const explicitObFile = useMemo(() => {
    if (!Array.isArray(files) || files.length === 0) return null;
    return (
      files.find(
        (f) =>
          f &&
          f.stage !== 'base_pps' &&
          (f.stage === 'ordem_bancaria' || (typeof f.fileName === 'string' && isObFileName(f.fileName)))
      ) || null
    );
  }, [files]);

  const hasValidFonteInCurrentList = useMemo(() => {
    if (!Array.isArray(ordensBancariasList) || ordensBancariasList.length === 0) return false;
    return ordensBancariasList.some((item) => {
      if (!item) return false;
      const f = String(item.fonteRecurso ?? '').trim();
      const upper = f.toUpperCase();
      if (
        !f ||
        upper === 'OUTRAS' ||
        upper === 'FONTE NÃO IDENTIFICADA' ||
        upper === 'FONTE NAO IDENTIFICADA'
      ) {
        return false;
      }
      return isValidFonteRecursoCode(f);
    });
  }, [ordensBancariasList]);

  useEffect(() => {
    userClearedRef.current = false;
  }, [explicitObFile]);

  useEffect(() => {
    if (userClearedRef.current || !explicitObFile || !onUpdateOrdensBancariasList) return;
    if (Array.isArray(ordensBancariasList) && ordensBancariasList.length > 0 && hasValidFonteInCurrentList) {
      return;
    }
    const healKey = `${explicitObFile.id}_${explicitObFile.rows?.length || 0}`;
    if (autoHealedObRef.current === healKey) return;

    const extracted = extractOrdensBancariasFromFileData(explicitObFile);
    if (extracted.length > 0 && extracted.some((it) => isValidFonteRecursoCode(it.fonteRecurso))) {
      autoHealedObRef.current = healKey;
      onUpdateOrdensBancariasList(extracted, explicitObFile.fileName);
    }
  }, [explicitObFile, ordensBancariasList, hasValidFonteInCurrentList, onUpdateOrdensBancariasList]);

  // Consolidated items: direct, fast, linear reading of ordensBancariasList (prioritizing explicit OB file if current list lacks valid fontes)
  const items = useMemo<OrdemBancariaItem[]>(() => {
    let rawList: unknown[] = [];

    if (
      explicitObFile &&
      (!Array.isArray(ordensBancariasList) ||
        ordensBancariasList.length === 0 ||
        !hasValidFonteInCurrentList)
    ) {
      rawList = extractOrdensBancariasFromFileData(explicitObFile);
    } else if (Array.isArray(ordensBancariasList) && ordensBancariasList.length > 0) {
      rawList = ordensBancariasList;
    } else if (Array.isArray(files) && files.length > 0) {
      const obFile = files.find(
        (f) =>
          f &&
          f.stage !== 'base_pps' &&
          (f.stage === 'ordem_bancaria' ||
            (typeof f.fileName === 'string' && isObFileName(f.fileName)) ||
            Boolean(f.detectedObCol && f.detectedFonteCol))
      );
      if (obFile) {
        rawList = extractOrdensBancariasFromFileData(obFile);
      }
    }

    if (!Array.isArray(rawList) || rawList.length === 0) {
      return [];
    }

    const validated: OrdemBancariaItem[] = [];
    for (let i = 0; i < rawList.length; i++) {
      const entry = rawList[i];
      if (!entry || typeof entry !== 'object') continue;

      const raw = entry as Record<string, unknown>;
      const rawVal = raw.valor ?? raw.Valor ?? raw.VALOR ?? raw.vlr ?? raw.valorPago;
      const valor = sanitizeNumericValue(rawVal);
      if (valor <= 0) continue;

      const rawOb = raw.ob ?? '';
      const cleanOb = String(rawOb).trim().toUpperCase().replace(/[\s\.\-\/]/g, '');
      const rawName = String(raw.favorecidoName ?? raw.favorecidoRaw ?? '').trim();
      const upperName = rawName.toUpperCase();

      // FILTRO RIGOROSO PARA BARRAR LINHAS TOTALIZADORAS
      if (!cleanOb || cleanOb === '-' || cleanOb === '0') continue;
      if (cleanOb.includes('TOTAL') || cleanOb.includes('RESUMO') || cleanOb.includes('SUBTOTAL')) continue;
      if (upperName.includes('TOTAL') || upperName.includes('RESUMO') || upperName.includes('SUBTOTAL')) continue;

      const favorecidoName = rawName || 'NÃO INFORMADO';
      const favorecidoCnpj = String(raw.favorecidoCnpj ?? '').trim() || 'N/I';

      const rawFonteStr = String(raw.fonteRecurso ?? '').trim();
      const fonteRecurso = isValidFonteRecursoCode(rawFonteStr)
        ? rawFonteStr
        : 'Fonte Não Identificada';
      const mesAnoKey = String(raw.mesAnoKey ?? '').trim();
      const mesAnoLabel = String(raw.mesAnoLabel ?? '').trim() || 'Sem Data';

      validated.push({
        id: String(raw.id || `ob_${cleanOb}_${i}`),
        ob: cleanOb,
        dataReferencia: String(raw.dataReferencia ?? ''),
        dataIso: typeof raw.dataIso === 'string' ? raw.dataIso : undefined,
        mesAnoKey,
        mesAnoLabel,
        valor,
        situacao: String(raw.situacao ?? ''),
        pp: String(raw.pp ?? '').trim(),
        fonteRecurso,
        favorecidoRaw: String(raw.favorecidoRaw ?? ''),
        favorecidoCnpj,
        favorecidoName,
        linhaOrigem: typeof raw.linhaOrigem === 'number' ? raw.linhaOrigem : i + 1,
      });
    }

    return validated;
  }, [ordensBancariasList, files, explicitObFile, hasValidFonteInCurrentList]);

  // Handle direct file upload in this view
  const handleFileUpload = async (e: React.ChangeEvent<HTMLInputElement>) => {
    const file = e.target.files?.[0];
    if (!file) return;

    try {
      setIsUploading(true);
      setErrorMessage(null);
      const matrix = await readSpreadsheetAsMatrix(file);
      const parsed = await parseListarOrdemBancariaMatrixAsync(matrix);

      if (parsed.length === 0) {
        setErrorMessage(
          'Nenhum registro de Ordem Bancária conclusivo foi identificado no arquivo. Certifique-se de carregar a planilha "Listar Ordem Bancária" exportada do SIGEF.'
        );
        return;
      }

      if (onUpdateOrdensBancariasList) {
        onUpdateOrdensBancariasList(parsed, file.name);
      }

      if (onFileUpload) {
        onFileUpload(file);
      }
    } catch (err: any) {
      setErrorMessage('Erro ao processar planilha: ' + (err?.message || 'Arquivo corrompido ou formato inválido.'));
    } finally {
      setIsUploading(false);
      e.target.value = '';
    }
  };

  // Find active FileData for OB report if available in files
  const activeObFile = useMemo(() => {
    if (!Array.isArray(files) || files.length === 0) return null;
    if (ordensBancariasFileName) {
      const match = files.find((f) => f.fileName === ordensBancariasFileName);
      if (match) return match;
    }
    return (
      files.find(
        (f) =>
          f.stage === 'ordem_bancaria' ||
          isObFileName(f.fileName) ||
          Boolean(f.detectedObCol && f.detectedFonteCol)
      ) || null
    );
  }, [files, ordensBancariasFileName]);

  // Vincula cada linha de OB à situação real da sua PP na Base de PPs mais recente (autorizada).
  // Cada linha é uma PP com seu próprio valor; nenhuma linha é descartada por número de OB repetido.
  const linkedResult = useMemo(() => {
    return linkOrdensBancariasToBasePps(items, files);
  }, [items, files]);

  const [showReconciliationModal, setShowReconciliationModal] = useState(false);

  const painelReconciliation = useMemo(
    () =>
      computePagamentosPainelReconciliation(files, items, new Date(), {
        groupFilter: hasInstitutionalGroup ? groupFilter : 'all',
        categories,
        overrides: categoryOverrides,
      }),
    [files, items, groupFilter, hasInstitutionalGroup, categories, categoryOverrides]
  );

  // Itens filtrados pelo seletor "Situação das PPs" (C, PPRJ, REPP, RENE, REE ficam sempre fora)
  const activeLinkedItems = useMemo(() => {
    return filterLinkedObsBySelector(linkedResult.items, situacaoFiltro);
  }, [linkedResult.items, situacaoFiltro]);

  const selectedSituacaoOption = useMemo(() => {
    return (
      PAGAMENTOS_FONTE_SITUACAO_OPTIONS.find((o) => o.value === situacaoFiltro) ||
      PAGAMENTOS_FONTE_SITUACAO_OPTIONS[0]
    );
  }, [situacaoFiltro]);

  const obFileDateDisplay = useMemo(() => {
    if (!activeObFile) return '';
    return extractFileExtractionTimestamp(activeObFile)?.displayShort || '';
  }, [activeObFile]);

  // Distinct list of Available Fontes de Recurso (respeitando o seletor de situação)
  const availableFontes = useMemo(() => {
    const fontesSet = new Set<string>();
    activeLinkedItems.forEach((it) => {
      const f = (it.fonteRecurso || '').trim();
      if (f && f !== '-' && f !== '0') fontesSet.add(f);
    });
    return Array.from(fontesSet).sort();
  }, [activeLinkedItems]);

  // Distinct list of Months (mantém todos os meses disponíveis na planilha de OBs)
  const availableMonths = useMemo(() => {
    const map = new Map<string, string>();
    linkedResult.items.forEach((it) => {
      if (it.mesAnoKey && it.mesAnoLabel) {
        map.set(it.mesAnoKey, it.mesAnoLabel);
      }
    });
    return Array.from(map.entries())
      .map(([key, label]) => ({ key, label }))
      .sort((a, b) => b.key.localeCompare(a.key));
  }, [linkedResult.items]);

  // Active Month Label for headers
  const activeMonthLabel = useMemo(() => {
    if (selectedMes === 'all') return 'Todos os Meses';
    const found = availableMonths.find((m) => m.key === selectedMes);
    return found ? found.label : selectedMes;
  }, [selectedMes, availableMonths]);

  // Contagens e valores auxiliares para o período selecionado (Rejeitadas RJ e OBs sem vínculo)
  const periodNotices = useMemo(() => {
    const query = searchTerm.toLowerCase().trim();
    const cleanQuery = query.replace(/\D/g, '');
    let rejeitadasCount = 0;
    let rejeitadasValue = 0;
    let semVinculoCount = 0;
    let semVinculoValue = 0;

    for (let i = 0; i < linkedResult.items.length; i++) {
      const it = linkedResult.items[i];
      if (selectedMes !== 'all' && it.mesAnoKey !== selectedMes) continue;
      if (query) {
        const cleanCnpj = (it.favorecidoCnpj || '').replace(/\D/g, '');
        const matchesSearch =
          (it.favorecidoName || '').toLowerCase().includes(query) ||
          (it.favorecidoCnpj || '').toLowerCase().includes(query) ||
          (cleanQuery.length >= 3 && cleanCnpj.includes(cleanQuery));
        if (!matchesSearch) continue;
      }

      if (it.grupoSituacaoPp === 'problema_banco') {
        rejeitadasCount += 1;
        rejeitadasValue += it.valor;
      } else if (it.grupoSituacaoPp === 'sem_vinculo') {
        semVinculoCount += 1;
        semVinculoValue += it.valor;
      }
    }

    return {
      rejeitadasCount,
      rejeitadasValue,
      semVinculoCount,
      semVinculoValue,
    };
  }, [linkedResult.items, selectedMes, searchTerm]);

  // Aggregated Supplier rows: single fast O(N) pass respeitando situacaoFiltro e distinguindo UG/CNPJ/CPF
  const supplierRows = useMemo<SupplierFonteRow[]>(() => {
    if (activeLinkedItems.length === 0) return [];

    const map = new Map<string, SupplierFonteRow>();

    for (let i = 0; i < activeLinkedItems.length; i++) {
      const it = activeLinkedItems[i];
      const parsedDoc = normalizeCpfCnpj(it.favorecidoCnpj);
      const rawName = it.favorecidoName.trim().toUpperCase();

      const key =
        parsedDoc.type === 'ug'
          ? `UG::${parsedDoc.digits}`
          : parsedDoc.type === 'cnpj' || parsedDoc.type === 'cpf'
          ? parsedDoc.digits
          : rawName || it.ob || String(i);

      let row = map.get(key);
      if (!row) {
        const displayCnpj =
          parsedDoc.formatted ||
          (it.favorecidoCnpj !== 'N/I' ? it.favorecidoCnpj : 'N/I');
        row = {
          key,
          name: it.favorecidoName,
          cnpj: displayCnpj,
          isInstitutional:
            hasInstitutionalGroup &&
            isRepasseInstitucional(
              { name: it.favorecidoName, cnpj: displayCnpj },
              categories,
              categoryOverrides
            ),
          qtdOrdens: 0,
          totalGeral: 0,
          pagoNoMes: 0,
          aguardandoPpValor: 0,
          aguardandoPpCount: 0,
          fontesValues: {},
          despesas: [],
        };
        map.set(key, row);
      } else {
        if ((!row.cnpj || row.cnpj === 'N/I') && it.favorecidoCnpj && it.favorecidoCnpj !== 'N/I') {
          row.cnpj = parsedDoc.formatted || it.favorecidoCnpj;
          if (!row.isInstitutional && hasInstitutionalGroup) {
            row.isInstitutional = isRepasseInstitucional(
              { name: row.name, cnpj: row.cnpj },
              categories,
              categoryOverrides
            );
          }
        }
        if ((row.name === 'NÃO INFORMADO' || row.name.length < 5) && it.favorecidoName && it.favorecidoName.length >= 5) {
          row.name = it.favorecidoName;
        }
      }

      const f = it.fonteRecurso || 'Fonte Não Identificada';
      const belongsToSelectedMonth = selectedMes === 'all' || it.mesAnoKey === selectedMes;

      row.totalGeral += it.valor;

      if (belongsToSelectedMonth) {
        row.pagoNoMes += it.valor;
        row.qtdOrdens += 1;
        if (it.grupoSituacaoPp === 'pago_aguardando_pp') {
          row.aguardandoPpValor += it.valor;
          row.aguardandoPpCount += 1;
        }
        row.fontesValues[f] = (row.fontesValues[f] || 0) + it.valor;
        row.despesas.push(it);
      }
    }

    return Array.from(map.values());
  }, [activeLinkedItems, selectedMes, hasInstitutionalGroup, categories, categoryOverrides]);

  // Favorecidos ativos no período + busca (antes do filtro de grupo, para manter KPIs de separação precisos)
  const periodScopedSuppliers = useMemo(() => {
    const query = searchTerm.toLowerCase().trim();
    const cleanQuery = query.replace(/\D/g, '');

    return supplierRows.filter((s) => {
      if (s.pagoNoMes <= 0 && selectedMes !== 'all') return false;
      if (!query) return true;

      const cleanCnpj = s.cnpj.replace(/\D/g, '');
      if (
        s.name.toLowerCase().includes(query) ||
        s.cnpj.toLowerCase().includes(query) ||
        (cleanQuery.length >= 3 && cleanCnpj.includes(cleanQuery))
      ) {
        return true;
      }

      // Também busca por OB, PP, Processo SEI, NF, Contrato, ARP ou Descrição no detalhamento SIGEF
      return s.despesas.some((d) => {
        if (d.ob.toLowerCase().includes(query) || (d.pp && d.pp.toLowerCase().includes(query))) {
          return true;
        }
        const det = lookupObDetalheForDocument(obDetalheLookup, { ob: d.ob, pp: d.pp });
        if (!det) return false;
        const hay = [
          det.processoSei,
          det.nfs,
          det.contrato,
          det.arp,
          det.descricao,
          det.motivoCancelamento,
        ]
          .join(' ')
          .toLowerCase();
        return hay.includes(query);
      });
    });
  }, [supplierRows, searchTerm, selectedMes, obDetalheLookup]);

  // Filter suppliers by selected group and sort
  const filteredSuppliers = useMemo(() => {
    const list = periodScopedSuppliers.filter((s) => {
      if (!hasInstitutionalGroup || groupFilter === 'all') return true;
      return groupFilter === 'repasses' ? s.isInstitutional : !s.isInstitutional;
    });

    // Sorting
    list.sort((a, b) => {
      let valA = 0;
      let valB = 0;

      if (sortField === 'name') {
        const comp = a.name.localeCompare(b.name);
        return sortOrder === 'asc' ? comp : -comp;
      } else if (sortField === 'cnpj') {
        const comp = a.cnpj.localeCompare(b.cnpj);
        return sortOrder === 'asc' ? comp : -comp;
      } else if (sortField === 'qtdOrdens') {
        valA = a.qtdOrdens;
        valB = b.qtdOrdens;
      } else {
        valA = a.pagoNoMes;
        valB = b.pagoNoMes;
      }

      if (valA < valB) return sortOrder === 'asc' ? -1 : 1;
      if (valA > valB) return sortOrder === 'asc' ? 1 : -1;
      return 0;
    });

    return list;
  }, [periodScopedSuppliers, hasInstitutionalGroup, groupFilter, sortField, sortOrder]);

  // Totals for table footer, KPI cards, and full breakdown of ALL Fonte de Recursos
  const columnTotals = useMemo(() => {
    let totalPagoNoMes = 0;
    let totalGeral = 0;
    let totalOrdens = 0;
    let aguardandoPpNoMesValue = 0;
    let aguardandoPpNoMesCount = 0;
    let fornecedoresAtendidosCount = 0;
    let repassesPagoNoMes = 0;
    let repassesOrgaosCount = 0;
    let totalScopedPagoNoMes = 0;
    const fonteTotalsMap = new Map<string, { fonte: string; total: number; qtdOrdens: number }>();

    for (let i = 0; i < periodScopedSuppliers.length; i++) {
      const s = periodScopedSuppliers[i];
      totalScopedPagoNoMes += s.pagoNoMes;
      if (s.isInstitutional) {
        repassesPagoNoMes += s.pagoNoMes;
        repassesOrgaosCount += 1;
      } else {
        fornecedoresAtendidosCount += 1;
      }
    }

    for (let i = 0; i < filteredSuppliers.length; i++) {
      const s = filteredSuppliers[i];
      totalPagoNoMes += s.pagoNoMes;
      totalGeral += s.totalGeral;
      totalOrdens += s.qtdOrdens;
      aguardandoPpNoMesValue += s.aguardandoPpValor;
      aguardandoPpNoMesCount += s.aguardandoPpCount;
      for (const d of s.despesas) {
        const fKey = d.fonteRecurso || 'Fonte Não Identificada';
        const cur = fonteTotalsMap.get(fKey) || { fonte: fKey, total: 0, qtdOrdens: 0 };
        cur.total += d.valor;
        cur.qtdOrdens += 1;
        fonteTotalsMap.set(fKey, cur);
      }
    }

    const fonteBreakdown = Array.from(fonteTotalsMap.values()).sort((a, b) => b.total - a.total);
    const repassesPct =
      totalScopedPagoNoMes > 0 ? (repassesPagoNoMes / totalScopedPagoNoMes) * 100 : 0;

    return {
      totalPagoNoMes,
      totalGeral,
      totalOrdens,
      aguardandoPpNoMesValue,
      aguardandoPpNoMesCount,
      fornecedoresCount: filteredSuppliers.length,
      fornecedoresAtendidosCount,
      repassesPagoNoMes,
      repassesOrgaosCount,
      repassesPct,
      fonteBreakdown,
    };
  }, [filteredSuppliers, periodScopedSuppliers]);

  // Pagination
  const totalPages = pageSize === 0 ? 1 : Math.ceil(filteredSuppliers.length / pageSize) || 1;
  const paginatedSuppliers = useMemo(() => {
    if (pageSize === 0) return filteredSuppliers;
    const start = (currentPage - 1) * pageSize;
    return filteredSuppliers.slice(start, start + pageSize);
  }, [filteredSuppliers, currentPage, pageSize]);

  // Toggle supplier expansion (Master-Detail)
  const toggleSupplierExpand = (key: string) => {
    setExpandedSuppliers((prev) => {
      const next = new Set(prev);
      if (next.has(key)) {
        next.delete(key);
      } else {
        next.add(key);
      }
      return next;
    });
  };

  // Expand or collapse all
  const handleToggleExpandAll = () => {
    if (expandedSuppliers.size >= filteredSuppliers.length && filteredSuppliers.length > 0) {
      setExpandedSuppliers(new Set());
    } else {
      setExpandedSuppliers(new Set(filteredSuppliers.map((s) => s.key)));
    }
  };

  // Toggle sort order
  const handleSort = (field: string) => {
    if (sortField === field) {
      setSortOrder(sortOrder === 'asc' ? 'desc' : 'asc');
    } else {
      setSortField(field);
      setSortOrder('desc');
    }
    setCurrentPage(1);
  };

  // Export to Excel: inclui opção selecionada + datas da Base de PPs e do relatório de OBs
  const handleExportExcel = async () => {
    if (filteredSuppliers.length === 0) return;

    const XLSX = await loadXlsx();
    const wb = XLSX.utils.book_new();

    // Sheet 1: Metadados e resumo do filtro aplicado
    const metaRows = [
      { Campo: 'Situação das PPs selecionada', Valor: selectedSituacaoOption.label },
      {
        Campo: 'Grupo selecionado',
        Valor: getInstitutionalGroupLabel(hasInstitutionalGroup ? groupFilter : 'all'),
      },
      { Campo: 'Período selecionado', Valor: activeMonthLabel },
      {
        Campo: 'Base de PPs utilizada',
        Valor: linkedResult.hasBasePps
          ? `${linkedResult.basePpsFileName || 'Base de PPs'}${
              linkedResult.basePpsExtractedDisplay ? ` (${linkedResult.basePpsExtractedDisplay})` : ''
            }`
          : 'Nenhuma Base de PPs carregada',
      },
      {
        Campo: 'Relatório de Ordens Bancárias',
        Valor: `${ordensBancariasFileName || activeObFile?.fileName || 'OBs - sigef - Principal'}${
          obFileDateDisplay ? ` (${obFileDateDisplay})` : ''
        }`,
      },
      { Campo: 'Fornecedores no filtro', Valor: filteredSuppliers.length },
      { Campo: 'Total de PPs/OBs no filtro', Valor: columnTotals.totalOrdens },
      { Campo: 'Total no período (R$)', Valor: columnTotals.totalPagoNoMes },
      {
        Campo: 'Inclui aguardando confirmação (PPNC/CBNC) (R$)',
        Valor: columnTotals.aguardandoPpNoMesValue,
      },
      {
        Campo: 'Rejeitadas pelo banco (RJ) no período',
        Valor: `${periodNotices.rejeitadasCount} PPs — ${formatBRL(periodNotices.rejeitadasValue)}`,
      },
      {
        Campo: 'OBs sem PP na Base de PPs no período',
        Valor: `${periodNotices.semVinculoCount} OBs — ${formatBRL(periodNotices.semVinculoValue)}`,
      },
    ];
    const wsMeta = XLSX.utils.json_to_sheet(metaRows);
    XLSX.utils.book_append_sheet(wb, wsMeta, 'Resumo e Filtros');

    // Sheet 2: Main Supplier summary with Fonte breakdown (respeitando situacaoFiltro)
    const matrixRows = filteredSuppliers.map((s, idx) => {
      const row: any = {
        '#': idx + 1,
        'Fornecedor / Favorecido': s.name,
        'CNPJ / CPF': s.cnpj,
        'Qtd de PPs/OBs': s.qtdOrdens,
        'Fontes Utilizadas': Object.keys(s.fontesValues).join(', '),
      };

      availableFontes.forEach((fonte) => {
        row[`Fonte ${fonte} (R$)`] = s.fontesValues[fonte] || 0;
      });

      row[`Total (${activeMonthLabel})`] = s.pagoNoMes;
      return row;
    });

    const wsMatrix = XLSX.utils.json_to_sheet(matrixRows);
    XLSX.utils.book_append_sheet(wb, wsMatrix, 'Fornecedores por Fonte');

    // Sheet 3: Detailed expenses (com situação real da PP vinda da Base de PPs)
    const detailRows: any[] = [];
    filteredSuppliers.forEach((s) => {
      s.despesas.forEach((d) => {
        const det = lookupObDetalheForDocument(obDetalheLookup, { ob: d.ob, pp: d.pp });
        detailRows.push({
          'Fornecedor': s.name,
          'CNPJ': s.cnpj,
          'Ordem Bancária (OB)': d.ob,
          'PP': d.pp || '',
          'Data': d.dataReferencia || '',
          'Mês': d.mesAnoLabel || '',
          'Fonte de Recursos': d.fonteRecurso || '',
          'Situação PP': d.situacaoPp || 'Sem vínculo',
          'Descrição Situação PP': d.situacaoPpDescricao || '',
          'Processo SEI': det?.processoSei || '',
          'NFs': det?.nfs || '',
          'Contrato': det?.contrato || '',
          'ARP': det?.arp || '',
          'Recursos Federais': det?.recursosFederais || '',
          'Situação OB (SIGEF)': det?.situacaoOb ? `${det.situacaoOb} — ${det.situacaoObTexto}` : '',
          'Descrição / Objeto': det?.descricao || '',
          'Valor (R$)': d.valor,
        });
      });
    });

    if (detailRows.length > 0) {
      const wsDetails = XLSX.utils.json_to_sheet(detailRows);
      XLSX.utils.book_append_sheet(wb, wsDetails, 'Detalhamento de Despesas');
    }

    XLSX.writeFile(wb, `Pagamentos_Fornecedores_Por_Fonte_${new Date().toISOString().slice(0, 10)}.xlsx`);
  };

  // Export structured, clear and objective PDF report for searched suppliers
  const handleExportSupplierPdf = async (specificSuppliers?: SupplierFonteRow[]) => {
    const targetList = specificSuppliers && specificSuppliers.length > 0 ? specificSuppliers : filteredSuppliers;
    if (targetList.length === 0) return;

    const { jsPDF, autoTable } = await loadJsPdf();
    const doc = new jsPDF({ orientation: 'portrait', unit: 'mm', format: 'a4' });
    const pageWidth = doc.internal.pageSize.getWidth();
    const margin = 14;
    const contentWidth = pageWidth - margin * 2;
    const nowStr = new Date().toLocaleString('pt-BR', {
      day: '2-digit',
      month: '2-digit',
      year: 'numeric',
      hour: '2-digit',
      minute: '2-digit',
    });
    const periodLabel = selectedMes === 'all' ? 'Todos os Meses (Acumulado)' : activeMonthLabel;
    const basePpsDateLabel = linkedResult.hasBasePps
      ? linkedResult.basePpsExtractedDisplay || linkedResult.basePpsFileName || 'carregada'
      : 'não carregada';
    const obDateLabel = obFileDateDisplay || ordensBancariasFileName || 'OBs - sigef';

    const drawHeader = (isFirst: boolean) => {
      doc.setFillColor(6, 29, 21);
      doc.rect(0, 0, pageWidth, 32, 'F');
      doc.setFillColor(16, 185, 129);
      doc.rect(0, 32, pageWidth, 1.2, 'F');

      doc.setTextColor(110, 231, 183);
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(7.5);
      doc.text('FUNDO ESTADUAL DE SAÚDE • SESAP / RN', margin, 8.5);

      doc.setTextColor(255, 255, 255);
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(13.5);
      doc.text('RELATÓRIO DE PAGAMENTOS POR FONTE — FORNECEDOR', margin, 15.5);

      doc.setTextColor(209, 250, 229);
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7.6);
      const groupText = hasInstitutionalGroup
        ? `  |  Grupo: ${getInstitutionalGroupLabel(groupFilter)}`
        : '';
      const subtitleText = `Período: ${periodLabel}  |  Situação: ${selectedSituacaoOption.label}${groupText}  |  Emissão: ${nowStr}${
        isFirst && !specificSuppliers && searchTerm.trim() ? `  |  Pesquisa: "${searchTerm.trim()}"` : ''
      }`;
      doc.text(subtitleText, margin, 22);
      doc.text(
        `Base de PPs: ${basePpsDateLabel}  |  Relatório de OBs: ${obDateLabel}`,
        margin,
        28
      );
    };

    targetList.forEach((supplier, supIdx) => {
      if (supIdx > 0) {
        doc.addPage();
      }
      drawHeader(supIdx === 0);

      let y = 38;

      // Bloco de Identificação do Fornecedor
      doc.setFillColor(248, 250, 252);
      doc.setDrawColor(203, 213, 225);
      doc.roundedRect(margin, y, contentWidth, 21, 2, 2, 'FD');

      doc.setFont('helvetica', 'bold');
      doc.setFontSize(7);
      doc.setTextColor(100, 116, 139);
      doc.text('FORNECEDOR / FAVORECIDO', margin + 4, y + 5.5);

      doc.setFont('helvetica', 'bold');
      doc.setFontSize(10.5);
      doc.setTextColor(15, 23, 42);
      const truncatedName = doc.splitTextToSize(supplier.name || 'NÃO INFORMADO', contentWidth - 8)[0];
      doc.text(truncatedName, margin + 4, y + 11.5);

      const fontesList = Object.keys(supplier.fontesValues);
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(8);
      doc.setTextColor(51, 65, 85);
      doc.text(
        `CNPJ / CPF: ${supplier.cnpj || 'N/I'}   •   Ordens Bancárias: ${supplier.qtdOrdens}   •   Fontes de Recursos: ${fontesList.length}`,
        margin + 4,
        y + 17.5
      );

      y += 25.5;

      // 4 KPI Cards objetivos
      const kpiGap = 3;
      const kpiW = (contentWidth - kpiGap * 3) / 4;
      const kpiH = 16.5;
      const kpis = [
        {
          label: selectedMes === 'all' ? 'TOTAL PAGO (ACUMULADO)' : 'PAGO NO PERÍODO',
          value: formatBRL(supplier.pagoNoMes),
          bg: [236, 253, 245] as [number, number, number],
          border: [167, 243, 208] as [number, number, number],
          text: [6, 95, 70] as [number, number, number],
        },
        {
          label: 'TOTAL GERAL ACUMULADO',
          value: formatBRL(supplier.totalGeral),
          bg: [248, 250, 252] as [number, number, number],
          border: [226, 232, 240] as [number, number, number],
          text: [15, 23, 42] as [number, number, number],
        },
        {
          label: 'ORDENS BANCÁRIAS',
          value: `${supplier.qtdOrdens} ${supplier.qtdOrdens === 1 ? 'ordem' : 'ordens'}`,
          bg: [239, 246, 255] as [number, number, number],
          border: [191, 219, 254] as [number, number, number],
          text: [30, 64, 175] as [number, number, number],
        },
        {
          label: 'FONTES UTILIZADAS',
          value: `${fontesList.length} ${fontesList.length === 1 ? 'fonte' : 'fontes'}`,
          bg: [240, 253, 250] as [number, number, number],
          border: [153, 246, 228] as [number, number, number],
          text: [17, 94, 89] as [number, number, number],
        },
      ];

      kpis.forEach((k, idx) => {
        const kx = margin + idx * (kpiW + kpiGap);
        doc.setFillColor(...k.bg);
        doc.setDrawColor(...k.border);
        doc.roundedRect(kx, y, kpiW, kpiH, 1.8, 1.8, 'FD');
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(6.2);
        doc.setTextColor(100, 116, 139);
        doc.text(k.label, kx + 3, y + 5.2);
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(9.5);
        doc.setTextColor(...k.text);
        doc.text(k.value, kx + 3, y + 12.2);
      });

      y += kpiH + 6;

      // SEÇÃO 1: Divisão por Fonte de Recursos (todos os números completos)
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(9.5);
      doc.setTextColor(6, 78, 59);
      doc.text('1. DIVISÃO DE PAGAMENTOS POR FONTE DE RECURSOS', margin, y);
      y += 2.5;

      const fonteCountMap = new Map<string, number>();
      supplier.despesas.forEach((d) => {
        const fk = d.fonteRecurso || 'Fonte Não Identificada';
        fonteCountMap.set(fk, (fonteCountMap.get(fk) || 0) + 1);
      });

      const fonteEntries = Object.entries(supplier.fontesValues).sort((a, b) => b[1] - a[1]);
      const fonteTableBody = fonteEntries.map(([fonte, val], idx) => {
        const pct = supplier.pagoNoMes > 0 ? ((val / supplier.pagoNoMes) * 100).toFixed(1).replace('.', ',') : '0,0';
        return [
          String(idx + 1),
          fonte,
          String(fonteCountMap.get(fonte) || 0),
          `${pct}%`,
          formatBRL(val),
        ];
      });

      autoTable(doc, {
        startY: y,
        margin: { left: margin, right: margin },
        head: [['#', 'Número da Fonte de Recursos', 'Qtd. OBs', 'Participação', 'Valor Pago (R$)']],
        body: fonteTableBody,
        foot: [['', 'SUBTOTAL POR FONTES', String(supplier.qtdOrdens), '100,0%', formatBRL(supplier.pagoNoMes)]],
        theme: 'grid',
        styles: { font: 'helvetica', fontSize: 8, cellPadding: 2.3, textColor: [30, 41, 59] },
        headStyles: { fillColor: [6, 78, 59], textColor: 255, fontStyle: 'bold', fontSize: 7.5 },
        footStyles: { fillColor: [236, 253, 245], textColor: [6, 78, 59], fontStyle: 'bold', fontSize: 8 },
        columnStyles: {
          0: { halign: 'center', cellWidth: 10 },
          1: { fontStyle: 'bold' },
          2: { halign: 'center', cellWidth: 22 },
          3: { halign: 'right', cellWidth: 26 },
          4: { halign: 'right', fontStyle: 'bold', cellWidth: 36 },
        },
      });

      y = (doc as any).lastAutoTable.finalY + 7;

      // SEÇÃO 2: Resumo Mensal de Pagamentos
      const monthMap = new Map<string, { key: string; label: string; qtd: number; valor: number }>();
      supplier.despesas.forEach((d) => {
        const mKey = d.mesAnoKey || 'sem-data';
        const mLabel = d.mesAnoLabel || 'Sem Data';
        const cur = monthMap.get(mKey) || { key: mKey, label: mLabel, qtd: 0, valor: 0 };
        cur.qtd += 1;
        cur.valor += d.valor;
        monthMap.set(mKey, cur);
      });
      const monthlyRows = Array.from(monthMap.values()).sort((a, b) => a.key.localeCompare(b.key));

      if (monthlyRows.length > 0) {
        if (y > 245) {
          doc.addPage();
          drawHeader(false);
          y = 35;
        }
        doc.setFont('helvetica', 'bold');
        doc.setFontSize(9.5);
        doc.setTextColor(6, 78, 59);
        doc.text('2. RESUMO MENSAL DE PAGAMENTOS', margin, y);
        y += 2.5;

        autoTable(doc, {
          startY: y,
          margin: { left: margin, right: margin },
          head: [['Mês / Referência', 'Qtd. OBs', 'Participação', 'Valor Pago (R$)']],
          body: monthlyRows.map((m) => {
            const pct = supplier.pagoNoMes > 0 ? ((m.valor / supplier.pagoNoMes) * 100).toFixed(1).replace('.', ',') : '0,0';
            return [m.label, String(m.qtd), `${pct}%`, formatBRL(m.valor)];
          }),
          foot: [['TOTAL NO PERÍODO', String(supplier.qtdOrdens), '100,0%', formatBRL(supplier.pagoNoMes)]],
          theme: 'grid',
          styles: { font: 'helvetica', fontSize: 8, cellPadding: 2.2, textColor: [30, 41, 59] },
          headStyles: { fillColor: [15, 118, 110], textColor: 255, fontStyle: 'bold', fontSize: 7.5 },
          footStyles: { fillColor: [240, 253, 250], textColor: [17, 94, 89], fontStyle: 'bold', fontSize: 8 },
          columnStyles: {
            1: { halign: 'center', cellWidth: 24 },
            2: { halign: 'right', cellWidth: 28 },
            3: { halign: 'right', fontStyle: 'bold', cellWidth: 38 },
          },
        });

        y = (doc as any).lastAutoTable.finalY + 7;
      }

      // SEÇÃO 3: Relação Detalhada de Ordens Bancárias (Situação estritamente em sigla SIGEF)
      if (y > 240) {
        doc.addPage();
        drawHeader(false);
        y = 35;
      }
      doc.setFont('helvetica', 'bold');
      doc.setFontSize(9.5);
      doc.setTextColor(6, 78, 59);
      doc.text(`3. RELAÇÃO DETALHADA DE ORDENS BANCÁRIAS (${supplier.despesas.length})`, margin, y);
      y += 2.5;

      const sortedDespesas = [...supplier.despesas].sort((a, b) =>
        (a.dataIso || a.dataReferencia || '').localeCompare(b.dataIso || b.dataReferencia || '')
      );

      autoTable(doc, {
        startY: y,
        margin: { left: margin, right: margin },
        head: [['#', 'Data', 'Ordem Bancária (OB)', 'PP', 'Fonte de Recursos', 'Situação PP', 'Valor (R$)']],
        body: sortedDespesas.map((d, dIdx) => [
          String(dIdx + 1),
          d.dataReferencia || '-',
          d.ob || '-',
          d.pp || '-',
          d.fonteRecurso || '-',
          d.situacaoPp || 'S/V',
          formatBRL(d.valor),
        ]),
        foot: [['', '', `TOTAL (${sortedDespesas.length} PPs/OBs)`, '', '', '', formatBRL(supplier.pagoNoMes)]],
        theme: 'striped',
        styles: { font: 'helvetica', fontSize: 7.4, cellPadding: 2, textColor: [30, 41, 59] },
        headStyles: { fillColor: [30, 41, 59], textColor: 255, fontStyle: 'bold', fontSize: 7.2 },
        footStyles: { fillColor: [241, 245, 249], textColor: [15, 23, 42], fontStyle: 'bold', fontSize: 7.8 },
        columnStyles: {
          0: { halign: 'center', cellWidth: 8 },
          1: { halign: 'center', cellWidth: 20 },
          2: { fontStyle: 'bold', cellWidth: 30 },
          3: { cellWidth: 28 },
          4: { fontStyle: 'bold' },
          5: { halign: 'center', fontStyle: 'bold', cellWidth: 16 },
          6: { halign: 'right', fontStyle: 'bold', cellWidth: 28 },
        },
      });
    });

    // Rodapé institucional com paginação em todas as páginas
    const totalPagesCount = doc.getNumberOfPages();
    for (let p = 1; p <= totalPagesCount; p++) {
      doc.setPage(p);
      const pageHeight = doc.internal.pageSize.getHeight();
      doc.setDrawColor(226, 232, 240);
      doc.line(margin, pageHeight - 11, pageWidth - margin, pageHeight - 11);
      doc.setFont('helvetica', 'normal');
      doc.setFontSize(7.2);
      doc.setTextColor(100, 116, 139);
      doc.text('Painel Financeiro FES/SESAP-RN — Relatório de Pagamentos por Fonte de Recursos', margin, pageHeight - 6.5);
      doc.text(`Página ${p} de ${totalPagesCount}`, pageWidth - margin, pageHeight - 6.5, { align: 'right' });
    }

    const safeName =
      targetList.length === 1
        ? targetList[0].name
            .normalize('NFD')
            .replace(/[\u0300-\u036f]/g, '')
            .replace(/[^a-zA-Z0-9]+/g, '_')
            .replace(/^_+|_+$/g, '')
            .slice(0, 40)
        : 'Pesquisa_Fornecedores';

    doc.save(`Pagamentos_Por_Fonte_${safeName}_${new Date().toISOString().slice(0, 10)}.pdf`);
  };

  const getSituationTone = (grupo?: string): SemanticTone => {
    switch (grupo) {
      case 'pago':
        return 'teal';
      case 'pago_aguardando_pp':
        return 'violet';
      case 'em_andamento':
        return 'emerald';
      case 'problema_banco':
        return 'rose';
      default:
        return 'slate';
    }
  };

  // Empty State: No data loaded
  if (items.length === 0) {
    return (
      <div className="space-y-6 animate-in fade-in-50 duration-200">
        <PageHeader
          title="Pagamentos por Fonte de Recursos"
          subtitle="Distribuição das Ordens Bancárias por fornecedor e fonte, cruzadas com a Base de PPs."
        />
        <EmptyState
          className="max-w-2xl mx-auto"
          icon={<Receipt className="w-6 h-6 text-teal-700" />}
          title="Nenhuma Ordem Bancária carregada"
          description="Importe a planilha OBs - sigef - Principal para consultar os pagamentos por fornecedor e fonte de recursos."
          action={
            isAdmin() ? (
              <div className="flex flex-col sm:flex-row items-center justify-center gap-2.5">
                <label className="inline-flex items-center justify-center gap-2 px-4 py-2 bg-emerald-700 hover:bg-emerald-800 text-white font-medium text-sm rounded-lg transition-colors cursor-pointer whitespace-nowrap">
                  <Upload className="w-4 h-4" />
                  <span>{isUploading ? 'Processando planilha...' : 'Carregar planilha de OBs'}</span>
                  <input
                    type="file"
                    accept=".xlsx, .xls, .csv"
                    onChange={handleFileUpload}
                    disabled={isUploading}
                    className="hidden"
                  />
                </label>

                {onNavigateToImportacoes && (
                  <UiButton variant="secondary" onClick={onNavigateToImportacoes}>
                    <span>Ir para Importações</span>
                    <ArrowRight className="w-4 h-4" />
                  </UiButton>
                )}
              </div>
            ) : (
              <span className="text-xs text-slate-500">
                Aguardando importação da planilha de Ordens Bancárias pelo administrador.
              </span>
            )
          }
        />
      </div>
    );
  }

  const isAllExpanded = expandedSuppliers.size >= filteredSuppliers.length && filteredSuppliers.length > 0;
  const pdfEnabled = Boolean(searchTerm.trim() && filteredSuppliers.length > 0);

  const moreMenuItems: ActionMenuItem[] = [];
  if (isAdmin() && activeObFile && onOpenColumnMapModal) {
    moreMenuItems.push({
      id: 'adjust-columns',
      label: 'Ajustar colunas da planilha',
      icon: <Settings2 className="w-4 h-4" />,
      onClick: () => onOpenColumnMapModal(activeObFile.id),
    });
  }
  if (isAdmin() && onUpdateOrdensBancariasList) {
    moreMenuItems.push({
      id: 'clear-ob-report',
      label: 'Limpar relatório de OBs',
      description: 'Remove apenas a planilha de OBs desta tela',
      icon: <Trash2 className="w-4 h-4" />,
      danger: true,
      dividerBefore: moreMenuItems.length > 0,
      onClick: () => setConfirmClear(true),
    });
  }

  return (
    <div className="space-y-6 animate-in fade-in-50 duration-200">
      {/* Cabeçalho da página com até 2 ações primárias + menu "Mais" */}
      <PageHeader
        title="Pagamentos por Fonte de Recursos"
        subtitle="Detalhamento das Ordens Bancárias por credor e fonte, com situação oficial da Base de PPs."
        actions={
          <>
            <UiButton
              variant="secondary"
              size="sm"
              onClick={handleExportExcel}
              title="Exportar fornecedores e detalhamento para Excel"
            >
              <Download className="w-4 h-4 text-slate-600" />
              <span>Exportar Excel</span>
            </UiButton>

            <UiButton
              variant="primary"
              size="sm"
              onClick={() => handleExportSupplierPdf()}
              disabled={!pdfEnabled}
              title={
                pdfEnabled
                  ? `Extrair relatório em PDF para ${filteredSuppliers.length} ${
                      filteredSuppliers.length === 1 ? 'fornecedor pesquisado' : 'fornecedores pesquisados'
                    }`
                  : 'Pesquise um fornecedor abaixo para habilitar o relatório em PDF'
              }
            >
              <FileText className="w-4 h-4" />
              <span>
                {pdfEnabled ? `Relatório PDF (${filteredSuppliers.length})` : 'Relatório PDF'}
              </span>
            </UiButton>
          </>
        }
        moreActions={moreMenuItems}
      />

      {/* Confirmação em duas etapas para limpar relatório de OBs */}
      {confirmClear && isAdmin() && onUpdateOrdensBancariasList && (
        <InlineAlert
          tipo="erro"
          title="Confirmar remoção do relatório de OBs"
          action={
            <div className="flex items-center gap-2">
              <UiButton
                variant="secondary"
                size="sm"
                onClick={() => setConfirmClear(false)}
              >
                Cancelar
              </UiButton>
              <button
                type="button"
                onClick={() => {
                  userClearedRef.current = true;
                  onUpdateOrdensBancariasList(null, '');
                  setConfirmClear(false);
                }}
                className="px-3 py-1.5 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-xs font-medium cursor-pointer transition-colors"
              >
                Sim, limpar relatório de OBs
              </button>
            </div>
          }
        >
          Esta ação limpa apenas o relatório de Ordens Bancárias desta aba, mantendo as demais
          planilhas do painel.
        </InlineAlert>
      )}

      {/* Erro de leitura */}
      {errorMessage && (
        <InlineAlert
          tipo="erro"
          action={
            <UiButton variant="ghost" size="sm" onClick={() => setErrorMessage(null)}>
              Fechar
            </UiButton>
          }
        >
          {errorMessage}
        </InlineAlert>
      )}

      {/* 4 KpiCards semânticos (teal, sky, violet, slate) */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <KpiCard
          label={selectedMes === 'all' ? 'Pago (OB confirmada)' : `Pago em ${activeMonthLabel}`}
          value={formatBRL(columnTotals.totalPagoNoMes)}
          fullValue={formatBRL(columnTotals.totalPagoNoMes)}
          tone="teal"
          icon={<Receipt className="w-4 h-4" />}
          support={
            columnTotals.aguardandoPpNoMesCount > 0 && situacaoFiltro !== 'somente_pp_confirmada'
              ? `Inclui ${formatBRL(columnTotals.aguardandoPpNoMesValue)} aguardando confirmação (PPNC e CBNC)`
              : selectedSituacaoOption.label
          }
        />

        <KpiCard
          label="Fornecedores atendidos"
          value={
            hasInstitutionalGroup
              ? columnTotals.fornecedoresAtendidosCount.toLocaleString('pt-BR')
              : columnTotals.fornecedoresCount.toLocaleString('pt-BR')
          }
          tone="sky"
          icon={<Building className="w-4 h-4" />}
          support={`${availableFontes.length} ${
            availableFontes.length === 1 ? 'fonte em operação' : 'fontes em operação'
          }${hasInstitutionalGroup ? ' · exclui repasses' : ''}`}
        />

        <KpiCard
          label="Aguardando confirmação da PP"
          value={formatBRL(columnTotals.aguardandoPpNoMesValue)}
          fullValue={formatBRL(columnTotals.aguardandoPpNoMesValue)}
          tone="violet"
          icon={<Clock className="w-4 h-4" />}
          support={`${columnTotals.aguardandoPpNoMesCount.toLocaleString('pt-BR')} ${
            columnTotals.aguardandoPpNoMesCount === 1 ? 'PP (PPNC/CBNC)' : 'PPs (PPNC/CBNC)'
          }`}
        />

        {hasInstitutionalGroup ? (
          <KpiCard
            label="Repasses institucionais"
            value={formatBRL(columnTotals.repassesPagoNoMes)}
            fullValue={formatBRL(columnTotals.repassesPagoNoMes)}
            tone="violet"
            icon={<Layers className="w-4 h-4" />}
            support={`${columnTotals.repassesOrgaosCount.toLocaleString('pt-BR')} ${
              columnTotals.repassesOrgaosCount === 1 ? 'órgão' : 'órgãos'
            } · ${columnTotals.repassesPct.toFixed(1).replace('.', ',')}% do pago`}
          />
        ) : (
          <KpiCard
            label="Total no período"
            value={formatBRL(columnTotals.totalGeral)}
            fullValue={formatBRL(columnTotals.totalGeral)}
            tone="slate"
            icon={<CheckCircle2 className="w-4 h-4" />}
            support={selectedSituacaoOption.label}
          />
        )}
      </div>

      {/* Linha discreta de conciliação Pagamentos por Fonte × Painel Geral */}
      {linkedResult.hasBasePps &&
        (painelReconciliation.isObReportMissingOrIncomplete ? (
          <InlineAlert tipo="aviso">
            Relatório de OB não carregado ou incompleto: reimporte a planilha completa de Ordens Bancárias para conciliar com a Base de PPs.
          </InlineAlert>
        ) : (
          (painelReconciliation.paidPpsWithoutObCount > 0 ||
            Math.abs(painelReconciliation.diferencaPainelMenosOb) >= 0.01) && (
            <div className="bg-white border border-slate-200 rounded-xl px-4 py-2.5 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
              <span className="tabular-nums">
                Diferença para o painel
                {hasInstitutionalGroup && groupFilter !== 'all'
                  ? ` (${getInstitutionalGroupLabel(groupFilter)})`
                  : ''}
                :{' '}
                <strong className="font-semibold text-slate-900">
                  {formatBRL(painelReconciliation.diferencaPainelMenosOb)}
                </strong>{' '}
                ({painelReconciliation.paidPpsWithoutObCount.toLocaleString('pt-BR')}{' '}
                {painelReconciliation.paidPpsWithoutObCount === 1
                  ? 'PP paga não encontrada no relatório de OB'
                  : 'PPs pagas não encontradas no relatório de OB'}
                )
              </span>
              {painelReconciliation.paidPpsWithoutObCount > 0 && (
                <button
                  type="button"
                  onClick={() => setShowReconciliationModal(true)}
                  className="text-emerald-700 hover:text-emerald-900 font-medium underline cursor-pointer"
                >
                  Ver PPs da diferença
                </button>
              )}
            </div>
          )
        ))}

      <PagamentosReconciliationModal
        isOpen={showReconciliationModal}
        onClose={() => setShowReconciliationModal(false)}
        reconciliation={painelReconciliation}
      />

      {/* Avisos de rejeitadas (RJ) e OBs sem vínculo na Base de PPs */}
      {(periodNotices.rejeitadasCount > 0 || periodNotices.semVinculoCount > 0) && (
        <InlineAlert tipo="aviso">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
            <div className="flex flex-wrap items-center gap-x-5 gap-y-1.5">
              {periodNotices.rejeitadasCount > 0 && (
                <span className="text-rose-800 font-medium">
                  Rejeitadas pelo banco (RJ):{' '}
                  {periodNotices.rejeitadasCount.toLocaleString('pt-BR')}{' '}
                  {periodNotices.rejeitadasCount === 1 ? 'PP' : 'PPs'} (
                  {formatBRL(periodNotices.rejeitadasValue)})
                  {situacaoFiltro !== 'todas_exceto_encerradas' ? ' — fora dos totais' : ''}
                </span>
              )}
              {periodNotices.semVinculoCount > 0 && (
                <span>
                  {periodNotices.semVinculoCount.toLocaleString('pt-BR')}{' '}
                  {periodNotices.semVinculoCount === 1 ? 'OB sem PP' : 'OBs sem PP'} na Base de PPs
                  (
                  {linkedResult.hasBasePps
                    ? `Base de PPs de ${linkedResult.basePpsExtractedDisplay || linkedResult.basePpsFileName}`
                    : 'nenhuma Base de PPs carregada'}
                  )
                </span>
              )}
            </div>
            {linkedResult.hasBasePps && linkedResult.basePpsExtractedDisplay && (
              <span className="text-xs text-amber-800 shrink-0">
                Base de PPs: {linkedResult.basePpsExtractedDisplay}
              </span>
            )}
          </div>
        </InlineAlert>
      )}

      {/* Barra de filtros em um SectionCard único */}
      <SectionCard>
        <div className="space-y-3">
          <div className="flex flex-col lg:flex-row items-stretch lg:items-center justify-between gap-3">
            {/* Busca */}
            <div className="relative flex-1 max-w-lg">
              <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchTerm}
                onChange={(e) => {
                  setSearchTerm(e.target.value);
                  setCurrentPage(1);
                }}
                placeholder="Pesquisar fornecedor por nome ou CNPJ..."
                aria-label="Pesquisar fornecedor por nome ou CNPJ"
                className="w-full pl-9 pr-8 py-2 bg-white border border-slate-300 rounded-lg text-sm text-slate-900 placeholder:text-slate-400 focus:outline-none focus:border-emerald-600 focus:ring-2 focus:ring-emerald-600/20"
              />
              {searchTerm && (
                <button
                  type="button"
                  onClick={() => setSearchTerm('')}
                  aria-label="Limpar busca"
                  className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700 text-xs font-medium cursor-pointer"
                >
                  ✕
                </button>
              )}
            </div>

            {/* Seletores de Situação e Mês */}
            <div className="flex flex-wrap items-center gap-2">
              <div className="flex items-center gap-2 bg-slate-50 border border-slate-200 px-3 py-1.5 rounded-lg text-xs">
                <Filter className="w-3.5 h-3.5 text-emerald-700 shrink-0" />
                <label htmlFor="pf-situacao" className="text-slate-600 font-medium whitespace-nowrap">
                  Situação das PPs:
                </label>
                <select
                  id="pf-situacao"
                  value={situacaoFiltro}
                  onChange={(e) => {
                    setSituacaoFiltro(e.target.value as PagamentosPorFonteSituacaoFiltro);
                    setCurrentPage(1);
                  }}
                  className="bg-transparent border-none font-semibold text-slate-900 text-xs cursor-pointer focus:outline-none"
                >
                  {PAGAMENTOS_FONTE_SITUACAO_OPTIONS.map((opt) => (
                    <option key={opt.value} value={opt.value}>
                      {opt.label}
                    </option>
                  ))}
                </select>
              </div>

              {hasInstitutionalGroup && (
                <div className="flex items-center gap-2 bg-slate-50 border border-slate-200 px-3 py-1.5 rounded-lg text-xs">
                  <Layers className="w-3.5 h-3.5 text-violet-700 shrink-0" />
                  <label htmlFor="pf-grupo" className="text-slate-600 font-medium whitespace-nowrap">
                    Grupo:
                  </label>
                  <select
                    id="pf-grupo"
                    value={groupFilter}
                    onChange={(e) => {
                      setGroupFilter(e.target.value as InstitutionalGroupFilter);
                      setCurrentPage(1);
                    }}
                    className="bg-transparent border-none font-semibold text-slate-900 text-xs cursor-pointer focus:outline-none"
                  >
                    <option value="all">Todos</option>
                    <option value="fornecedores">Fornecedores</option>
                    <option value="repasses">Repasses institucionais</option>
                  </select>
                </div>
              )}

              <div className="flex items-center gap-2 bg-slate-50 border border-slate-200 px-3 py-1.5 rounded-lg text-xs">
                <Calendar className="w-3.5 h-3.5 text-teal-700 shrink-0" />
                <label htmlFor="pf-mes" className="text-slate-600 font-medium whitespace-nowrap">
                  Mês:
                </label>
                <select
                  id="pf-mes"
                  value={selectedMes}
                  onChange={(e) => {
                    setSelectedMes(e.target.value);
                    setCurrentPage(1);
                  }}
                  className="bg-transparent border-none font-semibold text-slate-900 text-xs cursor-pointer focus:outline-none"
                >
                  <option value="all">Todos os meses</option>
                  {availableMonths.map((m) => (
                    <option key={m.key} value={m.key}>
                      {m.label}
                    </option>
                  ))}
                </select>
              </div>

              <UiButton
                variant="secondary"
                size="sm"
                onClick={handleToggleExpandAll}
                title={
                  isAllExpanded
                    ? 'Recolher fontes de todos os fornecedores'
                    : 'Expandir fontes de todos os fornecedores'
                }
              >
                <ChevronsUpDown className="w-3.5 h-3.5 text-slate-500" />
                <span>{isAllExpanded ? 'Recolher fontes' : 'Expandir fontes'}</span>
              </UiButton>
            </div>
          </div>

          <div className="flex flex-wrap items-center justify-between gap-2 pt-3 border-t border-slate-100 text-xs text-slate-600">
            <div className="flex items-center gap-2">
              <span>
                Exibindo{' '}
                <strong className="font-semibold text-slate-900">
                  {filteredSuppliers.length.toLocaleString('pt-BR')}
                </strong>{' '}
                fornecedores
              </span>
              {searchTerm && <Badge tone="emerald">Filtro: &ldquo;{searchTerm}&rdquo;</Badge>}
            </div>

            <div className="flex items-center gap-2">
              <label htmlFor="pf-pagesize" className="text-slate-500">
                Linhas:
              </label>
              <select
                id="pf-pagesize"
                value={pageSize}
                onChange={(e) => {
                  setPageSize(Number(e.target.value));
                  setCurrentPage(1);
                }}
                className="bg-white border border-slate-200 rounded-lg px-2 py-1 text-xs font-medium text-slate-800 cursor-pointer focus:outline-none"
              >
                <option value={25}>25</option>
                <option value={50}>50</option>
                <option value={100}>100</option>
                <option value={0}>Todas</option>
              </select>
            </div>
          </div>
        </div>
      </SectionCard>

      {/* Tabela principal Master-Detail */}
      <SectionCard noPadding>
        <div className="overflow-x-auto max-h-[700px] overflow-y-auto cls-table-wrap rounded-xl">
          <table className={DATA_TABLE_CLASSES.table}>
            <thead className={DATA_TABLE_CLASSES.thead}>
              <tr>
                <th className="px-3 py-3 w-12 text-center text-xs font-semibold text-slate-500">#</th>
                <th className="px-4 py-3 min-w-[240px] text-xs font-semibold text-slate-600">
                  <button
                    type="button"
                    onClick={() => handleSort('name')}
                    className="inline-flex items-center gap-1.5 hover:text-emerald-700 cursor-pointer"
                  >
                    <span>Fornecedor</span>
                    <ArrowUpDown className="w-3.5 h-3.5 text-slate-400" />
                  </button>
                </th>
                <th className="px-4 py-3 min-w-[160px] text-xs font-semibold text-slate-600">
                  <button
                    type="button"
                    onClick={() => handleSort('cnpj')}
                    className="inline-flex items-center gap-1.5 hover:text-emerald-700 cursor-pointer"
                  >
                    <span>CNPJ</span>
                    <ArrowUpDown className="w-3.5 h-3.5 text-slate-400" />
                  </button>
                </th>
                <th className="px-4 py-3 text-center min-w-[130px] text-xs font-semibold text-slate-600">
                  <button
                    type="button"
                    onClick={() => handleSort('qtdOrdens')}
                    className="inline-flex items-center gap-1.5 hover:text-emerald-700 cursor-pointer"
                  >
                    <span>Ordens</span>
                    <ArrowUpDown className="w-3.5 h-3.5 text-slate-400" />
                  </button>
                </th>
                <th className="px-4 py-3 text-right min-w-[180px] text-xs font-semibold text-slate-600">
                  <button
                    type="button"
                    onClick={() => handleSort('pagoNoMes')}
                    className="inline-flex items-center justify-end gap-1.5 w-full hover:text-emerald-700 cursor-pointer"
                  >
                    <span>{selectedMes === 'all' ? 'Pago no filtro' : `Pago em ${activeMonthLabel}`}</span>
                    <ArrowUpDown className="w-3.5 h-3.5 text-teal-700" />
                  </button>
                </th>
                <th className="px-4 py-3 text-center min-w-[150px] text-xs font-semibold text-slate-600">
                  Fontes de recurso
                </th>
              </tr>
            </thead>

            <tbody className={DATA_TABLE_CLASSES.tbody}>
              {paginatedSuppliers.length === 0 ? (
                <tr>
                  <td colSpan={6} className="py-12 text-center text-sm text-slate-500">
                    Nenhum fornecedor localizado com os filtros atuais.
                  </td>
                </tr>
              ) : (
                paginatedSuppliers.map((supplier, idx) => {
                  const realIndex = pageSize === 0 ? idx + 1 : (currentPage - 1) * pageSize + idx + 1;
                  const isExpanded = expandedSuppliers.has(supplier.key);

                  return (
                    <React.Fragment key={supplier.key}>
                      <tr
                        className={`${DATA_TABLE_CLASSES.tr} ${
                          isExpanded ? 'bg-teal-50/40' : ''
                        }`}
                      >
                        <td className="py-3 px-3 text-center font-mono text-xs text-slate-500">
                          {realIndex}
                        </td>

                        <td className="py-3 px-4">
                          <div className="flex items-center gap-2 flex-wrap">
                            <button
                              type="button"
                              onClick={() =>
                                onOpenCompanyAudit &&
                                onOpenCompanyAudit({
                                  name: supplier.name,
                                  cnpj: supplier.cnpj,
                                  initialSituacaoFiltro: situacaoFiltro,
                                })
                              }
                              className="flex items-center gap-2 text-left text-sm font-medium text-slate-900 hover:text-emerald-700 transition-colors cursor-pointer group"
                              title="Abrir extrato de auditoria do fornecedor"
                            >
                              <Building className="w-4 h-4 text-slate-400 group-hover:text-emerald-600 shrink-0" />
                              <span className="group-hover:underline">{supplier.name}</span>
                            </button>
                            {supplier.isInstitutional && <Badge tone="violet">Repasse</Badge>}
                          </div>
                        </td>

                        <td className="py-3 px-4 font-mono text-slate-600 text-xs whitespace-nowrap">
                          {supplier.cnpj}
                        </td>

                        <td className="py-3 px-4 text-center whitespace-nowrap">
                          <Badge tone="slate">
                            {supplier.qtdOrdens} {supplier.qtdOrdens === 1 ? 'ordem' : 'ordens'}
                          </Badge>
                        </td>

                        <td className="py-3 px-4 text-right tabular-nums whitespace-nowrap">
                          <span className="text-sm font-semibold text-teal-800">
                            {formatBRL(supplier.pagoNoMes)}
                          </span>
                        </td>

                        <td className="py-3 px-4 text-center whitespace-nowrap">
                          <button
                            type="button"
                            onClick={() => toggleSupplierExpand(supplier.key)}
                            className={`inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium transition-colors cursor-pointer ${
                              isExpanded
                                ? 'bg-teal-700 text-white'
                                : 'bg-white hover:bg-slate-50 text-slate-700 border border-slate-200'
                            }`}
                            title={
                              isExpanded
                                ? 'Ocultar divisão de fontes'
                                : 'Ver divisão de valores por fonte'
                            }
                          >
                            <Layers className="w-3.5 h-3.5" />
                            <span>Detalhar fontes</span>
                            {isExpanded ? (
                              <ChevronDown className="w-3.5 h-3.5" />
                            ) : (
                              <ChevronRight className="w-3.5 h-3.5" />
                            )}
                          </button>
                        </td>
                      </tr>

                      {isExpanded && (
                        <tr className="bg-slate-50/70">
                          <td colSpan={6} className="p-4 sm:p-5 border-b border-slate-200">
                            <div className="bg-white rounded-xl border border-slate-200 p-4 sm:p-5 space-y-4">
                              <div className="flex flex-col sm:flex-row items-start sm:items-center justify-between gap-3 border-b border-slate-100 pb-3">
                                <div className="flex items-center gap-2 flex-wrap">
                                  <Layers className="w-4 h-4 text-teal-700" />
                                  <h4 className="text-sm font-semibold text-slate-900">
                                    Divisão por fonte de recursos
                                  </h4>
                                  <span className="text-xs font-mono text-slate-500">
                                    {supplier.name} · {supplier.cnpj}
                                  </span>
                                </div>
                                <div className="flex flex-wrap items-center gap-2.5">
                                  {onOpenConsultaObs && (
                                    <UiButton
                                      variant="secondary"
                                      size="sm"
                                      onClick={() =>
                                        onOpenConsultaObs({
                                          cnpj: supplier.cnpj !== 'N/I' ? supplier.cnpj : undefined,
                                          supplierName: supplier.name,
                                        })
                                      }
                                      title="Abrir Consulta de OBs filtrada por este fornecedor"
                                    >
                                      <Search className="w-3.5 h-3.5" />
                                      <span>Ver OBs</span>
                                    </UiButton>
                                  )}
                                  <UiButton
                                    variant="primary"
                                    size="sm"
                                    onClick={() => handleExportSupplierPdf([supplier])}
                                    title="Extrair relatório em PDF deste fornecedor"
                                  >
                                    <FileText className="w-3.5 h-3.5" />
                                    <span>Extrair PDF</span>
                                  </UiButton>
                                  <div className="text-xs tabular-nums text-slate-600">
                                    Total:{' '}
                                    <strong className="text-sm font-semibold text-teal-800">
                                      {formatBRL(supplier.pagoNoMes)}
                                    </strong>
                                  </div>
                                </div>
                              </div>

                              {/* Resumo por fonte */}
                              <div className="space-y-2">
                                <p className="text-xs font-medium text-slate-600">Fontes utilizadas</p>
                                <div className="flex flex-wrap items-center gap-2">
                                  {Object.keys(supplier.fontesValues).length === 0 ? (
                                    <span className="text-xs text-slate-500">
                                      Nenhuma fonte vinculada.
                                    </span>
                                  ) : (
                                    Object.entries(supplier.fontesValues).map(([fonte, val]) => {
                                      const style = getFonteColorStyle(fonte);
                                      const pct =
                                        supplier.pagoNoMes > 0
                                          ? ((val / supplier.pagoNoMes) * 100).toLocaleString(
                                              'pt-BR',
                                              { minimumFractionDigits: 1, maximumFractionDigits: 1 }
                                            )
                                          : '0,0';
                                      return onOpenConsultaObs ? (
                                        <button
                                          key={fonte}
                                          type="button"
                                          onClick={() =>
                                            onOpenConsultaObs({
                                              cnpj: supplier.cnpj !== 'N/I' ? supplier.cnpj : undefined,
                                              supplierName: supplier.name,
                                              fonte,
                                            })
                                          }
                                          title={`Ver OBs deste fornecedor na Fonte ${fonte}`}
                                          className={`flex items-center gap-2 px-3 py-1.5 rounded-lg border ${style.badgeBg} ${style.badgeBorder} ${style.badgeText} text-xs tabular-nums hover:brightness-95 transition cursor-pointer`}
                                        >
                                          <span className={`w-2 h-2 rounded-full ${style.dot} shrink-0`} />
                                          <span className="font-mono font-medium">Fonte {fonte}:</span>
                                          <span className="font-semibold">{formatBRL(val)}</span>
                                          <span className="opacity-80">({pct}%)</span>
                                        </button>
                                      ) : (
                                        <div
                                          key={fonte}
                                          className={`flex items-center gap-2 px-3 py-1.5 rounded-lg border ${style.badgeBg} ${style.badgeBorder} ${style.badgeText} text-xs tabular-nums`}
                                        >
                                          <span className={`w-2 h-2 rounded-full ${style.dot} shrink-0`} />
                                          <span className="font-mono font-medium">Fonte {fonte}:</span>
                                          <span className="font-semibold">{formatBRL(val)}</span>
                                          <span className="opacity-80">({pct}%)</span>
                                        </div>
                                      );
                                    })
                                  )}
                                </div>
                              </div>

                              {/* Ordens Bancárias individuais */}
                              {supplier.despesas.length > 0 && (
                                <div className="space-y-2">
                                  <p className="text-xs font-medium text-slate-600">
                                    Ordens Bancárias ({supplier.despesas.length})
                                  </p>
                                  <div className="overflow-x-auto rounded-xl border border-slate-200">
                                    <table className={DATA_TABLE_CLASSES.table}>
                                      <thead className={DATA_TABLE_CLASSES.thead}>
                                        <tr>
                                          <th className="px-3 py-2.5 text-xs font-semibold text-slate-500">#</th>
                                          <th className="px-3 py-2.5 text-xs font-semibold text-slate-600">OB</th>
                                          <th className="px-3 py-2.5 text-xs font-semibold text-slate-600">PP</th>
                                          <th className="px-3 py-2.5 text-xs font-semibold text-slate-600">Data</th>
                                          <th className="px-3 py-2.5 text-xs font-semibold text-slate-600">Fonte</th>
                                          {obDetalheStore.obs.length > 0 && (
                                            <th className="px-3 py-2.5 text-xs font-semibold text-slate-600">
                                              SEI / NF / Contrato
                                            </th>
                                          )}
                                          <th className="px-3 py-2.5 text-xs font-semibold text-slate-600">Situação</th>
                                          <th className="px-3 py-2.5 text-right text-xs font-semibold text-slate-600">Valor</th>
                                        </tr>
                                      </thead>
                                      <tbody className={DATA_TABLE_CLASSES.tbody}>
                                        {supplier.despesas.map((despesa, dIdx) => {
                                          const fStyle = getFonteColorStyle(despesa.fonteRecurso || '');
                                          const obDet =
                                            obDetalheStore.obs.length > 0
                                              ? lookupObDetalheForDocument(obDetalheLookup, {
                                                  ob: despesa.ob,
                                                  pp: despesa.pp,
                                                })
                                              : null;
                                          return (
                                            <tr key={despesa.id || dIdx} className={DATA_TABLE_CLASSES.tr}>
                                              <td className="py-2.5 px-3 text-slate-500 font-mono text-xs">
                                                {dIdx + 1}
                                              </td>
                                              <td className="py-2.5 px-3 font-mono font-medium text-slate-900 text-xs whitespace-nowrap">
                                                <div>{despesa.ob}</div>
                                                {obDet?.recursosFederais === 'Sim' && (
                                                  <span className="text-[10px] font-sans font-medium text-sky-700">
                                                    Recurso Federal
                                                  </span>
                                                )}
                                              </td>
                                              <td className="py-2.5 px-3 font-mono text-slate-600 text-xs whitespace-nowrap">
                                                {despesa.pp || '—'}
                                              </td>
                                              <td className="py-2.5 px-3 text-slate-700 text-xs whitespace-nowrap">
                                                <div>{despesa.dataReferencia || '—'}</div>
                                                <div className="text-[11px] text-slate-500">
                                                  {despesa.mesAnoLabel || ''}
                                                </div>
                                              </td>
                                              <td className="py-2.5 px-3 text-xs whitespace-nowrap">
                                                <span className="inline-flex items-center gap-1.5 font-mono text-slate-700">
                                                  <span className={`w-2 h-2 rounded-full ${fStyle.dot}`} />
                                                  <span>Fonte {despesa.fonteRecurso || 'Não identificada'}</span>
                                                </span>
                                              </td>
                                              {obDetalheStore.obs.length > 0 && (
                                                <td className="py-2.5 px-3 text-xs text-slate-700 max-w-[280px]">
                                                  {obDet ? (
                                                    <div className="space-y-0.5">
                                                      {obDet.processoSei && (
                                                        <div className="font-mono text-[11px] text-slate-800">
                                                          SEI: {obDet.processoSei}
                                                        </div>
                                                      )}
                                                      <div className="flex flex-wrap items-center gap-x-2 gap-y-0.5 text-[11px] text-slate-600">
                                                        {obDet.nfs && (
                                                          <span title={`NFs: ${obDet.nfs}`}>
                                                            NF: {formatNfsPreview(obDet.nfs, 2)}
                                                          </span>
                                                        )}
                                                        {obDet.contrato && (
                                                          <span className="font-medium text-slate-800">
                                                            Ctr. {obDet.contrato}
                                                          </span>
                                                        )}
                                                        {obDet.arp && <span>ARP {obDet.arp}</span>}
                                                      </div>
                                                      {obDet.descricao && (
                                                        <div
                                                          className="text-[11px] text-slate-500 truncate"
                                                          title={obDet.descricao}
                                                        >
                                                          {obDet.descricao}
                                                        </div>
                                                      )}
                                                      {obDet.motivoCancelamento && (
                                                        <div
                                                          className="text-[11px] text-rose-700 truncate"
                                                          title={obDet.motivoCancelamento}
                                                        >
                                                          Cancel.: {obDet.motivoCancelamento}
                                                        </div>
                                                      )}
                                                    </div>
                                                  ) : (
                                                    <span className="text-slate-400">—</span>
                                                  )}
                                                </td>
                                              )}
                                              <td className="py-2.5 px-3 whitespace-nowrap">
                                                <StatusDot
                                                  tone={getSituationTone(despesa.grupoSituacaoPp)}
                                                  label={despesa.situacaoPp || 'Sem vínculo'}
                                                  title={
                                                    despesa.situacaoPpDescricao ||
                                                    'Sem vínculo na Base de PPs'
                                                  }
                                                />
                                              </td>
                                              <td className="py-2.5 px-3 text-right font-semibold text-teal-800 text-xs tabular-nums whitespace-nowrap">
                                                {formatBRL(despesa.valor)}
                                              </td>
                                            </tr>
                                          );
                                        })}
                                      </tbody>
                                    </table>
                                  </div>
                                </div>
                              )}
                            </div>
                          </td>
                        </tr>
                      )}
                    </React.Fragment>
                  );
                })
              )}
            </tbody>

            {filteredSuppliers.length > 0 && (
              <tfoot className={DATA_TABLE_CLASSES.tfoot}>
                <tr>
                  <td className="py-3.5 px-3 text-center text-slate-500 text-xs">Σ</td>
                  <td className="py-3.5 px-4 text-xs font-semibold text-slate-800">
                    Total consolidado ({filteredSuppliers.length} fornecedores)
                  </td>
                  <td className="py-3.5 px-4 text-slate-400 text-xs">—</td>
                  <td className="py-3.5 px-4 text-center text-xs font-semibold text-slate-800 tabular-nums">
                    {columnTotals.totalOrdens} {columnTotals.totalOrdens === 1 ? 'ordem' : 'ordens'}
                  </td>
                  <td className="py-3.5 px-4 text-right tabular-nums text-sm font-semibold text-teal-800">
                    {formatBRL(columnTotals.totalPagoNoMes)}
                  </td>
                  <td className="py-3.5 px-4 text-center text-slate-400 text-xs">—</td>
                </tr>
              </tfoot>
            )}
          </table>
        </div>

        {pageSize > 0 && totalPages > 1 && (
          <div className="px-4 py-3 border-t border-slate-100 flex flex-col sm:flex-row items-center justify-between gap-3 text-xs bg-slate-50/70">
            <span className="text-slate-600">
              Exibindo {filteredSuppliers.length.toLocaleString('pt-BR')} fornecedores
            </span>

            <div className="flex items-center gap-1.5 font-medium">
              <button
                type="button"
                onClick={() => setCurrentPage((p) => Math.max(1, p - 1))}
                disabled={currentPage === 1}
                aria-label="Página anterior"
                className="p-1.5 rounded-lg border border-slate-200 bg-white text-slate-600 hover:bg-slate-50 disabled:opacity-40 disabled:cursor-not-allowed cursor-pointer"
              >
                <ChevronLeft className="w-4 h-4" />
              </button>

              <span className="px-3 py-1 bg-white border border-slate-200 text-slate-800 rounded-lg tabular-nums">
                Página {currentPage} de {totalPages}
              </span>

              <button
                type="button"
                onClick={() => setCurrentPage((p) => Math.min(totalPages, p + 1))}
                disabled={currentPage === totalPages}
                aria-label="Próxima página"
                className="p-1.5 rounded-lg border border-slate-200 bg-white text-slate-600 hover:bg-slate-50 disabled:opacity-40 disabled:cursor-not-allowed cursor-pointer"
              >
                <ChevronRightIcon className="w-4 h-4" />
              </button>
            </div>
          </div>
        )}
      </SectionCard>
    </div>
  );
};
