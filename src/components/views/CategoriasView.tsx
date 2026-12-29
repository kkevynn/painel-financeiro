import React, { useState, useMemo, useEffect } from 'react';
import {
  FolderKanban,
  Plus,
  Trash2,
  Edit2,
  ChevronDown,
  ChevronUp,
  Tag,
  Search,
  SlidersHorizontal,
  Check,
  Layers,
  Building2,
  RotateCcw,
  Sparkles,
  CheckCircle2,
  AlertTriangle,
  X,
  DollarSign,
  PenLine,
  User,
} from 'lucide-react';
import { DashboardMetrics, CategoryDefinition, FileData } from '../../types';
import { formatBRL } from '../../utils/excelParser';
import { OrdemBancariaItem } from '../../utils/ordemBancariaParser';
import { isAdmin } from '../../utils/authService';
import { getMetasStore } from '../../utils/metasMensaisService';
import {
  getCategories,
  saveCategories,
  getSupplierOverrides,
  saveSupplierOverrideWithScope,
  saveSupplierOverridesBatchWithScope,
  removeSupplierOverride,
  groupSuppliersByCategory,
  resolveSupplierCategoryWithOrigin,
  autoCategorizeSuppliersFromFiles,
  DEFAULT_CATEGORIES,
  COLOR_MAP,
  COLOR_OPTIONS,
  subscribeToCategories,
  OverrideScope,
  CategoryResolutionOrigin,
  hasActiveInstitutionalCategory,
  isInstitutionalCategory,
} from '../../utils/categoryService';
import {
  getInstitutionalMoveSuggestion,
  InstitutionalMoveSuggestion,
  isUgDocument,
  matchSeededInstitutionalAgency,
} from '../../utils/institutionalTransfersService';
import {
  buildAutoBestNameDictionary,
  computeClassificationScoreboard,
  deduplicateSuppliersByCnpj,
  DeduplicatedSupplierRow,
  getSupplierAliases,
  removeSupplierAlias,
  saveSupplierAlias,
  setRuntimeAutoBestNameDict,
  subscribeSupplierAliases,
  suggestPublicEntityCategory,
} from '../../utils/supplierAliasService';
import {
  PageHeader,
  KpiCard,
  SectionCard,
  DATA_TABLE_CLASSES,
  Badge,
  InlineAlert,
  EmptyState,
  UiButton,
  formatCompactBRL,
} from '../common/ui';
import { PublicEntityRulesPanel } from '../PublicEntityRulesPanel';

interface CategoriasViewProps {
  metrics: DashboardMetrics;
  files?: FileData[];
  ordensBancariasList?: OrdemBancariaItem[] | null;
}

export const CategoriasView: React.FC<CategoriasViewProps> = ({
  metrics,
  files = [],
  ordensBancariasList = [],
}) => {
  const userIsAdmin = isAdmin();
  const [categories, setCategoriesState] = useState<CategoryDefinition[]>(() => getCategories());
  const [overrides, setOverrides] = useState<Record<string, string>>(() => getSupplierOverrides());
  const [aliases, setAliases] = useState<Record<string, string>>(() => getSupplierAliases());
  const [syncTick, setSyncTick] = useState(0);

  useEffect(() => {
    const unsubCat = subscribeToCategories(() => {
      setCategoriesState(getCategories());
      setOverrides(getSupplierOverrides());
      setSyncTick((t) => t + 1);
    });
    const unsubAlias = subscribeSupplierAliases(() => {
      setAliases(getSupplierAliases());
      setSyncTick((t) => t + 1);
    });
    return () => {
      unsubCat();
      unsubAlias();
    };
  }, []);

  // Workspace subtabs: 'classificar' | 'grupos' | 'gerenciar'
  const [activeSubTab, setActiveSubTab] = useState<'classificar' | 'grupos' | 'gerenciar'>('classificar');

  // Classification Worklist Filters (default: Pessoas jurídicas pendentes, sorted by descending value)
  const [searchTerm, setSearchTerm] = useState('');
  const [categoryFilter, setCategoryFilter] = useState<string>('pj_pendentes');
  const [minValueFilter, setMinValueFilter] = useState<number>(0);
  const [onlyTruncated, setOnlyTruncated] = useState<boolean>(false);
  const [overrideScope, setOverrideScope] = useState<OverrideScope>('root8');
  const [selectedSupplierKeys, setSelectedSupplierKeys] = useState<string[]>([]);
  const [bulkTargetCategory, setBulkTargetCategory] = useState<string>('');
  const [bulkPfTargetCategory, setBulkPfTargetCategory] = useState<string>('');
  const [confirmBulkPf, setConfirmBulkPf] = useState<boolean>(false);

  // Inline official name editing for CNPJ
  const [editingAliasCnpj, setEditingAliasCnpj] = useState<string | null>(null);
  const [editingAliasValue, setEditingAliasValue] = useState<string>('');

  // Grouped metrics expansion
  const [expandedCategoryId, setExpandedCategoryId] = useState<string | null>(null);

  // Category CRUD Form State
  const [editingCategory, setEditingCategory] = useState<CategoryDefinition | null>(null);
  const [isAddMode, setIsAddMode] = useState(false);
  const [formName, setFormName] = useState('');
  const [formColor, setFormColor] = useState('blue');
  const [formDesc, setFormDesc] = useState('');
  const [deletingCatId, setDeletingCatId] = useState<string | null>(null);
  const [confirmResetCategories, setConfirmResetCategories] = useState(false);
  const [infoAlert, setInfoAlert] = useState<string | null>(null);
  const [pendingInstitutionalMove, setPendingInstitutionalMove] = useState<{
    sup: DeduplicatedSupplierRow;
    newCategoryId: string;
    scope: OverrideScope;
    direction: 'add' | 'remove';
  } | null>(null);

  const hasInstitutionalGroup = useMemo(
    () => hasActiveInstitutionalCategory(categories),
    [categories]
  );

  const allSuppliers = metrics.consolidatedSuppliers || [];
  const grandTotal = metrics.grandTotalValue || 0;
  const empenhoFilesCount = useMemo(
    () => files.filter((f) => f.stage === 'natureza_despesa').length,
    [files]
  );

  // Dicionário automático CNPJ -> melhor nome (OBs, Publicação, Planilhas, Metas)
  const autoBestNameDict = useMemo(() => {
    const dict = buildAutoBestNameDictionary({
      files,
      ordensBancariasList,
      metasStore: getMetasStore(),
    });
    setRuntimeAutoBestNameDict(dict);
    return dict;
  }, [files, ordensBancariasList]);

  // Deduplicação por CNPJ de 14 dígitos + lista separada de sem CNPJ
  const deduped = useMemo(
    () => deduplicateSuppliersByCnpj(allSuppliers, autoBestNameDict, aliases),
    [allSuppliers, autoBestNameDict, aliases]
  );

  // Resolução efetiva para cada fornecedor único
  const resolvedByKey = useMemo(() => {
    void syncTick;
    const map = new Map<
      string,
      {
        category: CategoryDefinition;
        origin: CategoryResolutionOrigin;
        autoSubOrigin?: 'nome' | 'empenho';
        inheritedFromRoot8?: boolean;
        reason?: string;
        hasAutoSuggestion: boolean;
        autoCategoryName?: string;
        publicEntitySuggestion: { categoryId: string; ruleLabel: string; pattern: string } | null;
        institutionalMoveSuggestion: InstitutionalMoveSuggestion | null;
      }
    >();
    const emptyOverrides: Record<string, string> = {};

    for (const s of deduped.allUniqueSuppliers) {
      const cnpjArg =
        s.docType === 'pj'
          ? s.cnpj14
          : s.docType === 'pf'
          ? s.cpf11
          : s.docType === 'ug'
          ? s.ugCode || s.cnpjFormatted
          : '';
      const resolved = resolveSupplierCategoryWithOrigin(
        s.displayName,
        cnpjArg,
        categories,
        overrides,
        s.naturezasDespesa
      );
      const autoOnly = resolveSupplierCategoryWithOrigin(
        s.displayName,
        cnpjArg,
        categories,
        emptyOverrides,
        s.naturezasDespesa
      );
      const publicEntitySuggestion =
        resolved.category.id === 'cat_outros'
          ? suggestPublicEntityCategory(s.displayName) ||
            (s.rawName !== s.displayName ? suggestPublicEntityCategory(s.rawName) : null)
          : null;

      const institutionalMoveSuggestion = getInstitutionalMoveSuggestion({
        cnpj: cnpjArg,
        effectiveCategory: resolved.category,
        categories,
      });

      map.set(s.key, {
        ...resolved,
        hasAutoSuggestion:
          (autoOnly.origin === 'automatica' || autoOnly.origin === 'padrao_sistema') &&
          autoOnly.category.id !== 'cat_outros',
        autoCategoryName:
          autoOnly.origin === 'automatica' || autoOnly.origin === 'padrao_sistema'
            ? autoOnly.category.name
            : undefined,
        publicEntitySuggestion,
        institutionalMoveSuggestion,
      });
    }
    return map;
  }, [deduped.allUniqueSuppliers, categories, overrides, syncTick]);

  // Placar completo: quantidade e valor por origem (manual, pelo nome, pelos empenhos, pendente)
  const scoreboard = useMemo(
    () =>
      computeClassificationScoreboard(deduped.allUniqueSuppliers, (sup) => {
        const hit = resolvedByKey.get(sup.key);
        if (hit) return hit;
        const fallback = categories.find((c) => c.id === 'cat_outros') || DEFAULT_CATEGORIES[DEFAULT_CATEGORIES.length - 1];
        return { category: fallback, origin: 'padrao' };
      }),
    [deduped.allUniqueSuppliers, resolvedByKey, categories]
  );

  const truncatedRemainingCount = useMemo(
    () => deduped.allUniqueSuppliers.filter((s) => s.isTruncated).length,
    [deduped.allUniqueSuppliers]
  );

  // Agrupamento para aba "Painel por categoria"
  const categoryMetrics = useMemo(() => {
    if (!metrics.isProcessed || !metrics.consolidatedSuppliers) return [];
    return groupSuppliersByCategory(metrics.consolidatedSuppliers, categories, overrides);
  }, [metrics, categories, overrides, syncTick]);

  const handleReclassifyFromEmpenhos = () => {
    if (!userIsAdmin) return;
    autoCategorizeSuppliersFromFiles(files, allSuppliers, { silent: false });
    setSyncTick((t) => t + 1);
    setInfoAlert(
      'Classificação automática atualizada considerando nomes oficiais, dicionário multi-fonte e empenhos (ajustes manuais preservados).'
    );
    setTimeout(() => setInfoAlert(null), 5000);
  };

  const getSupplierDocKey = (sup: DeduplicatedSupplierRow): string => {
    if (sup.docType === 'pj' && sup.cnpj14) return sup.cnpj14;
    if (sup.docType === 'pf' && sup.cpf11) return sup.cpf11;
    if (sup.docType === 'ug' && sup.ugCode) return sup.ugCode;
    return '';
  };

  const applySupplierCategoryChange = (
    sup: DeduplicatedSupplierRow,
    newCategoryId: string,
    scope: OverrideScope = overrideScope
  ) => {
    if (!userIsAdmin) return;
    const info = resolvedByKey.get(sup.key);
    const docArg = getSupplierDocKey(sup);
    const isSeededOrUg =
      sup.docType === 'ug' ||
      Boolean(matchSeededInstitutionalAgency(docArg)) ||
      isUgDocument(docArg) ||
      info?.origin === 'padrao_sistema';
    let updated: Record<string, string>;
    if ((newCategoryId === 'cat_outros' || !newCategoryId) && !info?.hasAutoSuggestion && !isSeededOrUg) {
      updated = removeSupplierOverride(docArg || sup.displayName);
    } else {
      updated = saveSupplierOverrideWithScope(
        docArg,
        sup.displayName,
        newCategoryId || 'cat_outros',
        sup.docType === 'ug' || sup.docType === 'pf' ? 'exact14' : scope
      );
    }
    setOverrides(updated);
  };

  const handleSupplierCategoryChange = (
    sup: DeduplicatedSupplierRow,
    newCategoryId: string,
    scope: OverrideScope = overrideScope,
    skipConfirmation = false
  ) => {
    if (!userIsAdmin) return;
    const info = resolvedByKey.get(sup.key);
    const currentIsInst = isInstitutionalCategory(info?.category);
    const targetCat = categories.find((c) => c.id === newCategoryId);
    const targetIsInst = isInstitutionalCategory(targetCat);

    if (!skipConfirmation && currentIsInst !== targetIsInst) {
      setPendingInstitutionalMove({
        sup,
        newCategoryId,
        scope,
        direction: targetIsInst ? 'add' : 'remove',
      });
      return;
    }

    applySupplierCategoryChange(sup, newCategoryId, scope);
  };

  const handleRevertToAutomatic = (sup: DeduplicatedSupplierRow) => {
    if (!userIsAdmin) return;
    const docArg = getSupplierDocKey(sup);
    const updated = removeSupplierOverride(docArg || sup.displayName);
    setOverrides(updated);
  };

  const handleSaveOfficialAlias = (cnpj14: string) => {
    if (!userIsAdmin || !cnpj14) return;
    const trimmed = editingAliasValue.trim();
    if (!trimmed) {
      setAliases(removeSupplierAlias(cnpj14));
    } else {
      setAliases(saveSupplierAlias(cnpj14, trimmed));
    }
    setEditingAliasCnpj(null);
    setEditingAliasValue('');
  };

  const handleApplyBulkAssignment = () => {
    if (!userIsAdmin || !bulkTargetCategory || selectedSupplierKeys.length === 0) return;
    const selectedSet = new Set(selectedSupplierKeys);
    const batchItems: Array<{
      cnpj: string;
      supplierName: string;
      categoryId: string;
      scope: OverrideScope;
    }> = [];
    for (const sup of deduped.allUniqueSuppliers) {
      if (!selectedSet.has(sup.key)) continue;
      batchItems.push({
        cnpj: getSupplierDocKey(sup),
        supplierName: sup.displayName,
        categoryId: bulkTargetCategory,
        scope: overrideScope,
      });
    }
    if (batchItems.length === 0) return;
    const updated = saveSupplierOverridesBatchWithScope(batchItems);
    setOverrides(updated);
    setSelectedSupplierKeys([]);
    setBulkTargetCategory('');
  };

  const handleApplyBulkPfAssignment = () => {
    if (!userIsAdmin || !bulkPfTargetCategory || deduped.pessoaFisicaSuppliers.length === 0) return;
    const targetCat = categories.find((c) => c.id === bulkPfTargetCategory);
    const batchItems = deduped.pessoaFisicaSuppliers.map((sup) => ({
      cnpj: sup.cpf11,
      supplierName: sup.displayName,
      categoryId: bulkPfTargetCategory,
      scope: 'exact14' as OverrideScope,
    }));
    const updated = saveSupplierOverridesBatchWithScope(batchItems);
    setOverrides(updated);
    setConfirmBulkPf(false);
    setBulkPfTargetCategory('');
    setInfoAlert(
      `${batchItems.length.toLocaleString('pt-BR')} pessoas físicas classificadas como "${targetCat?.name || bulkPfTargetCategory}".`
    );
    setTimeout(() => setInfoAlert(null), 5000);
  };

  const toggleSelectSupplier = (key: string) => {
    setSelectedSupplierKeys((prev) =>
      prev.includes(key) ? prev.filter((k) => k !== key) : [...prev, key]
    );
  };

  const filteredSuppliers = useMemo(() => {
    const q = searchTerm.trim().toLowerCase();
    return deduped.allUniqueSuppliers
      .filter((sup) => {
        const resolved = resolvedByKey.get(sup.key);
        const currentCatId = resolved?.category.id || 'cat_outros';

        if (categoryFilter === 'pj_pendentes') {
          if (sup.docType !== 'pj' || currentCatId !== 'cat_outros' || isInstitutionalCategory(resolved?.category)) {
            return false;
          }
        } else if (categoryFilter === 'repasses') {
          if (!isInstitutionalCategory(resolved?.category)) return false;
        } else if (categoryFilter === 'pf') {
          if (sup.docType !== 'pf') return false;
        } else if (categoryFilter === 'sem_documento') {
          if (sup.docType !== 'sem_documento') return false;
        } else if (categoryFilter !== 'all') {
          if (currentCatId !== categoryFilter) return false;
        }

        if (minValueFilter > 0 && sup.totalValue < minValueFilter) return false;
        if (onlyTruncated && !sup.isTruncated) return false;

        if (q) {
          const hay = [
            sup.displayName,
            sup.rawName,
            ...sup.observedNames,
            sup.cnpjFormatted,
            sup.cnpj14,
            sup.cpf11,
            sup.ugCode || '',
            ...sup.naturezasDespesa,
            resolved?.reason || '',
          ]
            .join(' ')
            .toLowerCase();
          if (!hay.includes(q)) return false;
        }

        return true;
      })
      .sort((a, b) => b.totalValue - a.totalValue);
  }, [
    deduped.allUniqueSuppliers,
    resolvedByKey,
    categoryFilter,
    minValueFilter,
    onlyTruncated,
    searchTerm,
  ]);

  const toggleSelectAllFiltered = () => {
    const keys = filteredSuppliers.map((s) => s.key);
    const allSelected = keys.length > 0 && keys.every((k) => selectedSupplierKeys.includes(k));
    if (allSelected) {
      setSelectedSupplierKeys((prev) => prev.filter((k) => !keys.includes(k)));
    } else {
      setSelectedSupplierKeys((prev) => Array.from(new Set([...prev, ...keys])));
    }
  };

  // CRUD Categorias
  const handleOpenAddCategory = () => {
    if (!userIsAdmin) return;
    setIsAddMode(true);
    setEditingCategory(null);
    setFormName('');
    setFormColor('blue');
    setFormDesc('');
  };

  const handleOpenEditCategory = (cat: CategoryDefinition) => {
    if (!userIsAdmin) return;
    setIsAddMode(false);
    setEditingCategory(cat);
    setFormName(cat.name);
    setFormColor(cat.color);
    setFormDesc(cat.description || '');
  };

  const handleSaveCategoryForm = (e: React.FormEvent) => {
    e.preventDefault();
    if (!userIsAdmin || !formName.trim()) return;
    let updatedList: CategoryDefinition[] = [];
    if (isAddMode) {
      updatedList = [
        ...categories,
        {
          id: `cat_custom_${Date.now()}`,
          name: formName.trim(),
          color: formColor,
          description: formDesc.trim(),
          keywords: [],
          isDefault: false,
        },
      ];
    } else if (editingCategory) {
      updatedList = categories.map((cat) =>
        cat.id === editingCategory.id
          ? { ...cat, name: formName.trim(), color: formColor, description: formDesc.trim() }
          : cat
      );
    }
    setCategoriesState(updatedList);
    saveCategories(updatedList);
    setEditingCategory(null);
    setIsAddMode(false);
  };

  const executeDeleteCategory = (catId: string) => {
    if (!userIsAdmin) return;
    if (catId === 'cat_outros') {
      setInfoAlert('A categoria "Não Classificados" é padrão do sistema e não pode ser removida.');
      setTimeout(() => setInfoAlert(null), 3500);
      return;
    }
    const updatedCategories = categories.filter((c) => c.id !== catId);
    setCategoriesState(updatedCategories);
    saveCategories(updatedCategories);
    const currentOverrides = getSupplierOverrides();
    const newOverrides = { ...currentOverrides };
    Object.keys(newOverrides).forEach((k) => {
      if (newOverrides[k] === catId) delete newOverrides[k];
    });
    localStorage.setItem('sigecon_supplier_category_overrides', JSON.stringify(newOverrides));
    setOverrides(newOverrides);
    setDeletingCatId(null);
  };

  const executeResetDefaults = () => {
    if (!userIsAdmin) return;
    setCategoriesState(DEFAULT_CATEGORIES);
    saveCategories(DEFAULT_CATEGORIES);
    setConfirmResetCategories(false);
  };

  return (
    <div className="space-y-6">
      <PageHeader
        title="Categorias de Fornecedores"
        subtitle="Placar focado em Pessoas Jurídicas (CNPJ de 14 dígitos), com Pessoas Físicas (CPF) e Sem documento separados."
        actions={
          metrics.isProcessed && userIsAdmin ? (
            <UiButton
              variant="secondary"
              size="sm"
              onClick={handleReclassifyFromEmpenhos}
              title={
                empenhoFilesCount > 0
                  ? `Reaplicar classificação automática por nome e ${empenhoFilesCount} planilha(s) de empenhos`
                  : 'Reaplicar classificação automática pelos nomes oficiais'
              }
            >
              <Sparkles className="w-4 h-4 text-sky-700" />
              <span>Reclassificar automaticamente</span>
            </UiButton>
          ) : undefined
        }
      />

      {/* Placar de classificação: Pessoas Jurídicas (principal) + Repasses institucionais, PF e Sem documento */}
      <div
        className={`grid grid-cols-1 sm:grid-cols-2 ${
          hasInstitutionalGroup ? 'lg:grid-cols-5' : 'lg:grid-cols-4'
        } gap-4`}
      >
        <KpiCard
          label="Pessoas jurídicas classificadas"
          value={`${scoreboard.classifiedCount.toLocaleString('pt-BR')} de ${scoreboard.totalCount.toLocaleString('pt-BR')}`}
          support={`${scoreboard.classifiedCountPct.toFixed(1).replace('.', ',')}% · Manual: ${scoreboard.byOrigin.manual.count} · Nome: ${scoreboard.byOrigin.nome.count} · Empenhos: ${scoreboard.byOrigin.empenho.count}`}
          tone="emerald"
          icon={<CheckCircle2 className="w-4 h-4" />}
        />
        <KpiCard
          label="Valor classificado (PJ)"
          value={formatCompactBRL(scoreboard.classifiedValue)}
          fullValue={`${formatBRL(scoreboard.classifiedValue)} de ${formatBRL(scoreboard.totalValue)}`}
          support={`${scoreboard.classifiedValuePct.toFixed(1).replace('.', ',')}% de ${formatCompactBRL(scoreboard.totalValue)} · Pendente: ${formatCompactBRL(scoreboard.unclassifiedValue)}`}
          tone="teal"
          icon={<DollarSign className="w-4 h-4" />}
        />
        {hasInstitutionalGroup && (
          <KpiCard
            label="Repasses institucionais"
            value={scoreboard.repassesCount.toLocaleString('pt-BR')}
            fullValue={`${scoreboard.repassesCount.toLocaleString('pt-BR')} órgãos · ${formatBRL(scoreboard.repassesValue)}`}
            support={`${formatCompactBRL(scoreboard.repassesValue)} · Fora do placar de PJ`}
            tone="violet"
            icon={<Layers className="w-4 h-4" />}
          />
        )}
        <KpiCard
          label="Pessoas físicas"
          value={scoreboard.pfCount.toLocaleString('pt-BR')}
          fullValue={`${scoreboard.pfCount.toLocaleString('pt-BR')} fornecedores · ${formatBRL(scoreboard.pfValue)}`}
          support={`${formatCompactBRL(scoreboard.pfValue)} · Não entram como pendentes`}
          tone="sky"
          icon={<User className="w-4 h-4" />}
        />
        <KpiCard
          label="Sem documento"
          value={scoreboard.semDocumentoCount.toLocaleString('pt-BR')}
          fullValue={`${scoreboard.semDocumentoCount.toLocaleString('pt-BR')} fornecedores · ${formatBRL(scoreboard.semDocumentoValue)}`}
          support={`${formatCompactBRL(scoreboard.semDocumentoValue)} · ${autoBestNameDict.resolvedTruncatedCount} truncados resolvidos`}
          tone="slate"
          icon={<AlertTriangle className="w-4 h-4" />}
        />
      </div>

      {/* Sub-navigation Tabs */}
      <div className="flex flex-wrap items-center gap-1.5 bg-white p-1.5 rounded-xl border border-slate-200 shadow-2xs w-fit max-w-full overflow-x-auto">
        <button
          type="button"
          onClick={() => setActiveSubTab('classificar')}
          className={`px-3.5 py-2 rounded-lg text-xs font-medium inline-flex items-center gap-2 transition cursor-pointer shrink-0 ${
            activeSubTab === 'classificar'
              ? 'bg-emerald-700 text-white shadow-2xs'
              : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
          }`}
        >
          <Building2 className="w-4 h-4" />
          <span>Fila de classificação</span>
          {scoreboard.unclassifiedCount > 0 && (
            <span
              className={`px-1.5 py-0.5 rounded-md text-xs font-medium tabular-nums ${
                activeSubTab === 'classificar'
                  ? 'bg-emerald-800 text-emerald-50'
                  : 'bg-amber-100 text-amber-900'
              }`}
            >
              {scoreboard.unclassifiedCount}
            </span>
          )}
        </button>

        <button
          type="button"
          onClick={() => setActiveSubTab('grupos')}
          className={`px-3.5 py-2 rounded-lg text-xs font-medium inline-flex items-center gap-2 transition cursor-pointer shrink-0 ${
            activeSubTab === 'grupos'
              ? 'bg-emerald-700 text-white shadow-2xs'
              : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
          }`}
        >
          <Layers className="w-4 h-4" />
          <span>Painel por categoria</span>
        </button>

        <button
          type="button"
          onClick={() => setActiveSubTab('gerenciar')}
          className={`px-3.5 py-2 rounded-lg text-xs font-medium inline-flex items-center gap-2 transition cursor-pointer shrink-0 ${
            activeSubTab === 'gerenciar'
              ? 'bg-emerald-700 text-white shadow-2xs'
              : 'text-slate-600 hover:bg-slate-100 hover:text-slate-900'
          }`}
        >
          <SlidersHorizontal className="w-4 h-4" />
          <span>Gerenciar categorias e regras ({categories.length})</span>
        </button>
      </div>

      {infoAlert && (
        <InlineAlert
          tipo="aviso"
          action={
            <button
              type="button"
              onClick={() => setInfoAlert(null)}
              aria-label="Fechar aviso"
              className="p-1 text-amber-800 hover:bg-amber-100 rounded-md cursor-pointer"
            >
              <X className="w-4 h-4" />
            </button>
          }
        >
          {infoAlert}
        </InlineAlert>
      )}

      {pendingInstitutionalMove && userIsAdmin && (
        <InlineAlert
          tipo="aviso"
          title={
            pendingInstitutionalMove.direction === 'add'
              ? 'Mover para Repasses e obrigações institucionais?'
              : 'Remover de Repasses e obrigações institucionais?'
          }
          action={
            <div className="flex items-center gap-2">
              <UiButton
                variant="secondary"
                size="sm"
                onClick={() => setPendingInstitutionalMove(null)}
              >
                Cancelar
              </UiButton>
              <UiButton
                variant="primary"
                size="sm"
                onClick={() => {
                  const move = pendingInstitutionalMove;
                  setPendingInstitutionalMove(null);
                  applySupplierCategoryChange(move.sup, move.newCategoryId, move.scope);
                }}
              >
                <Check className="w-3.5 h-3.5" />
                <span>Confirmar</span>
              </UiButton>
            </div>
          }
        >
          {pendingInstitutionalMove.direction === 'add' ? (
            <>
              <strong>{pendingInstitutionalMove.sup.displayName}</strong> passará a contar no grupo
              de <strong>Repasses institucionais</strong>, saindo do placar de fornecedores, das
              metas mensais (salvo meta manual) e da lista detalhada de pendências.
            </>
          ) : (
            <>
              <strong>{pendingInstitutionalMove.sup.displayName}</strong> sairá do grupo de{' '}
              <strong>Repasses institucionais</strong> e voltará a ser tratado como fornecedor
              normal em metas, placar e pendências.
            </>
          )}
        </InlineAlert>
      )}

      {/* SUB-TAB 1: FILA DE CLASSIFICAÇÃO (PENDENTES / TODOS / SEM CNPJ) */}
      {activeSubTab === 'classificar' && (
        <div className="space-y-4">
          {!metrics.isProcessed ? (
            <EmptyState
              icon={<FolderKanban className="w-6 h-6" />}
              title="Nenhum dado importado para classificação"
              description="Faça o upload de suas planilhas na aba de Importações para carregar a lista de credores."
            />
          ) : (
            <SectionCard
              noPadding
              title="Lista de trabalho de classificação"
              subtitle={`${filteredSuppliers.length} de ${deduped.allUniqueSuppliers.length} credores únicos exibidos (ordenados do maior para o menor valor)`}
            >
              {/* Barra de filtros */}
              <div className="px-4 sm:px-5 py-3.5 border-b border-slate-100 space-y-3">
                <div className="flex flex-col lg:flex-row lg:items-center justify-between gap-3">
                  <div className="relative flex-1 max-w-md">
                    <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                    <input
                      type="text"
                      placeholder="Buscar por razão social, nome oficial, CNPJ ou CPF..."
                      aria-label="Buscar fornecedor para classificar"
                      value={searchTerm}
                      onChange={(e) => setSearchTerm(e.target.value)}
                      className="w-full pl-9 pr-3 py-1.5 bg-white border border-slate-200 rounded-lg text-sm text-slate-800 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600"
                    />
                  </div>

                  <div className="flex flex-wrap items-center gap-2">
                    <div className="flex flex-wrap items-center gap-1 bg-slate-100 p-1 rounded-lg">
                      <button
                        type="button"
                        onClick={() => {
                          setCategoryFilter('pj_pendentes');
                          setConfirmBulkPf(false);
                        }}
                        className={`px-2.5 py-1 rounded-md text-xs font-medium transition cursor-pointer ${
                          categoryFilter === 'pj_pendentes'
                            ? 'bg-white text-amber-800 shadow-2xs'
                            : 'text-slate-600 hover:text-amber-800'
                        }`}
                      >
                        Pessoas jurídicas pendentes ({scoreboard.unclassifiedCount})
                      </button>
                      {hasInstitutionalGroup && (
                        <button
                          type="button"
                          onClick={() => {
                            setCategoryFilter('repasses');
                            setConfirmBulkPf(false);
                          }}
                          className={`px-2.5 py-1 rounded-md text-xs font-medium transition cursor-pointer ${
                            categoryFilter === 'repasses'
                              ? 'bg-white text-violet-800 shadow-2xs'
                              : 'text-slate-600 hover:text-violet-800'
                          }`}
                        >
                          Repasses institucionais ({scoreboard.repassesCount})
                        </button>
                      )}
                      <button
                        type="button"
                        onClick={() => {
                          setCategoryFilter('pf');
                          setConfirmBulkPf(false);
                        }}
                        className={`px-2.5 py-1 rounded-md text-xs font-medium transition cursor-pointer ${
                          categoryFilter === 'pf'
                            ? 'bg-white text-sky-800 shadow-2xs'
                            : 'text-slate-600 hover:text-sky-800'
                        }`}
                      >
                        Pessoas físicas ({scoreboard.pfCount})
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setCategoryFilter('sem_documento');
                          setConfirmBulkPf(false);
                        }}
                        className={`px-2.5 py-1 rounded-md text-xs font-medium transition cursor-pointer ${
                          categoryFilter === 'sem_documento'
                            ? 'bg-white text-slate-900 shadow-2xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Sem documento ({scoreboard.semDocumentoCount})
                      </button>
                      <button
                        type="button"
                        onClick={() => {
                          setCategoryFilter('all');
                          setConfirmBulkPf(false);
                        }}
                        className={`px-2.5 py-1 rounded-md text-xs font-medium transition cursor-pointer ${
                          categoryFilter === 'all'
                            ? 'bg-white text-slate-900 shadow-2xs'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Todos ({scoreboard.allSuppliersCount})
                      </button>
                    </div>

                    <select
                      value={
                        categoryFilter !== 'all' &&
                        categoryFilter !== 'pj_pendentes' &&
                        categoryFilter !== 'repasses' &&
                        categoryFilter !== 'pf' &&
                        categoryFilter !== 'sem_documento'
                          ? categoryFilter
                          : ''
                      }
                      onChange={(e) => {
                        setCategoryFilter(e.target.value || 'all');
                        setConfirmBulkPf(false);
                      }}
                      aria-label="Filtrar por categoria"
                      className="px-2.5 py-1.5 bg-white border border-slate-200 rounded-lg text-xs font-medium text-slate-700 cursor-pointer"
                    >
                      <option value="">Por categoria...</option>
                      {categories.map((c) => (
                        <option key={c.id} value={c.id}>
                          {c.name}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>

                {/* Ação em lote exclusiva para aba Pessoas Físicas (admin, com confirmação inline) */}
                {userIsAdmin && categoryFilter === 'pf' && deduped.pessoaFisicaCount > 0 && (
                  <div className="bg-sky-50/80 border border-sky-200 px-3.5 py-2.5 rounded-xl space-y-2.5">
                    <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2.5">
                      <div className="flex items-center gap-2 text-xs text-sky-950">
                        <User className="w-4 h-4 text-sky-700 shrink-0" />
                        <span>
                          <strong>{deduped.pessoaFisicaCount.toLocaleString('pt-BR')}</strong> pessoas físicas
                          ({formatBRL(scoreboard.pfValue)}) — não entram como pendentes por padrão.
                        </span>
                      </div>

                      <div className="flex flex-wrap items-center gap-2">
                        <select
                          value={bulkPfTargetCategory}
                          onChange={(e) => {
                            setBulkPfTargetCategory(e.target.value);
                            setConfirmBulkPf(false);
                          }}
                          aria-label="Classificar todas as pessoas físicas como"
                          className="px-2.5 py-1.5 bg-white border border-sky-300 rounded-lg text-xs font-medium text-slate-800 cursor-pointer"
                        >
                          <option value="">Classificar todas como...</option>
                          {categories.map((c) => (
                            <option key={c.id} value={c.id}>
                              {c.name}
                            </option>
                          ))}
                        </select>
                        <UiButton
                          variant="primary"
                          size="sm"
                          disabled={!bulkPfTargetCategory}
                          onClick={() => setConfirmBulkPf(true)}
                        >
                          Classificar todas como...
                        </UiButton>
                      </div>
                    </div>

                    {confirmBulkPf && bulkPfTargetCategory && (
                      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 pt-2 border-t border-sky-200/80 text-xs text-sky-950">
                        <span>
                          Confirmar classificação em lote de{' '}
                          <strong>{deduped.pessoaFisicaCount.toLocaleString('pt-BR')} pessoas físicas</strong>{' '}
                          para{' '}
                          <strong>
                            {categories.find((c) => c.id === bulkPfTargetCategory)?.name || bulkPfTargetCategory}
                          </strong>
                          ?
                        </span>
                        <div className="flex items-center gap-2 shrink-0">
                          <UiButton
                            variant="primary"
                            size="sm"
                            onClick={handleApplyBulkPfAssignment}
                          >
                            <Check className="w-3.5 h-3.5" />
                            <span>Confirmar ({deduped.pessoaFisicaCount.toLocaleString('pt-BR')})</span>
                          </UiButton>
                          <UiButton
                            variant="secondary"
                            size="sm"
                            onClick={() => setConfirmBulkPf(false)}
                          >
                            Cancelar
                          </UiButton>
                        </div>
                      </div>
                    )}
                  </div>
                )}

                {/* Filtros avançados + escopo raiz 8 dígitos vs exato 14 dígitos */}
                <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
                  <div className="flex flex-wrap items-center gap-3">
                    <label className="inline-flex items-center gap-1.5">
                      <span>Valor mínimo:</span>
                      <select
                        value={minValueFilter}
                        onChange={(e) => setMinValueFilter(Number(e.target.value))}
                        className="px-2 py-1 bg-white border border-slate-200 rounded-md text-xs text-slate-700"
                      >
                        <option value={0}>Qualquer valor</option>
                        <option value={10000}>≥ R$ 10 mil</option>
                        <option value={50000}>≥ R$ 50 mil</option>
                        <option value={100000}>≥ R$ 100 mil</option>
                        <option value={500000}>≥ R$ 500 mil</option>
                      </select>
                    </label>

                    <label className="inline-flex items-center gap-1.5 cursor-pointer select-none">
                      <input
                        type="checkbox"
                        checked={onlyTruncated}
                        onChange={(e) => setOnlyTruncated(e.target.checked)}
                        className="rounded border-slate-300 text-emerald-600 accent-emerald-600"
                      />
                      <span>Somente nome truncado ({truncatedRemainingCount})</span>
                    </label>
                  </div>

                  {userIsAdmin && (
                    <div className="flex items-center gap-2">
                      <span className="text-slate-500">Ao classificar CNPJ manualmente:</span>
                      <select
                        value={overrideScope}
                        onChange={(e) => setOverrideScope(e.target.value as OverrideScope)}
                        className="px-2 py-1 bg-white border border-slate-200 rounded-md text-xs font-medium text-slate-700"
                        title="Define se a classificação manual vale para todas as filiais da raiz de 8 dígitos ou somente para o CNPJ exato de 14 dígitos"
                      >
                        <option value="root8">Herdar pela raiz (8 dígitos / filiais)</option>
                        <option value="exact14">Somente este CNPJ (14 dígitos)</option>
                      </select>
                    </div>
                  )}
                </div>

                {/* Barra de ação em lote */}
                {userIsAdmin && selectedSupplierKeys.length > 0 && (
                  <div className="bg-emerald-50/80 border border-emerald-200 px-3.5 py-2.5 rounded-xl flex flex-col sm:flex-row sm:items-center justify-between gap-3">
                    <div className="flex items-center gap-2">
                      <Badge tone="emerald">{selectedSupplierKeys.length}</Badge>
                      <span className="text-xs font-medium text-emerald-950">
                        {selectedSupplierKeys.length === 1
                          ? 'fornecedor selecionado'
                          : 'fornecedores selecionados'}
                      </span>
                    </div>

                    <div className="flex flex-wrap items-center gap-2">
                      <select
                        value={bulkTargetCategory}
                        onChange={(e) => setBulkTargetCategory(e.target.value)}
                        aria-label="Classificar selecionados como"
                        className="px-3 py-1.5 bg-white border border-emerald-300 rounded-lg text-xs font-medium text-slate-800 cursor-pointer"
                      >
                        <option value="">Classificar selecionados como...</option>
                        {categories.map((c) => (
                          <option key={c.id} value={c.id}>
                            {c.name}
                          </option>
                        ))}
                      </select>

                      <UiButton
                        variant="primary"
                        size="sm"
                        onClick={handleApplyBulkAssignment}
                        disabled={!bulkTargetCategory}
                      >
                        <Check className="w-3.5 h-3.5" />
                        <span>Aplicar em lote</span>
                      </UiButton>

                      <UiButton
                        variant="ghost"
                        size="sm"
                        onClick={() => setSelectedSupplierKeys([])}
                      >
                        Limpar
                      </UiButton>
                    </div>
                  </div>
                )}
              </div>

              {/* Tabela */}
              <div className={DATA_TABLE_CLASSES.container}>
                <table className={DATA_TABLE_CLASSES.table}>
                  <thead className={DATA_TABLE_CLASSES.thead}>
                    <tr>
                      {userIsAdmin && (
                        <th className={`${DATA_TABLE_CLASSES.th} text-center w-10`}>
                          <input
                            type="checkbox"
                            aria-label="Selecionar todos filtrados"
                            checked={
                              filteredSuppliers.length > 0 &&
                              filteredSuppliers.every((s) => selectedSupplierKeys.includes(s.key))
                            }
                            onChange={toggleSelectAllFiltered}
                            className="rounded border-slate-300 text-emerald-600 cursor-pointer accent-emerald-600"
                          />
                        </th>
                      )}
                      <th className={DATA_TABLE_CLASSES.th}>Favorecido / Nome oficial</th>
                      <th className={DATA_TABLE_CLASSES.th}>CNPJ / CPF</th>
                      <th className={DATA_TABLE_CLASSES.thRight}>Valor total (R$)</th>
                      <th className={`${DATA_TABLE_CLASSES.th} text-center`}>Categoria e origem</th>
                    </tr>
                  </thead>
                  <tbody className={DATA_TABLE_CLASSES.tbody}>
                    {filteredSuppliers.length === 0 ? (
                      <tr>
                        <td colSpan={userIsAdmin ? 5 : 4} className="py-12 text-center text-sm text-slate-500">
                          Nenhum fornecedor localizado com os filtros aplicados.
                        </td>
                      </tr>
                    ) : (
                      filteredSuppliers.map((sup) => {
                        const isSelected = selectedSupplierKeys.includes(sup.key);
                        const resolved = resolvedByKey.get(sup.key);
                        const currentCatId = resolved?.category.id || 'cat_outros';
                        const isUnclassified = currentCatId === 'cat_outros';
                        const catObj =
                          resolved?.category ||
                          categories.find((c) => c.id === currentCatId) ||
                          categories.find((c) => c.id === 'cat_outros');
                        const theme = COLOR_MAP[catObj?.color || 'slate'] || COLOR_MAP.slate;
                        const origin = resolved?.origin || 'padrao';
                        const pubSug = resolved?.publicEntitySuggestion;
                        const pubSugCat = pubSug
                          ? categories.find((c) => c.id === pubSug.categoryId)
                          : null;
                        const isEditingAlias =
                          sup.hasValidCnpj14 && editingAliasCnpj === sup.cnpj14;

                        return (
                          <tr
                            key={sup.key}
                            className={`${DATA_TABLE_CLASSES.tr} ${
                              isSelected ? 'bg-emerald-50/70' : ''
                            } ${!isUnclassified ? `border-l-4 ${theme.borderLeft}` : 'border-l-4 border-l-transparent'}`}
                          >
                            {userIsAdmin && (
                              <td className={`${DATA_TABLE_CLASSES.td} text-center`}>
                                <input
                                  type="checkbox"
                                  aria-label={`Selecionar ${sup.displayName}`}
                                  checked={isSelected}
                                  onChange={() => toggleSelectSupplier(sup.key)}
                                  className="rounded border-slate-300 text-emerald-600 cursor-pointer accent-emerald-600"
                                />
                              </td>
                            )}

                            <td className={`${DATA_TABLE_CLASSES.td} max-w-md`}>
                              {isEditingAlias ? (
                                <div className="flex items-center gap-1.5">
                                  <input
                                    type="text"
                                    value={editingAliasValue}
                                    onChange={(e) => setEditingAliasValue(e.target.value)}
                                    placeholder="Digite o nome oficial deste CNPJ..."
                                    className="flex-1 px-2.5 py-1 text-xs border border-emerald-400 rounded-md bg-white text-slate-900"
                                    autoFocus
                                  />
                                  <button
                                    type="button"
                                    onClick={() => handleSaveOfficialAlias(sup.cnpj14)}
                                    className="px-2 py-1 bg-emerald-700 text-white rounded-md text-xs font-medium cursor-pointer"
                                  >
                                    Salvar
                                  </button>
                                  <button
                                    type="button"
                                    onClick={() => {
                                      setEditingAliasCnpj(null);
                                      setEditingAliasValue('');
                                    }}
                                    className="px-2 py-1 bg-slate-100 text-slate-700 rounded-md text-xs cursor-pointer"
                                  >
                                    Cancelar
                                  </button>
                                </div>
                              ) : (
                                <div className="space-y-1">
                                  <div className="flex items-center gap-2 flex-wrap">
                                    {!isUnclassified && (
                                      <span
                                        className={`w-2.5 h-2.5 rounded-full shrink-0 ${theme.badge}`}
                                        title={`Categoria: ${catObj?.name}`}
                                      />
                                    )}
                                    <span
                                      className="font-medium text-slate-900"
                                      title={
                                        sup.observedNames.length > 1
                                          ? `Nomes observados nas planilhas: ${sup.observedNames.join(' | ')}`
                                          : sup.displayName
                                      }
                                    >
                                      {sup.displayName}
                                    </span>

                                    {sup.isTruncated && (
                                      <Badge tone="amber">Nome truncado</Badge>
                                    )}
                                    {sup.hasManualAlias && (
                                      <Badge tone="emerald">Nome oficial</Badge>
                                    )}
                                    {!sup.hasManualAlias && sup.resolvedFromAutoDict && (
                                      <Badge tone="sky">Completo via fontes</Badge>
                                    )}
                                    {sup.docType === 'ug' && (
                                      <Badge tone="violet">UG</Badge>
                                    )}
                                    {sup.docType === 'pf' && (
                                      <Badge tone="sky">Pessoa física</Badge>
                                    )}
                                    {sup.docType === 'sem_documento' && (
                                      <Badge tone="slate">Sem documento</Badge>
                                    )}

                                    {userIsAdmin && sup.hasValidCnpj14 && (
                                      <button
                                        type="button"
                                        onClick={() => {
                                          setEditingAliasCnpj(sup.cnpj14);
                                          setEditingAliasValue(sup.displayName);
                                        }}
                                        className="text-slate-400 hover:text-emerald-700 cursor-pointer"
                                        title="Definir nome oficial para este CNPJ"
                                      >
                                        <PenLine className="w-3.5 h-3.5" />
                                      </button>
                                    )}
                                  </div>

                                  {sup.rawName !== sup.displayName && (
                                    <p className="text-[11px] text-slate-500 truncate">
                                      Origem SIGEF: {sup.rawName}
                                    </p>
                                  )}

                                  {sup.naturezasDespesa.length > 0 && (
                                    <p
                                      className="text-xs text-slate-500 truncate"
                                      title={sup.naturezasDespesa.join(' | ')}
                                    >
                                      Empenho: {sup.naturezasDespesa[0]}
                                    </p>
                                  )}

                                  {resolved?.institutionalMoveSuggestion && (
                                    <div className="flex items-center gap-2 pt-0.5 flex-wrap">
                                      <span className="text-xs text-violet-800 bg-violet-50 border border-violet-200 rounded-md px-2 py-0.5">
                                        {resolved.institutionalMoveSuggestion.label} (
                                        {resolved.institutionalMoveSuggestion.reason})
                                      </span>
                                      {userIsAdmin && (
                                        <button
                                          type="button"
                                          onClick={() =>
                                            handleSupplierCategoryChange(
                                              sup,
                                              resolved.institutionalMoveSuggestion!.categoryId
                                            )
                                          }
                                          className="px-2 py-0.5 rounded-md bg-violet-700 hover:bg-violet-800 text-white text-xs font-medium cursor-pointer"
                                        >
                                          Aceitar
                                        </button>
                                      )}
                                    </div>
                                  )}

                                  {pubSug && pubSugCat && (
                                    <div className="flex items-center gap-2 pt-0.5">
                                      <span className="text-xs text-sky-800 bg-sky-50 border border-sky-200 rounded-md px-2 py-0.5">
                                        Sugestão ({pubSug.ruleLabel}):{' '}
                                        <strong>{pubSugCat.name.split(',')[0]}</strong>
                                      </span>
                                      {userIsAdmin && (
                                        <button
                                          type="button"
                                          onClick={() =>
                                            handleSupplierCategoryChange(sup, pubSug.categoryId)
                                          }
                                          className="px-2 py-0.5 rounded-md bg-emerald-700 hover:bg-emerald-800 text-white text-xs font-medium cursor-pointer"
                                        >
                                          Aceitar
                                        </button>
                                      )}
                                    </div>
                                  )}
                                </div>
                              )}
                            </td>

                            <td className={`${DATA_TABLE_CLASSES.td} font-mono text-xs text-slate-600 whitespace-nowrap`}>
                              {sup.cnpjFormatted}
                            </td>

                            <td className={`${DATA_TABLE_CLASSES.tdNum} font-medium text-slate-900`}>
                              {formatBRL(sup.totalValue)}
                            </td>

                            <td className={`${DATA_TABLE_CLASSES.td} text-center`}>
                              <div className="flex flex-col items-center justify-center gap-1">
                                <select
                                  value={currentCatId}
                                  disabled={!userIsAdmin}
                                  onChange={(e) =>
                                    handleSupplierCategoryChange(sup, e.target.value)
                                  }
                                  aria-label={`Categoria de ${sup.displayName}`}
                                  className={`w-full max-w-xs text-xs font-medium rounded-lg px-2.5 py-1.5 border transition ${
                                    userIsAdmin ? 'cursor-pointer' : 'opacity-75 cursor-not-allowed'
                                  } ${
                                    isUnclassified
                                      ? 'bg-amber-50 text-amber-900 border-amber-300'
                                      : `${theme.badgeText}`
                                  }`}
                                >
                                  {categories.map((c) => (
                                    <option key={c.id} value={c.id}>
                                      {c.id === 'cat_outros' ? 'Não classificado' : c.name}
                                    </option>
                                  ))}
                                </select>

                                <div className="flex items-center justify-center gap-2 text-xs flex-wrap">
                                  {origin === 'padrao_sistema' && (
                                    <span
                                      className="text-violet-700 font-medium"
                                      title={resolved?.reason || 'Classificação padrão institucional'}
                                    >
                                      Padrão (Repasse)
                                    </span>
                                  )}
                                  {origin === 'automatica' && (
                                    <span
                                      className="text-sky-700"
                                      title={resolved?.reason || 'Classificação automática'}
                                    >
                                      {resolved?.autoSubOrigin === 'nome'
                                        ? 'Pelo nome'
                                        : 'Pelos empenhos'}
                                    </span>
                                  )}
                                  {origin === 'manual' && (
                                    <>
                                      <span className="text-slate-600">
                                        {resolved?.inheritedFromRoot8
                                          ? 'Manual (raiz 8 dígitos)'
                                          : 'Manual'}
                                      </span>
                                      {userIsAdmin && resolved?.hasAutoSuggestion && (
                                        <button
                                          type="button"
                                          onClick={() => handleRevertToAutomatic(sup)}
                                          className="text-sky-700 hover:text-sky-900 underline cursor-pointer"
                                          title={`Voltar para automática: ${resolved.autoCategoryName}`}
                                        >
                                          Usar automática
                                        </button>
                                      )}
                                    </>
                                  )}
                                  {userIsAdmin &&
                                    categoryFilter === 'repasses' &&
                                    isInstitutionalCategory(catObj) && (
                                      <button
                                        type="button"
                                        onClick={() =>
                                          handleSupplierCategoryChange(sup, 'cat_outros')
                                        }
                                        className="text-rose-700 hover:text-rose-900 underline cursor-pointer"
                                        title="Remover órgão de Repasses institucionais"
                                      >
                                        Remover de Repasses
                                      </button>
                                    )}
                                </div>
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
          )}
        </div>
      )}

      {/* SUB-TAB 2: PAINEL POR CATEGORIA */}
      {activeSubTab === 'grupos' && (
        <div className="space-y-4">
          {!metrics.isProcessed ? (
            <EmptyState
              icon={<FolderKanban className="w-6 h-6" />}
              title="Nenhum dado importado para o painel"
              description="Carregue e processe as planilhas para visualizar os totais agrupados por categoria."
            />
          ) : (
            <div className="space-y-4">
              {categoryMetrics.map((catMetric) => {
                const { category, totalValue, totalCount, suppliers } = catMetric;
                const theme = COLOR_MAP[category.color] || COLOR_MAP.slate;
                const isExpanded = expandedCategoryId === category.id;
                const percentOfTotal = grandTotal > 0 ? (totalValue / grandTotal) * 100 : 0;

                return (
                  <div
                    key={category.id}
                    className={`bg-white rounded-xl border ${theme.border} shadow-2xs overflow-hidden`}
                  >
                    <div className={`p-4 sm:p-5 ${theme.bgLight} border-b ${theme.border}`}>
                      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-4">
                        <div className="flex items-start gap-3 min-w-0">
                          <div
                            className={`w-9 h-9 rounded-lg ${theme.badge} text-white flex items-center justify-center shrink-0`}
                          >
                            <Tag className="w-4 h-4" />
                          </div>
                          <div className="min-w-0">
                            <div className="flex items-center gap-2 flex-wrap">
                              <h3 className={`text-base font-semibold ${theme.text}`}>
                                {category.name}
                              </h3>
                              <span
                                className={`text-xs font-medium px-2 py-0.5 rounded-md border tabular-nums ${theme.badgeText}`}
                              >
                                {totalCount} {totalCount === 1 ? 'credor' : 'credores'}
                              </span>
                            </div>
                            {category.description && (
                              <p className="text-xs text-slate-600 mt-0.5 line-clamp-1">
                                {category.description}
                              </p>
                            )}
                          </div>
                        </div>

                        <div className="text-left sm:text-right shrink-0">
                          <span className="text-xs text-slate-500 block">Valor total</span>
                          <span className="text-lg font-semibold text-slate-900 font-mono tabular-nums block">
                            {formatBRL(totalValue)}
                          </span>
                          <span className="text-xs text-slate-600 tabular-nums">
                            {percentOfTotal.toFixed(1).replace('.', ',')}% do total
                          </span>
                        </div>
                      </div>

                      <div className="mt-4 pt-3 border-t border-slate-200/70 flex items-center justify-between gap-4 text-xs">
                        <div className="flex-1 bg-slate-200/80 h-2 rounded-full overflow-hidden">
                          <div
                            className={`h-full ${theme.badge}`}
                            style={{ width: `${Math.min(100, percentOfTotal)}%` }}
                          />
                        </div>
                        <button
                          type="button"
                          onClick={() => setExpandedCategoryId(isExpanded ? null : category.id)}
                          className={`text-xs font-medium ${theme.accent} hover:underline inline-flex items-center gap-1 cursor-pointer shrink-0`}
                        >
                          <span>{isExpanded ? 'Ocultar lista' : `Ver ${suppliers.length} credores`}</span>
                          {isExpanded ? <ChevronUp className="w-4 h-4" /> : <ChevronDown className="w-4 h-4" />}
                        </button>
                      </div>
                    </div>

                    {isExpanded && (
                      <div className="bg-white">
                        {suppliers.length === 0 ? (
                          <p className="text-sm text-slate-500 py-6 text-center">
                            Nenhum fornecedor nesta categoria.
                          </p>
                        ) : (
                          <div className={DATA_TABLE_CLASSES.container}>
                            <table className={DATA_TABLE_CLASSES.table}>
                              <thead className={DATA_TABLE_CLASSES.thead}>
                                <tr>
                                  <th className={`${DATA_TABLE_CLASSES.th} w-12 text-center`}>#</th>
                                  <th className={DATA_TABLE_CLASSES.th}>Favorecido</th>
                                  <th className={DATA_TABLE_CLASSES.th}>CNPJ</th>
                                  <th className={DATA_TABLE_CLASSES.thRight}>Valor total</th>
                                </tr>
                              </thead>
                              <tbody className={DATA_TABLE_CLASSES.tbody}>
                                {suppliers.map((sup, idx) => (
                                  <tr
                                    key={`cat_sup_row_${sup.cnpj || 'NI'}_${sup.name}_${idx}`}
                                    className={`${DATA_TABLE_CLASSES.tr} border-l-4 ${theme.borderLeft}`}
                                  >
                                    <td className={`${DATA_TABLE_CLASSES.td} text-slate-500 text-center text-xs tabular-nums`}>
                                      {idx + 1}
                                    </td>
                                    <td className={`${DATA_TABLE_CLASSES.td} font-medium text-slate-900`}>
                                      {sup.name}
                                    </td>
                                    <td className={`${DATA_TABLE_CLASSES.td} font-mono text-xs text-slate-600`}>
                                      {sup.cnpj || 'N/I'}
                                    </td>
                                    <td className={`${DATA_TABLE_CLASSES.tdNum} font-medium text-slate-900`}>
                                      {formatBRL(sup.totalValue)}
                                    </td>
                                  </tr>
                                ))}
                              </tbody>
                            </table>
                          </div>
                        )}
                      </div>
                    )}
                  </div>
                );
              })}
            </div>
          )}
        </div>
      )}

      {/* SUB-TAB 3: GERENCIAR CATEGORIAS E REGRAS DE ENTES PÚBLICOS */}
      {activeSubTab === 'gerenciar' && (
        <div className="space-y-5">
          <SectionCard
            title="Cadastro e edição de categorias"
            subtitle="Adicione, edite ou remova grupos de classificação mantendo suas cores de identificação."
            actions={
              userIsAdmin ? (
                <div className="flex flex-wrap items-center gap-2">
                  {confirmResetCategories ? (
                    <div className="flex items-center gap-2 bg-rose-50 border border-rose-200 rounded-lg px-3 py-1.5">
                      <span className="text-xs font-medium text-rose-800">Restaurar padrão?</span>
                      <UiButton variant="danger" size="sm" onClick={executeResetDefaults}>
                        Confirmar
                      </UiButton>
                      <UiButton
                        variant="secondary"
                        size="sm"
                        onClick={() => setConfirmResetCategories(false)}
                      >
                        Cancelar
                      </UiButton>
                    </div>
                  ) : (
                    <UiButton
                      variant="secondary"
                      size="sm"
                      onClick={() => setConfirmResetCategories(true)}
                    >
                      <RotateCcw className="w-3.5 h-3.5" />
                      <span>Restaurar padrão</span>
                    </UiButton>
                  )}

                  <UiButton variant="primary" size="sm" onClick={handleOpenAddCategory}>
                    <Plus className="w-4 h-4" />
                    <span>Nova categoria</span>
                  </UiButton>
                </div>
              ) : undefined
            }
          >
            <div className="space-y-5">
              {userIsAdmin && (isAddMode || editingCategory) && (
                <form
                  onSubmit={handleSaveCategoryForm}
                  className="bg-emerald-50/60 border border-emerald-200 p-4 sm:p-5 rounded-xl space-y-4"
                >
                  <div className="flex items-center justify-between border-b border-emerald-200/80 pb-2.5">
                    <h4 className="text-sm font-semibold text-emerald-950">
                      {isAddMode ? 'Adicionar categoria' : `Editar categoria: ${editingCategory?.name}`}
                    </h4>
                    <UiButton
                      variant="ghost"
                      size="sm"
                      onClick={() => {
                        setIsAddMode(false);
                        setEditingCategory(null);
                      }}
                    >
                      Cancelar
                    </UiButton>
                  </div>

                  <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
                    <div className="space-y-1">
                      <label className="block text-xs font-medium text-slate-700">
                        Nome da categoria *
                      </label>
                      <input
                        type="text"
                        required
                        placeholder="Ex: Material Cirúrgico e Descartáveis"
                        value={formName}
                        onChange={(e) => setFormName(e.target.value)}
                        className="w-full px-3 py-2 bg-white border border-slate-200 rounded-lg text-sm text-slate-800"
                      />
                    </div>

                    <div className="space-y-1">
                      <label className="block text-xs font-medium text-slate-700">Cor do grupo</label>
                      <select
                        value={formColor}
                        onChange={(e) => setFormColor(e.target.value)}
                        className="w-full px-3 py-2 bg-white border border-slate-200 rounded-lg text-sm text-slate-800 cursor-pointer"
                      >
                        {COLOR_OPTIONS.map((opt) => (
                          <option key={opt.id} value={opt.id}>
                            {opt.name}
                          </option>
                        ))}
                      </select>
                    </div>
                  </div>

                  <div className="space-y-1">
                    <label className="block text-xs font-medium text-slate-700">Descrição</label>
                    <input
                      type="text"
                      placeholder="Descrição para identificação do grupo..."
                      value={formDesc}
                      onChange={(e) => setFormDesc(e.target.value)}
                      className="w-full px-3 py-2 bg-white border border-slate-200 rounded-lg text-sm text-slate-800"
                    />
                  </div>

                  <div className="flex justify-end pt-1">
                    <UiButton type="submit" variant="primary" size="sm">
                      Salvar categoria
                    </UiButton>
                  </div>
                </form>
              )}

              <div className="grid grid-cols-1 md:grid-cols-2 gap-3.5">
                {categories.map((cat) => {
                  const theme = COLOR_MAP[cat.color] || COLOR_MAP.slate;
                  return (
                    <div
                      key={cat.id}
                      className="bg-slate-50/70 rounded-xl p-4 border border-slate-200 flex items-start justify-between gap-3"
                    >
                      <div className="flex items-start gap-3 min-w-0">
                        <div
                          className={`w-9 h-9 rounded-lg ${theme.badge} text-white flex items-center justify-center shrink-0`}
                        >
                          <Tag className="w-4 h-4" />
                        </div>
                        <div className="min-w-0">
                          <div className="flex items-center gap-2 flex-wrap">
                            <h4 className="text-sm font-semibold text-slate-900 truncate">
                              {cat.name}
                            </h4>
                            {cat.id === 'cat_outros' && <Badge tone="slate">Padrão</Badge>}
                          </div>
                          <p className="text-xs text-slate-600 line-clamp-2 mt-0.5">
                            {cat.description}
                          </p>
                        </div>
                      </div>

                      {userIsAdmin && (
                        <div className="flex items-center gap-1 shrink-0">
                          <button
                            type="button"
                            onClick={() => handleOpenEditCategory(cat)}
                            aria-label={`Editar categoria ${cat.name}`}
                            className="p-1.5 text-slate-500 hover:text-sky-700 hover:bg-sky-50 rounded-lg transition cursor-pointer"
                            title="Editar categoria"
                          >
                            <Edit2 className="w-4 h-4" />
                          </button>

                          {cat.id !== 'cat_outros' &&
                            (deletingCatId === cat.id ? (
                              <div className="flex items-center gap-1 bg-rose-50 border border-rose-200 rounded-lg px-2 py-1">
                                <span className="text-xs text-rose-800 font-medium">Excluir?</span>
                                <button
                                  type="button"
                                  onClick={() => executeDeleteCategory(cat.id)}
                                  className="px-1.5 py-0.5 bg-rose-600 text-white rounded text-xs cursor-pointer"
                                >
                                  Sim
                                </button>
                                <button
                                  type="button"
                                  onClick={() => setDeletingCatId(null)}
                                  className="px-1.5 py-0.5 bg-white border border-slate-200 text-slate-700 rounded text-xs cursor-pointer"
                                >
                                  Não
                                </button>
                              </div>
                            ) : (
                              <button
                                type="button"
                                onClick={() => setDeletingCatId(cat.id)}
                                aria-label={`Excluir categoria ${cat.name}`}
                                className="p-1.5 text-slate-500 hover:text-rose-700 hover:bg-rose-50 rounded-lg transition cursor-pointer"
                                title="Excluir categoria"
                              >
                                <Trash2 className="w-4 h-4" />
                              </button>
                            ))}
                        </div>
                      )}
                    </div>
                  );
                })}
              </div>
            </div>
          </SectionCard>

          <SectionCard>
            <PublicEntityRulesPanel
              categories={categories}
              isAdminUser={userIsAdmin}
              onRulesChanged={() => setSyncTick((t) => t + 1)}
            />
          </SectionCard>
        </div>
      )}
    </div>
  );
};
