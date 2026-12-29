import React, { useEffect, useMemo, useState } from 'react';
import {
  Check,
  Database,
  GitMerge,
  HardDrive,
  RefreshCw,
  Search,
  X,
} from 'lucide-react';
import { DashboardMetrics, FileData } from '../types';
import { OrdemBancariaItem } from '../utils/ordemBancariaParser';
import {
  analyzeSupplierDataQuality,
  computeDrivePayloadSizeBreakdown,
  DRIVE_PAYLOAD_WARNING_BYTES,
  DrivePayloadPartKey,
  DuplicateNameCnpjItem,
  formatByteSize,
} from '../utils/dataQualityService';
import { measureGzipPayloadSize } from '../utils/stateCompression';
import {
  getPublicEntitySuggestionRules,
  getSupplierAliases,
  saveSupplierAlias,
  subscribeSupplierAliases,
} from '../utils/supplierAliasService';
import { isAdmin } from '../utils/authService';
import { encodeFilesForCloud } from '../utils/cloudSyncService';
import { encodeCompactObIndex } from '../utils/compactObIndex';
import { toastAlertService } from '../utils/toastAlertService';
import { getPendenciaStates } from '../utils/pendenciasService';
import { paraPublicarService } from '../utils/paraPublicarService';
import { conciliacaoNlPpService } from '../utils/conciliacaoNlPpService';
import { getManualRecurringSuppliers } from '../utils/recorrenciaService';
import { getAllAtendimentos } from '../utils/atendimentoMensalService';
import { getMetasStore } from '../utils/metasMensaisService';
import { getCategories } from '../utils/categoryService';
import {
  encodeCompactObDetalheStore,
  getObDetalheStore,
  subscribeObDetalheStore,
} from '../utils/obDetalheSigefService';
import {
  Badge,
  DATA_TABLE_CLASSES,
  EmptyState,
  InlineAlert,
  SectionCard,
  UiButton,
} from './common/ui';

interface DataQualityAndStorageSectionProps {
  files: FileData[];
  metrics: DashboardMetrics;
  ordensBancariasList?: OrdemBancariaItem[] | null;
}

const PART_BAR_COLORS: Record<DrivePayloadPartKey, string> = {
  arquivos: 'bg-emerald-600',
  indice_obs: 'bg-sky-600',
  alertas: 'bg-amber-500',
  preferencias: 'bg-violet-500',
  outros: 'bg-slate-400',
};

const PART_DOT_COLORS: Record<DrivePayloadPartKey, string> = {
  arquivos: 'bg-emerald-600',
  indice_obs: 'bg-sky-600',
  alertas: 'bg-amber-500',
  preferencias: 'bg-violet-500',
  outros: 'bg-slate-400',
};

export const DataQualityAndStorageSection: React.FC<DataQualityAndStorageSectionProps> = ({
  files,
  metrics,
  ordensBancariasList,
}) => {
  const admin = isAdmin();
  const [aliasesVersion, setAliasesVersion] = useState(0);
  const [qualityTab, setQualityTab] = useState<'duplicados' | 'sem_cnpj'>('duplicados');
  const [qualitySearch, setQualitySearch] = useState('');
  const [showAllRows, setShowAllRows] = useState(false);

  // Estado do editor inline de unificação por CNPJ
  const [editingCnpj, setEditingCnpj] = useState<string | null>(null);
  const [draftOfficialName, setDraftOfficialName] = useState('');

  // Recalcular tamanho do payload sob demanda
  const [sizeCalcTick, setSizeCalcTick] = useState(0);

  useEffect(() => {
    const unsubAliases = subscribeSupplierAliases(() => setAliasesVersion((v) => v + 1));
    const unsubObDet = subscribeObDetalheStore(() => setSizeCalcTick((v) => v + 1));
    return () => {
      unsubAliases();
      unsubObDet();
    };
  }, []);

  const manualAliases = useMemo(() => {
    void aliasesVersion;
    return getSupplierAliases();
  }, [aliasesVersion]);

  const qualityReport = useMemo(
    () => analyzeSupplierDataQuality(files, ordensBancariasList, manualAliases),
    [files, ordensBancariasList, manualAliases]
  );

  const filteredDuplicates = useMemo(() => {
    const term = qualitySearch.trim().toLowerCase();
    if (!term) return qualityReport.duplicateNameCnpjs;
    const termDigits = term.replace(/\D/g, '');
    return qualityReport.duplicateNameCnpjs.filter(
      (item) =>
        item.cnpjFormatted.toLowerCase().includes(term) ||
        (termDigits.length > 0 && item.cnpj14.includes(termDigits)) ||
        item.names.some((n) => n.toLowerCase().includes(term)) ||
        (item.currentOfficialAlias || '').toLowerCase().includes(term)
    );
  }, [qualityReport.duplicateNameCnpjs, qualitySearch]);

  const filteredWithoutCnpj = useMemo(() => {
    const term = qualitySearch.trim().toLowerCase();
    if (!term) return qualityReport.suppliersWithoutCnpj;
    return qualityReport.suppliersWithoutCnpj.filter(
      (item) =>
        item.name.toLowerCase().includes(term) ||
        item.sources.some((s) => s.toLowerCase().includes(term))
    );
  }, [qualityReport.suppliersWithoutCnpj, qualitySearch]);

  const [compressedStats, setCompressedStats] = useState<{
    gzipBytes: number;
    encodedBytes: number;
    supported: boolean;
  } | null>(null);

  const { payloadBreakdown, serializedPayloadSample } = useMemo(() => {
    void sizeCalcTick;
    void aliasesVersion;
    const filesSummary = encodeFilesForCloud(files || []);
    const compactObDetalheIndex = encodeCompactObDetalheStore(getObDetalheStore());
    const compactObIndex = {
      obsPrincipal:
        ordensBancariasList && ordensBancariasList.length > 0
          ? encodeCompactObIndex(ordensBancariasList)
          : null,
      obsDetalheSigef: compactObDetalheIndex,
    };
    const alerts = {
      events: toastAlertService.getEventsForDriveSync(),
      pendenciaStates: getPendenciaStates(),
      alertBaseline: toastAlertService.exportBaselineSnapshot(),
    };
    const preferences = {
      recurring: getManualRecurringSuppliers(),
      atendimentos: getAllAtendimentos(),
      metasMensais: getMetasStore(),
      categories: getCategories(),
      categoryOverrides: localStorage.getItem('sigecon_supplier_category_overrides'),
      autoCategories: localStorage.getItem('sigecon_supplier_auto_categories'),
      supplierAliases: getSupplierAliases(),
      publicEntityRules: getPublicEntitySuggestionRules(),
    };
    const other = {
      metricsSummary: {
        grandTotalValue: metrics?.grandTotalValue || 0,
        consolidatedSuppliersCount: metrics?.consolidatedSuppliers?.length || 0,
      },
      paraPublicar: paraPublicarService.getItems(),
      conciliacao: {
        regrasRetencao: conciliacaoNlPpService.getTodasRegrasRetencao() || {},
        vinculosConciliacao: conciliacaoNlPpService.getVinculosExatosNl() || {},
      },
    };

    const partsObj = {
      filesSummary,
      compactObIndex,
      alerts,
      preferences,
      other,
    };
    let serialized = '';
    try {
      serialized = JSON.stringify(partsObj);
    } catch {
      serialized = '';
    }

    return {
      payloadBreakdown: computeDrivePayloadSizeBreakdown(partsObj),
      serializedPayloadSample: serialized,
    };
  }, [files, ordensBancariasList, metrics, sizeCalcTick, aliasesVersion]);

  useEffect(() => {
    let cancelled = false;
    if (!serializedPayloadSample) {
      setCompressedStats(null);
      return;
    }
    measureGzipPayloadSize(serializedPayloadSample)
      .then((res) => {
        if (!cancelled) {
          setCompressedStats({
            gzipBytes: res.gzipBytes,
            encodedBytes: res.encodedBytes,
            supported: res.supported,
          });
        }
      })
      .catch(() => {
        if (!cancelled) setCompressedStats(null);
      });
    return () => {
      cancelled = true;
    };
  }, [serializedPayloadSample]);

  const effectiveDriveBytes =
    compressedStats?.supported ? compressedStats.gzipBytes : payloadBreakdown.totalBytes;
  const exceeds30MbCompressed = effectiveDriveBytes > DRIVE_PAYLOAD_WARNING_BYTES;
  const formattedEffectiveTotal = formatByteSize(effectiveDriveBytes);

  const handleStartUnify = (item: DuplicateNameCnpjItem) => {
    setEditingCnpj(item.cnpj14);
    setDraftOfficialName(item.currentOfficialAlias || item.suggestedOfficialName);
  };

  const handleConfirmUnify = (cnpj14: string) => {
    const cleaned = draftOfficialName.trim();
    if (!cleaned) return;
    saveSupplierAlias(cnpj14, cleaned);
    setEditingCnpj(null);
    setDraftOfficialName('');
  };

  const visibleDuplicates = showAllRows ? filteredDuplicates : filteredDuplicates.slice(0, 30);
  const visibleWithoutCnpj = showAllRows ? filteredWithoutCnpj : filteredWithoutCnpj.slice(0, 30);

  return (
    <div className="space-y-6">
      {/* 1. Qualidade dos dados */}
      <SectionCard
        title={
          <span className="inline-flex items-center gap-2">
            <Database className="w-4 h-4 text-emerald-700" />
            <span>Qualidade dos dados</span>
          </span>
        }
        subtitle="Detecta CNPJs que aparecem com nomes diferentes entre planilhas e fornecedores sem documento (nem CNPJ, nem CPF, nem UG)."
        actions={
          <div className="flex flex-wrap items-center gap-2">
            <Badge tone={qualityReport.unresolvedDuplicateCnpjs > 0 ? 'amber' : 'emerald'}>
              {qualityReport.totalDuplicateCnpjs} CNPJs com nomes diferentes
            </Badge>
            <Badge tone={qualityReport.totalWithoutDoc > 0 ? 'slate' : 'emerald'}>
              {qualityReport.totalWithoutDoc} sem documento
            </Badge>
            {qualityReport.totalPessoaFisica > 0 && (
              <Badge tone="sky">
                {qualityReport.totalPessoaFisica.toLocaleString('pt-BR')} pessoas físicas (CPF)
              </Badge>
            )}
            {qualityReport.totalUg > 0 && (
              <Badge tone="violet">
                {qualityReport.totalUg.toLocaleString('pt-BR')} {qualityReport.totalUg === 1 ? 'UG' : 'UGs'}
              </Badge>
            )}
          </div>
        }
      >
        {files.length === 0 && (!ordensBancariasList || ordensBancariasList.length === 0) ? (
          <EmptyState
            icon={<Database className="w-6 h-6" />}
            title="Nenhuma fonte carregada para diagnóstico"
            description="Importe as planilhas do SIGEF para verificar divergências de nomes e cadastros sem documento."
            className="border-0 shadow-none"
          />
        ) : (
          <div className="space-y-4">
            {/* Abas e busca */}
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
              <div className="inline-flex items-center rounded-lg border border-slate-200 bg-slate-50 p-1">
                <button
                  type="button"
                  onClick={() => {
                    setQualityTab('duplicados');
                    setShowAllRows(false);
                  }}
                  className={`px-3 py-1.5 text-xs font-medium rounded-md transition cursor-pointer ${
                    qualityTab === 'duplicados'
                      ? 'bg-white text-slate-900 shadow-xs border border-slate-200'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Mesmo CNPJ, nomes diferentes ({qualityReport.totalDuplicateCnpjs})
                </button>
                <button
                  type="button"
                  onClick={() => {
                    setQualityTab('sem_cnpj');
                    setShowAllRows(false);
                  }}
                  className={`px-3 py-1.5 text-xs font-medium rounded-md transition cursor-pointer ${
                    qualityTab === 'sem_cnpj'
                      ? 'bg-white text-slate-900 shadow-xs border border-slate-200'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  Sem documento ({qualityReport.totalWithoutDoc})
                </button>
              </div>

              <div className="relative w-full sm:w-72">
                <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={qualitySearch}
                  onChange={(e) => setQualitySearch(e.target.value)}
                  placeholder="Filtrar por nome ou CNPJ..."
                  className="w-full pl-9 pr-8 py-1.5 text-xs bg-white border border-slate-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600"
                />
                {qualitySearch && (
                  <button
                    type="button"
                    onClick={() => setQualitySearch('')}
                    aria-label="Limpar busca"
                    className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700 cursor-pointer"
                  >
                    <X className="w-3.5 h-3.5" />
                  </button>
                )}
              </div>
            </div>

            {qualityTab === 'duplicados' ? (
              filteredDuplicates.length === 0 ? (
                <div className="py-8 text-center text-sm text-slate-500 border border-dashed border-slate-200 rounded-xl">
                  Nenhum CNPJ com nomes diferentes encontrado.
                </div>
              ) : (
                <div className="space-y-3">
                  <div className="border border-slate-200 rounded-xl overflow-hidden">
                    <div className={DATA_TABLE_CLASSES.container}>
                      <table className={DATA_TABLE_CLASSES.table}>
                        <thead className={DATA_TABLE_CLASSES.thead}>
                          <tr>
                            <th className={DATA_TABLE_CLASSES.th}>CNPJ</th>
                            <th className={DATA_TABLE_CLASSES.th}>Nomes encontrados nas fontes</th>
                            <th className={DATA_TABLE_CLASSES.th}>Fontes</th>
                            <th className={DATA_TABLE_CLASSES.thRight}>Ação</th>
                          </tr>
                        </thead>
                        <tbody className={DATA_TABLE_CLASSES.tbody}>
                          {visibleDuplicates.map((item) => {
                            const isEditing = editingCnpj === item.cnpj14;
                            return (
                              <tr key={item.cnpj14} className={DATA_TABLE_CLASSES.tr}>
                                <td className={`${DATA_TABLE_CLASSES.td} font-mono text-xs whitespace-nowrap align-top`}>
                                  <div className="font-medium text-slate-800">{item.cnpjFormatted}</div>
                                  <div className="mt-1">
                                    {item.hasUnifiedAlias ? (
                                      <Badge tone="emerald">Unificado</Badge>
                                    ) : (
                                      <Badge tone="amber">Pendente</Badge>
                                    )}
                                  </div>
                                </td>
                                <td className={`${DATA_TABLE_CLASSES.td} align-top`}>
                                  {item.currentOfficialAlias && (
                                    <div className="mb-1.5 text-xs text-emerald-800 font-medium">
                                      Nome oficial: {item.currentOfficialAlias}
                                    </div>
                                  )}
                                  <ul className="space-y-0.5 text-xs text-slate-700">
                                    {item.names.map((n, idx) => (
                                      <li key={`${item.cnpj14}_${idx}`} className="flex items-center gap-1.5">
                                        <span className="w-1.5 h-1.5 rounded-full bg-slate-300 shrink-0" />
                                        <span className="break-words">{n}</span>
                                      </li>
                                    ))}
                                  </ul>

                                  {isEditing && admin && (
                                    <div className="mt-3 p-3 rounded-lg bg-emerald-50/60 border border-emerald-200 space-y-2">
                                      <div className="text-xs font-medium text-emerald-900">
                                        Escolha ou edite o nome oficial para este CNPJ:
                                      </div>
                                      <div className="flex flex-wrap gap-1.5">
                                        {item.names.map((n, idx) => (
                                          <button
                                            key={`pick_${idx}`}
                                            type="button"
                                            onClick={() => setDraftOfficialName(n)}
                                            className={`px-2 py-1 rounded text-xs border transition cursor-pointer ${
                                              draftOfficialName === n
                                                ? 'bg-emerald-700 text-white border-emerald-700'
                                                : 'bg-white text-slate-700 border-slate-200 hover:border-emerald-400'
                                            }`}
                                          >
                                            {n}
                                          </button>
                                        ))}
                                      </div>
                                      <div className="flex flex-col sm:flex-row items-stretch sm:items-center gap-2">
                                        <input
                                          type="text"
                                          value={draftOfficialName}
                                          onChange={(e) => setDraftOfficialName(e.target.value)}
                                          className="flex-1 px-2.5 py-1.5 text-xs bg-white border border-emerald-300 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600/30"
                                          placeholder="Nome oficial do fornecedor"
                                        />
                                        <div className="flex items-center gap-1.5">
                                          <UiButton
                                            variant="primary"
                                            size="sm"
                                            onClick={() => handleConfirmUnify(item.cnpj14)}
                                            disabled={!draftOfficialName.trim()}
                                          >
                                            <Check className="w-3.5 h-3.5" />
                                            <span>Salvar</span>
                                          </UiButton>
                                          <UiButton
                                            variant="secondary"
                                            size="sm"
                                            onClick={() => setEditingCnpj(null)}
                                          >
                                            Cancelar
                                          </UiButton>
                                        </div>
                                      </div>
                                    </div>
                                  )}
                                </td>
                                <td className={`${DATA_TABLE_CLASSES.td} align-top text-xs text-slate-600`}>
                                  <div className="flex flex-wrap gap-1">
                                    {item.sources.map((src) => (
                                      <Badge key={src} tone="slate">
                                        {src}
                                      </Badge>
                                    ))}
                                  </div>
                                  <div className="mt-1 text-[11px] text-slate-500 tabular-nums">
                                    {item.occurrences.toLocaleString('pt-BR')} registros
                                  </div>
                                </td>
                                <td className={`${DATA_TABLE_CLASSES.tdNum} align-top whitespace-nowrap`}>
                                  {admin ? (
                                    <UiButton
                                      variant={item.hasUnifiedAlias ? 'secondary' : 'primary'}
                                      size="sm"
                                      onClick={() => handleStartUnify(item)}
                                    >
                                      <GitMerge className="w-3.5 h-3.5" />
                                      <span>{item.hasUnifiedAlias ? 'Alterar nome' : 'Unir por CNPJ'}</span>
                                    </UiButton>
                                  ) : (
                                    <span className="text-xs text-slate-400">Somente leitura</span>
                                  )}
                                </td>
                              </tr>
                            );
                          })}
                        </tbody>
                      </table>
                    </div>
                  </div>

                  {filteredDuplicates.length > 30 && (
                    <div className="flex justify-center">
                      <UiButton
                        variant="secondary"
                        size="sm"
                        onClick={() => setShowAllRows((prev) => !prev)}
                      >
                        {showAllRows
                          ? 'Mostrar apenas os 30 primeiros'
                          : `Ver todos os ${filteredDuplicates.length} CNPJs`}
                      </UiButton>
                    </div>
                  )}
                </div>
              )
            ) : filteredWithoutCnpj.length === 0 ? (
              <div className="py-8 text-center text-sm text-slate-500 border border-dashed border-slate-200 rounded-xl">
                Todos os fornecedores identificados possuem CNPJ ou CPF válido.
              </div>
            ) : (
              <div className="space-y-3">
                <div className="border border-slate-200 rounded-xl overflow-hidden">
                  <div className={DATA_TABLE_CLASSES.container}>
                    <table className={DATA_TABLE_CLASSES.table}>
                      <thead className={DATA_TABLE_CLASSES.thead}>
                        <tr>
                          <th className={DATA_TABLE_CLASSES.th}>Fornecedor / Favorecido</th>
                          <th className={DATA_TABLE_CLASSES.th}>Fontes</th>
                          <th className={DATA_TABLE_CLASSES.thRight}>Ocorrências</th>
                        </tr>
                      </thead>
                      <tbody className={DATA_TABLE_CLASSES.tbody}>
                        {visibleWithoutCnpj.map((item) => (
                          <tr key={item.key} className={DATA_TABLE_CLASSES.tr}>
                            <td className={`${DATA_TABLE_CLASSES.td} font-medium text-slate-800`}>
                              {item.name}
                            </td>
                            <td className={DATA_TABLE_CLASSES.td}>
                              <div className="flex flex-wrap gap-1">
                                {item.sources.map((src) => (
                                  <Badge key={src} tone="slate">
                                    {src}
                                  </Badge>
                                ))}
                              </div>
                            </td>
                            <td className={`${DATA_TABLE_CLASSES.tdNum} tabular-nums text-slate-600`}>
                              {item.occurrences.toLocaleString('pt-BR')}
                            </td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>

                {filteredWithoutCnpj.length > 30 && (
                  <div className="flex justify-center">
                    <UiButton
                      variant="secondary"
                      size="sm"
                      onClick={() => setShowAllRows((prev) => !prev)}
                    >
                      {showAllRows
                        ? 'Mostrar apenas os 30 primeiros'
                        : `Ver todos os ${filteredWithoutCnpj.length} registros`}
                    </UiButton>
                  </div>
                )}
              </div>
            )}
          </div>
        )}
      </SectionCard>

      {/* 2. Tamanho do estado no Drive */}
      <SectionCard
        title={
          <span className="inline-flex items-center gap-2">
            <HardDrive className="w-4 h-4 text-emerald-700" />
            <span>Tamanho do estado no Drive</span>
          </span>
        }
        subtitle="Tamanho real comprimido em gzip enviado ao Google Drive (SESAP_PAINEL_STATE_V1.json) e proporção de cada bloco antes da compressão."
        actions={
          <div className="flex flex-wrap items-center gap-2">
            <Badge tone={exceeds30MbCompressed ? 'rose' : 'emerald'}>
              {compressedStats?.supported
                ? `Comprimido (gzip): ${formattedEffectiveTotal}`
                : `Total: ${payloadBreakdown.formattedTotal}`}
            </Badge>
            {compressedStats?.supported && (
              <Badge tone="slate" title="Tamanho bruto do JSON antes da compressão gzip">
                JSON bruto: {payloadBreakdown.formattedTotal}
              </Badge>
            )}
            <UiButton
              variant="secondary"
              size="sm"
              onClick={() => setSizeCalcTick((t) => t + 1)}
              title="Recalcular tamanho atual do estado"
            >
              <RefreshCw className="w-3.5 h-3.5" />
              <span>Atualizar</span>
            </UiButton>
          </div>
        }
      >
        <div className="space-y-4">
          {exceeds30MbCompressed && (
            <InlineAlert
              tipo="aviso"
              title={`Estado acima de 30 MB (${formattedEffectiveTotal})`}
            >
              O arquivo sincronizado no Google Drive está se aproximando do limite seguro de envio do
              Apps Script. Remova planilhas antigas desnecessárias ou mantenha apenas a Base de PPs
              mais recente antes de salvar.
            </InlineAlert>
          )}

          {/* Barra proporcional */}
          <div className="space-y-1.5">
            <div className="h-3 w-full rounded-full bg-slate-100 overflow-hidden flex border border-slate-200/80">
              {payloadBreakdown.items.map((part) => (
                <div
                  key={part.key}
                  style={{ width: `${Math.max(part.percent, part.bytes > 0 ? 1 : 0)}%` }}
                  className={`${PART_BAR_COLORS[part.key]} h-full transition-all`}
                  title={`${part.label}: ${part.formattedSize} (${part.percent.toFixed(1)}%)`}
                />
              ))}
            </div>
            <div className="flex items-center justify-between text-xs text-slate-500 tabular-nums">
              <span>
                {compressedStats?.supported && payloadBreakdown.totalBytes > 0
                  ? `Redução gzip: ${Math.max(
                      0,
                      Math.round((1 - compressedStats.gzipBytes / payloadBreakdown.totalBytes) * 100)
                    )}% (${formattedEffectiveTotal} vs ${payloadBreakdown.formattedTotal})`
                  : '0 MB'}
              </span>
              <span>Alerta preventivo: 30 MB</span>
            </div>
          </div>

          {/* Lista detalhada das partes */}
          <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-5 gap-3">
            {payloadBreakdown.items.map((part) => (
              <div
                key={part.key}
                className="p-3 rounded-xl border border-slate-200 bg-slate-50/60 flex flex-col justify-between gap-1.5"
              >
                <div className="flex items-center gap-2 text-xs text-slate-600">
                  <span className={`w-2.5 h-2.5 rounded-full shrink-0 ${PART_DOT_COLORS[part.key]}`} />
                  <span className="font-medium text-slate-800 leading-tight">{part.label}</span>
                </div>
                <div className="flex items-baseline justify-between gap-2 pt-1">
                  <span className="text-base font-semibold text-slate-900 tabular-nums">
                    {part.formattedSize}
                  </span>
                  <span className="text-xs text-slate-500 tabular-nums">
                    {part.percent.toFixed(1).replace('.', ',')}%
                  </span>
                </div>
              </div>
            ))}
          </div>
        </div>
      </SectionCard>
    </div>
  );
};
