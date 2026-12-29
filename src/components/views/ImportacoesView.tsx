import React, { useState, useMemo } from 'react';
import {
  Table as TableIcon,
  ArrowRight,
  HelpCircle,
  Save,
  Loader2,
  Check,
  Settings2,
  ChevronLeft,
  ChevronRight,
  Search,
  X,
} from 'lucide-react';
import { FileData, DashboardMetrics, StageKey } from '../../types';
import { UploadSection } from '../UploadSection';
import { OrdemBancariaItem } from '../../utils/ordemBancariaParser';
import { DataQualityAndStorageSection } from '../DataQualityAndStorageSection';
import { ObDetalheImportCard } from '../ObDetalheImportCard';
import { isAdmin } from '../../utils/authService';
import {
  PageHeader,
  SectionCard,
  DATA_TABLE_CLASSES,
  Badge,
  EmptyState,
  UiButton,
} from '../common/ui';

interface ImportacoesViewProps {
  files: FileData[];
  onFileUpload: (file: File, stage?: StageKey) => void;
  onRemoveFile: (fileId: string) => void;
  onChangeFileStage?: (fileId: string, stage: StageKey) => void;
  onProcessData: () => void;
  onSaveData?: () => Promise<void> | void;
  onOpenColumnMapModal: (fileId: string) => void;
  isProcessing: boolean;
  metrics: DashboardMetrics;
  onNavigateToTab: (tab: string) => void;

  // Ordens Bancárias / Pagos (Listar Ordem Bancária)
  ordensBancariasList?: OrdemBancariaItem[] | null;
  ordensBancariasFileName?: string;
  onUpdateOrdensBancariasList?: (list: OrdemBancariaItem[] | null, fileName?: string) => void;
  onObDetalheChanged?: (message?: string) => void;
}

export const ImportacoesView: React.FC<ImportacoesViewProps> = ({
  files,
  onFileUpload,
  onRemoveFile,
  onChangeFileStage,
  onProcessData,
  onSaveData,
  onOpenColumnMapModal,
  isProcessing,
  metrics,
  onNavigateToTab,
  ordensBancariasList,
  onObDetalheChanged,
}) => {
  const [isSaving, setIsSaving] = useState(false);
  const [justSaved, setJustSaved] = useState(false);

  // Estados do Seletor e Paginação da Pré-visualização
  const [selectedPreviewFileId, setSelectedPreviewFileId] = useState<string>('');
  const [previewSearch, setPreviewSearch] = useState<string>('');
  const [previewPage, setPreviewPage] = useState<number>(1);
  const [previewPageSize, setPreviewPageSize] = useState<number>(50);

  const activePreviewFile = useMemo(() => {
    if (!files || files.length === 0) return null;
    return files.find((f) => f.id === selectedPreviewFileId) || files[0] || null;
  }, [files, selectedPreviewFileId]);

  // Linhas filtradas pela busca rápida
  const filteredRows = useMemo(() => {
    if (!activePreviewFile || !activePreviewFile.rows) return [];
    if (!previewSearch.trim()) return activePreviewFile.rows;
    const term = previewSearch.trim().toLowerCase();
    return activePreviewFile.rows.filter((row) => {
      return Object.values(row).some(
        (val) => val !== null && val !== undefined && String(val).toLowerCase().includes(term)
      );
    });
  }, [activePreviewFile, previewSearch]);

  // Cálculo de paginação
  const totalRows = filteredRows.length;
  const totalPages = Math.max(1, Math.ceil(totalRows / previewPageSize));
  const currentPage = Math.min(Math.max(1, previewPage), totalPages);
  const startIndex = (currentPage - 1) * previewPageSize;
  const endIndex = Math.min(startIndex + previewPageSize, totalRows);
  const paginatedRows = useMemo(() => {
    return filteredRows.slice(startIndex, endIndex);
  }, [filteredRows, startIndex, endIndex]);

  const handleSaveClick = async () => {
    if (!onSaveData || isSaving) return;
    setIsSaving(true);
    try {
      await onSaveData();
      setJustSaved(true);
      setTimeout(() => setJustSaved(false), 2500);
    } finally {
      setIsSaving(false);
    }
  };

  return (
    <div className="space-y-6 pb-12">
      <PageHeader
        title="Central de Importações"
        subtitle="Envie planilhas do SIGEF, ajuste o mapeamento de colunas e inspecione os registros antes de consolidar."
        actions={
          <>
            {files.length > 0 && onSaveData && (
              <UiButton
                variant="primary"
                size="sm"
                onClick={handleSaveClick}
                disabled={isSaving || isProcessing}
                title="Salvar importações e verificar alertas"
              >
                {isSaving ? (
                  <>
                    <Loader2 className="w-4 h-4 animate-spin" />
                    <span>Salvando...</span>
                  </>
                ) : justSaved ? (
                  <>
                    <Check className="w-4 h-4" />
                    <span>Importações salvas</span>
                  </>
                ) : (
                  <>
                    <Save className="w-4 h-4" />
                    <span>Salvar importações</span>
                  </>
                )}
              </UiButton>
            )}

            {metrics.isProcessed && (
              <UiButton
                variant="secondary"
                size="sm"
                onClick={() => onNavigateToTab('painel')}
              >
                <span>Ver Painel Geral</span>
                <ArrowRight className="w-4 h-4" />
              </UiButton>
            )}
          </>
        }
      />

      {/* Central Unified Upload Section */}
      <UploadSection
        files={files}
        onFileUpload={onFileUpload}
        onRemoveFile={onRemoveFile}
        onChangeFileStage={onChangeFileStage}
        onProcessData={() => {
          onProcessData();
          setTimeout(() => onNavigateToTab('painel'), 300);
        }}
        onOpenColumnMapModal={onOpenColumnMapModal}
        isProcessing={isProcessing}
      />

      {/* Extrações mensais detalhadas de OBs e PPs (SIGEF) */}
      <ObDetalheImportCard isAdmin={isAdmin()} onChanged={onObDetalheChanged} />

      {/* Sheet Row Data Preview Inspector */}
      <SectionCard
        title={
          <span className="inline-flex items-center gap-2">
            <TableIcon className="w-4 h-4 text-emerald-700" />
            <span>Inspeção prévia e mapeamento de colunas</span>
          </span>
        }
        subtitle="Confira os cabeçalhos detectados e navegue pelos registros brutos da planilha selecionada."
        actions={
          files.length > 1 ? (
            <div className="flex items-center gap-2">
              <label htmlFor="preview-file-select" className="text-xs font-medium text-slate-600 shrink-0">
                Planilha:
              </label>
              <select
                id="preview-file-select"
                value={activePreviewFile?.id || ''}
                onChange={(e) => {
                  setSelectedPreviewFileId(e.target.value);
                  setPreviewPage(1);
                  setPreviewSearch('');
                }}
                className="text-xs font-medium bg-white border border-slate-200 rounded-lg px-2.5 py-1.5 text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600 max-w-[260px] md:max-w-[360px] truncate cursor-pointer"
              >
                {files.map((f, idx) => (
                  <option key={f.id} value={f.id}>
                    {idx + 1}. {f.fileName} ({f.rows.length} registros)
                  </option>
                ))}
              </select>
            </div>
          ) : activePreviewFile ? (
            <Badge tone="slate" title={activePreviewFile.fileName}>
              {activePreviewFile.fileName}
            </Badge>
          ) : undefined
        }
      >
        {activePreviewFile ? (
          <div className="space-y-4">
            {/* Resumo das colunas mapeadas */}
            <div className="flex flex-wrap items-center justify-between gap-3 text-xs text-slate-600 bg-slate-50 px-3.5 py-3 rounded-xl border border-slate-200">
              <div className="flex flex-wrap items-center gap-x-4 gap-y-1.5">
                <span>
                  <strong className="font-semibold text-slate-800">Arquivo:</strong> {activePreviewFile.fileName}
                </span>
                <span>
                  <strong className="font-semibold text-slate-800">Total na planilha:</strong>{' '}
                  <span className="tabular-nums">{activePreviewFile.rows.length.toLocaleString('pt-BR')}</span>
                </span>
                {activePreviewFile.detectedObCol && (
                  <span>
                    <strong className="font-semibold text-slate-800">Coluna OB:</strong>{' '}
                    <span className="text-slate-900 font-medium">{activePreviewFile.detectedObCol}</span>
                  </span>
                )}
                {activePreviewFile.detectedFonteCol && (
                  <span>
                    <strong className="font-semibold text-slate-800">Coluna Fonte:</strong>{' '}
                    <span className="text-teal-700 font-medium">{activePreviewFile.detectedFonteCol}</span>
                  </span>
                )}
                <span>
                  <strong className="font-semibold text-slate-800">Coluna Favorecido:</strong>{' '}
                  <span className="text-emerald-700 font-medium">{activePreviewFile.detectedFavorecidoCol || 'Automático'}</span>
                </span>
                <span>
                  <strong className="font-semibold text-slate-800">Coluna Valor R$:</strong>{' '}
                  <span className="text-emerald-700 font-medium">{activePreviewFile.detectedValorCol || 'Automático'}</span>
                </span>
                {activePreviewFile.detectedPpCol && (
                  <span>
                    <strong className="font-semibold text-slate-800">Coluna PP:</strong>{' '}
                    <span className="text-sky-700 font-medium">{activePreviewFile.detectedPpCol}</span>
                  </span>
                )}
                {activePreviewFile.detectedSituacaoCol && (
                  <span>
                    <strong className="font-semibold text-slate-800">Coluna Situação:</strong>{' '}
                    <span className="text-amber-700 font-medium">{activePreviewFile.detectedSituacaoCol}</span>
                  </span>
                )}
              </div>

              <UiButton
                variant="primary"
                size="sm"
                onClick={() => onOpenColumnMapModal(activePreviewFile.id)}
              >
                <Settings2 className="w-3.5 h-3.5" />
                <span>Ajustar mapeamento</span>
              </UiButton>
            </div>

            {/* Barra de Busca Rápida e Paginação Superior */}
            <div className="flex flex-col md:flex-row md:items-center justify-between gap-3 text-xs bg-slate-50/70 p-3 rounded-xl border border-slate-200">
              <div className="flex items-center gap-2 flex-1 max-w-md relative">
                <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
                <input
                  type="text"
                  value={previewSearch}
                  onChange={(e) => {
                    setPreviewSearch(e.target.value);
                    setPreviewPage(1);
                  }}
                  placeholder="Filtrar dados nesta planilha..."
                  aria-label="Filtrar dados na planilha selecionada"
                  className="w-full pl-9 pr-8 py-1.5 text-sm bg-white border border-slate-200 rounded-lg focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600 text-slate-800"
                />
                {previewSearch && (
                  <button
                    type="button"
                    onClick={() => {
                      setPreviewSearch('');
                      setPreviewPage(1);
                    }}
                    aria-label="Limpar busca"
                    className="absolute right-2.5 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-700 cursor-pointer"
                    title="Limpar busca"
                  >
                    <X className="w-3.5 h-3.5" />
                  </button>
                )}
              </div>

              <div className="flex flex-wrap items-center gap-3 shrink-0">
                <div className="flex items-center gap-1.5 text-slate-600">
                  <span>Por página:</span>
                  <select
                    value={previewPageSize}
                    onChange={(e) => {
                      setPreviewPageSize(Number(e.target.value));
                      setPreviewPage(1);
                    }}
                    aria-label="Registros por página"
                    className="bg-white border border-slate-200 rounded-lg px-2 py-1 text-xs font-medium text-slate-700 focus:outline-none focus:ring-2 focus:ring-emerald-600/30 cursor-pointer"
                  >
                    <option value={50}>50</option>
                    <option value={100}>100</option>
                    <option value={250}>250</option>
                    <option value={500}>500</option>
                  </select>
                </div>

                <div className="text-slate-600 font-medium tabular-nums">
                  {totalRows > 0 ? (
                    <span>
                      Exibindo <strong className="font-semibold text-slate-900">{startIndex + 1}–{endIndex}</strong> de{' '}
                      <strong className="font-semibold text-slate-900">{totalRows}</strong>
                      {previewSearch && ' (filtrados)'}
                    </span>
                  ) : (
                    <span className="text-slate-500">0 registros</span>
                  )}
                </div>

                <div className="flex items-center gap-1">
                  <button
                    type="button"
                    onClick={() => setPreviewPage((p) => Math.max(1, p - 1))}
                    disabled={currentPage <= 1}
                    aria-label="Página anterior"
                    className="p-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-40 disabled:cursor-not-allowed text-slate-700 transition cursor-pointer"
                    title="Página anterior"
                  >
                    <ChevronLeft className="w-4 h-4" />
                  </button>
                  <span className="px-2 font-mono font-medium text-slate-800 tabular-nums">
                    {currentPage} / {totalPages}
                  </span>
                  <button
                    type="button"
                    onClick={() => setPreviewPage((p) => Math.min(totalPages, p + 1))}
                    disabled={currentPage >= totalPages}
                    aria-label="Próxima página"
                    className="p-1.5 rounded-lg border border-slate-200 bg-white hover:bg-slate-50 disabled:opacity-40 disabled:cursor-not-allowed text-slate-700 transition cursor-pointer"
                    title="Próxima página"
                  >
                    <ChevronRight className="w-4 h-4" />
                  </button>
                </div>
              </div>
            </div>

            {/* Tabela com todas as colunas */}
            <div className="overflow-x-auto border border-slate-200 rounded-xl max-h-[460px]">
              <table className={DATA_TABLE_CLASSES.table}>
                <thead className={DATA_TABLE_CLASSES.thead}>
                  <tr>
                    <th className={`${DATA_TABLE_CLASSES.th} border-r border-slate-200 w-14 text-center sticky left-0 bg-slate-50 z-20`}>
                      #
                    </th>
                    {(activePreviewFile.headers || []).map((col, cIdx) => {
                      const isObCol = col === activePreviewFile.detectedObCol;
                      const isFonteCol = col === activePreviewFile.detectedFonteCol;
                      const isFavCol = col === activePreviewFile.detectedFavorecidoCol;
                      const isValCol = col === activePreviewFile.detectedValorCol;
                      const isPpCol = col === activePreviewFile.detectedPpCol;
                      const isSitCol = col === activePreviewFile.detectedSituacaoCol;
                      const isHighlighted = isObCol || isFonteCol || isFavCol || isValCol || isPpCol || isSitCol;

                      return (
                        <th
                          key={`th_${col}_${cIdx}`}
                          className={`${DATA_TABLE_CLASSES.th} border-r border-slate-200 ${
                            isHighlighted ? 'bg-emerald-50 text-emerald-900' : ''
                          }`}
                        >
                          <div className="flex items-center gap-1.5">
                            <span>{col}</span>
                            {isObCol && <Badge tone="slate">OB</Badge>}
                            {isFonteCol && <Badge tone="teal">Fonte</Badge>}
                            {isFavCol && <Badge tone="emerald">Credor</Badge>}
                            {isValCol && <Badge tone="emerald">Valor</Badge>}
                            {isPpCol && <Badge tone="sky">PP</Badge>}
                            {isSitCol && <Badge tone="amber">Situação</Badge>}
                          </div>
                        </th>
                      );
                    })}
                  </tr>
                </thead>
                <tbody className={DATA_TABLE_CLASSES.tbody}>
                  {paginatedRows.length === 0 ? (
                    <tr>
                      <td
                        colSpan={(activePreviewFile.headers?.length || 0) + 1}
                        className="py-10 text-center text-sm text-slate-500"
                      >
                        Nenhum registro encontrado para o termo pesquisado.
                      </td>
                    </tr>
                  ) : (
                    paginatedRows.map((row, idx) => {
                      const rowNum = startIndex + idx + 1;
                      return (
                        <tr key={`row_${rowNum}_${idx}`} className={DATA_TABLE_CLASSES.tr}>
                          <td className="py-2.5 px-3 text-slate-500 border-r border-slate-100 text-xs text-center sticky left-0 bg-white tabular-nums">
                            {rowNum}
                          </td>
                          {(activePreviewFile.headers || []).map((col, cIdx) => (
                            <td
                              key={`td_${col}_${cIdx}`}
                              className="py-2.5 px-3 border-r border-slate-100 whitespace-nowrap text-xs font-mono text-slate-700 max-w-sm truncate"
                              title={String(row[col] ?? '')}
                            >
                              {String(row[col] ?? '')}
                            </td>
                          ))}
                        </tr>
                      );
                    })
                  )}
                </tbody>
              </table>
            </div>

            {/* Paginação Inferior e Resumo */}
            <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 text-xs text-slate-600 pt-1">
              <p>
                Visualizando todas as {activePreviewFile.headers?.length || 0} colunas da planilha selecionada ({activePreviewFile.rows.length} linhas totais).
              </p>

              {totalPages > 1 && (
                <div className="flex items-center gap-2 self-end sm:self-auto">
                  <UiButton
                    variant="secondary"
                    size="sm"
                    onClick={() => setPreviewPage((p) => Math.max(1, p - 1))}
                    disabled={currentPage <= 1}
                  >
                    Anterior
                  </UiButton>
                  <span className="font-mono font-medium text-slate-700 tabular-nums">
                    Página {currentPage} de {totalPages}
                  </span>
                  <UiButton
                    variant="secondary"
                    size="sm"
                    onClick={() => setPreviewPage((p) => Math.min(totalPages, p + 1))}
                    disabled={currentPage >= totalPages}
                  >
                    Próxima
                  </UiButton>
                </div>
              )}
            </div>
          </div>
        ) : (
          <EmptyState
            icon={<HelpCircle className="w-6 h-6" />}
            title="Nenhuma planilha carregada para inspeção"
            description="Utilize o campo de importação acima para selecionar seus arquivos Excel ou CSV."
            className="border-0 shadow-none"
          />
        )}
      </SectionCard>

      {/* Qualidade dos dados e Tamanho do estado no Drive */}
      <DataQualityAndStorageSection
        files={files}
        metrics={metrics}
        ordensBancariasList={ordensBancariasList}
      />
    </div>
  );
};
