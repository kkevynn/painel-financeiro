import React, { useRef } from 'react';
import {
  Upload,
  FileSpreadsheet,
  CheckCircle2,
  Trash2,
  Settings2,
  Play,
  Plus,
  Tag,
  Clock,
  AlertTriangle,
  FileCheck2,
  FolderUp,
} from 'lucide-react';
import { FileData, StageKey, STAGES_CONFIG } from '../types';
import { isManualPpsXlsx } from '../utils/sourceDateUtils';
import {
  SectionCard,
  Badge,
  InlineAlert,
  UiButton,
  TONE_TOKENS,
  SemanticTone,
} from './common/ui';
import { IgnoredImportsPanel } from './IgnoredImportsPanel';

interface UploadSectionProps {
  files: FileData[];
  onFileUpload: (file: File, stage?: StageKey) => void;
  onRemoveFile: (fileId: string) => void;
  onChangeFileStage?: (fileId: string, stage: StageKey) => void;
  onProcessData: () => void;
  onOpenColumnMapModal: (fileId: string) => void;
  isProcessing: boolean;
}

export const UploadSection: React.FC<UploadSectionProps> = ({
  files,
  onFileUpload,
  onRemoveFile,
  onChangeFileStage,
  onProcessData,
  onOpenColumnMapModal,
  isProcessing,
}) => {
  const generalInputRef = useRef<HTMLInputElement>(null);
  const ppInputRef = useRef<HTMLInputElement>(null);
  const obedeceInputRef = useRef<HTMLInputElement>(null);
  const naoObedeceInputRef = useRef<HTMLInputElement>(null);
  const naturezaInputRef = useRef<HTMLInputElement>(null);
  const obInputRef = useRef<HTMLInputElement>(null);
  const publicacaoInputRef = useRef<HTMLInputElement>(null);

  const handleGeneralFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    if (e.target.files) {
      Array.from(e.target.files).forEach((file) => onFileUpload(file));
      e.target.value = '';
    }
  };

  const handleStageFileChange = (e: React.ChangeEvent<HTMLInputElement>, stage: StageKey) => {
    if (e.target.files) {
      Array.from(e.target.files).forEach((file) => onFileUpload(file, stage));
      e.target.value = '';
    }
  };

  const handleDropGeneral = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.dataTransfer.files) {
      Array.from(e.dataTransfer.files).forEach((file) => onFileUpload(file));
    }
  };

  const handleDropStage = (e: React.DragEvent, stage: StageKey) => {
    e.preventDefault();
    e.stopPropagation();
    if (e.dataTransfer.files) {
      Array.from(e.dataTransfer.files).forEach((file) => onFileUpload(file, stage));
    }
  };

  const handleDragOver = (e: React.DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
  };

  // Count files per stage
  const ppCount = files.filter((f) => f.stage === 'base_pps' || f.stage === 'pp_prontas').length;
  const obedeceCount = files.filter((f) => f.stage === 'obedece').length;
  const naoObedeceCount = files.filter((f) => f.stage === 'nao_obedece').length;
  const naturezaCount = files.filter((f) => f.stage === 'natureza_despesa').length;
  const obCount = files.filter((f) => f.stage === 'ordem_bancaria').length;
  const publicacaoCount = files.filter((f) => f.stage === 'publicacao').length;

  const stageCards: {
    stage: StageKey;
    title: string;
    shortLabel: string;
    count: number;
    tone: SemanticTone;
    icon: React.ReactNode;
    inputRef: React.RefObject<HTMLInputElement | null>;
  }[] = [
    {
      stage: 'base_pps',
      title: 'Base de PPs',
      shortLabel: 'Relatório SIGEF',
      count: ppCount,
      tone: 'emerald',
      icon: <FileCheck2 className="w-4 h-4" />,
      inputRef: ppInputRef,
    },
    {
      stage: 'obedece',
      title: 'Liquidado - Obedece',
      shortLabel: 'Ordem cronológica',
      count: obedeceCount,
      tone: 'sky',
      icon: <Clock className="w-4 h-4" />,
      inputRef: obedeceInputRef,
    },
    {
      stage: 'nao_obedece',
      title: 'Não Obedece',
      shortLabel: 'Fora da fila',
      count: naoObedeceCount,
      tone: 'amber',
      icon: <AlertTriangle className="w-4 h-4" />,
      inputRef: naoObedeceInputRef,
    },
    {
      stage: 'ordem_bancaria',
      title: 'Pagamentos / OB',
      shortLabel: 'Listar OB',
      count: obCount,
      tone: 'teal',
      icon: <FileCheck2 className="w-4 h-4" />,
      inputRef: obInputRef,
    },
    {
      stage: 'natureza_despesa',
      title: 'Naturezas Despesa',
      shortLabel: 'Empenhos / Célula',
      count: naturezaCount,
      tone: 'violet',
      icon: <FileSpreadsheet className="w-4 h-4" />,
      inputRef: naturezaInputRef,
    },
    {
      stage: 'publicacao',
      title: 'Para Publicação',
      shortLabel: 'NLs para DOE',
      count: publicacaoCount,
      tone: 'slate',
      icon: <FileSpreadsheet className="w-4 h-4" />,
      inputRef: publicacaoInputRef,
    },
  ];

  return (
    <SectionCard
      title={
        <span className="inline-flex items-center gap-2">
          <FileSpreadsheet className="w-4 h-4 text-emerald-700" />
          <span>Upload e importação de planilhas</span>
        </span>
      }
      subtitle="Arraste os arquivos para a categoria desejada ou solte na área geral para detecção automática."
    >
      <div className="space-y-5">
        {/* Hidden Inputs for Stage Uploads */}
        <input
          type="file"
          ref={generalInputRef}
          accept=".xlsx, .xls, .csv"
          multiple
          className="hidden"
          onChange={handleGeneralFileChange}
        />
        <input
          type="file"
          ref={ppInputRef}
          accept=".xlsx, .xls, .csv"
          multiple
          className="hidden"
          onChange={(e) => handleStageFileChange(e, 'base_pps')}
        />
        <input
          type="file"
          ref={obedeceInputRef}
          accept=".xlsx, .xls, .csv"
          multiple
          className="hidden"
          onChange={(e) => handleStageFileChange(e, 'obedece')}
        />
        <input
          type="file"
          ref={naoObedeceInputRef}
          accept=".xlsx, .xls, .csv"
          multiple
          className="hidden"
          onChange={(e) => handleStageFileChange(e, 'nao_obedece')}
        />
        <input
          type="file"
          ref={naturezaInputRef}
          accept=".xlsx, .xls, .csv"
          multiple
          className="hidden"
          onChange={(e) => handleStageFileChange(e, 'natureza_despesa')}
        />
        <input
          type="file"
          ref={obInputRef}
          accept=".xlsx, .xls, .csv"
          multiple
          className="hidden"
          onChange={(e) => handleStageFileChange(e, 'ordem_bancaria')}
        />
        <input
          type="file"
          ref={publicacaoInputRef}
          accept=".xlsx, .xls, .csv"
          multiple
          className="hidden"
          onChange={(e) => handleStageFileChange(e, 'publicacao')}
        />

        {/* Dedicated stage upload cards */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-3 xl:grid-cols-6 gap-3">
          {stageCards.map((card) => {
            const tokens = TONE_TOKENS[card.tone];
            return (
              <div
                key={card.stage}
                role="button"
                tabIndex={0}
                onDragOver={handleDragOver}
                onDrop={(e) => handleDropStage(e, card.stage)}
                onClick={() => card.inputRef.current?.click()}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' || e.key === ' ') {
                    e.preventDefault();
                    card.inputRef.current?.click();
                  }
                }}
                className={`relative overflow-hidden border border-dashed ${tokens.border} ${tokens.cardBg} hover:border-solid rounded-xl p-4 cursor-pointer transition-all flex flex-col justify-between gap-3 group focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600/40`}
              >
                <span aria-hidden="true" className={`absolute left-0 top-0 bottom-0 w-[3px] ${tokens.bar}`} />
                <div className="flex items-center justify-between gap-2">
                  <div className={`w-8 h-8 rounded-lg flex items-center justify-center shrink-0 ${tokens.iconBox}`}>
                    {card.icon}
                  </div>
                  {card.count > 0 ? (
                    <Badge tone={card.tone}>{card.count}</Badge>
                  ) : (
                    <Upload className="w-4 h-4 text-slate-400 group-hover:text-slate-600 transition-colors" />
                  )}
                </div>
                <div className="space-y-0.5">
                  <h4 className="text-sm font-semibold text-slate-900 leading-snug">
                    {card.title}
                  </h4>
                  <p className="text-xs text-slate-500">{card.shortLabel}</p>
                </div>
              </div>
            );
          })}
        </div>

        {/* General Drag & Drop Zone */}
        <div
          role="button"
          tabIndex={0}
          onDragOver={handleDragOver}
          onDrop={handleDropGeneral}
          onClick={() => generalInputRef.current?.click()}
          onKeyDown={(e) => {
            if (e.key === 'Enter' || e.key === ' ') {
              e.preventDefault();
              generalInputRef.current?.click();
            }
          }}
          className="border border-dashed border-slate-300 hover:border-emerald-500 bg-slate-50/80 hover:bg-emerald-50/40 rounded-xl p-4 text-center cursor-pointer transition-colors flex items-center justify-center gap-2.5 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600/40"
        >
          <FolderUp className="w-4 h-4 text-emerald-700 shrink-0" />
          <p className="text-sm font-medium text-slate-700">
            Soltar arquivos aqui ou clicar para detecção automática (.xlsx, .xls, .csv — inclui Detalhe de OBs/PPs SIGEF)
          </p>
        </div>

        {/* List of Uploaded Files */}
        {files.length > 0 && (
          <div className="space-y-3 pt-1">
            <div className="flex items-center justify-between gap-2">
              <div className="flex items-center gap-2">
                <span className="text-sm font-semibold text-slate-800">Planilhas importadas</span>
                <Badge tone="slate">{files.length}</Badge>
              </div>
              <UiButton
                variant="ghost"
                size="sm"
                onClick={() => generalInputRef.current?.click()}
              >
                <Plus className="w-3.5 h-3.5" />
                <span>Adicionar mais planilhas</span>
              </UiButton>
            </div>

            <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
              {files.map((fileData) => {
                const currentStage = fileData.stage || 'outros';
                const stageConfig = STAGES_CONFIG[currentStage] || STAGES_CONFIG.outros;
                const isLiquidationStage =
                  currentStage === 'obedece' || currentStage === 'nao_obedece';

                const hasCeHeader =
                  Boolean(fileData.detectedCeCol) ||
                  (fileData.headers || []).some((h) => {
                    const nh = String(h || '')
                      .normalize('NFD')
                      .replace(/[\u0300-\u036f]/g, '')
                      .toLowerCase()
                      .trim();
                    return (
                      nh === 'ce' ||
                      nh.includes('despesa certificada') ||
                      nh.includes('certificacao') ||
                      nh.includes('num ce') ||
                      nh.includes('numero ce') ||
                      nh.includes('n ce')
                    );
                  });

                const hasCeInSampleRows =
                  !hasCeHeader &&
                  isLiquidationStage &&
                  (fileData.rows || []).slice(0, 30).some((row) =>
                    Object.values(row || {}).some(
                      (val) => typeof val === 'string' && /\b\d{4}CE\d+\b/i.test(val)
                    )
                  );

                const missingCeWarning =
                  isLiquidationStage &&
                  (fileData.rows || []).length > 0 &&
                  !hasCeHeader &&
                  !hasCeInSampleRows;

                return (
                  <div
                    key={fileData.id}
                    className="bg-slate-50/70 rounded-xl p-4 border border-slate-200 flex flex-col justify-between gap-3"
                  >
                    <div className="flex items-start justify-between gap-2">
                      <div className="flex items-start gap-2.5 min-w-0">
                        <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5" />
                        <div className="min-w-0">
                          <p className="text-sm font-medium text-slate-900 truncate" title={fileData.fileName}>
                            {fileData.fileName}
                          </p>
                          <p className="text-xs text-slate-500 tabular-nums">
                            {fileData.rows.length === 1
                              ? '1 registro no arquivo'
                              : `${fileData.rows.length.toLocaleString('pt-BR')} registros no arquivo`}
                          </p>
                        </div>
                      </div>

                      <button
                        type="button"
                        onClick={(e) => {
                          e.stopPropagation();
                          onRemoveFile(fileData.id);
                        }}
                        aria-label={`Remover e ignorar ${fileData.fileName}`}
                        className="text-slate-400 hover:text-rose-700 p-1.5 rounded-lg hover:bg-rose-50 transition cursor-pointer"
                        title="Remover e ignorar planilha"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </div>

                    {(fileData.isIgnoredManualFile || isManualPpsXlsx(fileData.fileName)) && (
                      <InlineAlert tipo="aviso">
                        Arquivo manual não usado — os valores oficiais de PPs vêm exclusivamente do relatório mais recente da Base de PPs (SIGEF).
                      </InlineAlert>
                    )}

                    {missingCeWarning && (
                      <InlineAlert tipo="aviso">
                        Coluna de CE (Despesa Certificada) não encontrada nesta planilha de liquidação. Verifique o arquivo ou use &ldquo;Ajustar colunas&rdquo;.
                      </InlineAlert>
                    )}

                    {/* Stage Tag Selector & Mapping button */}
                    <div className="pt-2.5 border-t border-slate-200/70 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                      <div className="flex items-center gap-1.5 min-w-0">
                        <Tag className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                        <select
                          value={currentStage === 'pp_prontas' ? 'base_pps' : currentStage}
                          onChange={(e) =>
                            onChangeFileStage && onChangeFileStage(fileData.id, e.target.value as StageKey)
                          }
                          aria-label={`Etapa da planilha ${fileData.fileName}`}
                          className={`text-xs font-medium px-2.5 py-1 rounded-lg border cursor-pointer max-w-full ${stageConfig?.badgeText || 'bg-white text-slate-800 border-slate-200'}`}
                        >
                          <option value="base_pps">Base de PPs (Relatório SIGEF)</option>
                          <option value="obedece">Liquidação - Obedece</option>
                          <option value="nao_obedece">Liquidação - Não Obedece</option>
                          <option value="ordem_bancaria">Detalhamento de Pagamentos (Listar OB)</option>
                          <option value="natureza_despesa">Natureza da Despesa</option>
                          <option value="publicacao">NLs para Publicação</option>
                          <option value="outros">Outras / Geral</option>
                        </select>
                      </div>

                      <button
                        type="button"
                        onClick={() => onOpenColumnMapModal(fileData.id)}
                        className="text-emerald-700 font-medium hover:text-emerald-900 hover:underline flex items-center gap-1 cursor-pointer shrink-0 self-end sm:self-auto text-xs"
                      >
                        <Settings2 className="w-3.5 h-3.5" />
                        <span>Ajustar colunas</span>
                      </button>
                    </div>
                  </div>
                );
              })}
            </div>
          </div>
        )}

        {/* Ignored imports collapsible panel (only visible when at least 1 file was removed) */}
        <IgnoredImportsPanel />

        {/* Action Footer */}
        <div className="pt-3 border-t border-slate-100 flex flex-col sm:flex-row items-center justify-between gap-4">
          <p className="text-xs text-slate-600">
            Status:{' '}
            <strong className="font-semibold text-slate-900">
              {files.length === 1 ? '1 planilha pronta' : `${files.length} planilhas prontas`}
            </strong>{' '}
            para consolidação.
          </p>

          <UiButton
            variant="primary"
            onClick={onProcessData}
            disabled={files.length === 0 || isProcessing}
            className="w-full sm:w-auto px-6 py-2.5"
          >
            {isProcessing ? (
              <>
                <div className="w-4 h-4 border-2 border-white/30 border-t-white rounded-full animate-spin" />
                <span>Processando...</span>
              </>
            ) : (
              <>
                <Play className="w-4 h-4 fill-current" />
                <span>Processar e consolidar dados</span>
              </>
            )}
          </UiButton>
        </div>
      </div>
    </SectionCard>
  );
};
