import React, { useRef } from 'react';
import {
  Upload,
  FileSpreadsheet,
  CheckCircle2,
  Trash2,
  Settings2,
  Play,
  Database,
  Plus,
  Check,
  Tag,
  Clock,
  AlertTriangle,
  FileCheck2,
} from 'lucide-react';
import { FileData, StageKey, STAGES_CONFIG } from '../types';
import { isManualPpsXlsx } from '../utils/sourceDateUtils';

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

  return (
    <section className="bg-white rounded-2xl p-6 shadow-xs border border-slate-200/90 space-y-6">
      {/* Header */}
      <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 border-b border-slate-100 pb-4">
        <div>
          <h3 className="text-base font-bold text-slate-900 flex items-center gap-2">
            <FileSpreadsheet className="w-5 h-5 text-emerald-600" />
            <span>Central de Upload e Importação de Planilhas</span>
          </h3>
        </div>
      </div>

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

      {/* DEDICATED STAGE UPLOAD CARDS */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-6 gap-3">
        {/* Card 1: Base de PPs (Relatório SIGEF) */}
        <div
          onDragOver={handleDragOver}
          onDrop={(e) => handleDropStage(e, 'base_pps')}
          onClick={() => ppInputRef.current?.click()}
          className="bg-emerald-50/60 hover:bg-emerald-100/60 border-2 border-dashed border-emerald-300 hover:border-emerald-500 rounded-2xl p-4 text-center cursor-pointer transition-all space-y-2.5 relative group"
        >
          <div className="flex items-center justify-between">
            <span className="px-2 py-0.5 bg-emerald-100 text-emerald-900 border border-emerald-300 rounded-lg text-[10px] font-black uppercase tracking-wider flex items-center gap-1">
              <FileCheck2 className="w-3 h-3 text-emerald-700" />
              Base de PPs
            </span>
            {ppCount > 0 && (
              <span className="bg-emerald-600 text-white text-[10px] font-bold px-1.5 py-0.5 rounded-full">
                {ppCount}
              </span>
            )}
          </div>

          <div className="w-10 h-10 rounded-xl bg-emerald-600 text-white flex items-center justify-center mx-auto shadow-md group-hover:scale-105 transition-transform">
            <Upload className="w-5 h-5" />
          </div>

          <div>
            <h4 className="text-xs font-black text-emerald-950 uppercase tracking-tight">
              Base de PPs
            </h4>
          </div>
        </div>

        {/* Card 2: Liquidação - Obedece */}
        <div
          onDragOver={handleDragOver}
          onDrop={(e) => handleDropStage(e, 'obedece')}
          onClick={() => obedeceInputRef.current?.click()}
          className="bg-blue-50/60 hover:bg-blue-100/60 border-2 border-dashed border-blue-300 hover:border-blue-500 rounded-2xl p-4 text-center cursor-pointer transition-all space-y-2.5 relative group"
        >
          <div className="flex items-center justify-between">
            <span className="px-2 py-0.5 bg-blue-100 text-blue-900 border border-blue-300 rounded-lg text-[10px] font-black uppercase tracking-wider flex items-center gap-1">
              <Clock className="w-3 h-3 text-blue-700" />
              Obedece
            </span>
            {obedeceCount > 0 && (
              <span className="bg-blue-600 text-white text-[10px] font-bold px-1.5 py-0.5 rounded-full">
                {obedeceCount}
              </span>
            )}
          </div>

          <div className="w-10 h-10 rounded-xl bg-blue-600 text-white flex items-center justify-center mx-auto shadow-md group-hover:scale-105 transition-transform">
            <Upload className="w-5 h-5" />
          </div>

          <div>
            <h4 className="text-xs font-black text-blue-950 uppercase tracking-tight">
              Liquidado - Obedece
            </h4>
          </div>
        </div>

        {/* Card 3: Liquidação - Não Obedece */}
        <div
          onDragOver={handleDragOver}
          onDrop={(e) => handleDropStage(e, 'nao_obedece')}
          onClick={() => naoObedeceInputRef.current?.click()}
          className="bg-amber-50/60 hover:bg-amber-100/60 border-2 border-dashed border-amber-300 hover:border-amber-500 rounded-2xl p-4 text-center cursor-pointer transition-all space-y-2.5 relative group"
        >
          <div className="flex items-center justify-between">
            <span className="px-2 py-0.5 bg-amber-100 text-amber-900 border border-amber-300 rounded-lg text-[10px] font-black uppercase tracking-wider flex items-center gap-1">
              <AlertTriangle className="w-3 h-3 text-amber-700" />
              Não Obedece
            </span>
            {naoObedeceCount > 0 && (
              <span className="bg-amber-600 text-white text-[10px] font-bold px-1.5 py-0.5 rounded-full">
                {naoObedeceCount}
              </span>
            )}
          </div>

          <div className="w-10 h-10 rounded-xl bg-amber-600 text-white flex items-center justify-center mx-auto shadow-md group-hover:scale-105 transition-transform">
            <Upload className="w-5 h-5" />
          </div>

          <div>
            <h4 className="text-xs font-black text-amber-950 uppercase tracking-tight">
              Não Obedece
            </h4>
          </div>
        </div>

        {/* Card 4: Detalhamento de Pagamentos (Listar OB) */}
        <div
          onDragOver={handleDragOver}
          onDrop={(e) => handleDropStage(e, 'ordem_bancaria')}
          onClick={() => obInputRef.current?.click()}
          className="bg-teal-50/60 hover:bg-teal-100/60 border-2 border-dashed border-teal-300 hover:border-teal-500 rounded-2xl p-4 text-center cursor-pointer transition-all space-y-2.5 relative group"
        >
          <div className="flex items-center justify-between">
            <span className="px-2 py-0.5 bg-teal-100 text-teal-900 border border-teal-300 rounded-lg text-[10px] font-black uppercase tracking-wider flex items-center gap-1">
              <FileCheck2 className="w-3 h-3 text-teal-700" />
              Pagamentos / OB
            </span>
            {obCount > 0 && (
              <span className="bg-teal-600 text-white text-[10px] font-bold px-1.5 py-0.5 rounded-full">
                {obCount}
              </span>
            )}
          </div>

          <div className="w-10 h-10 rounded-xl bg-teal-600 text-white flex items-center justify-center mx-auto shadow-md group-hover:scale-105 transition-transform">
            <Upload className="w-5 h-5" />
          </div>

          <div>
            <h4 className="text-xs font-black text-teal-950 uppercase tracking-tight">
              Detalhamento Pagamentos
            </h4>
          </div>
        </div>

        {/* Card 5: Naturezas de Despesa (Empenhos) */}
        <div
          onDragOver={handleDragOver}
          onDrop={(e) => handleDropStage(e, 'natureza_despesa')}
          onClick={() => naturezaInputRef.current?.click()}
          className="bg-violet-50/60 hover:bg-violet-100/60 border-2 border-dashed border-violet-300 hover:border-violet-500 rounded-2xl p-4 text-center cursor-pointer transition-all space-y-2.5 relative group"
        >
          <div className="flex items-center justify-between">
            <span className="px-2 py-0.5 bg-violet-100 text-violet-900 border border-violet-300 rounded-lg text-[10px] font-black uppercase tracking-wider flex items-center gap-1">
              <FileSpreadsheet className="w-3 h-3 text-violet-700" />
              Naturezas
            </span>
            {naturezaCount > 0 && (
              <span className="bg-violet-600 text-white text-[10px] font-bold px-1.5 py-0.5 rounded-full">
                {naturezaCount}
              </span>
            )}
          </div>

          <div className="w-10 h-10 rounded-xl bg-violet-600 text-white flex items-center justify-center mx-auto shadow-md group-hover:scale-105 transition-transform">
            <Upload className="w-5 h-5" />
          </div>

          <div>
            <h4 className="text-xs font-black text-violet-950 uppercase tracking-tight">
              Naturezas Despesa
            </h4>
          </div>
        </div>

        {/* Card 6: NLs para Publicação */}
        <div
          onDragOver={handleDragOver}
          onDrop={(e) => handleDropStage(e, 'publicacao')}
          onClick={() => publicacaoInputRef.current?.click()}
          className="bg-indigo-50/60 hover:bg-indigo-100/60 border-2 border-dashed border-indigo-300 hover:border-indigo-500 rounded-2xl p-4 text-center cursor-pointer transition-all space-y-2.5 relative group"
        >
          <div className="flex items-center justify-between">
            <span className="px-2 py-0.5 bg-indigo-100 text-indigo-900 border border-indigo-300 rounded-lg text-[10px] font-black uppercase tracking-wider flex items-center gap-1">
              <FileSpreadsheet className="w-3 h-3 text-indigo-700" />
              Publicação
            </span>
            {publicacaoCount > 0 && (
              <span className="bg-indigo-600 text-white text-[10px] font-bold px-1.5 py-0.5 rounded-full">
                {publicacaoCount}
              </span>
            )}
          </div>

          <div className="w-10 h-10 rounded-xl bg-indigo-600 text-white flex items-center justify-center mx-auto shadow-md group-hover:scale-105 transition-transform">
            <Upload className="w-5 h-5" />
          </div>

          <div>
            <h4 className="text-xs font-black text-indigo-950 uppercase tracking-tight">
              Para Publicação
            </h4>
          </div>
        </div>
      </div>

      {/* General Drag & Drop Zone */}
      <div
        onDragOver={handleDragOver}
        onDrop={handleDropGeneral}
        onClick={() => generalInputRef.current?.click()}
        className="border-2 border-dashed border-slate-300 hover:border-slate-400 bg-slate-50/80 hover:bg-slate-100/80 rounded-2xl p-4 text-center cursor-pointer transition-all space-y-1.5"
      >
        <p className="text-xs font-extrabold text-slate-700">
          📁 Soltar arquivos aqui para detecção automática
        </p>
      </div>

      {/* List of Uploaded Files */}
      {files.length > 0 && (
        <div className="space-y-3 pt-2">
          <div className="flex items-center justify-between text-xs font-bold text-slate-700">
            <span>Planilhas Importadas ({files.length})</span>
            <button
              onClick={() => generalInputRef.current?.click()}
              className="text-emerald-700 hover:text-emerald-900 flex items-center gap-1 cursor-pointer font-bold text-xs"
            >
              <Plus className="w-3.5 h-3.5" />
              <span>Adicionar Mais Planilhas</span>
            </button>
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
                  className="bg-slate-50 rounded-xl p-4 border border-slate-200 flex flex-col justify-between space-y-3 shadow-2xs"
                >
                  <div className="flex items-start justify-between gap-2">
                    <div className="flex items-center space-x-2.5 min-w-0">
                      <CheckCircle2 className="w-5 h-5 text-emerald-600 shrink-0" />
                      <div className="min-w-0">
                        <p className="text-xs font-bold text-slate-900 truncate" title={fileData.fileName}>
                          {fileData.fileName}
                        </p>
                        <p className="text-[11px] text-slate-500 font-medium">
                          {fileData.rows.length === 1
                            ? '1 registro no arquivo'
                            : `${fileData.rows.length} registros no arquivo`}
                        </p>
                      </div>
                    </div>

                    <button
                      onClick={(e) => {
                        e.stopPropagation();
                        onRemoveFile(fileData.id);
                      }}
                      className="text-slate-400 hover:text-rose-600 p-1 rounded-md hover:bg-rose-50 transition cursor-pointer"
                      title="Remover planilha"
                    >
                      <Trash2 className="w-4 h-4" />
                    </button>
                  </div>

                  {(fileData.isIgnoredManualFile || isManualPpsXlsx(fileData.fileName)) && (
                    <div className="bg-white border border-amber-300 rounded-lg px-3 py-2 flex items-start gap-2 text-xs text-slate-700">
                      <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                      <span>
                        Arquivo manual não usado — os valores oficiais de PPs vêm exclusivamente do relatório mais recente da Base de PPs (SIGEF).
                      </span>
                    </div>
                  )}

                  {missingCeWarning && (
                    <div className="bg-white border border-amber-300 rounded-lg px-3 py-2 flex items-start gap-2 text-xs text-slate-700">
                      <AlertTriangle className="w-4 h-4 text-amber-600 shrink-0 mt-0.5" />
                      <span>
                        Coluna de CE (Despesa Certificada) não encontrada nesta planilha de liquidação. Verifique o arquivo ou use &ldquo;Ajustar Colunas&rdquo;.
                      </span>
                    </div>
                  )}

                  {/* Stage Tag Selector & Mapping button */}
                  <div className="pt-2 border-t border-slate-200/60 flex flex-col sm:flex-row sm:items-center justify-between gap-2 text-[11px]">
                    <div className="flex items-center gap-1.5">
                      <Tag className="w-3.5 h-3.5 text-slate-400 shrink-0" />
                      <select
                        value={currentStage === 'pp_prontas' ? 'base_pps' : currentStage}
                        onChange={(e) =>
                          onChangeFileStage && onChangeFileStage(fileData.id, e.target.value as StageKey)
                        }
                        className={`text-xs font-medium px-2 py-1 rounded-lg border cursor-pointer ${stageConfig?.badgeText || 'bg-slate-100 text-slate-800'}`}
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
                      onClick={() => onOpenColumnMapModal(fileData.id)}
                      className="text-emerald-700 font-semibold hover:underline flex items-center gap-1 cursor-pointer shrink-0 self-end sm:self-auto text-xs"
                    >
                      <Settings2 className="w-3.5 h-3.5" />
                      <span>Ajustar Colunas</span>
                    </button>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {/* Action Button */}
      <div className="pt-2 flex flex-col sm:flex-row items-center justify-between gap-4">
        <p className="text-xs text-slate-500 font-medium">
          Status:{' '}
          <strong>
            {files.length === 1 ? '1 planilha pronta' : `${files.length} planilhas prontas`}
          </strong>{' '}
          para consolidação.
        </p>

        <button
          onClick={onProcessData}
          disabled={files.length === 0 || isProcessing}
          className={`w-full sm:w-auto px-8 py-3 rounded-xl font-bold text-sm shadow-md transition-all flex items-center justify-center gap-2 ${
            files.length > 0 && !isProcessing
              ? 'bg-emerald-600 hover:bg-emerald-700 text-white shadow-emerald-600/25 active:scale-98 cursor-pointer'
              : 'bg-slate-200 text-slate-400 cursor-not-allowed shadow-none'
          }`}
        >
          {isProcessing ? (
            <>
              <div className="w-4 h-4 border-2 border-white/30 border-t-white rounded-full animate-spin" />
              <span>Processando...</span>
            </>
          ) : (
            <>
              <Play className="w-4 h-4 fill-white" />
              <span>Processar e Consolidar Dados</span>
            </>
          )}
        </button>
      </div>
    </section>
  );
};
