import React, { useEffect, useMemo, useRef, useState } from 'react';
import {
  CheckCircle2,
  Download,
  FileSpreadsheet,
  Layers,
  Trash2,
  Upload,
  XCircle,
} from 'lucide-react';
import { formatBRL } from '../utils/excelParser';
import {
  clearObDetalheStore,
  downloadOngoingObsCsv,
  formatEmissaoShort,
  formatMonthKeyShort,
  formatObPeriodLabel,
  getObDetalheStore,
  importObDetalheFile,
  isFinalObSituacao,
  ObDetalheSigefStore,
  removeObDetalheBatch,
  subscribeObDetalheStore,
  summarizeObDetalheStore,
} from '../utils/obDetalheSigefService';
import { ignoreImport, isImportIgnored } from '../utils/ignoredImportsService';
import {
  Badge,
  InlineAlert,
  SectionCard,
  UiButton,
  formatCompactBRL,
} from './common/ui';

interface ObDetalheImportCardProps {
  isAdmin: boolean;
  onChanged?: (message?: string) => void;
}

export const ObDetalheImportCard: React.FC<ObDetalheImportCardProps> = ({
  isAdmin,
  onChanged,
}) => {
  const [store, setStore] = useState<ObDetalheSigefStore>(() => getObDetalheStore());
  const [isImporting, setIsImporting] = useState(false);
  const [feedback, setFeedback] = useState<{ tipo: 'sucesso' | 'erro' | 'info'; texto: string } | null>(
    null
  );
  const [confirmClear, setConfirmClear] = useState(false);
  const inputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    setStore(getObDetalheStore());
    return subscribeObDetalheStore((next) => setStore(next));
  }, []);

  const summary = useMemo(() => summarizeObDetalheStore(store), [store]);

  const ongoingCount = useMemo(
    () => store.obs.filter((r) => !isFinalObSituacao(r.situacao)).length,
    [store.obs]
  );

  const handleFilesSelected = async (fileList: FileList | null) => {
    if (!fileList || fileList.length === 0) return;
    setIsImporting(true);
    setFeedback(null);
    const files = Array.from(fileList);

    let totalAddedObs = 0;
    let totalUpdatedObs = 0;
    let totalFinalizadasMantidas = 0;
    let totalPps = 0;
    let minDateBr = '';
    let maxDateBr = '';
    let latestEmissao = '';
    const errors: string[] = [];
    const ignoredNames: string[] = [];

    for (const file of files) {
      if (isImportIgnored(file.name)) {
        ignoredNames.push(file.name);
        continue;
      }
      try {
        const res = await importObDetalheFile(file);
        totalAddedObs += res.addedObs;
        totalUpdatedObs += res.updatedObs;
        totalFinalizadasMantidas += res.finalizadasMantidas;
        totalPps += res.batch.ppCount;
        if (res.batch.minDateBr) {
          minDateBr = minDateBr || res.batch.minDateBr;
        }
        if (res.batch.maxDateBr) {
          maxDateBr = res.batch.maxDateBr;
        }
        if (res.batch.emissaoRelatorio) {
          latestEmissao = res.batch.emissaoRelatorio;
        }
      } catch (err: any) {
        errors.push(err?.message || `Falha ao importar ${file.name}`);
      }
    }

    setIsImporting(false);
    if (inputRef.current) inputRef.current.value = '';

    if (
      ignoredNames.length > 0 &&
      errors.length === 0 &&
      totalAddedObs === 0 &&
      totalUpdatedObs === 0 &&
      totalFinalizadasMantidas === 0
    ) {
      setFeedback({
        tipo: 'info',
        texto: `Ignorado(s) por terem sido removidos anteriormente: ${ignoredNames.join(', ')}. Para importar novamente, remova-os da lista de importações ignoradas.`,
      });
      return;
    }

    if (
      errors.length > 0 &&
      totalAddedObs === 0 &&
      totalUpdatedObs === 0 &&
      totalFinalizadasMantidas === 0
    ) {
      setFeedback({ tipo: 'erro', texto: errors.join(' | ') });
      return;
    }

    const periodText = formatObPeriodLabel(minDateBr, maxDateBr);
    const parts: string[] = [
      `${totalAddedObs.toLocaleString('pt-BR')} OBs novas`,
      `${totalUpdatedObs.toLocaleString('pt-BR')} atualizadas (em andamento)`,
      `${totalFinalizadasMantidas.toLocaleString('pt-BR')} finalizadas mantidas`,
    ];
    if (totalPps > 0) {
      parts.push(`${totalPps.toLocaleString('pt-BR')} PPs`);
    }
    if (periodText) {
      parts.push(`período ${periodText}`);
    }
    if (latestEmissao) {
      parts.push(`emissão ${latestEmissao}`);
    }

    const msg =
      `Detalhe de OBs importado: ${parts.join(' · ')}.` +
      (ignoredNames.length > 0 ? ` Ignorados: ${ignoredNames.join(', ')}.` : '') +
      (errors.length > 0 ? ` Avisos: ${errors.join(' | ')}` : '');

    setFeedback({ tipo: 'sucesso', texto: msg });
    onChanged?.(msg);
  };

  const handleExportOngoingCsv = () => {
    const count = downloadOngoingObsCsv(store);
    if (count === 0) {
      setFeedback({
        tipo: 'info',
        texto: 'Não há OBs em andamento no momento — todas as OBs carregadas já estão em situação final (CB, CM ou C).',
      });
      return;
    }
    setFeedback({
      tipo: 'sucesso',
      texto: `Lista exportada com ${count.toLocaleString('pt-BR')} ${
        count === 1 ? 'OB em andamento' : 'OBs em andamento'
      }.`,
    });
  };

  const handleRemoveBatch = async (batchId: string, fileName: string) => {
    ignoreImport(fileName, 'ob_detalhe');
    await removeObDetalheBatch(batchId);
    const msg = `Extração "${fileName}" removida e marcada como ignorada.`;
    setFeedback({ tipo: 'sucesso', texto: msg });
    onChanged?.(msg);
  };

  const handleConfirmClear = async () => {
    await clearObDetalheStore();
    setConfirmClear(false);
    const msg = 'Todas as extrações detalhadas de OBs/PPs foram removidas.';
    setFeedback({ tipo: 'sucesso', texto: msg });
    onChanged?.(msg);
  };

  const periodSummary = formatObPeriodLabel(summary.minDateBr, summary.maxDateBr);
  const emissaoShort = formatEmissaoShort(summary.latestEmissaoRelatorio);

  return (
    <SectionCard
      title="Detalhamento Mensal de OBs e PPs (SIGEF)"
      subtitle="Importe a planilha gerada pelo conversor (abas OBs e PPs). OBs confirmadas ou canceladas não mudam; as em andamento são atualizadas."
      actions={
        isAdmin ? (
          <div className="flex flex-wrap items-center gap-2">
            <input
              ref={inputRef}
              type="file"
              accept=".xlsx,.xls,.csv"
              multiple
              className="hidden"
              onChange={(e) => handleFilesSelected(e.target.files)}
            />
            <UiButton
              variant="primary"
              size="sm"
              disabled={isImporting}
              onClick={() => inputRef.current?.click()}
            >
              <Upload className="w-3.5 h-3.5" />
              {isImporting ? 'Importando...' : 'Importar Detalhe OBs/PPs'}
            </UiButton>
            {store.obs.length > 0 && (
              <UiButton
                variant="secondary"
                size="sm"
                onClick={handleExportOngoingCsv}
                disabled={ongoingCount === 0}
                title={
                  ongoingCount > 0
                    ? `Baixar CSV com ${ongoingCount.toLocaleString('pt-BR')} OBs ainda não finalizadas`
                    : 'Todas as OBs importadas já estão em situação final (CB, CM ou C)'
                }
              >
                <Download className="w-3.5 h-3.5" />
                <span>
                  Exportar lista de OBs em andamento ({ongoingCount.toLocaleString('pt-BR')})
                </span>
              </UiButton>
            )}
            {store.obs.length > 0 && !confirmClear && (
              <UiButton variant="danger" size="sm" onClick={() => setConfirmClear(true)}>
                <Trash2 className="w-3.5 h-3.5" />
                Limpar
              </UiButton>
            )}
            {confirmClear && (
              <div className="flex items-center gap-1.5">
                <UiButton variant="danger" size="sm" onClick={handleConfirmClear}>
                  Confirmar limpeza
                </UiButton>
                <UiButton variant="ghost" size="sm" onClick={() => setConfirmClear(false)}>
                  Cancelar
                </UiButton>
              </div>
            )}
          </div>
        ) : null
      }
    >
      <div className="space-y-4">
        {feedback && <InlineAlert tipo={feedback.tipo}>{feedback.texto}</InlineAlert>}

        {summary.totalObs === 0 ? (
          <div className="rounded-xl border border-dashed border-slate-200 bg-slate-50/60 px-5 py-5 flex items-start gap-3">
            <div className="w-10 h-10 rounded-lg bg-teal-100/80 text-teal-700 flex items-center justify-center shrink-0">
              <FileSpreadsheet className="w-5 h-5" />
            </div>
            <div className="space-y-1">
              <p className="text-sm font-semibold text-slate-800">
                Nenhum detalhe de OBs importado ainda
              </p>
              <p className="text-xs text-slate-600 leading-relaxed max-w-2xl">
                Importe a planilha gerada pelo conversor (abas <span className="font-medium text-slate-800">OBs</span> e{' '}
                <span className="font-medium text-slate-800">PPs</span>). OBs confirmadas ou canceladas não mudam;
                as em andamento são atualizadas.
              </p>
            </div>
          </div>
        ) : (
          <>
            {/* Resumo compacto do estado importado */}
            <div className="flex flex-wrap items-center justify-between gap-3 rounded-xl border border-slate-200 bg-slate-50/60 px-4 py-3 text-xs text-slate-700 tabular-nums">
              <div className="flex flex-wrap items-center gap-x-4 gap-y-1.5">
                <span>
                  <strong className="font-semibold text-slate-900">
                    {summary.totalObs.toLocaleString('pt-BR')} OBs
                  </strong>{' '}
                  <span title={formatBRL(summary.totalValorObs)}>
                    ({formatCompactBRL(summary.totalValorObs)})
                  </span>
                </span>
                {summary.totalPps > 0 && (
                  <span>
                    <strong className="font-semibold text-slate-900">
                      {summary.totalPps.toLocaleString('pt-BR')}
                    </strong>{' '}
                    PPs
                  </span>
                )}
                {periodSummary && <span>Período: {periodSummary}</span>}
                {emissaoShort && <span>Relatório de {emissaoShort}</span>}
              </div>

              <div className="flex flex-wrap items-center gap-1.5">
                <Badge tone="teal" title="Confirmada Banco">
                  CB {summary.bySituacao.CB.count.toLocaleString('pt-BR')}
                </Badge>
                {summary.bySituacao.CM.count > 0 && (
                  <Badge tone="emerald" title="Confirmada Manual">
                    CM {summary.bySituacao.CM.count.toLocaleString('pt-BR')}
                  </Badge>
                )}
                {summary.bySituacao.C.count > 0 && (
                  <Badge tone="rose" title="Cancelada">
                    C {summary.bySituacao.C.count.toLocaleString('pt-BR')}
                  </Badge>
                )}
                {ongoingCount > 0 && (
                  <Badge tone="amber" title="OBs em situação provisória (em andamento)">
                    Em andamento {ongoingCount.toLocaleString('pt-BR')}
                  </Badge>
                )}
              </div>
            </div>

            {/* Meses acumulados */}
            {summary.months.length > 0 && (
              <div className="flex flex-wrap items-center gap-2 text-xs text-slate-600">
                <span className="inline-flex items-center gap-1.5 font-medium text-slate-700">
                  <Layers className="w-3.5 h-3.5 text-teal-600" />
                  Meses carregados:
                </span>
                {summary.months.map((m) => (
                  <Badge key={m.key} tone="slate" title={`${m.obCount} OBs · ${formatBRL(m.valor)}`}>
                    {m.label} · {m.obCount.toLocaleString('pt-BR')} OBs
                  </Badge>
                ))}
              </div>
            )}

            {/* Lista de lotes importados */}
            {store.batches.length > 0 && (
              <div className="rounded-xl border border-slate-200 divide-y divide-slate-100 overflow-hidden">
                {store.batches.map((b) => {
                  const batchPeriod = formatObPeriodLabel(b.minDateBr || '', b.maxDateBr || '');
                  return (
                    <div
                      key={b.id}
                      className="px-3.5 py-2.5 bg-white hover:bg-slate-50/70 flex flex-col sm:flex-row sm:items-center justify-between gap-2 text-xs"
                    >
                      <div className="flex items-start sm:items-center gap-2.5 min-w-0">
                        <CheckCircle2 className="w-4 h-4 text-emerald-600 shrink-0 mt-0.5 sm:mt-0" />
                        <div className="min-w-0">
                          <p className="font-medium text-slate-800 truncate">{b.fileName}</p>
                          <p className="text-slate-500 flex flex-wrap items-center gap-x-2 gap-y-0.5 tabular-nums">
                            <span>{b.obCount.toLocaleString('pt-BR')} OBs</span>
                            {b.hasPpsSheet && (
                              <span>· {b.ppCount.toLocaleString('pt-BR')} PPs</span>
                            )}
                            {batchPeriod ? (
                              <span>· {batchPeriod}</span>
                            ) : b.months.length > 0 ? (
                              <span>· {b.months.map(formatMonthKeyShort).join(', ')}</span>
                            ) : null}
                            {b.emissaoRelatorio && <span>· Emissão: {b.emissaoRelatorio}</span>}
                          </p>
                        </div>
                      </div>
                      {isAdmin && (
                        <button
                          type="button"
                          onClick={() => handleRemoveBatch(b.id, b.fileName)}
                          className="inline-flex items-center gap-1 text-slate-500 hover:text-rose-700 px-2 py-1 rounded-md hover:bg-rose-50 transition-colors self-end sm:self-center shrink-0 cursor-pointer"
                          title="Remover este arquivo"
                        >
                          <XCircle className="w-3.5 h-3.5" />
                          Remover
                        </button>
                      )}
                    </div>
                  );
                })}
              </div>
            )}
          </>
        )}
      </div>
    </SectionCard>
  );
};
