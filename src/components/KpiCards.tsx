import React, { useMemo, useState } from 'react';
import { ChevronDown, ChevronUp } from 'lucide-react';
import { DashboardMetrics, FileData } from '../types';
import { formatBRL } from '../utils/excelParser';
import { buildSourcesFreshnessSummary } from '../utils/sourceDateUtils';

interface KpiCardsProps {
  metrics: DashboardMetrics;
  files?: FileData[];
}

function pluralize(count: number, singular: string, plural: string): string {
  return count === 1 ? `1 ${singular}` : `${count} ${plural}`;
}

export const KpiCards: React.FC<KpiCardsProps> = ({ metrics, files = [] }) => {
  const [obsOpen, setObsOpen] = useState(false);

  const {
    grandTotalValue,
    consolidatedSuppliers,
    totalPpProntas = 0,
    totalLiqObedece = 0,
    totalLiqNaoObedece = 0,
    totalAPagarSemOb = 0,
    totalPagoAno = 0,
    totalPagoAguardandoPp = 0,
    countPagoAguardandoPp = 0,
    dataObservations,
  } = metrics;

  const uniqueFavorecidosCount = consolidatedSuppliers?.length || 0;
  const basePpsValue = metrics.totalBasePps ?? totalPpProntas;

  const freshness = useMemo(() => buildSourcesFreshnessSummary(files), [files]);

  const ppncAntigasCount = dataObservations?.ppncAntigasCount || 0;
  const ppncAntigasValue = dataObservations?.ppncAntigasValue || 0;
  const ppncSemDataCount = dataObservations?.ppncSemDataCount || 0;
  const ppncSemDataValue = dataObservations?.ppncSemDataValue || 0;

  const observationLines = useMemo(() => {
    const lines: Array<{ key: string; text: string; detail?: string }> = [];
    if (!dataObservations) return lines;

    if (dataObservations.problemaBancoCount > 0) {
      lines.push({
        key: 'problema_banco',
        text: `${pluralize(dataObservations.problemaBancoCount, 'PP rejeitada pelo banco (RJ)', 'PPs rejeitadas pelo banco (RJ)')} (fora dos totais)`,
        detail: formatBRL(dataObservations.problemaBancoValue),
      });
    }

    if (ppncAntigasCount > 0 || ppncSemDataCount > 0) {
      const mainText =
        ppncAntigasCount > 0
          ? `${pluralize(ppncAntigasCount, 'PP aguardando confirmação há mais de 15 dias', 'PPs aguardando confirmação há mais de 15 dias')} (${formatBRL(ppncAntigasValue)}): podem precisar de regularização no SIGEF`
          : `${pluralize(ppncSemDataCount, 'PP aguardando confirmação sem data de OB', 'PPs aguardando confirmação sem data de OB')} (${formatBRL(ppncSemDataValue)})`;
      const detailParts: string[] = [];
      if (ppncAntigasCount > 0 && ppncSemDataCount > 0) {
        detailParts.push(
          `sem data: ${pluralize(ppncSemDataCount, 'PP', 'PPs')} (${formatBRL(ppncSemDataValue)})`
        );
      }
      lines.push({
        key: 'ppnc_antigas',
        text: mainText,
        detail: detailParts.length > 0 ? detailParts.join(' · ') : undefined,
      });
    }

    for (const unk of dataObservations.unknownSituations || []) {
      lines.push({
        key: `unk_${unk.sigla}`,
        text: `Situação não reconhecida: ${unk.sigla}`,
        detail: `${pluralize(unk.count, 'registro', 'registros')} · ${formatBRL(unk.value)} (fora dos totais)`,
      });
    }

    if (dataObservations.onlyInOlderBasePpsCount > 0) {
      lines.push({
        key: 'older_base_pps',
        text: `${pluralize(dataObservations.onlyInOlderBasePpsCount, 'PP aparece', 'PPs aparecem')} só em relatórios antigos`,
        detail: `${formatBRL(dataObservations.onlyInOlderBasePpsValue)} (fora dos totais)`,
      });
    }

    if (dataObservations.staleQueueNlCount > 0) {
      lines.push({
        key: 'stale_nl',
        text: `${pluralize(dataObservations.staleQueueNlCount, 'NL na fila já com PP gerada', 'NLs na fila já com PP gerada')} (fila desatualizada)`,
        detail: `${formatBRL(dataObservations.staleQueueNlValue)} excluídos para evitar contagem dupla`,
      });
    }

    if (dataObservations.ignoredManualFiles && dataObservations.ignoredManualFiles.length > 0) {
      lines.push({
        key: 'ignored_manual',
        text: `Arquivo manual não usado: ${dataObservations.ignoredManualFiles.join(', ')}`,
      });
    }

    return lines;
  }, [dataObservations, ppncAntigasCount, ppncAntigasValue, ppncSemDataCount, ppncSemDataValue]);

  return (
    <div className="space-y-4 cls-stable">
      {/* Resumo principal plano */}
      <div className="bg-white border border-slate-200 rounded-lg p-5 sm:p-6 flex flex-col md:flex-row md:items-center justify-between gap-4 cls-stable">
        <div className="min-w-0">
          <p className="text-xs text-slate-500">Consolidado em andamento</p>
          <h2 className="text-xl font-semibold text-slate-900 tracking-tight mt-0.5">
            Visão geral de credores e liquidações
          </h2>
          {freshness.formattedLine && (
            <div className="mt-1.5 flex flex-wrap items-center gap-2 text-[11px] text-slate-500">
              <span>{freshness.formattedLine}</span>
              {freshness.hasStaleSource && (
                <span className="px-1.5 py-0.5 rounded border border-amber-300 bg-amber-50 text-amber-800 font-medium">
                  dados desatualizados
                </span>
              )}
            </div>
          )}
          {totalPagoAno > 0 && (
            <p className="mt-1.5 text-xs text-slate-600 tabular-nums">
              Pago no ano: <span className="font-semibold text-slate-900">{formatBRL(totalPagoAno)}</span>
              {countPagoAguardandoPp > 0 && (
                <span className="text-[11px] text-slate-500">
                  {' '}
                  — inclui {formatBRL(totalPagoAguardandoPp)} ({pluralize(countPagoAguardandoPp, 'PP', 'PPs')}) aguardando confirmação da PP
                </span>
              )}
            </p>
          )}
        </div>

        <div className="md:text-right shrink-0">
          <span className="text-xs text-slate-500 block">Valor total</span>
          <div
            className="text-2xl sm:text-3xl font-semibold text-slate-900 tabular-nums tracking-tight"
            title={formatBRL(grandTotalValue)}
          >
            {formatBRL(grandTotalValue)}
          </div>
        </div>
      </div>

      {/* Cards de estágios neutros */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4 cls-stable">
        <div className="bg-white rounded-lg p-4 border border-slate-200 min-w-0 space-y-1 cls-card">
          <div className="flex items-center gap-2 text-xs text-slate-600">
            <span className="w-2 h-2 rounded-full bg-emerald-500 shrink-0" />
            <span>Base de PPs</span>
          </div>
          <div
            className="text-lg font-semibold text-slate-900 tabular-nums truncate"
            title={formatBRL(basePpsValue)}
          >
            {formatBRL(basePpsValue)}
          </div>
          {totalAPagarSemOb > 0 && (
            <p className="text-[11px] text-slate-500 tabular-nums">
              A pagar, sem OB: {formatBRL(totalAPagarSemOb)}
            </p>
          )}
        </div>

        <div className="bg-white rounded-lg p-4 border border-slate-200 min-w-0 space-y-1 cls-card">
          <div className="flex items-center gap-2 text-xs text-slate-600">
            <span className="w-2 h-2 rounded-full bg-sky-500 shrink-0" />
            <span>Liquidado — Obedece</span>
          </div>
          <div
            className="text-lg font-semibold text-slate-900 tabular-nums truncate"
            title={formatBRL(totalLiqObedece)}
          >
            {formatBRL(totalLiqObedece)}
          </div>
        </div>

        <div className="bg-white rounded-lg p-4 border border-slate-200 min-w-0 space-y-1 cls-card">
          <div className="flex items-center gap-2 text-xs text-slate-600">
            <span className="w-2 h-2 rounded-full bg-amber-500 shrink-0" />
            <span>Liquidado — Não obedece</span>
          </div>
          <div
            className="text-lg font-semibold text-slate-900 tabular-nums truncate"
            title={formatBRL(totalLiqNaoObedece)}
          >
            {formatBRL(totalLiqNaoObedece)}
          </div>
        </div>

        <div className="bg-white rounded-lg p-4 border border-slate-200 min-w-0 space-y-1 cls-card">
          <div className="flex items-center gap-2 text-xs text-slate-600">
            <span className="w-2 h-2 rounded-full bg-slate-400 shrink-0" />
            <span>Favorecidos</span>
          </div>
          <div className="text-lg font-semibold text-slate-900 tabular-nums">
            {uniqueFavorecidosCount}
          </div>
        </div>
      </div>

      {/* Aviso discreto no painel quando houver PPs aguardando confirmação há mais de 15 dias */}
      {(ppncAntigasCount > 0 || ppncSemDataCount > 0) && (
        <div className="bg-amber-50/70 border border-amber-200 rounded-lg px-4 py-2.5 flex flex-col sm:flex-row sm:items-center justify-between gap-1 text-xs text-amber-950">
          <span>
            {ppncAntigasCount > 0
              ? `${pluralize(ppncAntigasCount, 'PP aguardando confirmação há mais de 15 dias', 'PPs aguardando confirmação há mais de 15 dias')} (${formatBRL(ppncAntigasValue)}): podem precisar de regularização no SIGEF`
              : `${pluralize(ppncSemDataCount, 'PP aguardando confirmação sem data de OB', 'PPs aguardando confirmação sem data de OB')} (${formatBRL(ppncSemDataValue)})`}
          </span>
          {ppncAntigasCount > 0 && ppncSemDataCount > 0 && (
            <span className="text-[11px] text-amber-800 tabular-nums shrink-0">
              Sem data: {pluralize(ppncSemDataCount, 'PP', 'PPs')} ({formatBRL(ppncSemDataValue)})
            </span>
          )}
        </div>
      )}

      {/* Observações discretas sobre os dados */}
      {observationLines.length > 0 && (
        <div className="bg-white border border-slate-200 rounded-lg">
          <button
            type="button"
            onClick={() => setObsOpen((v) => !v)}
            className="w-full px-4 py-2.5 flex items-center justify-between text-left text-xs font-medium text-slate-700 hover:bg-slate-50 rounded-lg transition cursor-pointer"
          >
            <span>Observações sobre os dados ({observationLines.length})</span>
            {obsOpen ? (
              <ChevronUp className="w-4 h-4 text-slate-400" />
            ) : (
              <ChevronDown className="w-4 h-4 text-slate-400" />
            )}
          </button>

          {obsOpen && (
            <div className="border-t border-slate-200 divide-y divide-slate-100">
              {observationLines.map((line) => (
                <div
                  key={line.key}
                  className="px-4 py-2 flex flex-col sm:flex-row sm:items-center justify-between gap-1 text-xs"
                >
                  <span className="text-slate-700">{line.text}</span>
                  {line.detail && (
                    <span className="text-[11px] text-slate-500 tabular-nums">{line.detail}</span>
                  )}
                </div>
              ))}
            </div>
          )}
        </div>
      )}
    </div>
  );
};
