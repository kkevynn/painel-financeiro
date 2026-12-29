import React, { useEffect, useMemo, useState } from 'react';
import {
  Building2,
  CalendarClock,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Clock,
  FileCheck2,
  ListChecks,
} from 'lucide-react';
import { DashboardMetrics, FileData } from '../types';
import { formatBRL } from '../utils/excelParser';
import { OrdemBancariaItem } from '../utils/ordemBancariaParser';
import { buildSourcesFreshnessSummary } from '../utils/sourceDateUtils';
import { analyzeNlQueueAging } from '../utils/nlAgingService';
import {
  getCategories,
  getSupplierOverrides,
  hasActiveInstitutionalCategory,
  isRepasseInstitucional,
  subscribeToCategories,
} from '../utils/categoryService';
import { computeInstitutionalSplit } from '../utils/institutionalTransfersService';
import { LABEL_OB_AO, OUTRAS_OBS_EM_TRANSITO_SIGLAS } from '../utils/situacoesSigef';
import {
  Badge,
  CollapsibleInfo,
  InlineAlert,
  KpiCard,
  PageHeader,
} from './common/ui';

interface KpiCardsProps {
  metrics: DashboardMetrics;
  files?: FileData[];
  ordensBancariasList?: OrdemBancariaItem[] | null;
  ordensBancariasFileName?: string | null;
}

function pluralize(count: number, singular: string, plural: string): string {
  return count === 1 ? `1 ${singular}` : `${count} ${plural}`;
}

export const KpiCards: React.FC<KpiCardsProps> = ({
  metrics,
  files = [],
  ordensBancariasList = null,
  ordensBancariasFileName = null,
}) => {
  const [sourcesOpen, setSourcesOpen] = useState(false);
  const [catTick, setCatTick] = useState(0);

  useEffect(() => {
    return subscribeToCategories(() => setCatTick((t) => t + 1));
  }, []);

  const {
    grandTotalValue,
    consolidatedSuppliers,
    totalPpProntas = 0,
    totalOutrasObsEmTransito = 0,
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

  const institutionalSplit = useMemo(() => {
    const categories = getCategories();
    const overrides = getSupplierOverrides();
    const hasInst = hasActiveInstitutionalCategory(categories);
    return computeInstitutionalSplit(
      consolidatedSuppliers || [],
      (sup) => isRepasseInstitucional(sup, categories, overrides),
      hasInst
    );
  }, [consolidatedSuppliers, catTick]);

  const displayedRepassesPago = institutionalSplit.repassesPagoAno;
  const displayedFornecedoresPago =
    Math.abs(institutionalSplit.totalPagoAno - totalPagoAno) < 0.01
      ? institutionalSplit.fornecedoresPagoAno
      : Math.max(0, Math.round((totalPagoAno - displayedRepassesPago) * 100) / 100);

  const freshness = useMemo(
    () =>
      buildSourcesFreshnessSummary(files, Date.now(), {
        ordensBancariasList,
        ordensBancariasFileName,
      }),
    [files, ordensBancariasList, ordensBancariasFileName]
  );

  const nlAging = useMemo(() => analyzeNlQueueAging(files), [files]);

  const ppncAntigasCount = dataObservations?.ppncAntigasCount || 0;
  const ppncAntigasValue = dataObservations?.ppncAntigasValue || 0;
  const ppncSemDataCount = dataObservations?.ppncSemDataCount || 0;
  const ppncSemDataValue = dataObservations?.ppncSemDataValue || 0;

  const observationLines = useMemo(() => {
    const lines: Array<{ key: string; text: string; detail?: string }> = [];
    if (!dataObservations) return lines;

    if (dataObservations.basePpsSemSituacao) {
      lines.push({
        key: 'base_pps_sem_situacao',
        text: 'A Base de PPs importada não tem situação: valores de AO não calculados',
      });
    }

    if (dataObservations.problemaBancoCount > 0) {
      lines.push({
        key: 'problema_banco',
        text: `${pluralize(
          dataObservations.problemaBancoCount,
          'PP rejeitada pelo banco (RJ)',
          'PPs rejeitadas pelo banco (RJ)'
        )} (fora dos totais)`,
        detail: formatBRL(dataObservations.problemaBancoValue),
      });
    }

    if (ppncAntigasCount > 0 || ppncSemDataCount > 0) {
      const mainText =
        ppncAntigasCount > 0
          ? `${pluralize(
              ppncAntigasCount,
              'PP aguardando confirmação há mais de 15 dias',
              'PPs aguardando confirmação há mais de 15 dias'
            )} (${formatBRL(ppncAntigasValue)}): podem precisar de regularização no SIGEF`
          : `${pluralize(
              ppncSemDataCount,
              'PP aguardando confirmação sem data de OB',
              'PPs aguardando confirmação sem data de OB'
            )} (${formatBRL(ppncSemDataValue)})`;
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
        text: `${pluralize(
          dataObservations.onlyInOlderBasePpsCount,
          'PP aparece',
          'PPs aparecem'
        )} só em relatórios antigos`,
        detail: `${formatBRL(dataObservations.onlyInOlderBasePpsValue)} (fora dos totais)`,
      });
    }

    if (dataObservations.staleQueueNlCount > 0) {
      lines.push({
        key: 'stale_nl',
        text: `${pluralize(
          dataObservations.staleQueueNlCount,
          'NL na fila já com PP gerada',
          'NLs na fila já com PP gerada'
        )} (fila desatualizada)`,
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
      {/* Cabeçalho da página */}
      <PageHeader
        title="Visão geral de credores e liquidações"
        subtitle="Acompanhamento consolidado das PPs em andamento e das filas liquidadas do FES/SESAP."
      />

      {/* Cartão principal com toque sutil de degradé e Valor total */}
      <div className="bg-gradient-to-br from-white via-white to-emerald-50/50 border border-slate-200 rounded-xl p-5 sm:p-6 shadow-2xs space-y-5">
        <div className="flex flex-col md:flex-row md:items-end justify-between gap-4 pb-5 border-b border-slate-100">
          <div className="space-y-1">
            <p className="text-xs font-medium text-emerald-800">Consolidado em andamento</p>
            <p className="text-sm text-slate-600">
              Soma de {LABEL_OB_AO}, Liquidado (Obedece) e Liquidado (Não obedece).
            </p>
          </div>
          <div className="md:text-right shrink-0">
            <span className="text-xs font-medium text-slate-500 block">Valor total</span>
            <div
              className="text-2xl sm:text-3xl font-semibold text-slate-900 tabular-nums tracking-tight"
              title={formatBRL(grandTotalValue)}
            >
              {formatBRL(grandTotalValue)}
            </div>
            {nlAging.totalQueueCount > 0 && (
              <p className="text-xs text-slate-600 tabular-nums mt-1">
                Exercício atual{' '}
                <strong className="font-semibold text-slate-800">
                  {formatBRL(nlAging.exercicioAtualValor)}
                </strong>{' '}
                · Exercícios anteriores{' '}
                <strong className="font-semibold text-amber-800">
                  {formatBRL(nlAging.exerciciosAnterioresValor)}
                </strong>
              </p>
            )}
          </div>
        </div>

        {/* 4 KpiCards coloridos (verde, azul, âmbar, cinza) */}
        <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4 cls-stable">
          <KpiCard
            label={LABEL_OB_AO}
            value={formatBRL(basePpsValue)}
            fullValue={formatBRL(basePpsValue)}
            tone="emerald"
            icon={<FileCheck2 className="w-4 h-4" />}
            support={
              totalOutrasObsEmTransito > 0 || totalAPagarSemOb > 0 ? (
                <span
                  className="text-[11px] text-slate-500 cursor-help"
                  title={`Outras OBs em trânsito incluídas: ${OUTRAS_OBS_EM_TRANSITO_SIGLAS.join(', ')}`}
                >
                  Fora do total: outras OBs em trânsito {formatBRL(totalOutrasObsEmTransito)} · A pagar, sem OB {formatBRL(totalAPagarSemOb)}
                </span>
              ) : (
                'PPs em situação AO (dois ordenadores)'
              )
            }
          />

          <KpiCard
            label="Liquidado — Obedece"
            value={formatBRL(totalLiqObedece)}
            fullValue={formatBRL(totalLiqObedece)}
            tone="sky"
            icon={<ListChecks className="w-4 h-4" />}
            support="Fila sujeita à ordem cronológica"
          />

          <KpiCard
            label="Liquidado — Não obedece"
            value={formatBRL(totalLiqNaoObedece)}
            fullValue={formatBRL(totalLiqNaoObedece)}
            tone="amber"
            icon={<Clock className="w-4 h-4" />}
            support="Fila dispensada de ordem cronológica"
          />

          <KpiCard
            label="Favorecidos"
            value={uniqueFavorecidosCount.toLocaleString('pt-BR')}
            tone="slate"
            icon={<Building2 className="w-4 h-4" />}
            support={
              institutionalSplit.hasInstitutionalCategory && institutionalSplit.repassesCount > 0
                ? `${pluralize(institutionalSplit.repassesCount, 'repasse institucional', 'repasses institucionais')} · ${pluralize(
                    institutionalSplit.fornecedoresCount,
                    'fornecedor',
                    'fornecedores'
                  )}`
                : 'Credores ativos no consolidado'
            }
          />
        </div>
      </div>

      {/* Faixa discreta: Pago no ano + datas das fontes (recolhidas por padrão) */}
      {(totalPagoAno > 0 || freshness.formattedLine) && (
        <div className="bg-white border border-slate-200 rounded-xl px-4 py-3 flex flex-col gap-2">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-2 text-xs">
            {totalPagoAno > 0 ? (
              <div className="flex flex-col gap-1 text-slate-700 tabular-nums">
                <div className="flex flex-wrap items-center gap-x-2 gap-y-1">
                  <CheckCircle2 className="w-4 h-4 text-teal-600 shrink-0" />
                  <span>
                    Pago no ano:{' '}
                    <strong className="font-semibold text-teal-800">{formatBRL(totalPagoAno)}</strong>
                  </span>
                  {countPagoAguardandoPp > 0 && (
                    <span className="text-violet-800">
                      · inclui {formatBRL(totalPagoAguardandoPp)} (
                      {pluralize(countPagoAguardandoPp, 'PP', 'PPs')}) aguardando confirmação da PP
                    </span>
                  )}
                </div>
                {institutionalSplit.hasInstitutionalCategory && displayedRepassesPago > 0 && (
                  <div className="pl-6 flex flex-wrap items-center gap-x-2 gap-y-0.5 text-xs text-slate-600">
                    <span>
                      Fornecedores{' '}
                      <strong className="font-semibold text-slate-800">
                        {formatBRL(displayedFornecedoresPago)}
                      </strong>
                    </span>
                    <span className="text-slate-300">·</span>
                    <span className="text-violet-800">
                      Repasses institucionais{' '}
                      <strong className="font-semibold text-violet-900">
                        {formatBRL(displayedRepassesPago)}
                      </strong>
                    </span>
                  </div>
                )}
              </div>
            ) : (
              <span className="text-slate-500">Resumo de atualização das fontes</span>
            )}

            {freshness.formattedLine && (
              <button
                type="button"
                onClick={() => setSourcesOpen((v) => !v)}
                aria-expanded={sourcesOpen}
                className="inline-flex items-center gap-1.5 text-xs font-medium text-slate-600 hover:text-slate-900 transition-colors cursor-pointer shrink-0 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600/40 rounded-md px-1.5 py-0.5"
              >
                <CalendarClock className="w-3.5 h-3.5 text-slate-500" />
                <span>Datas das fontes</span>
                {freshness.hasStaleSource && <Badge tone="amber">Desatualizado</Badge>}
                {sourcesOpen ? (
                  <ChevronUp className="w-3.5 h-3.5 text-slate-400" />
                ) : (
                  <ChevronDown className="w-3.5 h-3.5 text-slate-400" />
                )}
              </button>
            )}
          </div>

          {sourcesOpen && freshness.formattedLine && (
            <div className="pt-2 border-t border-slate-100 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
              <span>{freshness.formattedLine}</span>
              {freshness.hasStaleSource && (
                <span className="text-amber-800 font-medium">
                  Uma ou mais fontes possuem data anterior às demais.
                </span>
              )}
            </div>
          )}
        </div>
      )}

      {/* Aviso de PPs aguardando confirmação há mais de 15 dias / sem data */}
      {(ppncAntigasCount > 0 || ppncSemDataCount > 0) && (
        <InlineAlert tipo="aviso">
          <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-1.5">
            <span>
              {ppncAntigasCount > 0
                ? `${pluralize(
                    ppncAntigasCount,
                    'PP aguardando confirmação há mais de 15 dias',
                    'PPs aguardando confirmação há mais de 15 dias'
                  )} (${formatBRL(ppncAntigasValue)}): podem precisar de regularização no SIGEF.`
                : `${pluralize(
                    ppncSemDataCount,
                    'PP aguardando confirmação sem data de OB',
                    'PPs aguardando confirmação sem data de OB'
                  )} (${formatBRL(ppncSemDataValue)}).`}
            </span>
            {ppncAntigasCount > 0 && ppncSemDataCount > 0 && (
              <span className="text-xs font-medium text-amber-800 tabular-nums shrink-0">
                Sem data: {pluralize(ppncSemDataCount, 'PP', 'PPs')} ({formatBRL(ppncSemDataValue)})
              </span>
            )}
          </div>
        </InlineAlert>
      )}

      {/* Observações sobre os dados (recolhidas por padrão) */}
      {observationLines.length > 0 && (
        <CollapsibleInfo
          title="Observações sobre os dados"
          badgeCount={observationLines.length}
          summary="Clique para ver detalhes"
        >
          <div className="divide-y divide-slate-100">
            {observationLines.map((line) => (
              <div
                key={line.key}
                className="px-4 py-2.5 flex flex-col sm:flex-row sm:items-center justify-between gap-1 text-xs"
              >
                <span className="text-slate-700">{line.text}</span>
                {line.detail && (
                  <span className="text-xs text-slate-500 tabular-nums shrink-0">
                    {line.detail}
                  </span>
                )}
              </div>
            ))}
          </div>
        </CollapsibleInfo>
      )}
    </div>
  );
};
