import React, { useMemo } from 'react';
import { ExternalLink } from 'lucide-react';
import { FileData } from '../types';
import { formatBRL } from '../utils/excelParser';
import { analyzeNlQueueAging } from '../utils/nlAgingService';
import { Badge, CollapsibleInfo, DATA_TABLE_CLASSES, formatCompactBRL } from './common/ui';

interface NlAgingCollapsibleCardProps {
  files: FileData[];
  onOpenCompanyAudit?: (supplier: { name: string; cnpj: string }) => void;
}

export const NlAgingCollapsibleCard: React.FC<NlAgingCollapsibleCardProps> = ({
  files,
  onOpenCompanyAudit,
}) => {
  const aging = useMemo(() => analyzeNlQueueAging(files), [files]);

  if (aging.totalQueueCount === 0) return null;

  const summaryText =
    aging.exerciciosAnterioresCount > 0
      ? `${aging.totalQueueCount.toLocaleString('pt-BR')} NLs · Exercícios anteriores: ${formatCompactBRL(aging.exerciciosAnterioresValor)}`
      : `${aging.totalQueueCount.toLocaleString('pt-BR')} NLs na fila`;

  return (
    <CollapsibleInfo
      title="Idade das liquidações na fila"
      badgeCount={aging.totalQueueCount}
      summary={summaryText}
    >
      <div className="p-4 space-y-5">
        {/* Tabela de faixas de idade separadas por Obedece e Não obedece */}
        <div className="space-y-2">
          <div className="flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
            <span className="font-medium text-slate-800">
              Distribuição por faixa de idade (Data Aceite ou ano da NL)
            </span>
            <span className="tabular-nums">
              Exercício {aging.referenceYear}:{' '}
              <strong className="text-slate-900">{formatBRL(aging.exercicioAtualValor)}</strong> (
              {aging.exercicioAtualCount}) · Anteriores:{' '}
              <strong className="text-amber-800">
                {formatBRL(aging.exerciciosAnterioresValor)}
              </strong>{' '}
              ({aging.exerciciosAnterioresCount})
            </span>
          </div>

          <div className="border border-slate-200 rounded-lg overflow-hidden">
            <div className={DATA_TABLE_CLASSES.container}>
              <table className={DATA_TABLE_CLASSES.table}>
                <thead className={DATA_TABLE_CLASSES.thead}>
                  <tr>
                    <th className={DATA_TABLE_CLASSES.th}>Faixa de idade</th>
                    <th className={`${DATA_TABLE_CLASSES.thRight} bg-sky-50/50 text-sky-800`}>
                      Obedece
                    </th>
                    <th className={`${DATA_TABLE_CLASSES.thRight} bg-amber-50/50 text-amber-800`}>
                      Não obedece
                    </th>
                    <th className={DATA_TABLE_CLASSES.thRight}>Total na fila</th>
                  </tr>
                </thead>
                <tbody className={DATA_TABLE_CLASSES.tbody}>
                  {aging.buckets.map((b) => (
                    <tr key={b.key} className={DATA_TABLE_CLASSES.tr}>
                      <td className={`${DATA_TABLE_CLASSES.td} font-medium text-slate-800`}>
                        {b.label}
                      </td>
                      <td className={`${DATA_TABLE_CLASSES.tdNum} text-sky-900`}>
                        <span className="font-medium">{formatBRL(b.obedeceValor)}</span>
                        <span className="text-xs text-slate-500 ml-1.5">
                          ({b.obedeceCount})
                        </span>
                      </td>
                      <td className={`${DATA_TABLE_CLASSES.tdNum} text-amber-900`}>
                        <span className="font-medium">{formatBRL(b.naoObedeceValor)}</span>
                        <span className="text-xs text-slate-500 ml-1.5">
                          ({b.naoObedeceCount})
                        </span>
                      </td>
                      <td className={`${DATA_TABLE_CLASSES.tdNum} font-semibold text-slate-900`}>
                        <span>{formatBRL(b.totalValor)}</span>
                        <span className="text-xs font-normal text-slate-500 ml-1.5">
                          ({b.totalCount})
                        </span>
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        </div>

        {/* Top 10 credores com NLs de exercícios anteriores */}
        {aging.topPriorYearCreditors.length > 0 && (
          <div className="space-y-2">
            <div className="flex items-center justify-between gap-2">
              <span className="text-xs font-medium text-slate-800">
                Top 10 credores com NLs de exercícios anteriores (anteriores a {aging.referenceYear})
              </span>
              <Badge tone="amber">{aging.exerciciosAnterioresCount} NLs</Badge>
            </div>

            <div className="border border-slate-200 rounded-lg overflow-hidden">
              <div className={DATA_TABLE_CLASSES.container}>
                <table className={DATA_TABLE_CLASSES.table}>
                  <thead className={DATA_TABLE_CLASSES.thead}>
                    <tr>
                      <th className={`${DATA_TABLE_CLASSES.th} w-10 text-center`}>#</th>
                      <th className={DATA_TABLE_CLASSES.th}>Fornecedor</th>
                      <th className={DATA_TABLE_CLASSES.th}>NL mais antiga</th>
                      <th className={DATA_TABLE_CLASSES.thRight}>Qtd. NLs</th>
                      <th className={DATA_TABLE_CLASSES.thRight}>Valor anterior</th>
                      {onOpenCompanyAudit && (
                        <th className={`${DATA_TABLE_CLASSES.th} text-center`}>Extrato</th>
                      )}
                    </tr>
                  </thead>
                  <tbody className={DATA_TABLE_CLASSES.tbody}>
                    {aging.topPriorYearCreditors.map((c, idx) => (
                      <tr key={c.key} className={DATA_TABLE_CLASSES.tr}>
                        <td className={`${DATA_TABLE_CLASSES.td} text-center text-xs text-slate-500 tabular-nums`}>
                          {idx + 1}
                        </td>
                        <td className={DATA_TABLE_CLASSES.td}>
                          <span className="font-medium text-slate-900 block truncate max-w-xs">
                            {c.fornecedor}
                          </span>
                          {c.cnpj && (
                            <span className="font-mono text-xs text-slate-500">{c.cnpj}</span>
                          )}
                        </td>
                        <td className={`${DATA_TABLE_CLASSES.td} font-mono text-xs text-slate-700`}>
                          {c.nlMaisAntiga} ({c.anoMaisAntigo})
                        </td>
                        <td className={`${DATA_TABLE_CLASSES.tdNum} text-slate-700`}>
                          {c.qtdNls}
                        </td>
                        <td className={`${DATA_TABLE_CLASSES.tdNum} font-semibold text-amber-900`}>
                          {formatBRL(c.valorTotal)}
                        </td>
                        {onOpenCompanyAudit && (
                          <td className={`${DATA_TABLE_CLASSES.td} text-center`}>
                            <button
                              type="button"
                              onClick={() =>
                                onOpenCompanyAudit({ name: c.fornecedor, cnpj: c.cnpj || '' })
                              }
                              className="inline-flex items-center gap-1 px-2 py-1 rounded-md border border-slate-200 bg-white hover:bg-slate-100 text-xs text-slate-700 cursor-pointer"
                            >
                              <ExternalLink className="w-3 h-3" />
                              <span>Abrir</span>
                            </button>
                          </td>
                        )}
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            </div>
          </div>
        )}
      </div>
    </CollapsibleInfo>
  );
};
