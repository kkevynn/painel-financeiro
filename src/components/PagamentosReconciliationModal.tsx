import React from 'react';
import { X, AlertCircle } from 'lucide-react';
import { formatBRL } from '../utils/excelParser';
import { PagamentosPainelReconciliation } from '../utils/pendenciasService';
import { Badge, DATA_TABLE_CLASSES, EmptyState, UiButton } from './common/ui';

interface PagamentosReconciliationModalProps {
  isOpen: boolean;
  onClose: () => void;
  reconciliation: PagamentosPainelReconciliation;
}

export const PagamentosReconciliationModal: React.FC<PagamentosReconciliationModalProps> = ({
  isOpen,
  onClose,
  reconciliation,
}) => {
  if (!isOpen) return null;

  const missing = reconciliation.paidPpsWithoutObReport;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/50 backdrop-blur-[1px]"
      onClick={onClose}
    >
      <div
        className="bg-white rounded-xl shadow-2xl border border-slate-200 w-full max-w-4xl max-h-[85vh] flex flex-col overflow-hidden"
        onClick={(e) => e.stopPropagation()}
        role="dialog"
        aria-modal="true"
        aria-label="Diferença entre Pagamentos por Fonte e Painel"
      >
        <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between gap-3">
          <div>
            <div className="flex items-center gap-2">
              <h3 className="text-base font-semibold text-slate-900">
                PPs pagas na Base de PPs ausentes no relatório de OB
              </h3>
              <Badge tone="amber">{missing.length}</Badge>
            </div>
            <p className="text-xs text-slate-500 mt-0.5 tabular-nums">
              Painel (Base de PPs paga): {formatBRL(reconciliation.painelPagoAnoTotal)} · Relatório
              de OB (pago): {formatBRL(reconciliation.obReportPagoTotal)} · Diferença:{' '}
              <strong className="text-slate-800">
                {formatBRL(reconciliation.diferencaPainelMenosOb)}
              </strong>
            </p>
          </div>

          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-lg border border-slate-200 text-slate-500 hover:text-slate-900 hover:bg-slate-50 cursor-pointer"
            aria-label="Fechar"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        <div className="flex-1 overflow-y-auto p-4">
          {missing.length === 0 ? (
            <EmptyState
              icon={<AlertCircle className="w-6 h-6" />}
              title="Nenhuma PP paga sem correspondência no relatório de OB"
              description="Todas as PPs pagas da Base de PPs aparecem no relatório de Ordens Bancárias carregado."
              className="border-0 shadow-none"
            />
          ) : (
            <div className="border border-slate-200 rounded-lg overflow-hidden">
              <div className={DATA_TABLE_CLASSES.container}>
                <table className={DATA_TABLE_CLASSES.table}>
                  <thead className={DATA_TABLE_CLASSES.thead}>
                    <tr>
                      <th className={DATA_TABLE_CLASSES.th}>PP</th>
                      <th className={DATA_TABLE_CLASSES.th}>OB (na Base)</th>
                      <th className={DATA_TABLE_CLASSES.th}>Situação</th>
                      <th className={DATA_TABLE_CLASSES.th}>Fornecedor</th>
                      <th className={DATA_TABLE_CLASSES.th}>CNPJ</th>
                      <th className={DATA_TABLE_CLASSES.thRight}>Valor (R$)</th>
                    </tr>
                  </thead>
                  <tbody className={DATA_TABLE_CLASSES.tbody}>
                    {missing.slice(0, 200).map((it) => (
                      <tr key={it.pp} className={DATA_TABLE_CLASSES.tr}>
                        <td className={`${DATA_TABLE_CLASSES.td} font-mono text-xs font-semibold text-slate-900`}>
                          {it.pp}
                        </td>
                        <td className={`${DATA_TABLE_CLASSES.td} font-mono text-xs text-slate-600`}>
                          {it.ob || 'Sem OB'}
                        </td>
                        <td className={DATA_TABLE_CLASSES.td}>
                          <Badge tone={it.situacao === 'PPNC' || it.situacao === 'CBNC' ? 'violet' : 'teal'}>
                            {it.situacao}
                          </Badge>
                        </td>
                        <td className={`${DATA_TABLE_CLASSES.td} text-slate-800 max-w-xs truncate`}>
                          {it.fornecedor}
                        </td>
                        <td className={`${DATA_TABLE_CLASSES.td} font-mono text-xs text-slate-500`}>
                          {it.cnpj || 'N/I'}
                        </td>
                        <td className={`${DATA_TABLE_CLASSES.tdNum} font-semibold text-slate-900`}>
                          {formatBRL(it.valor)}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
              {missing.length > 200 && (
                <div className="px-4 py-2 text-xs text-slate-500 bg-slate-50 border-t border-slate-200">
                  Mostrando as 200 PPs de maior valor de {missing.length} encontradas.
                </div>
              )}
            </div>
          )}
        </div>

        <div className="px-5 py-3 bg-slate-50 border-t border-slate-200 flex items-center justify-between text-xs text-slate-600">
          <span>
            Mesma reconciliação exibida em Alertas → Pendências (Divergências OB × Base de PPs).
          </span>
          <UiButton variant="secondary" size="sm" onClick={onClose}>
            Fechar
          </UiButton>
        </div>
      </div>
    </div>
  );
};
