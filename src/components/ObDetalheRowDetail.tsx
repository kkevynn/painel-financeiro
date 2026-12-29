import React, { useMemo, useState } from 'react';
import { ChevronDown, ChevronRight } from 'lucide-react';
import { formatBRL } from '../utils/excelParser';
import {
  isRetencaoOuRepassePp,
  isVigenciaExpired,
  ObDetalheSigefRecord,
  PpDetalheSigefRecord,
} from '../utils/obDetalheSigefService';
import {
  AutoBestNameDictionary,
  resolveOfficialSupplierDisplayName,
} from '../utils/supplierAliasService';

interface ObDetalheRowDetailProps {
  record: ObDetalheSigefRecord;
  linkedPps: PpDetalheSigefRecord[];
  batchFileName?: string;
  autoBestNameDict: AutoBestNameDictionary;
  manualAliases: Record<string, string>;
}

interface DetailField {
  label: string;
  value: string;
  mono?: boolean;
  fullWidth?: boolean;
  tone?: 'danger' | 'warn';
}

export const ObDetalheRowDetail: React.FC<ObDetalheRowDetailProps> = ({
  record,
  linkedPps,
  batchFileName,
  autoBestNameDict,
  manualAliases,
}) => {
  const [showRetencoes, setShowRetencoes] = useState(false);

  const { mainPps, retentionPps, retentionTotal } = useMemo(() => {
    const main: PpDetalheSigefRecord[] = [];
    const ret: PpDetalheSigefRecord[] = [];
    let retSum = 0;

    for (const pp of linkedPps) {
      if (isRetencaoOuRepassePp(pp.tipo)) {
        ret.push(pp);
        retSum += Number(pp.valor) || 0;
      } else {
        main.push(pp);
      }
    }

    return {
      mainPps: main,
      retentionPps: ret,
      retentionTotal: Math.round(retSum * 100) / 100,
    };
  }, [linkedPps]);

  const fields = useMemo<DetailField[]>(() => {
    const list: DetailField[] = [];
    if (record.nfs) list.push({ label: 'NFs', value: record.nfs, mono: true });
    if (record.contrato) list.push({ label: 'Contrato', value: record.contrato, mono: true });
    if (record.arp) list.push({ label: 'ARP', value: record.arp, mono: true });
    if (record.vigenciaAte) {
      const vencida = isVigenciaExpired(record.vigenciaAte);
      list.push({
        label: 'Vigência até',
        value: vencida ? `${record.vigenciaAte} (vencida)` : record.vigenciaAte,
        tone: vencida ? 'warn' : undefined,
      });
    }
    if (record.unidadeGestora) {
      list.push({ label: 'Unidade gestora', value: record.unidadeGestora });
    }
    if (batchFileName) {
      list.push({ label: 'Lote de origem', value: batchFileName });
    }
    if (record.dataLancamento) {
      list.push({ label: 'Data lançamento', value: record.dataLancamento });
    }
    if (record.dataSituacao) {
      list.push({ label: 'Data da situação', value: record.dataSituacao });
    }
    if (record.recursosFederais) {
      list.push({ label: 'Recursos federais', value: record.recursosFederais });
    }
    if (record.emissaoRelatorio) {
      list.push({ label: 'Emissão do relatório', value: record.emissaoRelatorio });
    }
    if (record.descricao) {
      list.push({ label: 'Descrição completa', value: record.descricao, fullWidth: true });
    }
    if (record.motivoCancelamento) {
      list.push({
        label: 'Motivo do cancelamento',
        value: record.motivoCancelamento,
        fullWidth: true,
        tone: 'danger',
      });
    }
    return list;
  }, [record, batchFileName]);

  const resolvePpName = (pp: PpDetalheSigefRecord): string => {
    if (!pp.favorecido && !pp.cnpj) return '—';
    const resolved = resolveOfficialSupplierDisplayName(
      pp.favorecido,
      pp.cnpj,
      autoBestNameDict,
      manualAliases
    );
    return resolved.displayName || pp.favorecido || pp.cnpj || '—';
  };

  const renderPpRow = (pp: PpDetalheSigefRecord) => {
    const favName = resolvePpName(pp);
    const nlNeParts = [pp.nl, pp.ne].filter(Boolean);
    return (
      <tr key={pp.key} className="bg-white hover:bg-slate-50/70">
        <td className="px-3 py-2 align-top whitespace-nowrap">
          <div className="font-mono text-xs font-medium text-slate-900">{pp.pp || '—'}</div>
          {pp.tipo && <div className="text-xs text-slate-500">{pp.tipo}</div>}
        </td>
        <td className="px-3 py-2 align-top min-w-[200px]">
          <div className="text-xs font-medium text-slate-800">{favName}</div>
          {pp.cnpj && (
            <div className="font-mono text-xs text-slate-500 mt-0.5">{pp.cnpj}</div>
          )}
        </td>
        <td className="px-3 py-2 align-top whitespace-nowrap">
          {nlNeParts.length > 0 ? (
            <div className="space-y-0.5 font-mono text-xs text-slate-700">
              {pp.nl && <div>{pp.nl}</div>}
              {pp.ne && <div className="text-slate-500">{pp.ne}</div>}
            </div>
          ) : (
            <span className="text-xs text-slate-400">—</span>
          )}
        </td>
        <td className="px-3 py-2 align-top font-mono text-xs text-slate-700 whitespace-nowrap">
          {pp.fonteRecurso || '—'}
        </td>
        <td className="px-3 py-2 align-top text-right text-xs font-semibold text-slate-900 tabular-nums whitespace-nowrap">
          {formatBRL(pp.valor)}
        </td>
      </tr>
    );
  };

  return (
    <div className="bg-slate-50/80 px-5 py-4 border-t border-slate-200/80 space-y-4">
      {/* Grade 2 colunas label/valor com todos os campos extras */}
      {fields.length > 0 && (
        <dl className="grid grid-cols-1 md:grid-cols-2 gap-x-8 gap-y-2.5 text-xs">
          {fields.map((f) => (
            <div
              key={f.label}
              className={`flex flex-col sm:flex-row sm:items-baseline gap-1 sm:gap-2 ${
                f.fullWidth ? 'md:col-span-2' : ''
              }`}
            >
              <dt className="text-slate-500 font-medium shrink-0 sm:w-36">{f.label}</dt>
              <dd
                className={`min-w-0 break-words ${
                  f.mono ? 'font-mono text-slate-800' : 'text-slate-800'
                } ${
                  f.tone === 'danger'
                    ? 'text-rose-700 font-medium'
                    : f.tone === 'warn'
                    ? 'text-amber-800 font-medium'
                    : ''
                }`}
              >
                {f.value}
              </dd>
            </div>
          ))}
        </dl>
      )}

      {/* Tabela de PPs vinculadas */}
      {linkedPps.length > 0 && (
        <div className="space-y-2">
          <div className="text-xs font-semibold text-slate-700">
            PPs vinculadas ({linkedPps.length.toLocaleString('pt-BR')})
          </div>
          <div className="overflow-x-auto rounded-lg border border-slate-200 bg-white">
            <table className="w-full text-left border-collapse text-xs">
              <thead className="bg-slate-50 border-b border-slate-200">
                <tr>
                  <th className="px-3 py-2 font-semibold text-slate-600 whitespace-nowrap">PP</th>
                  <th className="px-3 py-2 font-semibold text-slate-600">Favorecido</th>
                  <th className="px-3 py-2 font-semibold text-slate-600 whitespace-nowrap">NL e NE</th>
                  <th className="px-3 py-2 font-semibold text-slate-600 whitespace-nowrap">Fonte</th>
                  <th className="px-3 py-2 font-semibold text-slate-600 text-right whitespace-nowrap">Valor</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-100">
                {mainPps.map(renderPpRow)}

                {retentionPps.length > 0 && (
                  <tr className="bg-slate-50/70">
                    <td colSpan={5} className="p-0">
                      <button
                        type="button"
                        onClick={() => setShowRetencoes((prev) => !prev)}
                        aria-expanded={showRetencoes}
                        className="w-full px-3 py-2 flex items-center justify-between gap-2 text-left text-xs font-medium text-slate-700 hover:bg-slate-100/80 transition-colors cursor-pointer"
                      >
                        <span className="inline-flex items-center gap-1.5">
                          {showRetencoes ? (
                            <ChevronDown className="w-3.5 h-3.5 text-slate-500" />
                          ) : (
                            <ChevronRight className="w-3.5 h-3.5 text-slate-500" />
                          )}
                          <span>
                            Retenções e repasses:{' '}
                            {retentionPps.length.toLocaleString('pt-BR')}{' '}
                            {retentionPps.length === 1 ? 'PP' : 'PPs'}, {formatBRL(retentionTotal)}
                          </span>
                        </span>
                        <span className="text-slate-500">
                          {showRetencoes ? 'Ocultar' : 'Detalhar'}
                        </span>
                      </button>
                    </td>
                  </tr>
                )}

                {showRetencoes && retentionPps.map(renderPpRow)}
              </tbody>
            </table>
          </div>
        </div>
      )}
    </div>
  );
};
