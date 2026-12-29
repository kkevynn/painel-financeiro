import React, { useState, useEffect, useMemo } from 'react';
import {
  Send,
  Trash2,
  FileSpreadsheet,
  FileText,
  Search,
  Building,
  DollarSign,
  Layers,
} from 'lucide-react';
import { loadXlsx, loadJsPdf } from '../../utils/lazyLibs';
import { paraPublicarService, ItemParaPublicar } from '../../utils/paraPublicarService';
import { formatBRL } from '../../utils/excelParser';
import { resolveCnpj } from '../../utils/appKnowledgeDirectory';
import { extractSigefSituacaoSigla } from '../../utils/sigefUtils';
import {
  PageHeader,
  KpiCard,
  SectionCard,
  DATA_TABLE_CLASSES,
  Badge,
  StatusDot,
  EmptyState,
  InlineAlert,
  UiButton,
  formatCompactBRL,
} from '../common/ui';

export const ParaPublicarView: React.FC = () => {
  const [items, setItems] = useState<ItemParaPublicar[]>(paraPublicarService.getItems());
  const [searchTerm, setSearchTerm] = useState('');
  const [filterSource, setFilterSource] = useState<string>('all');
  const [sortBy, setSortBy] = useState<'date' | 'value' | 'supplier' | 'doc'>('date');
  const [sortAsc, setSortAsc] = useState(false);
  const [confirmClear, setConfirmClear] = useState(false);

  useEffect(() => {
    const unsub = paraPublicarService.subscribe((newItems) => {
      setItems([...(newItems || paraPublicarService.getItems())]);
    });
    return () => unsub();
  }, []);

  const totalValue = useMemo(() => {
    return items.reduce((sum, item) => sum + (Number(item.value) || 0), 0);
  }, [items]);

  const uniqueSuppliersCount = useMemo(() => {
    const set = new Set(items.map((i) => i.cnpj || i.supplierName));
    return set.size;
  }, [items]);

  const sourceCounts = useMemo(() => {
    const map: Record<string, number> = {};
    for (const item of items) {
      const src = item.sourceLabel || item.sourceType || 'Outro';
      map[src] = (map[src] || 0) + 1;
    }
    return map;
  }, [items]);

  const filteredItems = useMemo(() => {
    return items
      .filter((item) => {
        if (filterSource !== 'all' && item.sourceType !== filterSource) return false;
        if (!searchTerm.trim()) return true;
        const q = searchTerm.toLowerCase();
        return (
          item.documentNumber.toLowerCase().includes(q) ||
          item.supplierName.toLowerCase().includes(q) ||
          (item.cnpj && item.cnpj.toLowerCase().includes(q)) ||
          (item.fonteRecurso && item.fonteRecurso.toLowerCase().includes(q))
        );
      })
      .sort((a, b) => {
        let cmp = 0;
        if (sortBy === 'value') {
          cmp = (a.value || 0) - (b.value || 0);
        } else if (sortBy === 'supplier') {
          cmp = a.supplierName.localeCompare(b.supplierName);
        } else if (sortBy === 'doc') {
          cmp = a.documentNumber.localeCompare(b.documentNumber);
        } else {
          // date
          cmp = (a.addedAt || 0) - (b.addedAt || 0);
        }
        return sortAsc ? cmp : -cmp;
      });
  }, [items, filterSource, searchTerm, sortBy, sortAsc]);

  const handleExportExcel = async () => {
    if (items.length === 0) return;

    const XLSX = await loadXlsx();
    const data = items.map((item, idx) => ({
      '#': idx + 1,
      'Número da Liquidação': item.documentNumber.startsWith('NL') ? item.documentNumber : `NL ${item.documentNumber}`,
      'Fornecedor / Razão Social': item.supplierName,
      'CNPJ / CPF': item.cnpj || resolveCnpj(item.supplierName, item.documentNumber) || '-',
      'Origem': item.sourceLabel || item.sourceType,
      'Fonte de Recurso': item.fonteRecurso || '-',
      'Valor (R$)': item.value,
      'Situação': extractSigefSituacaoSigla(item.status || 'LI'),
      'Data de Seleção': new Date(item.addedAt).toLocaleString('pt-BR'),
    }));

    const ws = XLSX.utils.json_to_sheet(data);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, 'Para Publicar');

    const fileName = `Para_Publicar_Liquidacoes_${new Date().toISOString().slice(0, 10)}.xlsx`;
    XLSX.writeFile(wb, fileName);
  };

  const handleExportPdf = async () => {
    if (items.length === 0) return;

    const { jsPDF, autoTable } = await loadJsPdf();
    const doc = new jsPDF({ orientation: 'landscape', unit: 'pt', format: 'a4' });
    const primaryColor: [number, number, number] = [6, 29, 21];

    // Header banner
    doc.setFillColor(...primaryColor);
    doc.rect(0, 0, 842, 60, 'F');

    doc.setTextColor(255, 255, 255);
    doc.setFontSize(16);
    doc.setFont('helvetica', 'bold');
    doc.text('RELAÇÃO DE LIQUIDAÇÕES PARA PUBLICAÇÃO (DOE)', 30, 36);

    doc.setFontSize(9);
    doc.setFont('helvetica', 'normal');
    doc.text(`Gerado em: ${new Date().toLocaleString('pt-BR')} | Total: ${items.length} itens | Valor: ${formatBRL(totalValue)}`, 500, 36);

    const rows = filteredItems.map((item, idx) => [
      String(idx + 1),
      item.documentNumber.startsWith('NL') ? item.documentNumber : `NL ${item.documentNumber}`,
      item.supplierName,
      item.cnpj || resolveCnpj(item.supplierName, item.documentNumber) || '-',
      item.sourceLabel || item.sourceType,
      item.fonteRecurso || '-',
      extractSigefSituacaoSigla(item.status || 'LI'),
      formatBRL(item.value),
    ]);

    autoTable(doc, {
      startY: 75,
      head: [['#', 'Nº LIQUIDAÇÃO', 'FORNECEDOR', 'CNPJ/CPF', 'ORIGEM', 'FONTE', 'SITUAÇÃO', 'VALOR (R$)']],
      body: rows,
      theme: 'grid',
      headStyles: {
        fillColor: primaryColor,
        textColor: [255, 255, 255],
        fontStyle: 'bold',
        fontSize: 9,
      },
      styles: {
        fontSize: 8,
        cellPadding: 4,
      },
      columnStyles: {
        0: { cellWidth: 24, halign: 'center' },
        1: { cellWidth: 85, fontStyle: 'bold' },
        2: { cellWidth: 235 },
        3: { cellWidth: 95 },
        4: { cellWidth: 100 },
        5: { cellWidth: 85, halign: 'center', fontStyle: 'bold' },
        6: { cellWidth: 50, halign: 'center', fontStyle: 'bold' },
        7: { cellWidth: 88, halign: 'right', fontStyle: 'bold' },
      },
      foot: [
        ['', '', 'TOTAL CONSOLIDADO', '', '', '', `${items.length} itens`, formatBRL(totalValue)],
      ],
      footStyles: {
        fillColor: [241, 245, 249],
        textColor: [15, 23, 42],
        fontStyle: 'bold',
        fontSize: 9,
      },
    });

    doc.save(`Para_Publicar_Liquidacoes_${new Date().toISOString().slice(0, 10)}.pdf`);
  };

  const handleClearAll = () => {
    paraPublicarService.clearAll();
    setConfirmClear(false);
  };

  return (
    <div className="space-y-6 animate-in fade-in-50 duration-200">
      <PageHeader
        title="Para Publicar"
        subtitle="Liquidações selecionadas para envio à publicação no Diário Oficial (DOE)."
        actions={
          <>
            <UiButton
              variant="secondary"
              size="sm"
              onClick={handleExportPdf}
              disabled={items.length === 0}
              title="Exportar relação em PDF"
            >
              <FileText className="w-4 h-4 text-rose-600" />
              <span>Exportar PDF</span>
            </UiButton>
            <UiButton
              variant="primary"
              size="sm"
              onClick={handleExportExcel}
              disabled={items.length === 0}
              title="Exportar relação em Excel"
            >
              <FileSpreadsheet className="w-4 h-4" />
              <span>Exportar Excel</span>
            </UiButton>
          </>
        }
        moreActions={
          items.length > 0
            ? [
                {
                  id: 'clear-queue',
                  label: 'Limpar fila de publicação',
                  description: 'Remove todas as liquidações selecionadas',
                  icon: <Trash2 className="w-4 h-4" />,
                  danger: true,
                  onClick: () => setConfirmClear(true),
                },
              ]
            : undefined
        }
      />

      {confirmClear && (
        <InlineAlert
          tipo="aviso"
          title="Confirmar limpeza da fila"
          action={
            <div className="flex items-center gap-2">
              <UiButton variant="secondary" size="sm" onClick={() => setConfirmClear(false)}>
                Cancelar
              </UiButton>
              <UiButton variant="danger" size="sm" onClick={handleClearAll}>
                Confirmar limpeza
              </UiButton>
            </div>
          }
        >
          Tem certeza que deseja remover todas as {items.length} liquidações da fila de publicação?
        </InlineAlert>
      )}

      {/* KPIs */}
      <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
        <KpiCard
          label="Liquidações na fila"
          value={items.length.toLocaleString('pt-BR')}
          support="Prontas para publicação"
          tone="emerald"
          icon={<Send className="w-4 h-4" />}
        />

        <KpiCard
          label="Valor total bruto"
          value={formatCompactBRL(totalValue, 100_000_000)}
          fullValue={formatBRL(totalValue)}
          support="Soma das NLs selecionadas"
          tone="teal"
          icon={<DollarSign className="w-4 h-4" />}
        />

        <KpiCard
          label="Fornecedores únicos"
          value={uniqueSuppliersCount.toLocaleString('pt-BR')}
          support="Empresas distintas"
          tone="sky"
          icon={<Building className="w-4 h-4" />}
        />

        <KpiCard
          label="Origem dos dados"
          value={Object.keys(sourceCounts).length.toLocaleString('pt-BR')}
          support={
            Object.keys(sourceCounts).length > 0 ? (
              <div className="flex items-center gap-1.5 flex-wrap mt-1">
                {Object.entries(sourceCounts).map(([src, count]) => (
                  <Badge key={src} tone="slate">
                    {src}: {count}
                  </Badge>
                ))}
              </div>
            ) : (
              'Nenhum item na fila'
            )
          }
          tone="slate"
          icon={<Layers className="w-4 h-4" />}
        />
      </div>

      {/* Tabela principal */}
      <SectionCard
        noPadding
        title="Liquidações selecionadas"
        subtitle={`${filteredItems.length} de ${items.length} itens exibidos`}
        actions={
          <div className="flex flex-wrap items-center gap-2">
            <div className="relative w-full sm:w-64">
              <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2 pointer-events-none" />
              <input
                type="text"
                value={searchTerm}
                onChange={(e) => setSearchTerm(e.target.value)}
                placeholder="Buscar por NL, fornecedor, CNPJ..."
                aria-label="Buscar liquidações na fila"
                className="w-full pl-9 pr-3 py-1.5 bg-white border border-slate-200 rounded-lg text-sm text-slate-800 placeholder:text-slate-400 focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600"
              />
            </div>

            <div className="flex items-center gap-1 bg-slate-100 p-1 rounded-lg">
              <button
                type="button"
                onClick={() => setFilterSource('all')}
                className={`px-2.5 py-1 rounded-md text-xs font-medium transition cursor-pointer ${
                  filterSource === 'all'
                    ? 'bg-white text-slate-900 shadow-2xs'
                    : 'text-slate-600 hover:text-slate-900'
                }`}
              >
                Todas ({items.length})
              </button>
              <button
                type="button"
                onClick={() => setFilterSource('obedece')}
                className={`px-2.5 py-1 rounded-md text-xs font-medium transition cursor-pointer ${
                  filterSource === 'obedece'
                    ? 'bg-white text-sky-800 shadow-2xs'
                    : 'text-slate-600 hover:text-sky-700'
                }`}
              >
                Obedece
              </button>
              <button
                type="button"
                onClick={() => setFilterSource('nao_obedece')}
                className={`px-2.5 py-1 rounded-md text-xs font-medium transition cursor-pointer ${
                  filterSource === 'nao_obedece'
                    ? 'bg-white text-amber-800 shadow-2xs'
                    : 'text-slate-600 hover:text-amber-700'
                }`}
              >
                Não Obedece
              </button>
            </div>
          </div>
        }
      >
        {filteredItems.length === 0 ? (
          <div className="p-6">
            <EmptyState
              icon={<Send className="w-6 h-6" />}
              title="Nenhuma liquidação selecionada para publicação"
              description='Para adicionar liquidações a esta fila, abra o "Extrato" de um fornecedor no Painel Geral e marque a opção "Publicar" na tabela.'
              className="border-0 shadow-none"
            />
          </div>
        ) : (
          <div className={DATA_TABLE_CLASSES.container}>
            <table className={DATA_TABLE_CLASSES.table}>
              <thead className={DATA_TABLE_CLASSES.thead}>
                <tr>
                  <th className={`${DATA_TABLE_CLASSES.th} text-center w-12`}>#</th>
                  <th className={`${DATA_TABLE_CLASSES.th} w-44`}>Nº liquidação</th>
                  <th className={`${DATA_TABLE_CLASSES.th} min-w-[240px]`}>Fornecedor</th>
                  <th className={`${DATA_TABLE_CLASSES.th} w-40`}>Origem</th>
                  <th className={`${DATA_TABLE_CLASSES.th} w-28 text-center`}>Fonte</th>
                  <th className={`${DATA_TABLE_CLASSES.thRight} w-40`}>Valor (R$)</th>
                  <th className={`${DATA_TABLE_CLASSES.th} text-center w-20`}>Ação</th>
                </tr>
              </thead>
              <tbody className={DATA_TABLE_CLASSES.tbody}>
                {filteredItems.map((item, idx) => (
                  <tr key={item.id} className={DATA_TABLE_CLASSES.tr}>
                    <td className={`${DATA_TABLE_CLASSES.td} text-center text-xs text-slate-500 tabular-nums`}>
                      {idx + 1}
                    </td>
                    <td className={`${DATA_TABLE_CLASSES.td} font-mono text-xs font-medium text-slate-900 whitespace-nowrap`}>
                      {item.documentNumber.startsWith('NL') ? item.documentNumber : `NL ${item.documentNumber}`}
                    </td>
                    <td className={DATA_TABLE_CLASSES.td}>
                      <div className="flex flex-col gap-0.5">
                        <span className="font-medium text-slate-900 text-sm">
                          {item.supplierName}
                        </span>
                        <span className="text-xs text-slate-500 font-mono">
                          CNPJ: {item.cnpj || resolveCnpj(item.supplierName, item.documentNumber) || 'Não informado'}
                        </span>
                      </div>
                    </td>
                    <td className={DATA_TABLE_CLASSES.td}>
                      <StatusDot
                        tone={item.sourceType === 'nao_obedece' ? 'amber' : 'sky'}
                        label={item.sourceLabel || item.sourceType}
                      />
                    </td>
                    <td className={`${DATA_TABLE_CLASSES.td} text-center font-mono text-xs text-slate-700 whitespace-nowrap`}>
                      {item.fonteRecurso || '—'}
                    </td>
                    <td className={`${DATA_TABLE_CLASSES.tdNum} font-medium text-slate-900`}>
                      {formatBRL(item.value)}
                    </td>
                    <td className={`${DATA_TABLE_CLASSES.td} text-center`}>
                      <button
                        type="button"
                        onClick={() => paraPublicarService.removeItem(item.id)}
                        aria-label={`Remover ${item.documentNumber} da fila`}
                        className="p-1.5 text-slate-500 hover:text-rose-700 hover:bg-rose-50 rounded-lg transition cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600/40"
                        title="Remover da fila"
                      >
                        <Trash2 className="w-4 h-4" />
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
              <tfoot className={DATA_TABLE_CLASSES.tfoot}>
                <tr>
                  <td colSpan={5} className="px-4 py-3 text-right text-xs font-semibold text-slate-700">
                    Total consolidado ({filteredItems.length} itens):
                  </td>
                  <td className="px-4 py-3 text-right font-mono text-sm font-semibold text-emerald-800 tabular-nums whitespace-nowrap">
                    {formatBRL(
                      filteredItems.reduce((sum, item) => sum + (Number(item.value) || 0), 0)
                    )}
                  </td>
                  <td />
                </tr>
              </tfoot>
            </table>
          </div>
        )}
      </SectionCard>
    </div>
  );
};
