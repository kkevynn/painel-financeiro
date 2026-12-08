/**
 * Índice colunar compacto de Ordens Bancárias para persistência no Google Drive.
 * Preserva 100% das OBs com número da OB, data exata, PP, valor em centavos,
 * fonte, CNPJ, favorecido e situação sem truncar para 200 linhas e sem perder datas.
 */

import { OrdemBancariaItem } from './ordemBancariaParser';

const MONTH_NAMES_PT = [
  'Janeiro',
  'Fevereiro',
  'Março',
  'Abril',
  'Maio',
  'Junho',
  'Julho',
  'Agosto',
  'Setembro',
  'Outubro',
  'Novembro',
  'Dezembro',
];

/**
 * Tupla compacta por linha de OB:
 * [ob, dataIso, pp, valorCents, fonteIdx, cnpjIdx, nameIdx, sitIdx]
 */
export type CompactObRowTuple = [
  string,
  string,
  string,
  number,
  number,
  number,
  number,
  number,
];

export interface CompactObIndexV1 {
  v: 1;
  fontes: string[];
  cnpjs: string[];
  names: string[];
  situacoes: string[];
  rows: CompactObRowTuple[];
}

function internString(value: string, list: string[], map: Map<string, number>): number {
  const clean = value || '';
  const existing = map.get(clean);
  if (existing !== undefined) return existing;
  const idx = list.length;
  list.push(clean);
  map.set(clean, idx);
  return idx;
}

function normalizeIsoDate(item: OrdemBancariaItem): string {
  if (item.dataIso && /^\d{4}-\d{2}-\d{2}$/.test(item.dataIso)) {
    return item.dataIso;
  }
  const ref = String(item.dataReferencia || '').trim();
  const br = ref.match(/^(\d{2})\/(\d{2})\/(\d{4})/);
  if (br) return `${br[3]}-${br[2]}-${br[1]}`;
  const iso = ref.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) return `${iso[1]}-${iso[2]}-${iso[3]}`;
  return '';
}

/**
 * Codifica toda a lista de Ordens Bancárias em índice colunar com dicionários
 * compartilhados de fonte, CNPJ, nome e situação.
 */
export function encodeCompactObIndex(items: OrdemBancariaItem[]): CompactObIndexV1 {
  const fontes: string[] = [];
  const cnpjs: string[] = [];
  const names: string[] = [];
  const situacoes: string[] = [];

  const fonteMap = new Map<string, number>();
  const cnpjMap = new Map<string, number>();
  const nameMap = new Map<string, number>();
  const sitMap = new Map<string, number>();

  const rows: CompactObRowTuple[] = [];
  const seen = new Set<string>();

  for (const item of items || []) {
    if (!item) continue;
    const ob = String(item.ob || '').trim().toUpperCase();
    const pp = String(item.pp || '').trim().toUpperCase();
    const dataIso = normalizeIsoDate(item);
    const valorCents = Math.round((Number(item.valor) || 0) * 100);
    const fonte = String(item.fonteRecurso || '').trim();
    const cnpj = String(item.favorecidoCnpj || '').trim();
    const name = String(item.favorecidoName || '').trim();
    const sit = String(item.situacao || '').trim().toUpperCase();

    if (!ob && !pp && valorCents === 0) continue;

    // Deduplica apenas linhas idênticas (mesma OB + mesma PP + mesmo valor + mesma data + mesma fonte)
    // Nunca descarta PPs distintas pertencentes à mesma OB!
    const dedupeKey = `${ob}|${pp}|${valorCents}|${dataIso}|${fonte}|${cnpj}`;
    if (seen.has(dedupeKey)) continue;
    seen.add(dedupeKey);

    rows.push([
      ob,
      dataIso,
      pp,
      valorCents,
      internString(fonte, fontes, fonteMap),
      internString(cnpj, cnpjs, cnpjMap),
      internString(name, names, nameMap),
      internString(sit, situacoes, sitMap),
    ]);
  }

  return {
    v: 1,
    fontes,
    cnpjs,
    names,
    situacoes,
    rows,
  };
}

/**
 * Reconstrói a lista completa de `OrdemBancariaItem` a partir do índice colunar.
 */
export function decodeCompactObIndex(index: CompactObIndexV1 | null | undefined): OrdemBancariaItem[] {
  if (!index || index.v !== 1 || !Array.isArray(index.rows)) return [];
  const fontes = Array.isArray(index.fontes) ? index.fontes : [];
  const cnpjs = Array.isArray(index.cnpjs) ? index.cnpjs : [];
  const names = Array.isArray(index.names) ? index.names : [];
  const situacoes = Array.isArray(index.situacoes) ? index.situacoes : [];

  const result: OrdemBancariaItem[] = new Array(index.rows.length);
  for (let i = 0; i < index.rows.length; i++) {
    const [ob, dataIso, pp, valorCents, fonteIdx, cnpjIdx, nameIdx, sitIdx] = index.rows[i];
    let mesAnoKey = '';
    let mesAnoLabel = 'Sem Data';
    let dataReferencia = '';

    if (dataIso && /^\d{4}-\d{2}-\d{2}$/.test(dataIso)) {
      const [y, m, d] = dataIso.split('-');
      const mIdx = Number(m) - 1;
      mesAnoKey = `${y}-${m}`;
      mesAnoLabel = mIdx >= 0 && mIdx < 12 ? `${MONTH_NAMES_PT[mIdx]}/${y}` : mesAnoKey;
      dataReferencia = `${d}/${m}/${y}`;
    }

    const cnpj = cnpjs[cnpjIdx] || '';
    const name = names[nameIdx] || '';
    const fonteRecurso = fontes[fonteIdx] || '';
    const situacao = situacoes[sitIdx] || '';

    result[i] = {
      id: `ob_idx_${i}_${ob || pp}`,
      ob: ob || '',
      dataReferencia,
      dataIso: dataIso || undefined,
      mesAnoKey,
      mesAnoLabel,
      valor: (Number(valorCents) || 0) / 100,
      situacao,
      pp: pp || '',
      fonteRecurso,
      favorecidoRaw: cnpj && name ? `${cnpj} ${name}` : name || cnpj,
      favorecidoCnpj: cnpj,
      favorecidoName: name,
    };
  }

  return result;
}

export function isValidCompactObIndex(value: unknown): value is CompactObIndexV1 {
  if (!value || typeof value !== 'object') return false;
  const v = value as any;
  return v.v === 1 && Array.isArray(v.rows) && Array.isArray(v.fontes);
}
