/**
 * Cruzamento silencioso entre Detalhamento de OBs/PPs (SIGEF) e Notas de Lançamento (NLs).
 *
 * Opera em segundo plano (sem tela de validação manual) para:
 * 1. Identificar NLs da fila (Obedece / Não Obedece) que já possuem OB/PP ativa ou confirmada.
 * 2. Enriquecer documentos de NL no Extrato do Fornecedor com a OB/PP correspondente
 *    e oferecer ponte PP/OB -> NL para resolução de Competência.
 *
 * Critérios de vínculo (apenas OBs não canceladas):
 * - Nível 1 (direto): número da NL explícito na aba "PPs" do Detalhamento de OBs/PPs.
 * - Nível 2 (forte): mesmo Processo SEI (>= 10 dígitos) + mesma NF (+ validação de CNPJ quando presente nos dois lados).
 */

import {
  normalizeNlCode,
  normalizeProcessoSei,
  parseNfList,
} from './documentNormalization';
import {
  normalizeObCode,
  normalizePpCode,
  ObDetalheSigefRecord,
  ObDetalheSigefStore,
  PpDetalheSigefRecord,
} from './obDetalheSigefService';

export type ObNlMatchSource = 'nl_direta' | 'sei_nf';

export interface ObNlCrossRefMatch {
  ob: string;
  pp: string;
  nl: string;
  situacaoOb: string;
  situacaoObTexto: string;
  dataSituacao: string;
  valorOb: number;
  valorPp: number;
  cnpjDigits: string;
  processoSei: string;
  nfs: string[];
  matchSource: ObNlMatchSource;
  emissaoTs: number;
}

export interface ObNlCrossRefIndex {
  byNl: Map<string, ObNlCrossRefMatch>;
  bySeiNf: Map<string, ObNlCrossRefMatch[]>;
  ppOrObToNl: Map<string, string>;
}

function isCanceledOb(situacao?: string | null): boolean {
  const s = String(situacao || '').trim().toUpperCase();
  return s === 'C' || s.startsWith('CANCEL');
}

function isConfirmedOb(situacao?: string | null): boolean {
  const s = String(situacao || '').trim().toUpperCase();
  return s === 'CB' || s === 'CM';
}

function normalizeSeiDigits(raw?: string | null): string {
  if (!raw) return '';
  const formatted = normalizeProcessoSei(raw) || String(raw);
  const digits = formatted.replace(/\D/g, '');
  return digits.length >= 10 ? digits : '';
}

function normalizeCnpjDigits(raw?: string | null): string {
  const digits = String(raw || '').replace(/\D/g, '');
  return digits.length === 14 || digits.length === 11 ? digits : '';
}

export function normalizeNfMatchToken(raw?: string | null): string {
  const s = String(raw || '').trim().toUpperCase();
  if (!s || s === '-' || s === 'N/I' || s === 'S/N') return '';
  const digits = s.replace(/\D/g, '');
  if (digits.length >= 2) {
    const trimmed = digits.replace(/^0+/, '');
    return trimmed || '0';
  }
  const compact = s.replace(/[^A-Z0-9]/g, '');
  return compact.length >= 2 ? compact : '';
}

function extractNfTokens(input?: string | string[] | null): string[] {
  if (!input) return [];
  const rawList = Array.isArray(input) ? input : parseNfList(input);
  const tokens = new Set<string>();
  for (const raw of rawList) {
    const t = normalizeNfMatchToken(raw);
    if (t) tokens.add(t);
  }
  return Array.from(tokens);
}

function compareMatchPriority(a: ObNlCrossRefMatch, b: ObNlCrossRefMatch): number {
  const aConf = isConfirmedOb(a.situacaoOb) ? 1 : 0;
  const bConf = isConfirmedOb(b.situacaoOb) ? 1 : 0;
  if (aConf !== bConf) return bConf - aConf;
  if (a.matchSource !== b.matchSource) {
    return a.matchSource === 'nl_direta' ? -1 : 1;
  }
  return (b.emissaoTs || 0) - (a.emissaoTs || 0);
}

/**
 * Constrói o índice silencioso OB/PP <-> NL a partir do Detalhamento de OBs/PPs do SIGEF.
 */
export function buildObNlCrossRefIndex(
  store: ObDetalheSigefStore | null | undefined
): ObNlCrossRefIndex {
  const byNl = new Map<string, ObNlCrossRefMatch>();
  const bySeiNf = new Map<string, ObNlCrossRefMatch[]>();
  const ppOrObToNl = new Map<string, string>();

  if (!store || (store.obs.length === 0 && store.pps.length === 0)) {
    return { byNl, bySeiNf, ppOrObToNl };
  }

  const obByCode = new Map<string, ObDetalheSigefRecord>();
  for (const ob of store.obs) {
    const code = normalizeObCode(ob.ob);
    if (code) obByCode.set(code, ob);
  }

  const ppsByOb = new Map<string, PpDetalheSigefRecord[]>();
  for (const pp of store.pps) {
    const obCode = normalizeObCode(pp.ob);
    if (!obCode) continue;
    const list = ppsByOb.get(obCode);
    if (list) list.push(pp);
    else ppsByOb.set(obCode, [pp]);
  }

  const addSeiNfEntry = (seiDigits: string, nfTokens: string[], match: ObNlCrossRefMatch) => {
    if (!seiDigits || nfTokens.length === 0) return;
    for (const nf of nfTokens) {
      const key = `${seiDigits}|${nf}`;
      const list = bySeiNf.get(key);
      if (list) {
        if (!list.some((x) => x.ob === match.ob && x.pp === match.pp)) {
          list.push(match);
        }
      } else {
        bySeiNf.set(key, [match]);
      }
    }
  };

  // 1. Indexa PPs da aba "PPs" (contém NL direta, CNPJ, Processo SEI, NFs e vínculo com OB)
  for (const pp of store.pps) {
    const obCode = normalizeObCode(pp.ob);
    const ppCode = normalizePpCode(pp.pp);
    const parentOb = obCode ? obByCode.get(obCode) : undefined;
    const effectiveSit = parentOb?.situacao || pp.situacao || '';
    const effectiveSitTexto = parentOb?.situacaoTexto || pp.situacaoTexto || '';

    const nlCode = normalizeNlCode(pp.nl);
    if (nlCode) {
      if (ppCode && !ppOrObToNl.has(ppCode)) ppOrObToNl.set(ppCode, nlCode);
      if (obCode && !ppOrObToNl.has(obCode)) ppOrObToNl.set(obCode, nlCode);
    }

    if (isCanceledOb(effectiveSit)) continue;

    const seiRaw = pp.processoSei || parentOb?.processoSei || '';
    const seiDigits = normalizeSeiDigits(seiRaw);
    const nfsList = parseNfList(pp.nfs || parentOb?.nfs || '');
    const nfTokens = extractNfTokens(nfsList);
    const cnpjDigits = normalizeCnpjDigits(pp.cnpj);

    const baseMatch: ObNlCrossRefMatch = {
      ob: obCode,
      pp: ppCode,
      nl: nlCode,
      situacaoOb: effectiveSit,
      situacaoObTexto: effectiveSitTexto,
      dataSituacao: parentOb?.dataSituacao || pp.dataReferencia || '',
      valorOb: parentOb?.valorTotal || pp.valor || 0,
      valorPp: pp.valor || 0,
      cnpjDigits,
      processoSei: seiRaw,
      nfs: nfsList,
      matchSource: nlCode ? 'nl_direta' : 'sei_nf',
      emissaoTs: Math.max(pp.emissaoTs || 0, parentOb?.emissaoTs || 0),
    };

    if (nlCode) {
      const prev = byNl.get(nlCode);
      if (!prev || compareMatchPriority(baseMatch, prev) < 0) {
        byNl.set(nlCode, { ...baseMatch, matchSource: 'nl_direta' });
      }
    }

    if (seiDigits && nfTokens.length > 0) {
      addSeiNfEntry(seiDigits, nfTokens, { ...baseMatch, matchSource: 'sei_nf' });
    }
  }

  // 2. Indexa também OBs da aba "OBs" (mesmo quando não houver aba "PPs" no arquivo)
  for (const ob of store.obs) {
    if (isCanceledOb(ob.situacao)) continue;
    const obCode = normalizeObCode(ob.ob);
    if (!obCode) continue;

    const seiDigits = normalizeSeiDigits(ob.processoSei);
    const nfsList = parseNfList(ob.nfs || '');
    const nfTokens = extractNfTokens(nfsList);
    if (!seiDigits || nfTokens.length === 0) continue;

    const childPps = ppsByOb.get(obCode) || [];
    const primaryPp =
      childPps.find((p) => (p.tipo || '').toLowerCase().includes('despesa')) || childPps[0];
    const cnpjDigits = normalizeCnpjDigits(primaryPp?.cnpj);

    const obMatch: ObNlCrossRefMatch = {
      ob: obCode,
      pp: primaryPp ? normalizePpCode(primaryPp.pp) : '',
      nl: primaryPp ? normalizeNlCode(primaryPp.nl) : '',
      situacaoOb: ob.situacao || '',
      situacaoObTexto: ob.situacaoTexto || '',
      dataSituacao: ob.dataSituacao || ob.dataReferencia || '',
      valorOb: ob.valorTotal || 0,
      valorPp: primaryPp?.valor || 0,
      cnpjDigits,
      processoSei: ob.processoSei || '',
      nfs: nfsList,
      matchSource: 'sei_nf',
      emissaoTs: ob.emissaoTs || 0,
    };

    addSeiNfEntry(seiDigits, nfTokens, obMatch);
  }

  return { byNl, bySeiNf, ppOrObToNl };
}

/**
 * Busca silenciosamente a OB/PP correspondente a uma NL (por NL direta ou Processo SEI + NF + CNPJ).
 */
export function findObForNl(
  index: ObNlCrossRefIndex | null | undefined,
  query: {
    nl?: string | null;
    processoSei?: string | null;
    nfs?: string | string[] | null;
    cnpj?: string | null;
  }
): ObNlCrossRefMatch | null {
  if (!index) return null;

  // Nível 1: NL direta na aba PPs
  const nlCode = normalizeNlCode(query.nl);
  if (nlCode) {
    const direct = index.byNl.get(nlCode);
    if (direct) return direct;
  }

  // Nível 2: Processo SEI + NF (+ guarda de CNPJ quando ambos informados)
  const seiDigits = normalizeSeiDigits(query.processoSei);
  if (!seiDigits) return null;

  const nfTokens = extractNfTokens(query.nfs);
  if (nfTokens.length === 0) return null;

  const queryCnpj = normalizeCnpjDigits(query.cnpj);
  const candidates: ObNlCrossRefMatch[] = [];

  for (const nf of nfTokens) {
    const bucket = index.bySeiNf.get(`${seiDigits}|${nf}`);
    if (!bucket) continue;
    for (const cand of bucket) {
      if (queryCnpj && cand.cnpjDigits && queryCnpj !== cand.cnpjDigits) {
        continue;
      }
      candidates.push(cand);
    }
  }

  if (candidates.length === 0) return null;
  candidates.sort(compareMatchPriority);
  return candidates[0];
}
