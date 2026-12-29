/**
 * Verificação de NLs na fila (Obedece / Não obedece) que já possuem PP/OB gerada.
 * Quando uma NL da fila já tem PP ou OB vinculada (por coluna explícita, conciliação
 * NL/PP ou publicação), ela sai da soma "Em andamento" para evitar contagem dupla e
 * aparece nas observações como "NL já com PP gerada (fila desatualizada)".
 */

import { FileData } from '../types';
import { OrdemBancariaItem } from './ordemBancariaParser';
import { classifySituacaoSigef } from './situacoesSigef';
import { linkOrdensBancariasToBasePps } from './obPpStatus';
import { selectAuthoritativeBasePps } from './sourceDateUtils';
import { conciliacaoNlPpService } from './conciliacaoNlPpService';
import { getObDetalheStore, ObDetalheSigefStore } from './obDetalheSigefService';
import { buildObNlCrossRefIndex, findObForNl } from './obNlCrossRefService';

export interface ConvertedNlLink {
  nlKey: string;
  ppNumber: string;
  obNumber: string;
  origin: 'base_pps' | 'ordem_bancaria' | 'conciliacao' | 'publicacao' | 'ob_detalhe';
}

export interface GeneratedPpNlIndex {
  byNlKey: Map<string, ConvertedNlLink>;
}

const NL_REGEX = /\b(20\d{2}NL\d{4,})\b/i;
const PP_REGEX = /\b(20\d{2}PP\d{4,})\b/i;
const OB_REGEX = /\b(20\d{2}OB\d{4,})\b/i;

export function normalizeNlKey(raw: unknown): string {
  if (raw === null || raw === undefined) return '';
  const s = String(raw).trim().toUpperCase();
  if (!s) return '';
  const m = s.match(NL_REGEX);
  if (m) return m[1];
  return '';
}

function extractToken(row: Record<string, any>, regex: RegExp, marker?: 'NL' | 'PP' | 'OB'): string {
  const markerLower = marker ? marker.toLowerCase() : '';
  for (const key in row) {
    const v = row[key];
    if (v === null || v === undefined) continue;
    if (typeof v === 'string') {
      if (v.length < 10) continue;
      if (marker && v.indexOf(marker) === -1 && v.indexOf(markerLower) === -1) continue;
      const m = v.match(regex);
      if (m) return m[1].toUpperCase();
    } else if (!marker) {
      const m = String(v).match(regex);
      if (m) return m[1].toUpperCase();
    }
  }
  return '';
}

/**
 * Constrói índice de todas as NLs que já geraram PP/OB ativa (não encerrada).
 */
export function buildGeneratedPpNlIndex(
  files: FileData[],
  ordensBancariasList?: OrdemBancariaItem[] | null,
  obDetalheStoreOverride?: ObDetalheSigefStore | null
): GeneratedPpNlIndex {
  const byNlKey = new Map<string, ConvertedNlLink>();

  const register = (nlRaw: unknown, ppRaw: unknown, obRaw: unknown, origin: ConvertedNlLink['origin']) => {
    const nlKey = normalizeNlKey(nlRaw);
    if (!nlKey) return;
    const ppNumber = String(ppRaw || '').trim().toUpperCase();
    const obNumber = String(obRaw || '').trim().toUpperCase();
    if (!ppNumber && !obNumber) return;
    if (!byNlKey.has(nlKey)) {
      byNlKey.set(nlKey, { nlKey, ppNumber, obNumber, origin });
    }
  };

  // 1) Base de PPs mais recente (apenas PPs não encerradas)
  const { latestFile } = selectAuthoritativeBasePps(files || []);
  if (latestFile && Array.isArray(latestFile.rows)) {
    for (const row of latestFile.rows) {
      const sitRaw = latestFile.detectedSituacaoCol ? row[latestFile.detectedSituacaoCol] : '';
      const cls = classifySituacaoSigef(sitRaw, 'PP');
      if (cls.isEncerrada) continue;
      const nlKey = extractToken(row, NL_REGEX, 'NL');
      if (!nlKey) continue;
      const ppNum =
        (latestFile.detectedPpCol && String(row[latestFile.detectedPpCol] || '').trim().toUpperCase()) ||
        extractToken(row, PP_REGEX, 'PP');
      const obNum =
        (latestFile.detectedObCol && String(row[latestFile.detectedObCol] || '').trim().toUpperCase()) ||
        extractToken(row, OB_REGEX, 'OB');
      register(nlKey, ppNum, obNum, 'base_pps');
    }
  }

  // 2) Planilhas de publicação que já registram NL + PP/OB na mesma linha
  for (const file of files || []) {
    if (file.stage !== 'publicacao' || !Array.isArray(file.rows)) continue;
    for (const row of file.rows) {
      const nlKey = extractToken(row, NL_REGEX, 'NL');
      if (!nlKey) continue;
      const ppNum = extractToken(row, PP_REGEX, 'PP');
      const obNum = extractToken(row, OB_REGEX, 'OB');
      if (ppNum || obNum) {
        register(nlKey, ppNum, obNum, 'publicacao');
      }
    }
  }

  // 3) Relatório de Ordens Bancárias (caso traga referência de NL) — usa situação real da PP na Base de PPs
  if (Array.isArray(ordensBancariasList) && ordensBancariasList.length > 0) {
    const linkedObs = linkOrdensBancariasToBasePps(ordensBancariasList, files || []);
    for (const ob of linkedObs.items) {
      if (linkedObs.hasBasePps) {
        if (
          ob.grupoSituacaoPp === 'encerrada' ||
          ob.grupoSituacaoPp === 'desconhecida' ||
          ob.grupoSituacaoPp === 'problema_banco'
        ) {
          continue;
        }
      } else {
        const cls = classifySituacaoSigef(ob.situacao, 'OB');
        if (cls.isEncerrada) continue;
      }
      const nlKey = normalizeNlKey((ob as any).nl || ob.favorecidoRaw);
      if (nlKey) {
        register(nlKey, ob.pp, ob.ob, 'ordem_bancaria');
      }
    }
  }

  // 4) Detalhamento de OBs/PPs do SIGEF (cruzamento silencioso por NL direta ou Processo SEI + NF + CNPJ)
  try {
    const obDetalheStore = obDetalheStoreOverride ?? getObDetalheStore();
    if (obDetalheStore && (obDetalheStore.obs.length > 0 || obDetalheStore.pps.length > 0)) {
      const crossRef = buildObNlCrossRefIndex(obDetalheStore);

      // 4a. NLs explícitas na aba PPs (de OBs não canceladas)
      for (const [nlKey, match] of crossRef.byNl.entries()) {
        register(nlKey, match.pp, match.ob, 'ob_detalhe');
      }

      // 4b. NLs da fila (Obedece / Não Obedece) casadas por Processo SEI + NF (+ CNPJ)
      if (crossRef.bySeiNf.size > 0) {
        for (const file of files || []) {
          if (file.stage !== 'obedece' && file.stage !== 'nao_obedece') continue;
          if (!Array.isArray(file.rows)) continue;
          const procCol = file.detectedProcessoCol;
          const nfCol = file.detectedNfCol;
          const cnpjCol = file.detectedCnpjCol;
          const favCol = file.detectedFavorecidoCol;
          const numCol = file.detectedNumeroCol || file.detectedPpCol;
          if (!procCol || !nfCol) continue;

          for (const row of file.rows) {
            const nlKey =
              normalizeNlKey(numCol ? row[numCol] : '') || extractToken(row, NL_REGEX, 'NL');
            if (!nlKey || byNlKey.has(nlKey)) continue;
            const processoSei = String(row[procCol] ?? '').trim();
            const nfs = String(row[nfCol] ?? '').trim();
            if (!processoSei || !nfs) continue;
            const cnpjRaw = String((cnpjCol ? row[cnpjCol] : '') || (favCol ? row[favCol] : '') || '');
            const match = findObForNl(crossRef, {
              nl: nlKey,
              processoSei,
              nfs,
              cnpj: cnpjRaw,
            });
            if (match && (match.pp || match.ob)) {
              register(nlKey, match.pp, match.ob, 'ob_detalhe');
            }
          }
        }
      }
    }
  } catch {
    // Ambiente sem IndexedDB/storage
  }

  // 5) Vínculos de conciliação NL -> PP previamente salvos no estado
  try {
    const vinculos = conciliacaoNlPpService.getConciliacoes?.() || [];
    for (const v of vinculos) {
      if (v && v.statusValidacao === 'confirmado' && v.nlNumero && (v.ppNumero || v.obNumero)) {
        register(v.nlNumero, v.ppNumero, v.obNumero, 'conciliacao');
      }
    }
  } catch {
    // Ambiente de teste sem localStorage
  }

  return { byNlKey };
}

/**
 * Verifica se uma NL de Obedece / Não obedece já possui PP/OB gerada.
 */
export function checkNlAlreadyConvertedToPp(
  nlRaw: unknown,
  index?: GeneratedPpNlIndex | null
): ConvertedNlLink | null {
  if (!index || index.byNlKey.size === 0) return null;
  const nlKey = normalizeNlKey(nlRaw);
  if (!nlKey) return null;
  return index.byNlKey.get(nlKey) || null;
}
