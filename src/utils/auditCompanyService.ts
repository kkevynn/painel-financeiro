import {
  FileData,
  CompanyAuditSummary,
  AuditRowItem,
  ConsolidatedSupplier,
  QuebraOrdemItem,
} from '../types';
import {
  parseCurrencyValue,
  parseFavorecidoField,
  formatBRL,
  isSituacaoAO,
  isSituacaoEnviadaBanco,
  evaluatePPProntaAO,
  isTotalizadorRow,
  isSituacaoConclusivaPagamento,
  resolveEffectiveFavorecidoCol,
} from './excelParser';
import {
  classifySituacaoSigef,
  contaComoPago,
  evaluatePPInProgress,
  getSituacaoSigefLabel,
  isAoValida,
  LABEL_OB_AO,
  LABEL_OB_AO_UPPER,
  PPNC_ALERTA_DIAS,
} from './situacoesSigef';
import {
  buildBasePpsStatusIndex,
  computeObAgeDays,
} from './obPpStatus';
import {
  selectAuthoritativeBasePps,
  isManualPpsXlsx,
} from './sourceDateUtils';
import {
  buildGeneratedPpNlIndex,
  checkNlAlreadyConvertedToPp,
} from './nlQueueDedupe';
import { loadXlsx, loadJsPdf } from './lazyLibs';
import {
  parseDateToMonthInfo,
  OrdemBancariaItem,
  loadOrdensBancariasFromStorage,
  isObFileName,
  isValidFonteRecursoCode,
  findFonteRecursoInRow,
} from './ordemBancariaParser';
import { extractSigefSituacaoSigla, extractFullFonteRecurso } from './sigefUtils';
import {
  extractRealNlFromRow,
  isValidNL,
  resolveCnpj,
} from './appKnowledgeDirectory';
import { normalizeCpfCnpj, formatCpfCnpj } from './documentNormalization';

/**
 * Normalizes string for fuzzy / robust matching
 */
function normalizeText(text: string): string {
  if (!text) return '';
  return text
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Normalizes document number to clean NL identifier without row numbers or prefix repetition
 */
export function formatCleanNL(doc: string | undefined): string {
  if (!doc) return 'NL Pendente';
  const clean = String(doc).trim();
  if (/^linha\s*\d+$/i.test(clean) || /^#?\d{1,4}$/.test(clean)) return 'NL Pendente';
  if (/\b\d{4}NL\d+\b/i.test(clean)) {
    const match = clean.match(/\b\d{4}NL\d+\b/i);
    return match ? match[0].toUpperCase() : clean.toUpperCase();
  }
  if (/\b\d+NL\d+\b/i.test(clean)) {
    const match = clean.match(/\b\d+NL\d+\b/i);
    return match ? match[0].toUpperCase() : clean.toUpperCase();
  }
  if (/^nl\s*[:#]?\s*([A-Z0-9]+)/i.test(clean)) {
    const match = clean.match(/^nl\s*[:#]?\s*([A-Z0-9]+)/i);
    return match ? `NL ${match[1].toUpperCase()}` : clean.toUpperCase();
  }
  return clean;
}

/**
 * Normalizes an OB identifier for deduplication across Base de PPs and OBs - sigef - Principal
 */
function normalizeObKey(raw?: string): string {
  if (!raw) return '';
  const upper = String(raw).trim().toUpperCase();
  const explicitMatch = upper.match(/\b\d{4}OB\d+\b/);
  if (explicitMatch) return explicitMatch[0];
  const obPrefix = upper.match(/\bOB\s*[:#\-]?\s*([A-Z0-9]+)\b/);
  if (obPrefix && obPrefix[1]) {
    const cleaned = obPrefix[1].replace(/[^A-Z0-9]/g, '');
    return cleaned.includes('OB') ? cleaned : `OB${cleaned}`;
  }
  const cleaned = upper.replace(/[\s\.\-\/]/g, '');
  return cleaned.includes('OB') ? cleaned : '';
}

/**
 * Formats a raw spreadsheet date cell (Excel serial number, ISO string, or DD/MM/YYYY) into a clean display string
 */
function formatDateCell(raw: any): string {
  if (raw === null || raw === undefined || raw === '') return '';
  if (raw instanceof Date && !isNaN(raw.getTime())) {
    const isUtcMidnight =
      raw.getUTCHours() === 0 && raw.getUTCMinutes() === 0 && raw.getUTCSeconds() === 0;
    const dd = String(isUtcMidnight ? raw.getUTCDate() : raw.getDate()).padStart(2, '0');
    const mm = String((isUtcMidnight ? raw.getUTCMonth() : raw.getMonth()) + 1).padStart(2, '0');
    const yyyy = isUtcMidnight ? raw.getUTCFullYear() : raw.getFullYear();
    return `${dd}/${mm}/${yyyy}`;
  }
  const numSerial =
    typeof raw === 'number'
      ? raw
      : typeof raw === 'string' && /^\d{5}(\.\d+)?$/.test(raw.trim())
      ? parseFloat(raw.trim())
      : NaN;
  if (!isNaN(numSerial) && numSerial > 30000 && numSerial < 70000) {
    // Excel serial date
    const utcDays = Math.floor(numSerial - 25569 + 1e-6);
    const dt = new Date(utcDays * 86400 * 1000);
    if (!isNaN(dt.getTime())) {
      const dd = String(dt.getUTCDate()).padStart(2, '0');
      const mm = String(dt.getUTCMonth() + 1).padStart(2, '0');
      const yyyy = dt.getUTCFullYear();
      return `${dd}/${mm}/${yyyy}`;
    }
  }
  const str = String(raw).trim();
  if (!str || str === '-' || str === '0') return '';
  const isoMatch = str.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (isoMatch) {
    return `${isoMatch[3]}/${isoMatch[2]}/${isoMatch[1]}`;
  }
  const brMatch = str.match(/(\d{1,2})[\/\-\.](\d{1,2})(?:[\/\-\.](\d{2,4}))?/);
  if (brMatch) {
    let dd = parseInt(brMatch[1], 10);
    let mm = parseInt(brMatch[2], 10);
    if (brMatch[3]) {
      if (mm > 12 && dd >= 1 && dd <= 12 && mm <= 31) {
        const tmp = dd;
        dd = mm;
        mm = tmp;
      }
      if (mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31) {
        const yr = brMatch[3].length === 2 ? `20${brMatch[3]}` : brMatch[3];
        return `${String(dd).padStart(2, '0')}/${String(mm).padStart(2, '0')}/${yr}`;
      }
    } else if (mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31) {
      return `${String(dd).padStart(2, '0')}/${String(mm).padStart(2, '0')}`;
    }
  }
  return str;
}

/**
 * Fallback date extraction from spreadsheet file or tab name (e.g. "Obedece 27-11.xlsx", "Relatorio_27112026120944.xls")
 */
function extractDateFromFileName(fileName?: string): string {
  if (!fileName) return '';
  const relMatch = fileName.match(/relatorio[_\s-]*(\d{2})(\d{2})(\d{4})/i);
  if (relMatch) {
    return `${relMatch[1]}/${relMatch[2]}/${relMatch[3]}`;
  }
  const fullDateMatch = fileName.match(/(?:^|[^\d])(\d{1,2})[\/\-\._](\d{1,2})[\/\-\._](20\d{2})(?:[^\d]|$)/);
  if (fullDateMatch) {
    const d = parseInt(fullDateMatch[1], 10);
    const m = parseInt(fullDateMatch[2], 10);
    if (d >= 1 && d <= 31 && m >= 1 && m <= 12) {
      return `${String(d).padStart(2, '0')}/${String(m).padStart(2, '0')}/${fullDateMatch[3]}`;
    }
  }
  const dmMatch = fileName.match(/(?:^|[^\d])(\d{1,2})[\/\-\.](\d{1,2})(?:[^\d]|$)/);
  if (dmMatch) {
    const d = parseInt(dmMatch[1], 10);
    const m = parseInt(dmMatch[2], 10);
    if (d >= 1 && d <= 31 && m >= 1 && m <= 12) {
      return `${String(d).padStart(2, '0')}/${String(m).padStart(2, '0')}`;
    }
  }
  return '';
}

function isPaidStatusCode(sit?: string): boolean {
  if (!sit) return false;
  return contaComoPago(classifySituacaoSigef(sit, 'PP'));
}

/**
 * Checks if a row belongs to the target supplier by CNPJ (exact or 8-digit root), CPF (exact only), or Name.
 */
function matchSupplierDetailed(
  targetDoc: ReturnType<typeof normalizeCpfCnpj>,
  targetNormName: string,
  rowCnpj: string,
  rowFavRaw: string
): { matched: boolean; byName: boolean; matchedCnpj14: string } {
  const rowDoc = normalizeCpfCnpj(rowCnpj || rowFavRaw);
  const rawDigits = String(rowCnpj || '').replace(/\D/g, '');

  if (targetDoc.digits && rowDoc.digits) {
    if (targetDoc.digits === rowDoc.digits) {
      return {
        matched: true,
        byName: false,
        matchedCnpj14: rowDoc.type === 'cnpj' ? rowDoc.digits : '',
      };
    }
    // Raiz de 8 dígitos SOMENTE para CNPJ (14 dígitos). CPF (11 dígitos) exige correspondência exata.
    if (
      targetDoc.type === 'cnpj' &&
      rowDoc.type === 'cnpj' &&
      targetDoc.root8 &&
      rowDoc.root8 &&
      targetDoc.root8 === rowDoc.root8
    ) {
      return { matched: true, byName: false, matchedCnpj14: rowDoc.digits };
    }
    return { matched: false, byName: false, matchedCnpj14: '' };
  }

  // Suporte a CNPJ encurtado de 8 dígitos (comum em relatórios de liquidação SIGEF) apenas quando alvo é CNPJ
  if (
    targetDoc.type === 'cnpj' &&
    targetDoc.root8 &&
    !rowDoc.digits &&
    rawDigits.length === 8 &&
    rawDigits === targetDoc.root8
  ) {
    return { matched: true, byName: false, matchedCnpj14: '' };
  }

  const { name: rowCleanName } = parseFavorecidoField(rowFavRaw);
  const rowNormName = normalizeText(rowCleanName || rowFavRaw);

  if (targetNormName && rowNormName) {
    if (targetNormName === rowNormName) {
      return { matched: true, byName: !rowDoc.digits, matchedCnpj14: '' };
    }
    if (targetNormName.length > 6 && rowNormName.length > 6) {
      if (targetNormName.includes(rowNormName) || rowNormName.includes(targetNormName)) {
        return { matched: true, byName: !rowDoc.digits, matchedCnpj14: '' };
      }
    }
  }

  return { matched: false, byName: false, matchedCnpj14: '' };
}

function matchesSupplier(
  targetDoc: ReturnType<typeof normalizeCpfCnpj>,
  targetNormName: string,
  rowCnpj: string,
  rowFavRaw: string
): boolean {
  return matchSupplierDetailed(targetDoc, targetNormName, rowCnpj, rowFavRaw).matched;
}

export interface BankAuditRecord {
  pp: string;
  ob: string;
  favorecido: string;
  notaEmpenho: string;
  valor: number;
  sigla: string;
  origemLinha?: number;
}

/**
 * Builds a comprehensive audit summary for a specific company / supplier
 * across all uploaded files, bank status records, and emitted payment records.
 * Uses the exact same canonical deduplication/upsert and evaluatePPProntaAO rules as consolidateMetrics.
 */
export function buildCompanyAuditSummary(
  supplier: { name: string; cnpj: string },
  files: FileData[],
  quebraOrdemItems?: QuebraOrdemItem[],
  bankRecords?: BankAuditRecord[],
  ordensBancariasList?: OrdemBancariaItem[] | null,
  referenceDate: Date = new Date()
): CompanyAuditSummary {
  const targetDoc = normalizeCpfCnpj(supplier.cnpj || '');
  const targetNormName = normalizeText(supplier.name);

  const allRows: AuditRowItem[] = [];
  const matchedCnpj14Set = new Set<string>();
  if (targetDoc.type === 'cnpj' && targetDoc.digits) {
    matchedCnpj14Set.add(targetDoc.digits);
  }

  let totalConsolidatedValue = 0;
  let ppProntasValue = 0;
  let ppProntasCount = 0;
  let ppProntasAOValue = 0;
  let ppProntasAOCount = 0;
  let outrasObsEmTransitoValue = 0;
  let outrasObsEmTransitoCount = 0;
  let basePpsSemSituacao = false;
  let aPagarSemObValue = 0;
  let aPagarSemObCount = 0;
  let problemaBancoValue = 0;
  let problemaBancoCount = 0;
  let pagoAguardandoPpValue = 0;
  let pagoAguardandoPpCount = 0;
  let ppncAntigasCount = 0;
  let ppncAntigasValue = 0;
  let ppncSemDataCount = 0;
  let ppncSemDataValue = 0;
  let encerradasCount = 0;
  let staleQueueNlCount = 0;
  let staleQueueNlValue = 0;
  let incompleteAOCount = 0;
  let incompleteAOValue = 0;
  let enviadasBancoValue = 0;
  let enviadasBancoCount = 0;
  let liqObedeceValue = 0;
  let liqObedeceCount = 0;
  let liqNaoObedeceValue = 0;
  let liqNaoObedeceCount = 0;
  let outrosNaoBancoValue = 0;
  const unknownSituationsMap = new Map<string, { sigla: string; count: number; value: number }>();

  const cleanDocKey = (v?: string) => String(v || '').trim().toUpperCase().replace(/[\s\.\-\/]/g, '');

  // Seleciona SOMENTE a Base de PPs mais recente como fonte oficial de situação das PPs
  const basePpsSel = selectAuthoritativeBasePps(files);
  const latestBasePpsId = basePpsSel.latestFile?.id || null;

  // Effective OBs from "OBs - sigef - Principal" / ordensBancariasList
  const loadedOBs = loadOrdensBancariasFromStorage();
  const effectiveOBList: OrdemBancariaItem[] =
    ordensBancariasList && ordensBancariasList.length > 0
      ? ordensBancariasList
      : (loadedOBs && loadedOBs.items) || [];

  // Índice de NLs que já geraram PP/OB (para excluir duplicatas de fila desatualizada)
  const nlQueueIndex = buildGeneratedPpNlIndex(files, effectiveOBList);

  // Mapas de cruzamento para anexar Fonte de Recursos e Data real do relatório de OBs
  // (nunca substitui situação oficial da Base de PPs)
  const obFonteByOb = new Map<string, string>();
  const obFonteByPp = new Map<string, string>();
  const obFonteBySupplierVal = new Map<string, string>();
  const obDateByOb = new Map<string, string>();
  const obDateByPp = new Map<string, string>();

  if (effectiveOBList && effectiveOBList.length > 0) {
    effectiveOBList.forEach((obItem) => {
      const obK = cleanDocKey(obItem.ob);
      const ppK = cleanDocKey(obItem.pp);
      const obDateStr =
        obItem.dataReferencia || (obItem.dataIso ? formatDateCell(obItem.dataIso) : '');
      if (obDateStr) {
        if (ppK && !obDateByPp.has(ppK)) obDateByPp.set(ppK, obDateStr);
        if (obK && !obDateByOb.has(obK)) obDateByOb.set(obK, obDateStr);
      }

      if (!isValidFonteRecursoCode(obItem.fonteRecurso)) return;
      const validFonte = obItem.fonteRecurso.trim().toUpperCase();
      if (obK && !obFonteByOb.has(obK)) obFonteByOb.set(obK, validFonte);
      if (ppK && !obFonteByPp.has(ppK)) obFonteByPp.set(ppK, validFonte);

      const match = matchesSupplier(
        targetDoc,
        targetNormName,
        obItem.favorecidoCnpj,
        obItem.favorecidoRaw || obItem.favorecidoName
      );
      if (match && (obItem.valor || 0) > 0) {
        const valKey = String(Math.round((obItem.valor || 0) * 100));
        if (!obFonteBySupplierVal.has(valKey)) obFonteBySupplierVal.set(valKey, validFonte);
      }
    });
  }

  // Pré-indexa fontes e datas a partir de eventuais planilhas stage === 'ordem_bancaria' presentes em files
  files.forEach((file) => {
    const fileStage = file.stage || 'outros';
    if (fileStage !== 'ordem_bancaria' && !isObFileName(file.fileName || '')) return;
    const obCol = file.detectedObCol;
    const ppCol = file.detectedPpCol || file.detectedNumeroCol;
    const fonteCol = file.detectedFonteCol;
    const dataCol = file.detectedDataCol;
    const valCol = file.detectedValorCol;
    const favCol = file.detectedFavorecidoCol;

    file.rows.forEach((row) => {
      const rawFav = favCol ? row[favCol] : undefined;
      if (isTotalizadorRow(row, rawFav)) return;

      let obStr = obCol ? String(row[obCol] || '').trim() : '';
      let ppStr = ppCol ? String(row[ppCol] || '').trim() : '';
      if (!obStr || !ppStr) {
        for (const v of Object.values(row)) {
          if (v === null || v === undefined) continue;
          const s = String(v).trim();
          if (!obStr) {
            const mOb = s.match(/\b\d{4}OB\d+\b/i);
            if (mOb) obStr = mOb[0];
          }
          if (!ppStr) {
            const mPp = s.match(/\b\d{4}PP\d+\b/i);
            if (mPp) ppStr = mPp[0];
          }
        }
      }
      const obK = cleanDocKey(obStr);
      const ppK = cleanDocKey(ppStr);

      if (dataCol && row[dataCol] !== undefined && row[dataCol] !== null) {
        const dt = formatDateCell(row[dataCol]);
        if (dt) {
          if (ppK && !obDateByPp.has(ppK)) obDateByPp.set(ppK, dt);
          if (obK && !obDateByOb.has(obK)) obDateByOb.set(obK, dt);
        }
      }

      let rawFonte = fonteCol ? String(row[fonteCol] || '').trim().toUpperCase() : '';
      if (!isValidFonteRecursoCode(rawFonte)) {
        rawFonte = findFonteRecursoInRow(Object.values(row));
      }
      if (!isValidFonteRecursoCode(rawFonte)) return;

      if (obK && !obFonteByOb.has(obK)) obFonteByOb.set(obK, rawFonte);
      if (ppK && !obFonteByPp.has(ppK)) obFonteByPp.set(ppK, rawFonte);

      const { cnpj: rowCnpj } = parseFavorecidoField(rawFav);
      if (matchesSupplier(targetDoc, targetNormName, rowCnpj, rawFav)) {
        const v = valCol ? parseCurrencyValue(row[valCol]) : 0;
        if (v > 0) {
          const valKey = String(Math.round(v * 100));
          if (!obFonteBySupplierVal.has(valKey)) obFonteBySupplierVal.set(valKey, rawFonte);
        }
      }
    });
  });

  // Registra situações oficiais lidas de obedece, nao_obedece e base_pps mais recente
  const officialSituacaoByOb = new Map<string, string>();
  const officialSituacaoByPp = new Map<string, string>();
  const seenBasePpsPpKeys = new Set<string>();
  const seenBasePpsObKeys = new Set<string>();

  type PendingAuditTx = {
    id: string;
    stage: NonNullable<FileData['stage']>;
    fileName: string;
    fileHasSituacaoValues: boolean;
    rawFav: any;
    docNumber: string;
    ppNumber: string;
    obNumber: string;
    neNumber: string;
    dateVal: string;
    fonteRecurso: string;
    situacao: string;
    val: number;
    matchedByName: boolean;
    matchedCnpj: string;
    rawData: Record<string, any>;
  };
  const fileTxMap = new Map<string, PendingAuditTx>();

  files.forEach((file) => {
    if (file.isIgnoredManualFile || isManualPpsXlsx(file.fileName)) {
      return;
    }
    const favCol = resolveEffectiveFavorecidoCol(file);
    const valCol = file.detectedValorCol;
    const stage = file.stage || 'outros';

    if (stage === 'ordem_bancaria' || isObFileName(file.fileName || '')) {
      return;
    }

    // Apenas a Base de PPs mais recente entra nos cálculos e na tabela principal
    if ((stage === 'base_pps' || stage === 'pp_prontas') && latestBasePpsId && file.id !== latestBasePpsId) {
      return;
    }

    // Não inventa data a partir do nome do arquivo para Base de PPs
    const fileFallbackDate =
      stage === 'base_pps' || stage === 'pp_prontas' ? '' : extractDateFromFileName(file.fileName);

    const sitCol = file.detectedSituacaoCol;
    const sitObCol = file.detectedSituacaoObCol;
    const fileHasSituacaoValues = Boolean(
      (sitCol && file.rows.some((r) => r[sitCol] !== undefined && r[sitCol] !== null && String(r[sitCol]).trim() !== '')) ||
      (sitObCol && file.rows.some((r) => r[sitObCol] !== undefined && r[sitObCol] !== null && String(r[sitObCol]).trim() !== ''))
    );
    if ((stage === 'base_pps' || stage === 'pp_prontas') && file.rows.length > 0 && !fileHasSituacaoValues) {
      basePpsSemSituacao = true;
    }
    const fileTxOccurrences = new Map<string, number>();

    file.rows.forEach((row, rowIndex) => {
      const rawFav = row[favCol];
      const rawNumCheck =
        (file.detectedNumeroCol && row[file.detectedNumeroCol] ? String(row[file.detectedNumeroCol]).trim() : '') ||
        (file.detectedPpCol && row[file.detectedPpCol] ? String(row[file.detectedPpCol]).trim() : '');
      const rawObCheck =
        file.detectedObCol && row[file.detectedObCol] ? String(row[file.detectedObCol]).trim() : '';

      if (stage === 'base_pps' || stage === 'pp_prontas') {
        if (!rawNumCheck && !rawObCheck) {
          return;
        }
      }

      if (isTotalizadorRow(row, rawFav, rawNumCheck)) {
        return;
      }

      const { cnpj: favCnpj } = parseFavorecidoField(rawFav);
      const rawColCnpj =
        file.detectedCnpjCol && row[file.detectedCnpjCol] !== undefined && row[file.detectedCnpjCol] !== null
          ? String(row[file.detectedCnpjCol]).trim()
          : '';
      const rowCnpj = favCnpj && favCnpj !== 'N/I' ? favCnpj : rawColCnpj || favCnpj;

      const matchRes = matchSupplierDetailed(targetDoc, targetNormName, rowCnpj, rawFav);
      if (!matchRes.matched) {
        return;
      }
      if (matchRes.matchedCnpj14) {
        matchedCnpj14Set.add(matchRes.matchedCnpj14);
      }

      const val = parseCurrencyValue(row[valCol]);

      let docNumber = '';
      let obNumber = file.detectedObCol && row[file.detectedObCol] ? String(row[file.detectedObCol]).trim() : '';
      let ppNumber = '';
      let neNumber =
        file.detectedNotaEmpenhoCol && row[file.detectedNotaEmpenhoCol]
          ? String(row[file.detectedNotaEmpenhoCol]).trim()
          : '';
      let dateVal = '';
      let fonteRecurso =
        file.detectedFonteCol && row[file.detectedFonteCol] ? String(row[file.detectedFonteCol]).trim() : '';
      let situacao =
        (sitCol && row[sitCol] ? String(row[sitCol]).trim() : '') ||
        (sitObCol && row[sitObCol] ? String(row[sitObCol]).trim() : '');

      if (file.detectedDataCol && row[file.detectedDataCol] !== undefined && row[file.detectedDataCol] !== null) {
        dateVal = formatDateCell(row[file.detectedDataCol]);
      }

      const realExtractedNl = extractRealNlFromRow(row, file.detectedNumeroCol || file.detectedPpCol);
      if (realExtractedNl) {
        docNumber = realExtractedNl;
      }

      if (!docNumber && file.detectedNumeroCol && row[file.detectedNumeroCol]) {
        const valCandidate = String(row[file.detectedNumeroCol] || '').trim();
        if (isValidNL(valCandidate)) {
          docNumber = formatCleanNL(valCandidate);
        } else if (!/^linha\s*\d+$/i.test(valCandidate) && !/^#?\d{1,4}$/.test(valCandidate)) {
          docNumber = valCandidate;
        }
      }
      if (file.detectedPpCol && row[file.detectedPpCol]) {
        const valCandidate = String(row[file.detectedPpCol] || '').trim();
        if (!ppNumber && !/^linha\s*\d+$/i.test(valCandidate) && !/^#?\d{1,4}$/.test(valCandidate)) {
          ppNumber = valCandidate;
        }
        if (!docNumber) {
          if (isValidNL(valCandidate)) {
            docNumber = formatCleanNL(valCandidate);
          } else if (!/^linha\s*\d+$/i.test(valCandidate) && !/^#?\d{1,4}$/.test(valCandidate)) {
            docNumber = valCandidate;
          }
        }
      }

      for (const [key, value] of Object.entries(row)) {
        const lk = key
          .toLowerCase()
          .normalize('NFD')
          .replace(/[\u0300-\u036f]/g, '')
          .trim();
        const strVal = String(value || '').trim();
        if (!strVal) continue;

        if (
          !obNumber &&
          !lk.includes('observ') &&
          !lk.includes('obedece') &&
          (lk === 'ob' || lk === 'n ob' || lk === 'numero ob' || lk.includes('ordem bancaria'))
        ) {
          obNumber = strVal;
        }
        if (!neNumber && (lk.includes('empenho') || lk === 'ne' || lk.includes('nota empenho'))) {
          neNumber = strVal;
        }
        if (!docNumber) {
          if (
            lk === 'nl' ||
            lk.includes('numero nl') ||
            lk.includes('n nl') ||
            lk.includes('liquidacao')
          ) {
            if (isValidNL(strVal)) {
              docNumber = formatCleanNL(strVal);
            } else if (!/^linha\s*\d+$/i.test(strVal) && !/^#?\d{1,4}$/.test(strVal)) {
              docNumber = strVal;
            }
          }
        }
        if (!dateVal && (lk.includes('data') || lk.includes('emiss') || lk.includes('venc'))) {
          dateVal = formatDateCell(value);
        }
        if (!fonteRecurso && (lk.includes('fonte') || lk.includes('recurso'))) {
          fonteRecurso = strVal;
        }
        if (!situacao && (lk.includes('situa') || lk.includes('status') || lk.includes('sigla'))) {
          situacao = strVal;
        }
        if (!ppNumber && (lk === 'pp' || lk.includes('proposta') || lk.includes('preparacao'))) {
          ppNumber = strVal;
        }
      }
      if (!dateVal && fileFallbackDate) {
        dateVal = fileFallbackDate;
      }

      if (!docNumber) {
        for (const [, value] of Object.entries(row)) {
          const strVal = String(value || '').trim();
          const matchNL =
            strVal.match(/\b(?:\d{2,4})?NL[\s\-_]*\d+\b/i) ||
            strVal.match(/\b\d+NL\d+\b/i) ||
            strVal.match(/\bNL\s*\d+\b/i);
          if (matchNL) {
            docNumber = formatCleanNL(matchNL[0]);
            break;
          }
        }
      }

      if (!docNumber) {
        for (const [key, value] of Object.entries(row)) {
          const lk = key.toLowerCase().trim();
          const strVal = String(value || '').trim();
          if (
            (lk.includes('documento') || lk.includes('número') || lk.includes('numero') || lk.includes('processo')) &&
            strVal &&
            !/^linha\s*\d+$/i.test(strVal) &&
            !/^#?\d{1,4}$/.test(strVal)
          ) {
            docNumber = strVal;
            break;
          }
        }
      }

      if (/^linha\s*\d+$/i.test(docNumber) || /^#?\d{1,4}$/.test(docNumber)) {
        docNumber = '';
      }

      // Chave canônica por PP (unidade de valor na Base de PPs) idêntica à do consolidateMetrics
      const numDoc = cleanDocKey(ppNumber || docNumber);
      const obDoc = cleanDocKey(obNumber);
      const neDoc = cleanDocKey(neNumber);
      const valCents = Math.round(val * 100);

      let txKey = '';
      if (stage === 'obedece' || stage === 'nao_obedece') {
        const nlDoc = cleanDocKey(docNumber);
        const baseLiqKey = `LIQ_${stage}_${nlDoc || 'S_N'}${neDoc ? `_NE_${neDoc}` : ''}_${valCents}`;
        const occ = (fileTxOccurrences.get(baseLiqKey) || 0) + 1;
        fileTxOccurrences.set(baseLiqKey, occ);
        txKey = occ > 1 ? `${baseLiqKey}_#${occ}` : baseLiqKey;
      } else if (stage === 'base_pps' || stage === 'pp_prontas') {
        if (numDoc) {
          txKey = `PP_${numDoc}`;
        } else if (obDoc) {
          txKey = `OB_${obDoc}_${valCents}_${rowIndex}`;
        } else {
          txKey = `TX_${stage}_${valCents}_${file.id}_${rowIndex}`;
        }
      } else if (numDoc) {
        txKey = `DOC_${stage}_${numDoc}${neDoc ? `_NE_${neDoc}` : ''}${valCents > 0 ? `_${valCents}` : ''}`;
      } else if (neDoc) {
        txKey = `NE_${neDoc}_${valCents}`;
      } else {
        txKey = `TX_${stage}_${valCents}_${file.id}_${rowIndex}`;
      }

      const existing = fileTxMap.get(txKey);
      if (existing) {
        const newInfo = classifySituacaoSigef(situacao, 'PP');
        const oldInfo = classifySituacaoSigef(existing.situacao, 'PP');
        const isNewTerminal = contaComoPago(newInfo) || newInfo.isEncerrada || newInfo.isProblemaBanco;
        const isOldTerminal = contaComoPago(oldInfo) || oldInfo.isEncerrada || oldInfo.isProblemaBanco;

        if (isNewTerminal || !isOldTerminal || (situacao && situacao !== '-' && situacao !== '0')) {
          existing.situacao = situacao || existing.situacao;
        }
        if (obNumber && !existing.obNumber) existing.obNumber = obNumber;
        if (ppNumber && !existing.ppNumber) existing.ppNumber = ppNumber;
        if (neNumber && !existing.neNumber) existing.neNumber = neNumber;
        if (dateVal && !existing.dateVal) existing.dateVal = dateVal;
        if (fonteRecurso && !existing.fonteRecurso) existing.fonteRecurso = fonteRecurso;
        if (fileHasSituacaoValues) existing.fileHasSituacaoValues = true;
        if (!matchRes.byName) existing.matchedByName = false;
        if (matchRes.matchedCnpj14 && !existing.matchedCnpj) existing.matchedCnpj = matchRes.matchedCnpj14;
      } else {
        fileTxMap.set(txKey, {
          id: `aud_${file.id}_${rowIndex}`,
          stage,
          fileName: file.fileName,
          fileHasSituacaoValues,
          rawFav,
          docNumber,
          ppNumber: ppNumber || (stage === 'base_pps' || stage === 'pp_prontas' ? docNumber : ''),
          obNumber,
          neNumber,
          dateVal,
          fonteRecurso,
          situacao,
          val,
          matchedByName: matchRes.byName,
          matchedCnpj: matchRes.matchedCnpj14,
          rawData: row,
        });
      }
    });
  });

  // Consolidar linhas deduplicadas aplicando as regras unificadas de situacoesSigef.ts e nlQueueDedupe.ts
  fileTxMap.forEach((tx) => {
    const {
      stage,
      docNumber,
      ppNumber,
      obNumber,
      neNumber,
      fonteRecurso,
      situacao,
      val,
      rawFav,
      fileHasSituacaoValues,
    } = tx;

    const obLookupKey = cleanDocKey(obNumber);
    const ppLookupKey = cleanDocKey(ppNumber);
    const docLookupKey = cleanDocKey(docNumber);
    const valLookupKey = val > 0 ? String(Math.round(val * 100)) : '';

    // Enriquecimento de Fonte e Data a partir do relatório de OBs (nunca inventando data)
    const matchedObFonte =
      (ppLookupKey && obFonteByPp.get(ppLookupKey)) ||
      (docLookupKey && obFonteByPp.get(docLookupKey)) ||
      (obLookupKey && obFonteByOb.get(obLookupKey)) ||
      (valLookupKey && obFonteBySupplierVal.get(valLookupKey)) ||
      '';
    const resolvedFonte =
      (isValidFonteRecursoCode(matchedObFonte) ? extractFullFonteRecurso(matchedObFonte) || matchedObFonte : '') ||
      (isValidFonteRecursoCode(fonteRecurso) ? extractFullFonteRecurso(fonteRecurso) || fonteRecurso.trim().toUpperCase() : '') ||
      extractFullFonteRecurso(fonteRecurso) ||
      '';

    const enrichedDate =
      tx.dateVal ||
      (ppLookupKey && obDateByPp.get(ppLookupKey)) ||
      (docLookupKey && obDateByPp.get(docLookupKey)) ||
      (obLookupKey && obDateByOb.get(obLookupKey)) ||
      '';

    const sitInfo = classifySituacaoSigef(situacao, 'PP');
    let sourceLabel = 'Outros';
    let rowStatus = sitInfo.descricao || (situacao || '').trim().toUpperCase() || sourceLabel;
    let effectiveSourceType: typeof stage | 'status_banco' | 'base_pps' = stage;
    let isIncompleteAO = false;
    let incompleteAOMissingFields: string[] | undefined;
    let incompleteAOReason: string | undefined;
    let rowWarnings: string[] | undefined;
    let isStaleQueueNl = false;
    let staleQueueLinkedPp: string | undefined;
    let ppncIdadeDias: number | null | undefined;
    let isPpncAntiga = false;
    let isPpncSemData = false;

    if (stage === 'base_pps' || stage === 'pp_prontas') {
      sourceLabel = 'Base de PPs';
      effectiveSourceType = 'base_pps';

      const canonicalPpKey = ppLookupKey || docLookupKey;
      if (canonicalPpKey) seenBasePpsPpKeys.add(canonicalPpKey);
      if (obLookupKey) seenBasePpsObKeys.add(obLookupKey);

      if (sitInfo.grupo === 'encerrada') {
        encerradasCount++;
        rowStatus = sitInfo.descricao;
      } else if (sitInfo.grupo === 'problema_banco') {
        problemaBancoCount++;
        problemaBancoValue += val;
        rowStatus = sitInfo.descricao;
      } else if (sitInfo.grupo === 'desconhecida') {
        if (fileHasSituacaoValues && !sitInfo.isEmpty) {
          const key = sitInfo.sigla || 'N/I';
          const cur = unknownSituationsMap.get(key) || { sigla: key, count: 0, value: 0 };
          cur.count++;
          cur.value += val;
          unknownSituationsMap.set(key, cur);
        }
        rowStatus = sitInfo.descricao;
      } else if (sitInfo.grupo === 'a_pagar') {
        aPagarSemObCount++;
        aPagarSemObValue += val;
        rowStatus = sitInfo.descricao;
      } else if (sitInfo.grupo === 'pago_aguardando_pp') {
        pagoAguardandoPpCount++;
        pagoAguardandoPpValue += val;
        if (contaComoPago(sitInfo)) {
          enviadasBancoValue += val;
          enviadasBancoCount++;
        }
        const ageDays = computeObAgeDays(enrichedDate, undefined, referenceDate);
        if (ageDays === null) {
          ppncIdadeDias = null;
          isPpncSemData = true;
          ppncSemDataCount++;
          ppncSemDataValue += val;
        } else {
          ppncIdadeDias = ageDays;
          if (ageDays > PPNC_ALERTA_DIAS) {
            isPpncAntiga = true;
            ppncAntigasCount++;
            ppncAntigasValue += val;
          }
        }
        rowStatus = sitInfo.descricao;
      } else if (contaComoPago(sitInfo)) {
        enviadasBancoValue += val;
        enviadasBancoCount++;
        rowStatus = sitInfo.descricao;
      } else if (sitInfo.grupo === 'em_andamento') {
        const ppEvalInput = {
          situacaoRaw: situacao,
          numeroPP: ppNumber || docNumber,
          ordemBancaria: obNumber,
          favorecido: rawFav,
          notaEmpenho: neNumber,
          fonteRecurso: resolvedFonte,
          valor: val,
        };
        const ppEval = evaluatePPInProgress(ppEvalInput);
        if (isAoValida(ppEvalInput)) {
          ppProntasValue += val;
          ppProntasCount++;
          ppProntasAOValue += val;
          ppProntasAOCount++;
          rowStatus = sitInfo.descricao || 'Com OB associada dois ordenadores';
          if (ppEval.warnings.length > 0) {
            rowWarnings = ppEval.warnings;
          }
        } else if (ppEval.countsAsOutrasObsEmTransito) {
          outrasObsEmTransitoValue += val;
          outrasObsEmTransitoCount++;
          rowStatus = sitInfo.descricao;
          if (ppEval.warnings.length > 0) {
            rowWarnings = ppEval.warnings;
          }
        } else if (sitInfo.sigla === 'AO') {
          isIncompleteAO = true;
          incompleteAOMissingFields = ppEval.missingFields;
          incompleteAOReason = ppEval.reason;
          incompleteAOCount++;
          incompleteAOValue += val;
          rowStatus = ppEval.reason;
        } else {
          rowStatus = ppEval.reason || sitInfo.descricao;
        }
      }
    } else if (stage === 'obedece' || stage === 'nao_obedece') {
      sourceLabel = stage === 'obedece' ? 'Liquidado - Obedece' : 'Liquidado - Não Obedece';
      effectiveSourceType = stage;
      const staleCheck = checkNlAlreadyConvertedToPp(docNumber, nlQueueIndex);
      if (staleCheck) {
        isStaleQueueNl = true;
        staleQueueLinkedPp = staleCheck.ppNumber || staleCheck.obNumber;
        staleQueueNlCount++;
        staleQueueNlValue += val;
        rowStatus = 'NL já com PP gerada (fila desatualizada)';
        rowWarnings = [
          staleQueueLinkedPp
            ? `NL já convertida em ${staleQueueLinkedPp} (fila desatualizada)`
            : 'NL já com PP gerada (fila desatualizada)',
        ];
      } else if (stage === 'obedece') {
        liqObedeceValue += val;
        liqObedeceCount++;
        rowStatus = (situacao || '').trim() || sourceLabel;
      } else {
        liqNaoObedeceValue += val;
        liqNaoObedeceCount++;
        rowStatus = (situacao || '').trim() || sourceLabel;
      }
    } else if (stage === 'natureza_despesa') {
      sourceLabel = 'Natureza da Despesa';
      effectiveSourceType = 'natureza_despesa';
      rowStatus = (situacao || '').trim() || sourceLabel;
    } else if (stage === 'publicacao') {
      sourceLabel = 'Para Publicação';
      effectiveSourceType = 'publicacao';
      rowStatus = (situacao || '').trim() || sourceLabel;
    } else if (contaComoPago(sitInfo)) {
      sourceLabel = 'Pago no Banco';
      if (sitInfo.grupo === 'pago_aguardando_pp') {
        pagoAguardandoPpCount++;
        pagoAguardandoPpValue += val;
      }
      enviadasBancoValue += val;
      enviadasBancoCount++;
      rowStatus = sitInfo.descricao;
      effectiveSourceType = 'status_banco';
    } else {
      outrosNaoBancoValue += val;
    }

    const sitSigla = sitInfo.sigla;
    if (sitSigla) {
      if (obLookupKey && !officialSituacaoByOb.has(obLookupKey)) officialSituacaoByOb.set(obLookupKey, sitSigla);
      if ((ppLookupKey || docLookupKey) && !officialSituacaoByPp.has(ppLookupKey || docLookupKey)) {
        officialSituacaoByPp.set(ppLookupKey || docLookupKey, sitSigla);
      }
    }

    allRows.push({
      id: tx.id,
      sourceType: effectiveSourceType,
      sourceLabel,
      sourceFileName: tx.fileName,
      documentNumber: docNumber || ppNumber || obNumber || 'Sem documento',
      date: enrichedDate || undefined,
      value: val,
      status: rowStatus,
      situacaoSigla: sitSigla || undefined,
      situacaoDescricao: sitInfo.descricao || undefined,
      situacaoGrupo: stage === 'base_pps' || stage === 'pp_prontas' ? sitInfo.grupo : undefined,
      warnings: rowWarnings,
      isStaleQueueNl: isStaleQueueNl || undefined,
      staleQueueLinkedPp,
      ppncIdadeDias: ppncIdadeDias !== undefined ? ppncIdadeDias : undefined,
      isPpncAntiga: isPpncAntiga || undefined,
      isPpncSemData: isPpncSemData || undefined,
      fonteRecurso: resolvedFonte,
      pp: ppNumber || undefined,
      ob: obNumber || undefined,
      notaEmpenho: neNumber || undefined,
      isIncompleteAO: isIncompleteAO || undefined,
      incompleteAOMissingFields,
      incompleteAOReason,
      matchedByName: tx.matchedByName || undefined,
      matchedCnpj: tx.matchedCnpj ? formatCpfCnpj(tx.matchedCnpj) : undefined,
      rawData: tx.rawData,
    });
  });

  // Contabiliza PPs deste fornecedor que existiam APENAS em relatórios antigos da Base de PPs
  let onlyInOlderBasePpsCount = 0;
  let onlyInOlderBasePpsValue = 0;
  if (basePpsSel.olderFiles.length > 0) {
    const olderPpSeen = new Set<string>();
    for (const oldFile of basePpsSel.olderFiles) {
      const favCol = resolveEffectiveFavorecidoCol(oldFile);
      const valCol = oldFile.detectedValorCol;
      const ppCol = oldFile.detectedPpCol || oldFile.detectedNumeroCol;
      for (const row of oldFile.rows || []) {
        const rawFav = favCol ? row[favCol] : '';
        const rawPp = ppCol ? String(row[ppCol] || '').trim() : '';
        if (!rawPp || isTotalizadorRow(row, rawFav, rawPp)) continue;
        const { cnpj: favCnpj } = parseFavorecidoField(rawFav);
        const rawColCnpj = oldFile.detectedCnpjCol && row[oldFile.detectedCnpjCol] ? String(row[oldFile.detectedCnpjCol]).trim() : '';
        const rowCnpj = favCnpj && favCnpj !== 'N/I' ? favCnpj : rawColCnpj || favCnpj;
        if (!matchesSupplier(targetDoc, targetNormName, rowCnpj, rawFav)) continue;
        const ppK = cleanDocKey(rawPp);
        if (!ppK || seenBasePpsPpKeys.has(ppK) || olderPpSeen.has(ppK)) continue;
        olderPpSeen.add(ppK);
        onlyInOlderBasePpsCount++;
        onlyInOlderBasePpsValue += valCol ? parseCurrencyValue(row[valCol]) : 0;
      }
    }
  }

  // Total em andamento idêntico à tabela principal: Em andamento (PPs) + Liquidado Obedece + Liquidado Não Obedece + Outros
  totalConsolidatedValue = ppProntasAOValue + liqObedeceValue + liqNaoObedeceValue + outrosNaoBancoValue;

  // 2. Scan Quebra de Ordem / Pagamentos Emitidos (if provided)
  let quebraOrdemCount = 0;
  let quebraOrdemValue = 0;

  if (quebraOrdemItems && quebraOrdemItems.length > 0) {
    quebraOrdemItems.forEach((qo, qoIdx) => {
      const { cnpj: qoCnpj } = parseFavorecidoField(qo.favorecido);
      if (matchesSupplier(targetDoc, targetNormName, qo.cnpj || qoCnpj, qo.favorecido)) {
        quebraOrdemCount++;
        quebraOrdemValue += qo.valorOB;

        const doc =
          [qo.pp ? `PP: ${qo.pp}` : '', qo.ob ? `OB: ${qo.ob}` : ''].filter(Boolean).join(' / ') ||
          qo.processo ||
          'OB Emitida';

        allRows.push({
          id: `aud_qo_${qoIdx}`,
          sourceType: 'pagamentos_emitidos',
          sourceLabel: 'Pagamentos Emitidos (AO)',
          sourceFileName: 'Relatório de Pagamentos Emitidos',
          documentNumber: doc,
          value: qo.valorOB,
          status: getSituacaoSigefLabel('AO', 'PP').descricao,
          situacaoSigla: 'AO',
          situacaoDescricao: getSituacaoSigefLabel('AO', 'PP').descricao,
          situacaoGrupo: 'em_andamento',
          fonteRecurso: extractFullFonteRecurso(qo.fonteRecurso) || qo.fonteRecurso || '',
          pp: qo.pp || undefined,
          ob: qo.ob || undefined,
          details: qo.liquidacaoCorrespondente
            ? `Liq. vinculada: ${formatBRL(qo.liquidacaoCorrespondente.valorLiquidacao)} (Diferença Impostos: ${formatBRL(qo.liquidacaoCorrespondente.diferencaImpostos)})`
            : 'Com OB associada a dois ordenadores',
          rawData: qo.rawRow || {},
        });
      }
    });
  }

  // 3. Scan OrdemBancariaItem from "OBs - sigef - Principal"
  // Regra estrita: a situação real de cada PP vem SEMPRE da Base de PPs mais recente.
  // Se a PP já está na Base de PPs, a OB já enriqueceu fonte e data acima e NÃO gera linha nem soma valor adicional.
  // Se há Base de PPs carregada e a PP não foi encontrada nela, entra apenas como informativa (sem_vinculo),
  // nunca usando a coluna "Situação" da planilha de OBs para decidir totais.
  let bancoRecordsCount = 0;
  let bancoConfirmedCount = 0;
  let bancoConfirmedValue = 0;
  let bancoPendingAOCount = 0;
  let bancoPendingAOValue = 0;

  const basePpsStatusIndex = buildBasePpsStatusIndex(files);
  const seenBankDocKeys = new Set<string>();

  if (effectiveOBList && effectiveOBList.length > 0) {
    effectiveOBList.forEach((obItem, obIdx) => {
      const matchRes = matchSupplierDetailed(
        targetDoc,
        targetNormName,
        obItem.favorecidoCnpj,
        obItem.favorecidoRaw || obItem.favorecidoName
      );
      if (!matchRes.matched) return;
      if (matchRes.matchedCnpj14) matchedCnpj14Set.add(matchRes.matchedCnpj14);

      const obK = cleanDocKey(obItem.ob);
      const ppK = cleanDocKey(obItem.pp);

      // Se a PP já consta na Base de PPs mais recente, o relatório de OB só complementa fonte/data (já aplicado acima)
      if (ppK && seenBasePpsPpKeys.has(ppK)) return;
      // Se não tem PP mas a OB já está representada na Base de PPs, evita duplicar o valor do lote
      if (!ppK && obK && seenBasePpsObKeys.has(obK)) return;

      const dedupeKey = ppK
        ? `PP_${ppK}`
        : `${obK || obItem.ob || ''}_${Math.round((obItem.valor || 0) * 100)}_${obItem.dataIso || ''}`;
      if (seenBankDocKeys.has(dedupeKey)) return;
      seenBankDocKeys.add(dedupeKey);

      const docDisplay =
        [obItem.ob ? `OB: ${obItem.ob}` : '', obItem.pp ? `PP: ${obItem.pp}` : ''].filter(Boolean).join(' / ') ||
        'OB Bancária';

      const validObFonte = isValidFonteRecursoCode(obItem.fonteRecurso)
        ? (extractFullFonteRecurso(obItem.fonteRecurso) || obItem.fonteRecurso.trim().toUpperCase())
        : (extractFullFonteRecurso(obItem.fonteRecurso) || '');

      const obDateStr = obItem.dataReferencia || (obItem.dataIso ? formatDateCell(obItem.dataIso) : undefined);

      // Quando existe Base de PPs carregada, qualquer OB cuja PP não está lá é "sem_vinculo" e NÃO altera totais.
      if (basePpsStatusIndex.hasBasePps) {
        bancoRecordsCount++;
        allRows.push({
          id: `aud_ob_${obItem.id || obIdx}`,
          sourceType: 'status_banco',
          sourceLabel: 'Ordem Bancária (Sem vínculo na Base de PPs)',
          sourceFileName: 'OBs - sigef - Principal (Fonte de Recursos)',
          documentNumber: docDisplay,
          date: obDateStr,
          value: obItem.valor || 0,
          status: 'OB sem vínculo na Base de PPs',
          warnings: ['PP não encontrada na Base de PPs mais recente (não somada nos totais)'],
          fonteRecurso: validObFonte,
          pp: obItem.pp || undefined,
          ob: obItem.ob || undefined,
          details: [
            obItem.ob ? `OB: ${obItem.ob}` : '',
            obItem.pp ? `PP: ${obItem.pp}` : '',
            obItem.mesAnoLabel ? `Mês Ref: ${obItem.mesAnoLabel}` : '',
          ].filter(Boolean).join(' • '),
          rawData: { ...(obItem as any) },
        });
        return;
      }

      const officialSit =
        (ppK && officialSituacaoByPp.get(ppK)) ||
        (obK && officialSituacaoByOb.get(obK)) ||
        '';
      const effectiveSit = officialSit || (obItem.situacao || '').trim().toUpperCase();
      const sitInfo = classifySituacaoSigef(effectiveSit, 'OB');

      bancoRecordsCount++;
      let obPpncIdadeDias: number | null | undefined;
      let obIsPpncAntiga = false;
      let obIsPpncSemData = false;

      if (sitInfo.grupo === 'encerrada') {
        encerradasCount++;
      } else if (sitInfo.grupo === 'problema_banco') {
        problemaBancoCount++;
        problemaBancoValue += obItem.valor || 0;
      } else if (sitInfo.grupo === 'pago_aguardando_pp') {
        pagoAguardandoPpCount++;
        pagoAguardandoPpValue += obItem.valor || 0;
        if (contaComoPago(sitInfo)) {
          bancoConfirmedCount++;
          bancoConfirmedValue += obItem.valor || 0;
        }
        const ageDays = computeObAgeDays(obItem.dataReferencia, obItem.dataIso, referenceDate);
        if (ageDays === null) {
          obPpncIdadeDias = null;
          obIsPpncSemData = true;
          ppncSemDataCount++;
          ppncSemDataValue += obItem.valor || 0;
        } else {
          obPpncIdadeDias = ageDays;
          if (ageDays > PPNC_ALERTA_DIAS) {
            obIsPpncAntiga = true;
            ppncAntigasCount++;
            ppncAntigasValue += obItem.valor || 0;
          }
        }
      } else if (contaComoPago(sitInfo)) {
        bancoConfirmedCount++;
        bancoConfirmedValue += obItem.valor || 0;
      } else if (sitInfo.grupo === 'em_andamento') {
        bancoPendingAOCount++;
        bancoPendingAOValue += obItem.valor || 0;
      }

      allRows.push({
        id: `aud_ob_${obItem.id || obIdx}`,
        sourceType: 'status_banco',
        sourceLabel:
          sitInfo.grupo === 'pago_aguardando_pp'
            ? 'Ordem Bancária (Pago, PP aguardando confirmação)'
            : contaComoPago(sitInfo)
            ? 'Ordem Bancária (Paga)'
            : sitInfo.grupo === 'em_andamento'
            ? 'Ordem Bancária (Em andamento)'
            : sitInfo.grupo === 'problema_banco'
            ? 'Ordem Bancária (Rejeitada pelo banco)'
            : 'Ordem Bancária',
        sourceFileName: 'OBs - sigef - Principal (Fonte de Recursos)',
        documentNumber: docDisplay,
        date: obDateStr,
        value: obItem.valor || 0,
        status: sitInfo.descricao || 'Ordem bancária',
        situacaoSigla: sitInfo.sigla || undefined,
        situacaoDescricao: sitInfo.descricao || undefined,
        situacaoGrupo: sitInfo.grupo,
        ppncIdadeDias: obPpncIdadeDias !== undefined ? obPpncIdadeDias : undefined,
        isPpncAntiga: obIsPpncAntiga || undefined,
        isPpncSemData: obIsPpncSemData || undefined,
        fonteRecurso: validObFonte,
        pp: obItem.pp || undefined,
        ob: obItem.ob || undefined,
        details: [
          obItem.ob ? `OB: ${obItem.ob}` : '',
          obItem.pp ? `PP: ${obItem.pp}` : '',
          obItem.mesAnoLabel ? `Mês Ref: ${obItem.mesAnoLabel}` : '',
        ].filter(Boolean).join(' • '),
        rawData: { ...(obItem as any), situacao: sitInfo.sigla },
      });
    });
  }

  // Also include bankRecords if passed and not duplicate
  if (bankRecords && bankRecords.length > 0) {
    bankRecords.forEach((rec, bIdx) => {
      const { cnpj: recCnpj } = parseFavorecidoField(rec.favorecido);
      if (matchesSupplier(targetDoc, targetNormName, recCnpj, rec.favorecido)) {
        const ppK = cleanDocKey(rec.pp);
        if (ppK && seenBasePpsPpKeys.has(ppK)) return;
        const dedupeKey = ppK ? `PP_${ppK}` : `${rec.ob || ''}_${rec.pp || ''}_${rec.valor || 0}`;
        if (seenBankDocKeys.has(dedupeKey)) return;
        seenBankDocKeys.add(dedupeKey);

        bancoRecordsCount++;
        const sitInfo = classifySituacaoSigef(rec.sigla, 'PP');

        if (sitInfo.grupo === 'pago_aguardando_pp') {
          pagoAguardandoPpCount++;
          pagoAguardandoPpValue += rec.valor || 0;
          if (contaComoPago(sitInfo)) {
            bancoConfirmedCount++;
            bancoConfirmedValue += rec.valor || 0;
          }
        } else if (contaComoPago(sitInfo)) {
          bancoConfirmedCount++;
          bancoConfirmedValue += rec.valor || 0;
        } else if (sitInfo.grupo === 'em_andamento') {
          bancoPendingAOCount++;
          bancoPendingAOValue += rec.valor || 0;
        } else if (sitInfo.grupo === 'problema_banco') {
          problemaBancoCount++;
          problemaBancoValue += rec.valor || 0;
        }

        const doc =
          [rec.pp ? `PP: ${rec.pp}` : '', rec.ob ? `OB: ${rec.ob}` : ''].filter(Boolean).join(' / ') ||
          rec.notaEmpenho ||
          'Registro Banco';

        allRows.push({
          id: `aud_banco_${bIdx}`,
          sourceType: 'status_banco',
          sourceLabel:
            sitInfo.grupo === 'pago_aguardando_pp'
              ? 'Status Banco (Pago, PP aguardando confirmação)'
              : contaComoPago(sitInfo)
              ? 'Status Banco (Pago)'
              : sitInfo.grupo === 'em_andamento'
              ? 'Status Banco (Em andamento)'
              : 'Status Banco',
          sourceFileName: 'Base de Dados Bancária',
          documentNumber: doc,
          value: rec.valor || 0,
          status: sitInfo.descricao,
          situacaoSigla: sitInfo.sigla || undefined,
          situacaoDescricao: sitInfo.descricao || undefined,
          situacaoGrupo: sitInfo.grupo,
          fonteRecurso: extractFullFonteRecurso((rec as any).fonteRecurso) || '',
          pp: rec.pp || undefined,
          ob: rec.ob || undefined,
          details: rec.notaEmpenho ? `NE: ${rec.notaEmpenho}` : undefined,
          rawData: rec as any,
        });
      }
    });
  }

  const resolvedCnpj =
    targetDoc.formatted ||
    (supplier.cnpj && supplier.cnpj !== 'N/I' && supplier.cnpj !== '-'
      ? supplier.cnpj
      : resolveCnpj(supplier.name, undefined, supplier.cnpj));

  const matchedFiliais =
    matchedCnpj14Set.size > 1
      ? Array.from(matchedCnpj14Set)
          .sort()
          .map((d) => formatCpfCnpj(d))
      : [];

  return {
    supplierName: supplier.name,
    cnpj: resolvedCnpj || supplier.cnpj || 'N/I',
    totalConsolidatedValue,
    ppProntasValue,
    ppProntasCount,
    ppProntasAOValue,
    ppProntasAOCount,
    outrasObsEmTransitoValue,
    outrasObsEmTransitoCount,
    basePpsSemSituacao,
    aPagarSemObValue,
    aPagarSemObCount,
    problemaBancoValue,
    problemaBancoCount,
    pagoAguardandoPpValue,
    pagoAguardandoPpCount,
    ppncAntigasCount,
    ppncAntigasValue,
    ppncSemDataCount,
    ppncSemDataValue,
    encerradasCount,
    onlyInOlderBasePpsCount,
    onlyInOlderBasePpsValue,
    staleQueueNlCount,
    staleQueueNlValue,
    unknownSituations: Array.from(unknownSituationsMap.values()).sort((a, b) => b.value - a.value),
    incompleteAOCount,
    incompleteAOValue,
    enviadasBancoValue,
    enviadasBancoCount,
    liqObedeceValue,
    liqObedeceCount,
    liqNaoObedeceValue,
    liqNaoObedeceCount,
    bancoRecordsCount,
    bancoConfirmedCount,
    bancoConfirmedValue,
    bancoPendingAOCount,
    bancoPendingAOValue,
    quebraOrdemCount,
    quebraOrdemValue,
    matchedFiliais,
    allRows,
  };
}

export interface CompanyPaymentsAuditBreakdown {
  monthlyList: Array<{ mesAnoKey: string; mesAnoLabel: string; count: number; total: number }>;
  confirmedBankOrders: Array<{
    id: string;
    ob: string;
    pp: string;
    data: string;
    valor: number;
    situacao: string;
    fonteRecurso: string;
  }>;
  pendingAoBankOrders: Array<{
    id: string;
    ob: string;
    pp: string;
    data: string;
    valor: number;
    situacao: string;
    fonteRecurso: string;
  }>;
  totalPago: number;
  totalPendenteAO: number;
  totalLiquidado: number;
  semDataCount: number;
  semDataTotal: number;
  pagoAguardandoPpCount: number;
  pagoAguardandoPpTotal: number;
}

export type AuditPeriodMode = 'completo' | 'anual' | 'mensal';

export interface AuditPeriodSelection {
  mode: AuditPeriodMode;
  year?: string;
  month?: string; // YYYY-MM
  label?: string;
}

/**
 * Extracts normalized date/year/month metadata from an AuditRowItem
 */
export function getAuditRowPeriodInfo(row: AuditRowItem): {
  year: string;
  mesAnoKey: string;
  mesAnoLabel: string;
} {
  const rawData = row.rawData || {};
  const candidates = [
    row.date,
    rawData.dataReferencia,
    rawData.dataIso,
    rawData.data,
    rawData.dataPagamento,
  ].filter(Boolean);

  // Ano de referência a partir dos identificadores do documento (ex: 2025OB..., 2026NL..., nome do arquivo)
  const docPool = [row.ob, row.pp, row.documentNumber, row.sourceFileName].filter(Boolean).join(' ');
  const docYearMatch = docPool.match(/\b(202\d)(?:NL|PP|OB|NE)\d+/i) || docPool.match(/\b(202\d)\b/);
  const inferredDocYear = docYearMatch ? docYearMatch[1] : '';

  for (const cand of candidates) {
    const info = parseDateToMonthInfo(cand);
    if (info.mesAnoKey) {
      return {
        year: info.mesAnoKey.slice(0, 4),
        mesAnoKey: info.mesAnoKey,
        mesAnoLabel: info.mesAnoLabel,
      };
    }
    const str = String(cand).trim();
    const dmOnly = str.match(/^(\d{1,2})[\/\-\.](\d{1,2})$/);
    if (dmOnly) {
      const yr = inferredDocYear || String(new Date().getFullYear());
      const infoWithYear = parseDateToMonthInfo(
        `${dmOnly[1].padStart(2, '0')}/${dmOnly[2].padStart(2, '0')}/${yr}`
      );
      if (infoWithYear.mesAnoKey) {
        return {
          year: yr,
          mesAnoKey: infoWithYear.mesAnoKey,
          mesAnoLabel: infoWithYear.mesAnoLabel,
        };
      }
    }
  }

  if (inferredDocYear) {
    return {
      year: inferredDocYear,
      mesAnoKey: '',
      mesAnoLabel: '',
    };
  }

  return { year: '', mesAnoKey: '', mesAnoLabel: '' };
}

/**
 * Filters a CompanyAuditSummary by the selected period (Completo, Total Anual, or Mensal)
 * and recalculates all KPI card totals consistently for that slice.
 */
export function filterAuditSummaryByPeriod(
  summary: CompanyAuditSummary,
  period?: AuditPeriodSelection
): CompanyAuditSummary {
  if (!period || period.mode === 'completo') {
    return summary;
  }

  const filteredRows = summary.allRows.filter((row) => {
    const pInfo = getAuditRowPeriodInfo(row);
    if (period.mode === 'anual') {
      if (!period.year) return true;
      return pInfo.year === period.year;
    }
    if (period.mode === 'mensal') {
      if (!period.month) return true;
      return pInfo.mesAnoKey === period.month;
    }
    return true;
  });

  let ppProntasValue = 0;
  let ppProntasCount = 0;
  let ppProntasAOValue = 0;
  let ppProntasAOCount = 0;
  let outrasObsEmTransitoValue = 0;
  let outrasObsEmTransitoCount = 0;
  let aPagarSemObValue = 0;
  let aPagarSemObCount = 0;
  let problemaBancoValue = 0;
  let problemaBancoCount = 0;
  let pagoAguardandoPpValue = 0;
  let pagoAguardandoPpCount = 0;
  let ppncAntigasCount = 0;
  let ppncAntigasValue = 0;
  let ppncSemDataCount = 0;
  let ppncSemDataValue = 0;
  let encerradasCount = 0;
  let staleQueueNlCount = 0;
  let staleQueueNlValue = 0;
  let incompleteAOCount = 0;
  let incompleteAOValue = 0;
  let enviadasBancoValue = 0;
  let enviadasBancoCount = 0;
  let liqObedeceValue = 0;
  let liqObedeceCount = 0;
  let liqNaoObedeceValue = 0;
  let liqNaoObedeceCount = 0;
  let outrosNaoBancoValue = 0;
  let bancoRecordsCount = 0;
  let bancoConfirmedCount = 0;
  let bancoConfirmedValue = 0;
  let bancoPendingAOCount = 0;
  let bancoPendingAOValue = 0;
  let quebraOrdemCount = 0;
  let quebraOrdemValue = 0;

  filteredRows.forEach((row) => {
    const val = row.value || 0;
    const tipo = row.sourceType === 'status_banco' ? 'OB' : 'PP';
    const grupo =
      row.situacaoGrupo ||
      classifySituacaoSigef(row.situacaoSigla || row.status || '', tipo).grupo;
    const rowPaid = contaComoPago({ grupo });

    if (row.sourceType === 'base_pps' || row.sourceType === 'pp_prontas') {
      if (grupo === 'encerrada') {
        encerradasCount++;
      } else if (grupo === 'problema_banco') {
        problemaBancoCount++;
        problemaBancoValue += val;
      } else if (grupo === 'a_pagar') {
        aPagarSemObCount++;
        aPagarSemObValue += val;
      } else if (grupo === 'pago_aguardando_pp') {
        pagoAguardandoPpCount++;
        pagoAguardandoPpValue += val;
        if (row.isPpncAntiga) {
          ppncAntigasCount++;
          ppncAntigasValue += val;
        } else if (row.isPpncSemData) {
          ppncSemDataCount++;
          ppncSemDataValue += val;
        }
        if (rowPaid) {
          enviadasBancoValue += val;
          enviadasBancoCount++;
        }
      } else if (rowPaid) {
        enviadasBancoValue += val;
        enviadasBancoCount++;
      } else if (row.isIncompleteAO) {
        incompleteAOCount++;
        incompleteAOValue += val;
      } else if (grupo === 'em_andamento') {
        const sigla =
          row.situacaoSigla ||
          classifySituacaoSigef(row.status || '', tipo).sigla;
        if (sigla === 'AO') {
          ppProntasValue += val;
          ppProntasCount++;
          ppProntasAOValue += val;
          ppProntasAOCount++;
        } else {
          outrasObsEmTransitoValue += val;
          outrasObsEmTransitoCount++;
        }
      }
    } else if (row.sourceType === 'obedece') {
      if (row.isStaleQueueNl) {
        staleQueueNlCount++;
        staleQueueNlValue += val;
      } else {
        liqObedeceValue += val;
        liqObedeceCount++;
      }
    } else if (row.sourceType === 'nao_obedece') {
      if (row.isStaleQueueNl) {
        staleQueueNlCount++;
        staleQueueNlValue += val;
      } else {
        liqNaoObedeceValue += val;
        liqNaoObedeceCount++;
      }
    } else if (row.sourceType === 'pagamentos_emitidos') {
      quebraOrdemCount++;
      quebraOrdemValue += val;
    } else if (row.sourceType === 'status_banco') {
      bancoRecordsCount++;
      if (!row.situacaoGrupo && !row.situacaoSigla) {
        // OB sem vínculo na Base de PPs — apenas informativa
      } else if (grupo === 'encerrada') {
        encerradasCount++;
      } else if (grupo === 'problema_banco') {
        problemaBancoCount++;
        problemaBancoValue += val;
      } else if (grupo === 'pago_aguardando_pp') {
        pagoAguardandoPpCount++;
        pagoAguardandoPpValue += val;
        if (row.isPpncAntiga) {
          ppncAntigasCount++;
          ppncAntigasValue += val;
        } else if (row.isPpncSemData) {
          ppncSemDataCount++;
          ppncSemDataValue += val;
        }
        if (rowPaid) {
          bancoConfirmedCount++;
          bancoConfirmedValue += val;
        }
      } else if (rowPaid) {
        bancoConfirmedCount++;
        bancoConfirmedValue += val;
      } else if (grupo === 'em_andamento') {
        bancoPendingAOCount++;
        bancoPendingAOValue += val;
      }
    } else if (row.sourceType === 'natureza_despesa' || row.sourceType === 'publicacao') {
      // Excluded from consolidated financial value
    } else {
      if (rowPaid) {
        enviadasBancoValue += val;
        enviadasBancoCount++;
      } else {
        outrosNaoBancoValue += val;
      }
    }
  });

  const totalConsolidatedValue =
    ppProntasAOValue + liqObedeceValue + liqNaoObedeceValue + outrosNaoBancoValue;

  return {
    ...summary,
    totalConsolidatedValue,
    ppProntasValue,
    ppProntasCount,
    ppProntasAOValue,
    ppProntasAOCount,
    outrasObsEmTransitoValue,
    outrasObsEmTransitoCount,
    aPagarSemObValue,
    aPagarSemObCount,
    problemaBancoValue,
    problemaBancoCount,
    pagoAguardandoPpValue,
    pagoAguardandoPpCount,
    ppncAntigasCount,
    ppncAntigasValue,
    ppncSemDataCount,
    ppncSemDataValue,
    encerradasCount,
    staleQueueNlCount,
    staleQueueNlValue,
    incompleteAOCount,
    incompleteAOValue,
    enviadasBancoValue,
    enviadasBancoCount,
    liqObedeceValue,
    liqObedeceCount,
    liqNaoObedeceValue,
    liqNaoObedeceCount,
    bancoRecordsCount,
    bancoConfirmedCount,
    bancoConfirmedValue,
    bancoPendingAOCount,
    bancoPendingAOValue,
    quebraOrdemCount,
    quebraOrdemValue,
    allRows: filteredRows,
  };
}

/**
 * Groups paid bank orders by month and separates confirmed payments from pending in-progress orders.
 * Deduplicates by PP first (so one OB paying multiple PPs sums every PP without discarding values),
 * falling back to OB only when no PP number is present.
 */
export function computeMonthlyPaymentsBreakdown(summary: CompanyAuditSummary): CompanyPaymentsAuditBreakdown {
  const map = new Map<string, { mesAnoKey: string; mesAnoLabel: string; count: number; total: number }>();
  let totalPago = 0;
  let totalPendenteAO = 0;
  let semDataCount = 0;
  let semDataTotal = 0;
  let pagoAguardandoPpCount = 0;
  let pagoAguardandoPpTotal = 0;

  type OrderItem = {
    id: string;
    ob: string;
    pp: string;
    data: string;
    valor: number;
    situacao: string;
    fonteRecurso: string;
    isPagoAguardandoPp?: boolean;
  };

  const confirmedByKey = new Map<string, OrderItem>();
  const pendingAoByKey = new Map<string, OrderItem>();

  summary.allRows.forEach((r) => {
    if (
      r.sourceType === 'natureza_despesa' ||
      r.sourceType === 'publicacao' ||
      r.sourceType === 'obedece' ||
      r.sourceType === 'nao_obedece' ||
      r.isIncompleteAO ||
      r.isStaleQueueNl
    ) {
      return;
    }

    const rawData = r.rawData || {};
    const tipo = r.sourceType === 'status_banco' ? 'OB' : 'PP';
    // OB sem vínculo na Base de PPs não entra nos totais de pago nem em andamento
    if (r.sourceType === 'status_banco' && !r.situacaoGrupo && !r.situacaoSigla) {
      return;
    }
    const sitInfo = r.situacaoGrupo
      ? { grupo: r.situacaoGrupo, descricao: r.situacaoDescricao || r.status || '' }
      : classifySituacaoSigef(r.situacaoSigla || rawData.situacao || r.status || '', tipo);

    if (
      sitInfo.grupo === 'encerrada' ||
      sitInfo.grupo === 'problema_banco' ||
      sitInfo.grupo === 'desconhecida' ||
      sitInfo.grupo === 'a_pagar'
    ) {
      return;
    }

    const isConfirmed = contaComoPago(sitInfo);
    const isInProgress = sitInfo.grupo === 'em_andamento';

    let obNum = r.ob || rawData.ob || '';
    let ppNum = r.pp || rawData.pp || '';
    if (!obNum) {
      const obMatch =
        r.documentNumber.match(/\b\d{4}OB\d+\b/i) ||
        r.documentNumber.match(/\bOB\s*[:#]?\s*([A-Z0-9]+)\b/i);
      if (obMatch) obNum = obMatch[1] || obMatch[0];
    }
    if (!ppNum) {
      const ppMatch =
        r.documentNumber.match(/\b\d{4}PP\d+\b/i) ||
        r.documentNumber.match(/\bPP\s*[:#]?\s*([A-Z0-9]+)\b/i);
      if (ppMatch) ppNum = ppMatch[1] || ppMatch[0];
    }

    const rowDate =
      r.date ||
      rawData.dataReferencia ||
      rawData.dataIso ||
      rawData.data ||
      rawData.dataPagamento ||
      '-';
    const rowFonte = r.fonteRecurso || rawData.fonteRecurso || '';
    const normPp = String(ppNum || '').toUpperCase().replace(/[^A-Z0-9]/g, '');
    const normOb = normalizeObKey(obNum || r.documentNumber);

    if (isConfirmed && r.value > 0) {
      // Chave primária = PP (uma OB pode pagar várias PPs). Só usa OB quando não houver PP.
      const dedupeKey = normPp
        ? `PP_${normPp}`
        : normOb
        ? `OB_${normOb}_${Math.round(r.value * 100)}`
        : `DOC_${String(r.documentNumber || r.id).toUpperCase().replace(/[^A-Z0-9]/g, '')}_${Math.round(r.value * 100)}`;

      const candidate: OrderItem = {
        id: r.id,
        ob: obNum || r.documentNumber || 'OB Confirmada',
        pp: ppNum || '-',
        data: rowDate,
        valor: r.value,
        situacao: sitInfo.descricao || r.status || 'Confirmada banco',
        fonteRecurso: rowFonte,
        isPagoAguardandoPp: sitInfo.grupo === 'pago_aguardando_pp',
      };

      const existing = confirmedByKey.get(dedupeKey);
      if (!existing) {
        confirmedByKey.set(dedupeKey, candidate);
      } else {
        const existingHasFullDate = Boolean(parseDateToMonthInfo(existing.data).mesAnoKey);
        const candidateHasFullDate = Boolean(parseDateToMonthInfo(candidate.data).mesAnoKey);
        const mergedDate =
          !existingHasFullDate && candidateHasFullDate
            ? candidate.data
            : existing.data && existing.data !== '-'
            ? existing.data
            : candidate.data;
        const mergedPp =
          existing.pp && existing.pp !== '-' ? existing.pp : candidate.pp;
        const mergedFonte =
          existing.fonteRecurso && existing.fonteRecurso !== '-'
            ? existing.fonteRecurso
            : candidate.fonteRecurso;
        confirmedByKey.set(dedupeKey, {
          ...existing,
          data: mergedDate,
          pp: mergedPp,
          fonteRecurso: mergedFonte,
          isPagoAguardandoPp: existing.isPagoAguardandoPp ?? candidate.isPagoAguardandoPp,
        });
      }
    } else if (isInProgress && r.value > 0) {
      const pendingKey = normPp
        ? `PP_${normPp}`
        : normOb
        ? `OB_${normOb}_${Math.round(r.value * 100)}`
        : r.id;

      if (!pendingAoByKey.has(pendingKey)) {
        pendingAoByKey.set(pendingKey, {
          id: r.id,
          ob: obNum || (r.documentNumber.includes('OB') ? r.documentNumber : '-'),
          pp: ppNum || (r.documentNumber.includes('PP') ? r.documentNumber : r.documentNumber),
          data: rowDate,
          valor: r.value,
          situacao: sitInfo.descricao || r.status || 'Em andamento',
          fonteRecurso: rowFonte,
        });
      }
    }
  });

  const confirmedBankOrders = Array.from(confirmedByKey.values());
  const pendingAoBankOrders = Array.from(pendingAoByKey.values());

  confirmedBankOrders.forEach((ob) => {
    totalPago += ob.valor;
    if (ob.isPagoAguardandoPp) {
      pagoAguardandoPpCount += 1;
      pagoAguardandoPpTotal += ob.valor;
    }
    const dInfo = parseDateToMonthInfo(ob.data);
    if (!dInfo.mesAnoKey) {
      semDataCount += 1;
      semDataTotal += ob.valor;
    }
    const key = dInfo.mesAnoKey || 'sem_data';
    const label = dInfo.mesAnoLabel || 'Sem data';

    const existing = map.get(key) || {
      mesAnoKey: key,
      mesAnoLabel: label,
      count: 0,
      total: 0,
    };
    existing.count += 1;
    existing.total += ob.valor;
    map.set(key, existing);
  });

  pendingAoBankOrders.forEach((ob) => {
    totalPendenteAO += ob.valor;
  });

  const monthlyList = Array.from(map.values()).sort((a, b) => {
    if (a.mesAnoKey === 'sem_data') return 1;
    if (b.mesAnoKey === 'sem_data') return -1;
    return a.mesAnoKey.localeCompare(b.mesAnoKey);
  });

  const totalLiquidado = (summary.liqObedeceValue || 0) + (summary.liqNaoObedeceValue || 0);

  return {
    monthlyList,
    confirmedBankOrders,
    pendingAoBankOrders,
    totalPago,
    totalPendenteAO,
    totalLiquidado,
    semDataCount,
    semDataTotal: Math.round(semDataTotal * 100) / 100,
    pagoAguardandoPpCount,
    pagoAguardandoPpTotal: Math.round(pagoAguardandoPpTotal * 100) / 100,
  };
}

/**
 * Exports complete company audit report to formatted Excel sheet with colors and merged headers
 */
export async function exportCompanyAuditToExcel(summary: CompanyAuditSummary) {
  const XLSX = await loadXlsx();
  const { monthlyList, confirmedBankOrders, pendingAoBankOrders, totalPago, totalPendenteAO, totalLiquidado } =
    computeMonthlyPaymentsBreakdown(summary);

  const metaSheetData: any[][] = [
    ['GOVERNO DO ESTADO DO RIO GRANDE DO NORTE — SESAP / FES'],
    ['EXTRATO FINANCEIRO E AUDITORIA DE FORNECEDOR'],
    ['Emitido em: ' + new Date().toLocaleString('pt-BR')],
    [],
    ['DADOS DO FORNECEDOR / CREDOR', ''],
    ['Razão Social / Favorecido:', summary.supplierName],
    ['CNPJ / CPF:', summary.cnpj],
    [],
    ['RESUMO GERAL', 'VALOR (R$)', 'QTD REGISTROS'],
    ['Total', summary.totalConsolidatedValue, summary.allRows.length],
    ['Total Liquidado (Obedece)', summary.liqObedeceValue, summary.liqObedeceCount],
    ['Total Liquidado (Não Obedece)', summary.liqNaoObedeceValue, summary.liqNaoObedeceCount],
    ['Total Geral Liquidado (Obedece + Não Obedece)', totalLiquidado, summary.liqObedeceCount + summary.liqNaoObedeceCount],
    [LABEL_OB_AO, summary.ppProntasAOValue || 0, summary.ppProntasAOCount || 0],
    ['Total Pago Confirmado no Banco', totalPago, confirmedBankOrders.length],
    [],
    ['DIVISÃO MENSAL DOS PAGAMENTOS EFETUADOS', 'QTD PAGAMENTOS', 'TOTAL PAGO (R$)'],
  ];

  if (monthlyList.length > 0) {
    monthlyList.forEach((m) => {
      metaSheetData.push([m.mesAnoLabel, m.count, m.total]);
    });
    metaSheetData.push(['TOTAL PAGO ACUMULADO', monthlyList.reduce((acc, it) => acc + it.count, 0), totalPago]);
  } else {
    metaSheetData.push(['Nenhum pagamento bancário registrado com data', 0, 0]);
  }

  // Confirmed Bank Orders sheet data (Situação estritamente em sigla SIGEF)
  const obsConfirmadasRows = confirmedBankOrders.map((ob, i) => ({
    'ITEM': i + 1,
    'DATA': ob.data,
    'ORDEM BANCÁRIA (OB)': ob.ob,
    'PREPARAÇÃO (PP)': ob.pp,
    'VALOR PAGO (R$)': ob.valor,
    'SITUAÇÃO': extractSigefSituacaoSigla(ob.situacao),
    'FONTE DE RECURSO': ob.fonteRecurso || '-',
  }));

  // Pending AO Bank Orders sheet data (Situação estritamente em sigla SIGEF)
  const obsAORows = pendingAoBankOrders.map((ob, i) => ({
    'ITEM': i + 1,
    'DATA': ob.data,
    'ORDEM BANCÁRIA / DOC': ob.ob,
    'PREPARAÇÃO (PP)': ob.pp,
    'VALOR PENDENTE (R$)': ob.valor,
    'SITUAÇÃO': extractSigefSituacaoSigla(ob.situacao || 'AO'),
    'FONTE DE RECURSO': ob.fonteRecurso || '-',
  }));

  // Liquidations sheet data (Situação estritamente em sigla SIGEF)
  const liquidacoesRows = summary.allRows
    .filter((r) => r.sourceType === 'obedece' || r.sourceType === 'nao_obedece')
    .map((r, i) => ({
      'ITEM': i + 1,
      'FILA / LIQUIDAÇÃO': r.sourceLabel,
      'NÚMERO DA LIQUIDAÇÃO (NL)': formatCleanNL(r.documentNumber),
      'VALOR BRUTO (R$)': r.value,
      'SITUAÇÃO': extractSigefSituacaoSigla(r.status || 'LI'),
      'FONTE DE RECURSO': r.fonteRecurso || '-',
      'ARQUIVO DE ORIGEM': r.sourceFileName,
    }));

  // All records sheet data (Situação estritamente em sigla SIGEF)
  const rowsData = summary.allRows.map((r, i) => ({
    'ITEM': i + 1,
    'ORIGEM / LIQUIDAÇÃO': r.sourceLabel,
    'NÚMERO DO DOCUMENTO / NL': formatCleanNL(r.documentNumber),
    'DATA': r.date || '-',
    'VALOR (R$)': r.value,
    'SITUAÇÃO': extractSigefSituacaoSigla(r.status),
    'FONTE DE RECURSO': r.fonteRecurso || '-',
    'ARQUIVO DE ORIGEM': r.sourceFileName,
  }));

  const workbook = XLSX.utils.book_new();

  // Create Resumo Sheet
  const summaryWs = XLSX.utils.aoa_to_sheet(metaSheetData);
  summaryWs['!cols'] = [{ wch: 45 }, { wch: 25 }, { wch: 20 }];
  summaryWs['!merges'] = [
    { s: { r: 0, c: 0 }, e: { r: 0, c: 2 } },
    { s: { r: 1, c: 0 }, e: { r: 1, c: 2 } },
    { s: { r: 2, c: 0 }, e: { r: 2, c: 2 } },
  ];
  XLSX.utils.book_append_sheet(workbook, summaryWs, 'Resumo Financeiro');

  // Create Confirmed OBs Sheet
  if (obsConfirmadasRows.length > 0) {
    const obWs = XLSX.utils.json_to_sheet(obsConfirmadasRows);
    obWs['!cols'] = [
      { wch: 6 },
      { wch: 15 },
      { wch: 26 },
      { wch: 24 },
      { wch: 20 },
      { wch: 28 },
      { wch: 20 },
    ];
    XLSX.utils.book_append_sheet(workbook, obWs, 'OBs Pagas Confirmadas');
  }

  // Create Pending AO OBs Sheet
  if (obsAORows.length > 0) {
    const aoWs = XLSX.utils.json_to_sheet(obsAORows);
    aoWs['!cols'] = [
      { wch: 6 },
      { wch: 15 },
      { wch: 26 },
      { wch: 24 },
      { wch: 20 },
      { wch: 28 },
      { wch: 20 },
    ];
    XLSX.utils.book_append_sheet(workbook, aoWs, 'OBs Pendentes (AO)');
  }

  // Create Liquidations Sheet
  if (liquidacoesRows.length > 0) {
    const liqWs = XLSX.utils.json_to_sheet(liquidacoesRows);
    liqWs['!cols'] = [
      { wch: 6 },
      { wch: 26 },
      { wch: 28 },
      { wch: 20 },
      { wch: 18 },
      { wch: 20 },
      { wch: 30 },
    ];
    XLSX.utils.book_append_sheet(workbook, liqWs, 'Liquidações');
  }

  // Create All Occurrences Sheet
  const rowsWs = XLSX.utils.json_to_sheet(rowsData);
  rowsWs['!cols'] = [
    { wch: 6 },
    { wch: 26 },
    { wch: 28 },
    { wch: 15 },
    { wch: 20 },
    { wch: 22 },
    { wch: 20 },
    { wch: 30 },
  ];
  XLSX.utils.book_append_sheet(workbook, rowsWs, 'Extrato Completo');

  const safeFileName = `Extrato_${summary.supplierName.substring(0, 30).replace(/[^a-zA-Z0-9]/g, '_')}_${new Date().toISOString().slice(0, 10)}.xlsx`;
  XLSX.writeFile(workbook, safeFileName);
}

/**
 * Generates an official, publication-ready PDF report for the Supplier statement
 * showing total liquidated, confirmed paid bank orders, pending AO orders, and monthly breakdown.
 */
export async function exportCompanyAuditToPdf(
  summary: CompanyAuditSummary,
  periodSelection?: AuditPeriodSelection
) {
  const { jsPDF, autoTable } = await loadJsPdf();
  const effectiveSummary = periodSelection
    ? filterAuditSummaryByPeriod(summary, periodSelection)
    : summary;

  const periodLabel =
    periodSelection?.label ||
    (periodSelection?.mode === 'anual'
      ? `Total Anual (${periodSelection.year || new Date().getFullYear()})`
      : periodSelection?.mode === 'mensal'
      ? `Mensal (${periodSelection.month || 'Todos'})`
      : 'Completo (Todos os Registros)');

  const doc = new jsPDF({
    orientation: 'portrait',
    unit: 'mm',
    format: 'a4',
  });

  const pageWidth = doc.internal.pageSize.getWidth();
  const pageHeight = doc.internal.pageSize.getHeight();
  const marginX = 14;

  const { monthlyList, confirmedBankOrders, pendingAoBankOrders, totalPago, totalPendenteAO, totalLiquidado } =
    computeMonthlyPaymentsBreakdown(effectiveSummary);

  // 1. Institutional Header
  doc.setFillColor(6, 29, 21); // #061d15
  doc.rect(0, 0, pageWidth, 28, 'F');

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(11);
  doc.setTextColor(255, 255, 255);
  doc.text('GOVERNO DO ESTADO DO RIO GRANDE DO NORTE', marginX, 9);

  doc.setFont('helvetica', 'normal');
  doc.setFontSize(8.5);
  doc.setTextColor(167, 243, 208); // Emerald 200
  doc.text('SECRETARIA DE ESTADO DA SAÚDE PÚBLICA — SESAP / FES', marginX, 15);

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(10);
  doc.setTextColor(255, 255, 255);
  doc.text('EXTRATO DE LIQUIDAÇÕES E PAGAMENTOS POR FORNECEDOR', marginX, 22);

  const emissaoStr = new Date().toLocaleDateString('pt-BR') + ' às ' + new Date().toLocaleTimeString('pt-BR');
  doc.setFontSize(7.5);
  doc.setTextColor(209, 250, 229);
  doc.text(`Emissão: ${emissaoStr}`, pageWidth - marginX, 22, { align: 'right' });

  let curY = 34;

  // 2. Creditor Details Block - "TOTAL:" strictly without "CONSOLIDADO"
  doc.setFillColor(248, 250, 252); // Slate 50
  doc.setDrawColor(226, 232, 240); // Slate 200
  doc.roundedRect(marginX, curY, pageWidth - marginX * 2, 24, 2, 2, 'FD');

  doc.setFont('helvetica', 'bold');
  doc.setFontSize(8.5);
  doc.setTextColor(15, 23, 42);
  doc.text('CREDOR / FAVORECIDO:', marginX + 4, curY + 6);
  doc.setFont('helvetica', 'normal');
  doc.text(effectiveSummary.supplierName, marginX + 44, curY + 6);

  doc.setFont('helvetica', 'bold');
  doc.text('CNPJ / CPF:', marginX + 4, curY + 13);
  doc.setFont('helvetica', 'normal');
  doc.text(effectiveSummary.cnpj, marginX + 24, curY + 13);

  doc.setFont('helvetica', 'bold');
  doc.text('PERÍODO:', marginX + 4, curY + 20);
  doc.setFont('helvetica', 'normal');
  doc.setTextColor(51, 65, 85);
  doc.text(periodLabel, marginX + 22, curY + 20);

  doc.setFont('helvetica', 'bold');
  doc.setTextColor(15, 23, 42);
  doc.text('VALOR TOTAL:', marginX + 108, curY + 13);
  doc.setFont('helvetica', 'bold');
  doc.setTextColor(6, 78, 59); // Emerald 900
  doc.text(formatBRL(effectiveSummary.totalConsolidatedValue), marginX + 134, curY + 13);

  curY += 29;

  // 3. Consolidated Totals KPI Boxes (4 boxes side-by-side)
  const kpiBoxWidth = (pageWidth - marginX * 2 - 9) / 4;

  // Box 1: Ordens bancárias - AO
  doc.setFillColor(236, 253, 245); // Emerald 50
  doc.setDrawColor(167, 243, 208);
  doc.roundedRect(marginX, curY, kpiBoxWidth, 16, 2, 2, 'FD');
  doc.setFontSize(6.5);
  doc.setFont('helvetica', 'bold');
  doc.setTextColor(6, 95, 70);
  doc.text(LABEL_OB_AO_UPPER, marginX + 2.5, curY + 5);
  doc.setFontSize(8.5);
  doc.text(formatBRL(effectiveSummary.ppProntasAOValue || 0), marginX + 2.5, curY + 12);

  // Box 2: Liquidado Obedece
  doc.setFillColor(239, 246, 255); // Blue 50
  doc.setDrawColor(191, 219, 254);
  doc.roundedRect(marginX + kpiBoxWidth + 3, curY, kpiBoxWidth, 16, 2, 2, 'FD');
  doc.setFontSize(6.5);
  doc.setFont('helvetica', 'bold');
  doc.setTextColor(30, 64, 175); // Blue 800
  doc.text('LIQUIDADO - OBEDECE', marginX + kpiBoxWidth + 5.5, curY + 5);
  doc.setFontSize(8.5);
  doc.text(formatBRL(effectiveSummary.liqObedeceValue), marginX + kpiBoxWidth + 5.5, curY + 12);

  // Box 3: Liquidado Não Obedece
  doc.setFillColor(254, 243, 199); // Amber 50
  doc.setDrawColor(253, 230, 138);
  doc.roundedRect(marginX + (kpiBoxWidth + 3) * 2, curY, kpiBoxWidth, 16, 2, 2, 'FD');
  doc.setFontSize(6.5);
  doc.setFont('helvetica', 'bold');
  doc.setTextColor(146, 64, 14); // Amber 800
  doc.text('LIQ. NÃO OBEDECE', marginX + (kpiBoxWidth + 3) * 2 + 2.5, curY + 5);
  doc.setFontSize(8.5);
  doc.text(formatBRL(effectiveSummary.liqNaoObedeceValue), marginX + (kpiBoxWidth + 3) * 2 + 2.5, curY + 12);

  // Box 4: Total Pago Confirmado no Banco
  doc.setFillColor(240, 253, 250); // Teal 50
  doc.setDrawColor(153, 246, 228);
  doc.roundedRect(marginX + (kpiBoxWidth + 3) * 3, curY, kpiBoxWidth, 16, 2, 2, 'FD');
  doc.setFontSize(6.5);
  doc.setFont('helvetica', 'bold');
  doc.setTextColor(17, 94, 89); // Teal 800
  doc.text('PAGO NO BANCO (OBS)', marginX + (kpiBoxWidth + 3) * 3 + 2.5, curY + 5);
  doc.setFontSize(8.5);
  doc.text(formatBRL(totalPago), marginX + (kpiBoxWidth + 3) * 3 + 2.5, curY + 12);

  curY += 21;

  // Helper for checking page breaks cleanly
  function ensurePageSpace(neededHeight: number) {
    if (curY + neededHeight > pageHeight - 20) {
      doc.addPage();
      curY = 20;
    }
  }

  // 4. Section 1: ORDENS BANCÁRIAS CONFIRMADAS NO BANCO (PAGO)
  ensurePageSpace(35);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(8.5);
  doc.setTextColor(6, 95, 70);
  doc.text('1. ORDENS BANCÁRIAS CONFIRMADAS NO BANCO (VALORES PAGOS)', marginX, curY);
  curY += 3.5;

  const confirmedBody: any[] = confirmedBankOrders.map((ob, idx) => [
    idx + 1,
    ob.data || '-',
    ob.ob || 'OB Confirmada',
    ob.pp || '-',
    formatBRL(ob.valor),
    extractSigefSituacaoSigla(ob.situacao || 'CB'),
    ob.fonteRecurso || '-',
  ]);

  if (confirmedBody.length === 0) {
    confirmedBody.push([
      { content: 'Nenhuma ordem bancária confirmada registrada para este fornecedor', colSpan: 7, styles: { halign: 'center', textColor: [100, 116, 139] } }
    ]);
  } else {
    // Totalizer row with wide colSpan to eliminate word breaks (no "TO TAL")
    confirmedBody.push([
      { content: 'TOTAL PAGO NO BANCO:', colSpan: 4, styles: { halign: 'right', fontStyle: 'bold', fillColor: [236, 253, 245], textColor: [6, 95, 70] } },
      { content: formatBRL(totalPago), styles: { halign: 'right', fontStyle: 'bold', fillColor: [236, 253, 245], textColor: [6, 95, 70] } },
      { content: confirmedBankOrders.length === 1 ? '1 OB' : `${confirmedBankOrders.length} OBs`, colSpan: 2, styles: { halign: 'center', fontStyle: 'bold', fillColor: [236, 253, 245], textColor: [6, 95, 70] } },
    ]);
  }

  autoTable(doc, {
    startY: curY,
    head: [['#', 'DATA', 'ORDEM BANCÁRIA (OB)', 'PREPARAÇÃO (PP)', 'VALOR PAGO (R$)', 'SITUAÇÃO', 'FONTE']],
    body: confirmedBody,
    theme: 'grid',
    headStyles: {
      fillColor: [6, 78, 59], // Emerald 900
      textColor: [255, 255, 255],
      fontSize: 7,
      fontStyle: 'bold',
      halign: 'center',
    },
    bodyStyles: {
      fontSize: 7,
      textColor: [30, 41, 59],
    },
    columnStyles: {
      0: { cellWidth: 8, halign: 'center' },
      1: { cellWidth: 20, halign: 'center' },
      2: { cellWidth: 36, halign: 'left', fontStyle: 'bold' },
      3: { cellWidth: 34, halign: 'left' },
      4: { cellWidth: 34, halign: 'right', fontStyle: 'bold' },
      5: { cellWidth: 18, halign: 'center', fontStyle: 'bold' },
      6: { cellWidth: 32, halign: 'center' },
    },
    margin: { left: marginX, right: marginX },
  });

  curY = (doc as any).lastAutoTable.finalY + 7;

  // 5. Section 2: ORDENS BANCÁRIAS E PPS EM SITUAÇÃO AO (PENDENTE)
  ensurePageSpace(35);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(8.5);
  doc.setTextColor(194, 65, 12);
  doc.text('2. ORDENS BANCÁRIAS E PPS EM SITUAÇÃO AO (PENDENTE)', marginX, curY);
  curY += 3.5;

  const pendingBody: any[] = pendingAoBankOrders.map((ob, idx) => [
    idx + 1,
    ob.data || '-',
    ob.ob || '-',
    ob.pp || '-',
    formatBRL(ob.valor),
    extractSigefSituacaoSigla(ob.situacao || 'AO'),
    ob.fonteRecurso || '-',
  ]);

  if (pendingBody.length === 0) {
    pendingBody.push([
      { content: 'Nenhuma ordem bancária ou PP pendente em situação AO', colSpan: 7, styles: { halign: 'center', textColor: [100, 116, 139] } }
    ]);
  } else {
    // Totalizer row with wide colSpan to eliminate word breaks
    pendingBody.push([
      { content: 'TOTAL PENDENTE (AO):', colSpan: 4, styles: { halign: 'right', fontStyle: 'bold', fillColor: [254, 243, 199], textColor: [146, 64, 14] } },
      { content: formatBRL(totalPendenteAO), styles: { halign: 'right', fontStyle: 'bold', fillColor: [254, 243, 199], textColor: [146, 64, 14] } },
      { content: pendingAoBankOrders.length === 1 ? '1 item' : `${pendingAoBankOrders.length} itens`, colSpan: 2, styles: { halign: 'center', fontStyle: 'bold', fillColor: [254, 243, 199], textColor: [146, 64, 14] } },
    ]);
  }

  autoTable(doc, {
    startY: curY,
    head: [['#', 'DATA', 'ORDEM BANCÁRIA / DOC', 'PREPARAÇÃO (PP)', 'VALOR PENDENTE (R$)', 'SITUAÇÃO', 'FONTE']],
    body: pendingBody,
    theme: 'grid',
    headStyles: {
      fillColor: [180, 83, 9], // Amber 700
      textColor: [255, 255, 255],
      fontSize: 7,
      fontStyle: 'bold',
      halign: 'center',
    },
    bodyStyles: {
      fontSize: 7,
      textColor: [30, 41, 59],
    },
    columnStyles: {
      0: { cellWidth: 8, halign: 'center' },
      1: { cellWidth: 20, halign: 'center' },
      2: { cellWidth: 36, halign: 'left', fontStyle: 'bold' },
      3: { cellWidth: 34, halign: 'left' },
      4: { cellWidth: 34, halign: 'right', fontStyle: 'bold' },
      5: { cellWidth: 18, halign: 'center', fontStyle: 'bold' },
      6: { cellWidth: 32, halign: 'center' },
    },
    margin: { left: marginX, right: marginX },
  });

  curY = (doc as any).lastAutoTable.finalY + 7;

  // 6. Section 3: DIVISÃO MENSAL DOS PAGAMENTOS EFETUADOS
  ensurePageSpace(35);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(8.5);
  doc.setTextColor(15, 23, 42);
  doc.text('3. DIVISÃO MENSAL DOS PAGAMENTOS EFETUADOS (ORDENS BANCÁRIAS)', marginX, curY);
  curY += 3.5;

  const monthlyTableBody: any[] = monthlyList.map((m) => [
    m.mesAnoLabel,
    m.count === 1 ? '1 pagamento' : `${m.count} pagamentos`,
    formatBRL(m.total),
    totalPago > 0 ? ((m.total / totalPago) * 100).toFixed(1).replace('.', ',') + '%' : '0%',
  ]);

  if (monthlyTableBody.length === 0) {
    monthlyTableBody.push([
      { content: 'Nenhum pagamento registrado com data', colSpan: 4, styles: { halign: 'center', textColor: [100, 116, 139] } }
    ]);
  } else {
    // Totalizer row with colSpan 2 so label never wraps
    monthlyTableBody.push([
      { content: 'TOTAL GERAL PAGO NO PERÍODO:', colSpan: 2, styles: { halign: 'right', fontStyle: 'bold', fillColor: [236, 253, 245], textColor: [6, 95, 70] } },
      { content: formatBRL(totalPago), styles: { halign: 'right', fontStyle: 'bold', fillColor: [236, 253, 245], textColor: [6, 95, 70] } },
      { content: '100.0%', styles: { halign: 'center', fontStyle: 'bold', fillColor: [236, 253, 245], textColor: [6, 95, 70] } },
    ]);
  }

  autoTable(doc, {
    startY: curY,
    head: [['MÊS / ANO DE PAGAMENTO', 'QUANTIDADE', 'VALOR PAGO (R$)', '% DO PAGO']],
    body: monthlyTableBody,
    theme: 'grid',
    headStyles: {
      fillColor: [6, 29, 21],
      textColor: [255, 255, 255],
      fontSize: 7.5,
      fontStyle: 'bold',
      halign: 'center',
    },
    bodyStyles: {
      fontSize: 7.5,
      textColor: [30, 41, 59],
    },
    columnStyles: {
      0: { cellWidth: 70, halign: 'left' },
      1: { cellWidth: 35, halign: 'center' },
      2: { cellWidth: 45, halign: 'right', fontStyle: 'bold' },
      3: { cellWidth: 32, halign: 'center' },
    },
    margin: { left: marginX, right: marginX },
  });

  curY = (doc as any).lastAutoTable.finalY + 7;

  // 7. Section 4: DEMONSTRATIVO DE LIQUIDAÇÕES (OBEDECE E NÃO OBEDECE)
  ensurePageSpace(35);
  doc.setFont('helvetica', 'bold');
  doc.setFontSize(8.5);
  doc.setTextColor(15, 23, 42);
  doc.text('4. DEMONSTRATIVO DE LIQUIDAÇÕES (OBEDECE E NÃO OBEDECE)', marginX, curY);
  curY += 3.5;

  const liquidacoesRows = effectiveSummary.allRows.filter(
    (r) => r.sourceType === 'obedece' || r.sourceType === 'nao_obedece'
  );

  const liqTableBody: any[] = liquidacoesRows.map((r, idx) => [
    idx + 1,
    r.sourceLabel,
    formatCleanNL(r.documentNumber),
    formatBRL(r.value),
    extractSigefSituacaoSigla(r.status || 'LI'),
    r.fonteRecurso || '-',
  ]);

  if (liqTableBody.length === 0) {
    liqTableBody.push([
      { content: 'Nenhuma liquidação em fila registrada', colSpan: 6, styles: { halign: 'center', textColor: [100, 116, 139] } }
    ]);
  } else {
    // Totalizer row with colSpan 3 (96mm width) so "TOTAL:" NEVER wraps into "TO TAL"
    liqTableBody.push([
      { content: 'TOTAL:', colSpan: 3, styles: { halign: 'right', fontStyle: 'bold', fillColor: [241, 245, 249], textColor: [15, 23, 42] } },
      { content: formatBRL(totalLiquidado), styles: { halign: 'right', fontStyle: 'bold', fillColor: [241, 245, 249], textColor: [15, 23, 42] } },
      { content: liquidacoesRows.length === 1 ? '1 liquidação' : `${liquidacoesRows.length} liquidações`, colSpan: 2, styles: { halign: 'center', fontStyle: 'bold', fillColor: [241, 245, 249], textColor: [15, 23, 42] } },
    ]);
  }

  autoTable(doc, {
    startY: curY,
    head: [['#', 'FILA / LIQUIDAÇÃO', 'NÚMERO DA LIQUIDAÇÃO (NL)', 'VALOR BRUTO (R$)', 'SITUAÇÃO', 'FONTE']],
    body: liqTableBody,
    theme: 'grid',
    headStyles: {
      fillColor: [15, 23, 42], // Slate 900
      textColor: [255, 255, 255],
      fontSize: 7.5,
      fontStyle: 'bold',
      halign: 'center',
    },
    bodyStyles: {
      fontSize: 7,
      textColor: [30, 41, 59],
    },
    columnStyles: {
      0: { cellWidth: 8, halign: 'center' },
      1: { cellWidth: 38, halign: 'left' },
      2: { cellWidth: 44, halign: 'left', fontStyle: 'bold' },
      3: { cellWidth: 36, halign: 'right', fontStyle: 'bold' },
      4: { cellWidth: 20, halign: 'center', fontStyle: 'bold' },
      5: { cellWidth: 36, halign: 'center' },
    },
    margin: { left: marginX, right: marginX },
  });

  // Footer / Page numbers on all pages
  const totalPages = doc.getNumberOfPages();
  for (let i = 1; i <= totalPages; i++) {
    doc.setPage(i);
    doc.setFont('helvetica', 'normal');
    doc.setFontSize(7);
    doc.setTextColor(148, 163, 184); // Slate 400
    doc.text(
      `Painel Financeiro FES/SESAP — Página ${i} de ${totalPages}`,
      marginX,
      pageHeight - 8
    );
    doc.text(
      `Relatório de Extrato de Liquidações e Pagamentos`,
      pageWidth - marginX,
      pageHeight - 8,
      { align: 'right' }
    );
  }

  const periodSlug =
    periodSelection?.mode === 'anual'
      ? `_Anual_${periodSelection.year || ''}`
      : periodSelection?.mode === 'mensal'
      ? `_Mensal_${(periodSelection.month || '').replace(/[^0-9-]/g, '')}`
      : '';
  const safeFileName = `Extrato_Fornecedor_${effectiveSummary.supplierName.substring(0, 25).replace(/[^a-zA-Z0-9]/g, '_')}${periodSlug}_${new Date().toISOString().slice(0, 10)}.pdf`;
  doc.save(safeFileName);
}

