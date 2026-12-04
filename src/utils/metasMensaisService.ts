/**
 * Serviço de Metas Mensais por Fornecedor (Faturamento Médio Mensal / Grupo Gerencial)
 *
 * Regras de negócio:
 * - Importa planilhas (.xlsx / .xls / .csv) do relatório SESAP/RN "Empresas por grupo gerencial - Faturamento médio mensal".
 * - Normaliza CNPJ para 14 dígitos. Quando o CNPJ vier ausente ("-"), vincula por nome normalizado e marca `vinculoPorNome: true`.
 * - NUNCA soma duplicidades de mesmo CNPJ: preserva todos os candidatos em `duplicidades` e seleciona por padrão
 *   o candidato com maior prioridade de Origem do Valor:
 *     1. Contrato mensal
 *     2. Faturamento informado
 *     3. Média gerencial (atualizada / editada)
 *     4. Média mensal de pagamento
 *     5. Média histórica do sistema
 * - Valores "Não informado" / "Sem referência mensal" ficam como `metaMensal: null` ("Sem meta") e são excluídos dos totais.
 * - Persiste em localStorage (+ backup) e sincroniza via cloudSyncService (localPreferences.metasMensais).
 */

import * as XLSX from 'xlsx';
import { parseCurrencyValue } from './excelParser';
import {
  normalizeCnpj14,
  formatCnpj14,
  normalizeSupplierNameForMatching,
} from './documentNormalization';

export const GRUPOS_GERENCIAIS: readonly string[] = [
  'Alimentação e nutrição',
  'Assistência e serviços clínicos',
  'Diagnóstico e laboratório',
  'Hemodiálise e nefrologia',
  'Logística e utilidades',
  'Materiais médico-hospitalares',
  'Medicamentos e insumos',
  'Outros fornecedores',
  'Prioritários / estratégicos',
  'Serviços terceirizados e apoio operacional',
] as const;

export const ORIGENS_VALOR_OPCOES: readonly string[] = [
  'Contrato mensal',
  'Faturamento informado',
  'Média gerencial (editada)',
  'Média mensal de pagamento',
  'Média histórica do sistema',
  'Sem referência mensal',
] as const;

export interface MetaCandidate {
  id: string;
  empresa: string;
  cnpjRaw: string;
  cnpj14: string; // '' quando ausente
  categoria: string;
  metaMensal: number | null; // null = Sem meta ("Não informado" / "Sem referência mensal")
  valorRaw: string;
  origemValor: string;
  grupoGerencial: string;
  prioridadeOrigem: number;
  sheetName?: string;
  rowIndex: number;
}

export interface MetaEntry {
  key: string; // cnpj14 ou `NAME:${normalizedName}`
  empresa: string;
  cnpj14: string;
  cnpjFormatted: string;
  categoria: string;
  metaMensal: number | null;
  origemValor: string;
  grupoGerencial: string;
  vinculoPorNome: boolean;
  selectedCandidateId: string;
  hasDuplicate: boolean;
  duplicateCount: number;
}

export interface MetaDuplicateGroup {
  cnpj14: string;
  cnpjFormatted: string;
  selectedCandidateId: string;
  candidates: MetaCandidate[];
}

export interface ManualMetaOverride {
  key: string; // cnpj14 ou `NAME:${normalizedName}`
  empresa: string;
  cnpj14: string;
  metaMensal: number | null;
  origemValor: string;
  grupoGerencial: string;
  categoria: string;
  updatedAt: number;
}

export interface MetasMensaisStore {
  version: number;
  updatedAt: number;
  importedFileName?: string;
  importedAt?: string;
  entries: MetaEntry[];
  duplicidades: MetaDuplicateGroup[];
  manualOverrides: Record<string, ManualMetaOverride>;
}

export interface MetaImportPreview {
  fileName: string;
  totalRawRows: number;
  entries: MetaEntry[];
  duplicidades: MetaDuplicateGroup[];
  withMetaCount: number;
  semMetaCount: number;
  semCnpjCount: number;
  duplicidadesCount: number;
  gruposDetectados: string[];
  previewRows: MetaCandidate[];
}

export interface ResolvedSupplierMeta {
  metaMensal: number | null;
  origemValor: string;
  grupoGerencial: string;
  categoria: string;
  vinculoPorNome: boolean;
  isManualOverride: boolean;
  hasDuplicate: boolean;
  duplicateCount: number;
  sourceEmpresa: string;
  key: string;
}

const STORAGE_KEY = 'painel_fes_metas_mensais_v1';
const STORAGE_BACKUP_KEY = 'painel_fes_metas_mensais_backup_v1';

function createEmptyStore(): MetasMensaisStore {
  return {
    version: 1,
    updatedAt: 0,
    entries: [],
    duplicidades: [],
    manualOverrides: {},
  };
}

function normText(raw: any): string {
  return String(raw ?? '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/\s+/g, ' ')
    .trim();
}

/**
 * Normaliza o nome do grupo gerencial para um dos 10 grupos oficiais quando houver correspondência.
 */
export function normalizeGrupoGerencial(raw: any): string {
  const s = String(raw ?? '').trim();
  if (!s || s === '-' || s === '—') return 'Outros fornecedores';
  const n = normText(s);
  for (const g of GRUPOS_GERENCIAIS) {
    const ng = normText(g);
    if (n === ng || n.includes(ng) || ng.includes(n)) {
      return g;
    }
  }
  if (n.includes('alimenta') || n.includes('nutric')) return 'Alimentação e nutrição';
  if (n.includes('assistenc') || n.includes('clinic')) return 'Assistência e serviços clínicos';
  if (n.includes('diagnost') || n.includes('laborat')) return 'Diagnóstico e laboratório';
  if (n.includes('hemodial') || n.includes('nefrol')) return 'Hemodiálise e nefrologia';
  if (n.includes('logist') || n.includes('utilid')) return 'Logística e utilidades';
  if (n.includes('materiais') || n.includes('hospitalar')) return 'Materiais médico-hospitalares';
  if (n.includes('medicament') || n.includes('insum')) return 'Medicamentos e insumos';
  if (n.includes('priorit') || n.includes('estrateg')) return 'Prioritários / estratégicos';
  if (n.includes('terceiriz') || n.includes('apoio operacional')) {
    return 'Serviços terceirizados e apoio operacional';
  }
  return s;
}

/**
 * Prioridade oficial da "Origem do valor" (menor número = maior prioridade):
 * 1. Contrato mensal
 * 2. Faturamento informado
 * 3. Média gerencial (atualizada / editada)
 * 4. Média mensal de pagamento
 * 5. Média histórica do sistema
 */
export function getOrigemPrioridade(origemRaw: string): number {
  const n = normText(origemRaw);
  if (!n || n === '-' || n.includes('sem referencia') || n.includes('nao informado')) return 99;
  if (n.includes('edicao manual') || n.includes('manual')) return 0;
  if (n.includes('contrato mensal') || n.includes('contrato')) return 1;
  if (n.includes('faturamento informado') || n.includes('faturamento')) return 2;
  if (n.includes('media gerencial') || n.includes('gerencial')) return 3;
  if (n.includes('media mensal de pagamento') || n.includes('mensal de pagamento')) return 4;
  if (n.includes('media historica') || n.includes('historica do sistema') || n.includes('historico')) return 5;
  return 6;
}

function isSemMetaValue(valorRaw: any, origemRaw: any): boolean {
  const nv = normText(valorRaw);
  const no = normText(origemRaw);
  if (
    nv === '' ||
    nv === '-' ||
    nv === '—' ||
    nv === 'n/i' ||
    nv.includes('nao informado') ||
    nv.includes('sem referencia') ||
    nv.includes('sem meta')
  ) {
    return true;
  }
  if (no.includes('sem referencia mensal') || no.includes('nao informado')) {
    const num = parseCurrencyValue(valorRaw);
    if (!num || num <= 0) return true;
  }
  return false;
}

function pickBestCandidate(candidates: MetaCandidate[]): MetaCandidate {
  const sorted = [...candidates].sort((a, b) => {
    const aHasVal = a.metaMensal !== null && a.metaMensal > 0 ? 0 : 1;
    const bHasVal = b.metaMensal !== null && b.metaMensal > 0 ? 0 : 1;
    if (aHasVal !== bHasVal) return aHasVal - bHasVal;

    if (a.prioridadeOrigem !== b.prioridadeOrigem) {
      return a.prioridadeOrigem - b.prioridadeOrigem;
    }

    const aVal = a.metaMensal ?? -1;
    const bVal = b.metaMensal ?? -1;
    if (aVal !== bVal) return bVal - aVal;

    return a.rowIndex - b.rowIndex;
  });
  return sorted[0];
}

function candidateToEntry(
  candidate: MetaCandidate,
  hasDuplicate: boolean,
  duplicateCount: number
): MetaEntry {
  const hasCnpj = Boolean(candidate.cnpj14);
  const key = hasCnpj
    ? candidate.cnpj14
    : `NAME:${normalizeSupplierNameForMatching(candidate.empresa)}`;
  return {
    key,
    empresa: candidate.empresa,
    cnpj14: candidate.cnpj14,
    cnpjFormatted: hasCnpj ? formatCnpj14(candidate.cnpj14) : '',
    categoria: candidate.categoria,
    metaMensal: candidate.metaMensal,
    origemValor: candidate.origemValor || (candidate.metaMensal === null ? 'Sem referência mensal' : 'Informado'),
    grupoGerencial: candidate.grupoGerencial || 'Outros fornecedores',
    vinculoPorNome: !hasCnpj,
    selectedCandidateId: candidate.id,
    hasDuplicate,
    duplicateCount,
  };
}

/**
 * Converte matrizes de abas de planilha em prévia estruturada de metas mensais.
 * Exportado para uso no browser e em testes automatizados.
 */
export function parseMetasMatrices(
  sheets: Array<{ sheetName: string; matrix: any[][] }>,
  fileName: string
): MetaImportPreview {
  const allCandidates: MetaCandidate[] = [];
  let globalRowCounter = 0;

  for (const sheet of sheets) {
    const matrix = sheet.matrix || [];
    if (matrix.length === 0) continue;

    // Detectar se o nome da aba já corresponde a um dos grupos gerenciais
    const sheetNorm = normText(sheet.sheetName);
    const sheetGroupMatch = GRUPOS_GERENCIAIS.find((g) => {
      const ng = normText(g);
      return sheetNorm === ng || sheetNorm.includes(ng) || ng.includes(sheetNorm);
    });

    // Localizar linha de cabeçalho (procura até as primeiras 20 linhas)
    let headerRowIdx = -1;
    let empresaIdx = -1;
    let cnpjIdx = -1;
    let categoriaIdx = -1;
    let valorIdx = -1;
    let origemIdx = -1;
    let grupoIdx = -1;

    for (let r = 0; r < Math.min(20, matrix.length); r++) {
      const row = matrix[r] || [];
      let foundEmp = -1;
      let foundCnpj = -1;
      let foundCat = -1;
      let foundVal = -1;
      let foundOrig = -1;
      let foundGrp = -1;

      row.forEach((cell, cIdx) => {
        const n = normText(cell);
        if (!n) return;
        if (
          foundEmp === -1 &&
          (n === 'empresa' ||
            n === 'fornecedor' ||
            n === 'favorecido' ||
            n === 'credor' ||
            n.includes('razao social') ||
            n.includes('nome da empresa'))
        ) {
          foundEmp = cIdx;
        } else if (foundCnpj === -1 && (n === 'cnpj' || n.includes('cnpj') || n === 'cpf cnpj')) {
          foundCnpj = cIdx;
        } else if (foundCat === -1 && (n === 'categoria' || n.includes('categor'))) {
          foundCat = cIdx;
        } else if (
          foundVal === -1 &&
          (n.includes('faturamento medio') ||
            n.includes('meta mensal') ||
            n === 'meta' ||
            n.includes('faturamento') ||
            n.includes('valor mensal') ||
            n === 'valor')
        ) {
          foundVal = cIdx;
        } else if (foundOrig === -1 && (n.includes('origem do valor') || n.includes('origem') || n.includes('fonte do valor'))) {
          foundOrig = cIdx;
        } else if (foundGrp === -1 && (n.includes('grupo gerencial') || n === 'grupo')) {
          foundGrp = cIdx;
        }
      });

      const score =
        (foundEmp >= 0 ? 2 : 0) +
        (foundVal >= 0 ? 2 : 0) +
        (foundCnpj >= 0 ? 1 : 0) +
        (foundOrig >= 0 ? 1 : 0) +
        (foundGrp >= 0 ? 1 : 0);

      if (score >= 4) {
        headerRowIdx = r;
        empresaIdx = foundEmp;
        cnpjIdx = foundCnpj;
        categoriaIdx = foundCat;
        valorIdx = foundVal;
        origemIdx = foundOrig;
        grupoIdx = foundGrp;
        break;
      }
    }

    if (headerRowIdx === -1 || empresaIdx === -1) continue;

    let currentSectionGroup = sheetGroupMatch || '';

    for (let r = headerRowIdx + 1; r < matrix.length; r++) {
      const row = matrix[r] || [];
      if (!row || row.every((cell) => String(cell ?? '').trim() === '')) continue;

      const rawEmpresa = String(row[empresaIdx] ?? '').trim();
      const rawCnpj = cnpjIdx >= 0 ? String(row[cnpjIdx] ?? '').trim() : '';
      const rawCategoria = categoriaIdx >= 0 ? String(row[categoriaIdx] ?? '').trim() : '';
      const rawValorCell = valorIdx >= 0 ? row[valorIdx] : '';
      const rawValorStr = String(rawValorCell ?? '').trim();
      const rawOrigem = origemIdx >= 0 ? String(row[origemIdx] ?? '').trim() : '';
      const rawGrupo = grupoIdx >= 0 ? String(row[grupoIdx] ?? '').trim() : '';

      // Ignorar cabeçalhos repetidos no meio da planilha ou linhas de totalizador
      const empNorm = normText(rawEmpresa);
      if (
        !rawEmpresa ||
        empNorm === 'empresa' ||
        empNorm === 'fornecedor' ||
        empNorm.startsWith('total') ||
        empNorm.startsWith('subtotal') ||
        empNorm.includes('total geral') ||
        empNorm.includes('resumo geral')
      ) {
        // Verifica se é linha separadora de grupo gerencial (ex.: apenas o nome do grupo na 1ª coluna)
        if (rawEmpresa && !rawCnpj && !rawValorStr) {
          const matchedGrp = GRUPOS_GERENCIAIS.find((g) => {
            const ng = normText(g);
            return empNorm === ng || empNorm.includes(ng);
          });
          if (matchedGrp) {
            currentSectionGroup = matchedGrp;
          }
        }
        continue;
      }

      // Se toda a linha só tem o título de um grupo gerencial sem valor/origem/CNPJ, atualiza o grupo atual
      if (!rawCnpj && !rawValorStr && !rawOrigem && !rawGrupo) {
        const matchedGrp = GRUPOS_GERENCIAIS.find((g) => {
          const ng = normText(g);
          return empNorm === ng || empNorm.includes(ng);
        });
        if (matchedGrp) {
          currentSectionGroup = matchedGrp;
          continue;
        }
      }

      const cnpj14 = normalizeCnpj14(rawCnpj);
      let metaMensal: number | null = null;
      if (!isSemMetaValue(rawValorCell, rawOrigem)) {
        const parsed = parseCurrencyValue(rawValorCell);
        if (Number.isFinite(parsed) && parsed > 0) {
          metaMensal = Math.round(parsed * 100) / 100;
        }
      }

      const effectiveGrupo = normalizeGrupoGerencial(rawGrupo || currentSectionGroup || sheetGroupMatch || 'Outros fornecedores');
      const effectiveOrigem =
        rawOrigem && rawOrigem !== '-'
          ? rawOrigem
          : metaMensal === null
          ? 'Sem referência mensal'
          : 'Faturamento informado';

      globalRowCounter++;
      allCandidates.push({
        id: `cand_${globalRowCounter}_${cnpj14 || 'nocnpj'}`,
        empresa: rawEmpresa,
        cnpjRaw: rawCnpj,
        cnpj14,
        categoria: rawCategoria && rawCategoria !== '-' ? rawCategoria : '',
        metaMensal,
        valorRaw: rawValorStr,
        origemValor: effectiveOrigem,
        grupoGerencial: effectiveGrupo,
        prioridadeOrigem: getOrigemPrioridade(effectiveOrigem),
        sheetName: sheet.sheetName,
        rowIndex: r + 1,
      });
    }
  }

  // Agrupar por CNPJ (14 dígitos) para detectar duplicidades SEM SOMAR.
  // Linhas sem CNPJ agrupam-se por nome normalizado.
  const byCnpj = new Map<string, MetaCandidate[]>();
  const byNameOnly = new Map<string, MetaCandidate[]>();

  for (const cand of allCandidates) {
    if (cand.cnpj14) {
      const list = byCnpj.get(cand.cnpj14) || [];
      list.push(cand);
      byCnpj.set(cand.cnpj14, list);
    } else {
      const nameKey = normalizeSupplierNameForMatching(cand.empresa);
      if (!nameKey) continue;
      const list = byNameOnly.get(nameKey) || [];
      list.push(cand);
      byNameOnly.set(nameKey, list);
    }
  }

  const entries: MetaEntry[] = [];
  const duplicidades: MetaDuplicateGroup[] = [];

  for (const [cnpj14, cands] of byCnpj.entries()) {
    // Deduplicar linhas 100% idênticas (mesma empresa, mesmo valor, mesma origem e mesmo grupo)
    const distinctCands: MetaCandidate[] = [];
    const sigSet = new Set<string>();
    for (const c of cands) {
      const sig = `${normText(c.empresa)}|${c.metaMensal ?? 'NULL'}|${normText(c.origemValor)}|${normText(c.grupoGerencial)}`;
      if (!sigSet.has(sig)) {
        sigSet.add(sig);
        distinctCands.push(c);
      }
    }

    const best = pickBestCandidate(distinctCands);
    const hasDup = distinctCands.length > 1;
    entries.push(candidateToEntry(best, hasDup, distinctCands.length));

    if (hasDup) {
      duplicidades.push({
        cnpj14,
        cnpjFormatted: formatCnpj14(cnpj14),
        selectedCandidateId: best.id,
        candidates: distinctCands,
      });
    }
  }

  for (const [, cands] of byNameOnly.entries()) {
    const best = pickBestCandidate(cands);
    entries.push(candidateToEntry(best, false, cands.length));
  }

  entries.sort((a, b) => a.empresa.localeCompare(b.empresa, 'pt-BR'));
  duplicidades.sort((a, b) =>
    (a.candidates[0]?.empresa || '').localeCompare(b.candidates[0]?.empresa || '', 'pt-BR')
  );

  const gruposSet = new Set<string>();
  let withMetaCount = 0;
  let semMetaCount = 0;
  let semCnpjCount = 0;
  for (const e of entries) {
    gruposSet.add(e.grupoGerencial);
    if (e.metaMensal !== null && e.metaMensal > 0) withMetaCount++;
    else semMetaCount++;
    if (!e.cnpj14) semCnpjCount++;
  }

  return {
    fileName,
    totalRawRows: allCandidates.length,
    entries,
    duplicidades,
    withMetaCount,
    semMetaCount,
    semCnpjCount,
    duplicidadesCount: duplicidades.length,
    gruposDetectados: Array.from(gruposSet).sort((a, b) => a.localeCompare(b, 'pt-BR')),
    previewRows: allCandidates,
  };
}

/**
 * Lê um arquivo .xlsx / .xls / .csv no navegador e gera o preview de importação de metas.
 */
export async function parseMetasSpreadsheetFile(file: File): Promise<MetaImportPreview> {
  const buffer = await file.arrayBuffer();
  const isCsv = /\.(csv|txt|tsv)$/i.test(file.name);
  const workbook = XLSX.read(buffer, {
    type: 'array',
    raw: true,
    ...(isCsv ? { codepage: 65001 } : {}),
  });

  const sheets: Array<{ sheetName: string; matrix: any[][] }> = [];
  for (const sheetName of workbook.SheetNames) {
    const ws = workbook.Sheets[sheetName];
    if (!ws) continue;
    const matrix = XLSX.utils.sheet_to_json<any[]>(ws, {
      header: 1,
      defval: '',
      blankrows: false,
    });
    if (matrix.length > 0) {
      sheets.push({ sheetName, matrix });
    }
  }

  const preview = parseMetasMatrices(sheets, file.name);
  if (preview.entries.length === 0) {
    throw new Error(
      'Nenhuma linha de meta válida foi encontrada. Verifique se a planilha contém as colunas Empresa, CNPJ, Faturamento médio mensal (ou Meta), Origem do valor e Grupo gerencial.'
    );
  }
  return preview;
}

function dispatchMetasChanged(): void {
  if (typeof window !== 'undefined') {
    window.dispatchEvent(new CustomEvent('finance_metas_mensais_changed'));
  }
}

export function getMetasStore(): MetasMensaisStore {
  if (typeof localStorage === 'undefined') return createEmptyStore();
  try {
    const raw =
      localStorage.getItem(STORAGE_KEY) || localStorage.getItem(STORAGE_BACKUP_KEY);
    if (!raw) return createEmptyStore();
    const parsed = JSON.parse(raw);
    if (!parsed || typeof parsed !== 'object') return createEmptyStore();
    return {
      version: Number(parsed.version || 1),
      updatedAt: Number(parsed.updatedAt || 0),
      importedFileName: parsed.importedFileName || undefined,
      importedAt: parsed.importedAt || undefined,
      entries: Array.isArray(parsed.entries) ? parsed.entries : [],
      duplicidades: Array.isArray(parsed.duplicidades) ? parsed.duplicidades : [],
      manualOverrides:
        parsed.manualOverrides && typeof parsed.manualOverrides === 'object'
          ? parsed.manualOverrides
          : {},
    };
  } catch {
    return createEmptyStore();
  }
}

export function saveMetasStore(store: MetasMensaisStore, silent = false): void {
  if (typeof localStorage === 'undefined') return;
  try {
    const payload = JSON.stringify(store);
    localStorage.setItem(STORAGE_KEY, payload);
    localStorage.setItem(STORAGE_BACKUP_KEY, payload);
  } catch (e) {
    console.warn('Falha ao salvar metas mensais no localStorage:', e);
  }
  if (!silent) {
    dispatchMetasChanged();
  }
}

/**
 * Confirma uma importação de metas mensais, substituindo as metas importadas anteriormente
 * (mantendo eventuais edições manuais do Admin separadas, ou limpando se indicado).
 */
export function applyImportedMetasPreview(
  preview: MetaImportPreview,
  options?: { clearManualOverrides?: boolean }
): MetasMensaisStore {
  const current = getMetasStore();
  const next: MetasMensaisStore = {
    version: 1,
    updatedAt: Date.now(),
    importedFileName: preview.fileName,
    importedAt: new Date().toISOString(),
    entries: preview.entries,
    duplicidades: preview.duplicidades,
    manualOverrides: options?.clearManualOverrides ? {} : current.manualOverrides || {},
  };
  saveMetasStore(next);
  return next;
}

/**
 * Permite ao Administrador escolher qual registro prevalece para um CNPJ duplicado.
 */
export function selectDuplicateMetaCandidate(
  cnpj14: string,
  candidateId: string
): MetasMensaisStore {
  const store = getMetasStore();
  const dupIdx = store.duplicidades.findIndex((d) => d.cnpj14 === cnpj14);
  if (dupIdx === -1) return store;

  const group = store.duplicidades[dupIdx];
  const chosen = group.candidates.find((c) => c.id === candidateId);
  if (!chosen) return store;

  const updatedDuplicidades = store.duplicidades.map((d, idx) =>
    idx === dupIdx ? { ...d, selectedCandidateId: chosen.id } : d
  );

  const nextEntry = candidateToEntry(chosen, true, group.candidates.length);
  const updatedEntries = store.entries.map((e) =>
    e.cnpj14 === cnpj14 ? nextEntry : e
  );

  // Se havia override manual antigo para o mesmo CNPJ, mantém intacto apenas se o usuário não quiser sobrescrever;
  // aqui escolher explicitamente o candidato da duplicidade passa a valer imediatamente.
  const nextManual = { ...(store.manualOverrides || {}) };
  if (nextManual[cnpj14]) {
    delete nextManual[cnpj14];
  }

  const next: MetasMensaisStore = {
    ...store,
    updatedAt: Date.now(),
    entries: updatedEntries,
    duplicidades: updatedDuplicidades,
    manualOverrides: nextManual,
  };
  saveMetasStore(next);
  return next;
}

/**
 * Edição manual (Admin) da meta mensal e grupo gerencial de um fornecedor.
 */
export function upsertManualMetaForSupplier(params: {
  empresa: string;
  cnpj?: string;
  metaMensal: number | null;
  grupoGerencial: string;
  origemValor?: string;
  categoria?: string;
}): MetasMensaisStore {
  const store = getMetasStore();
  const cnpj14 = normalizeCnpj14(params.cnpj || '');
  const key = cnpj14
    ? cnpj14
    : `NAME:${normalizeSupplierNameForMatching(params.empresa)}`;

  const override: ManualMetaOverride = {
    key,
    empresa: params.empresa.trim(),
    cnpj14,
    metaMensal:
      params.metaMensal !== null && Number.isFinite(params.metaMensal) && params.metaMensal > 0
        ? Math.round(params.metaMensal * 100) / 100
        : null,
    origemValor:
      (params.origemValor || '').trim() ||
      (params.metaMensal && params.metaMensal > 0 ? 'Média gerencial (editada)' : 'Sem referência mensal'),
    grupoGerencial: normalizeGrupoGerencial(params.grupoGerencial),
    categoria: (params.categoria || '').trim(),
    updatedAt: Date.now(),
  };

  const next: MetasMensaisStore = {
    ...store,
    updatedAt: Date.now(),
    manualOverrides: {
      ...(store.manualOverrides || {}),
      [key]: override,
    },
  };
  saveMetasStore(next);
  return next;
}

export function clearManualMetaOverride(key: string): MetasMensaisStore {
  const store = getMetasStore();
  const nextManual = { ...(store.manualOverrides || {}) };
  delete nextManual[key];
  const next: MetasMensaisStore = {
    ...store,
    updatedAt: Date.now(),
    manualOverrides: nextManual,
  };
  saveMetasStore(next);
  return next;
}

/**
 * Mescla metas vindas da nuvem com as metas locais (mantendo a versão mais recente).
 */
export function mergeMetasFromCloud(
  cloudRaw: string | MetasMensaisStore | null | undefined
): { store: MetasMensaisStore; localHadNewer: boolean } {
  const local = getMetasStore();
  if (!cloudRaw) {
    return { store: local, localHadNewer: local.updatedAt > 0 };
  }

  let remote: MetasMensaisStore | null = null;
  try {
    remote = typeof cloudRaw === 'string' ? JSON.parse(cloudRaw) : cloudRaw;
  } catch {
    return { store: local, localHadNewer: local.updatedAt > 0 };
  }

  if (!remote || typeof remote !== 'object') {
    return { store: local, localHadNewer: local.updatedAt > 0 };
  }

  const remoteUpdated = Number(remote.updatedAt || 0);
  const localUpdated = Number(local.updatedAt || 0);

  if (localUpdated > remoteUpdated && (local.entries.length > 0 || Object.keys(local.manualOverrides).length > 0)) {
    return { store: local, localHadNewer: true };
  }

  const merged: MetasMensaisStore = {
    version: 1,
    updatedAt: Math.max(remoteUpdated, localUpdated),
    importedFileName: remote.importedFileName,
    importedAt: remote.importedAt,
    entries: Array.isArray(remote.entries) ? remote.entries : [],
    duplicidades: Array.isArray(remote.duplicidades) ? remote.duplicidades : [],
    manualOverrides:
      remote.manualOverrides && typeof remote.manualOverrides === 'object'
        ? remote.manualOverrides
        : {},
  };

  saveMetasStore(merged, true);
  return { store: merged, localHadNewer: false };
}

/**
 * Busca a meta mensal aplicável para um fornecedor (por CNPJ 14 dígitos, raiz 8 dígitos ou nome normalizado).
 */
export function findMetaForSupplier(
  supplierName: string,
  supplierCnpj?: string,
  providedStore?: MetasMensaisStore
): ResolvedSupplierMeta | null {
  const store = providedStore || getMetasStore();
  const cnpj14 = normalizeCnpj14(supplierCnpj || '');
  const cnpjRoot = cnpj14 ? cnpj14.slice(0, 8) : '';
  const normName = normalizeSupplierNameForMatching(supplierName);
  const nameKey = normName ? `NAME:${normName}` : '';

  const overrides = store.manualOverrides || {};

  // 1. Verificar overrides manuais (por CNPJ exato ou por nome normalizado)
  if (cnpj14 && overrides[cnpj14]) {
    const ov = overrides[cnpj14];
    const baseEntry = store.entries.find((e) => e.cnpj14 === cnpj14);
    return {
      metaMensal: ov.metaMensal,
      origemValor: ov.origemValor,
      grupoGerencial: ov.grupoGerencial,
      categoria: ov.categoria || baseEntry?.categoria || '',
      vinculoPorNome: false,
      isManualOverride: true,
      hasDuplicate: Boolean(baseEntry?.hasDuplicate),
      duplicateCount: baseEntry?.duplicateCount || 1,
      sourceEmpresa: ov.empresa || supplierName,
      key: ov.key,
    };
  }
  if (nameKey && overrides[nameKey]) {
    const ov = overrides[nameKey];
    return {
      metaMensal: ov.metaMensal,
      origemValor: ov.origemValor,
      grupoGerencial: ov.grupoGerencial,
      categoria: ov.categoria || '',
      vinculoPorNome: !cnpj14,
      isManualOverride: true,
      hasDuplicate: false,
      duplicateCount: 1,
      sourceEmpresa: ov.empresa || supplierName,
      key: ov.key,
    };
  }

  // 2. Correspondência exata por CNPJ 14 dígitos nas metas importadas
  if (cnpj14) {
    const exact = store.entries.find((e) => e.cnpj14 === cnpj14);
    if (exact) {
      return {
        metaMensal: exact.metaMensal,
        origemValor: exact.origemValor,
        grupoGerencial: exact.grupoGerencial,
        categoria: exact.categoria,
        vinculoPorNome: false,
        isManualOverride: false,
        hasDuplicate: exact.hasDuplicate,
        duplicateCount: exact.duplicateCount,
        sourceEmpresa: exact.empresa,
        key: exact.key,
      };
    }

    // 2b. Correspondência por raiz de 8 dígitos (somente se única)
    if (cnpjRoot) {
      const rootMatches = store.entries.filter(
        (e) => e.cnpj14 && e.cnpj14.slice(0, 8) === cnpjRoot
      );
      if (rootMatches.length === 1) {
        const m = rootMatches[0];
        return {
          metaMensal: m.metaMensal,
          origemValor: m.origemValor,
          grupoGerencial: m.grupoGerencial,
          categoria: m.categoria,
          vinculoPorNome: false,
          isManualOverride: false,
          hasDuplicate: m.hasDuplicate,
          duplicateCount: m.duplicateCount,
          sourceEmpresa: m.empresa,
          key: m.key,
        };
      }
    }
  }

  // 3. Correspondência por nome normalizado (para metas importadas sem CNPJ ou fornecedor sem CNPJ)
  if (normName.length >= 4) {
    const exactName = store.entries.find(
      (e) => normalizeSupplierNameForMatching(e.empresa) === normName
    );
    if (exactName) {
      return {
        metaMensal: exactName.metaMensal,
        origemValor: exactName.origemValor,
        grupoGerencial: exactName.grupoGerencial,
        categoria: exactName.categoria,
        vinculoPorNome: true,
        isManualOverride: false,
        hasDuplicate: exactName.hasDuplicate,
        duplicateCount: exactName.duplicateCount,
        sourceEmpresa: exactName.empresa,
        key: exactName.key,
      };
    }

    // Fallback: entrada SEM CNPJ cujo nome esteja contido no nome completo do fornecedor (ex.: nome curto no relatório)
    const nameOnlyEntries = store.entries.filter((e) => !e.cnpj14);
    for (const e of nameOnlyEntries) {
      const en = normalizeSupplierNameForMatching(e.empresa);
      if (en.length >= 6 && (normName.includes(en) || en.includes(normName))) {
        return {
          metaMensal: e.metaMensal,
          origemValor: e.origemValor,
          grupoGerencial: e.grupoGerencial,
          categoria: e.categoria,
          vinculoPorNome: true,
          isManualOverride: false,
          hasDuplicate: e.hasDuplicate,
          duplicateCount: e.duplicateCount,
          sourceEmpresa: e.empresa,
          key: e.key,
        };
      }
    }
  }

  return null;
}
