/**
 * Regras e utilitários centrais do grupo "Repasses e obrigações institucionais".
 *
 * Princípios:
 * - Nenhum total existente muda; este módulo apenas separa fornecedores de órgãos públicos/repasses.
 * - A categoria especial tem id 'cat_repasses_institucionais' e isInstitutional: true.
 * - Se o administrador excluir a categoria institucional, hasActiveInstitutionalCategory retorna false
 *   e o app volta a tratar todos os favorecidos como antes.
 * - Códigos de Unidade Gestora (UG, 6+5 dígitos como 220500-00001) sempre usam correspondência exata
 *   e nunca entram em "Sem documento".
 */

import { CategoryDefinition, ConsolidatedSupplier } from '../types';
import { normalizeCpfCnpj } from './documentNormalization';

export const INSTITUTIONAL_CATEGORY_ID = 'cat_repasses_institucionais';

export const INSTITUTIONAL_CATEGORY_DEFAULT: CategoryDefinition = {
  id: INSTITUTIONAL_CATEGORY_ID,
  name: 'Repasses e obrigações institucionais',
  color: 'violet',
  description:
    'Órgãos públicos estaduais e federais, previdência, Judiciário, Tesouro Estadual e demais repasses/obrigações institucionais (separados dos fornecedores).',
  keywords: [],
  isDefault: true,
  isInstitutional: true,
};

export interface SeededInstitutionalAgency {
  id: string;
  name: string;
  docType: 'cnpj' | 'ug';
  /** 14 dígitos puros para CNPJ ou 'XXXXXX-XXXXX' para UG */
  docKey: string;
  docFormatted: string;
}

/**
 * Órgãos públicos já conhecidos no SIGEF/SESAP-RN classificados por padrão
 * (correspondência exata de CNPJ 14 dígitos ou código UG — editável/removível pelo administrador).
 */
export const SEEDED_INSTITUTIONAL_AGENCIES: SeededInstitutionalAgency[] = [
  {
    id: 'rn_sead',
    name: 'RN SEC DA ADMINISTRAÇÃO GAB SECRETARIO',
    docType: 'cnpj',
    docKey: '08241788000130',
    docFormatted: '08.241.788/0001-30',
  },
  {
    id: 'ipern',
    name: 'IPERN',
    docType: 'cnpj',
    docKey: '08242034000102',
    docFormatted: '08.242.034/0001-02',
  },
  {
    id: 'tjrn',
    name: 'TRIBUNAL DE JUSTIÇA DO RN',
    docType: 'cnpj',
    docKey: '08546459000105',
    docFormatted: '08.546.459/0001-05',
  },
  {
    id: 'caf_tesouro',
    name: 'COORDENADORIA DE ADMINISTRAÇÃO FINANCEIRA / GESTÃO TESOURO',
    docType: 'ug',
    docKey: '220500-00001',
    docFormatted: 'UG 220500-00001',
  },
  {
    id: 'jfrn',
    name: 'JUSTIÇA FEDERAL DE PRIMEIRO GRAU NO RN',
    docType: 'cnpj',
    docKey: '05441836000145',
    docFormatted: '05.441.836/0001-45',
  },
];

const SEEDED_BY_DOC_KEY = new Map<string, SeededInstitutionalAgency>(
  SEEDED_INSTITUTIONAL_AGENCIES.map((a) => [a.docKey, a])
);

export type InstitutionalGroupFilter = 'all' | 'fornecedores' | 'repasses';

export function getInstitutionalGroupLabel(filter: InstitutionalGroupFilter): string {
  switch (filter) {
    case 'fornecedores':
      return 'Fornecedores';
    case 'repasses':
      return 'Repasses institucionais';
    default:
      return 'Todos';
  }
}

/**
 * Verifica se uma definição de categoria representa o grupo institucional.
 */
export function isInstitutionalCategory(
  category?: Pick<CategoryDefinition, 'id' | 'isInstitutional'> | null
): boolean {
  if (!category) return false;
  return Boolean(category.isInstitutional || category.id === INSTITUTIONAL_CATEGORY_ID);
}

/**
 * Localiza a categoria institucional ativa na lista de categorias atual.
 * Retorna null se o administrador tiver excluído a categoria.
 */
export function findInstitutionalCategory(
  categories?: CategoryDefinition[] | null
): CategoryDefinition | null {
  if (!Array.isArray(categories) || categories.length === 0) return null;
  return categories.find((c) => isInstitutionalCategory(c)) || null;
}

/**
 * Indica se existe uma categoria institucional ativa.
 */
export function hasActiveInstitutionalCategory(
  categories?: CategoryDefinition[] | null
): boolean {
  return findInstitutionalCategory(categories) !== null;
}

/**
 * Verifica se o documento informado corresponde a um dos 5 órgãos públicos semeados por padrão
 * (correspondência estrita: 14 dígitos exatos para CNPJ ou código exato para UG).
 */
export function matchSeededInstitutionalAgency(
  cnpjOrDoc?: string | null
): SeededInstitutionalAgency | null {
  if (!cnpjOrDoc) return null;
  const doc = normalizeCpfCnpj(cnpjOrDoc);
  if (!doc.digits) return null;
  if (doc.type === 'cnpj' && doc.digits.length === 14) {
    return SEEDED_BY_DOC_KEY.get(doc.digits) || null;
  }
  if (doc.type === 'ug') {
    return SEEDED_BY_DOC_KEY.get(doc.digits) || null;
  }
  return null;
}

/**
 * Indica se o documento informado é um código válido de Unidade Gestora (UG).
 */
export function isUgDocument(cnpjOrDoc?: string | null): boolean {
  if (!cnpjOrDoc) return false;
  return normalizeCpfCnpj(cnpjOrDoc).type === 'ug';
}

export interface InstitutionalMoveSuggestion {
  categoryId: string;
  categoryName: string;
  label: string;
  reason: string;
}

/**
 * Se um dos órgãos públicos semeados (ou uma UG) estiver classificado manualmente
 * em outra categoria, retorna uma sugestão não-invasiva para movê-lo a Repasses.
 */
export function getInstitutionalMoveSuggestion(params: {
  cnpj?: string | null;
  effectiveCategory?: CategoryDefinition | null;
  categories?: CategoryDefinition[];
}): InstitutionalMoveSuggestion | null {
  const instCat = findInstitutionalCategory(params.categories);
  if (!instCat) return null;
  if (isInstitutionalCategory(params.effectiveCategory)) return null;

  const seeded = matchSeededInstitutionalAgency(params.cnpj);
  if (seeded) {
    return {
      categoryId: instCat.id,
      categoryName: instCat.name,
      label: 'Mover para Repasses institucionais',
      reason: `Órgão público identificado (${seeded.docFormatted})`,
    };
  }

  if (isUgDocument(params.cnpj)) {
    const ugFormatted = normalizeCpfCnpj(params.cnpj).formatted;
    return {
      categoryId: instCat.id,
      categoryName: instCat.name,
      label: 'Mover para Repasses institucionais',
      reason: `Unidade Gestora (${ugFormatted})`,
    };
  }

  return null;
}

export interface InstitutionalSplitSummary {
  hasInstitutionalCategory: boolean;
  fornecedoresPagoAno: number;
  repassesPagoAno: number;
  totalPagoAno: number;
  fornecedoresCount: number;
  repassesCount: number;
  totalCount: number;
  fornecedoresEmAndamento: number;
  repassesEmAndamento: number;
  fornecedoresObedece: number;
  repassesObedece: number;
  fornecedoresNaoObedece: number;
  repassesNaoObedece: number;
  fornecedoresPpnc: number;
  repassesPpnc: number;
}

/**
 * Separa os totais já consolidados entre Fornecedores e Repasses institucionais.
 * Invariante: fornecedores + repasses === total original em todos os campos.
 */
export function computeInstitutionalSplit(
  suppliers: ConsolidatedSupplier[],
  isInstitutionalFn: (supplier: ConsolidatedSupplier) => boolean,
  hasInstitutionalCategory = true
): InstitutionalSplitSummary {
  let fornecedoresPagoAno = 0;
  let repassesPagoAno = 0;
  let fornecedoresCount = 0;
  let repassesCount = 0;
  let fornecedoresEmAndamento = 0;
  let repassesEmAndamento = 0;
  let fornecedoresObedece = 0;
  let repassesObedece = 0;
  let fornecedoresNaoObedece = 0;
  let repassesNaoObedece = 0;
  let fornecedoresPpnc = 0;
  let repassesPpnc = 0;

  for (const sup of suppliers || []) {
    if (!sup) continue;
    const isInst = hasInstitutionalCategory && isInstitutionalFn(sup);
    const pago = sup.valorPagoAno || 0;
    const emAnd = sup.basePpsValue ?? sup.ppProntasValue ?? 0;
    const ob = sup.liqObedeceValue || 0;
    const naoOb = sup.liqNaoObedeceValue || 0;
    const ppnc = sup.pagoAguardandoPpValue || 0;

    if (isInst) {
      repassesCount += 1;
      repassesPagoAno += pago;
      repassesEmAndamento += emAnd;
      repassesObedece += ob;
      repassesNaoObedece += naoOb;
      repassesPpnc += ppnc;
    } else {
      fornecedoresCount += 1;
      fornecedoresPagoAno += pago;
      fornecedoresEmAndamento += emAnd;
      fornecedoresObedece += ob;
      fornecedoresNaoObedece += naoOb;
      fornecedoresPpnc += ppnc;
    }
  }

  const round2 = (v: number) => Math.round(v * 100) / 100;

  return {
    hasInstitutionalCategory,
    fornecedoresPagoAno: round2(fornecedoresPagoAno),
    repassesPagoAno: round2(repassesPagoAno),
    totalPagoAno: round2(fornecedoresPagoAno + repassesPagoAno),
    fornecedoresCount,
    repassesCount,
    totalCount: fornecedoresCount + repassesCount,
    fornecedoresEmAndamento: round2(fornecedoresEmAndamento),
    repassesEmAndamento: round2(repassesEmAndamento),
    fornecedoresObedece: round2(fornecedoresObedece),
    repassesObedece: round2(repassesObedece),
    fornecedoresNaoObedece: round2(fornecedoresNaoObedece),
    repassesNaoObedece: round2(repassesNaoObedece),
    fornecedoresPpnc: round2(fornecedoresPpnc),
    repassesPpnc: round2(repassesPpnc),
  };
}
