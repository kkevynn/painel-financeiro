import { describe, it, expect, beforeEach } from 'vitest';
import { CategoryDefinition, ConsolidatedSupplier, DashboardMetrics, FileData } from '../../types';
import { OrdemBancariaItem } from '../ordemBancariaParser';
import { normalizeCpfCnpj, normalizeUgCode } from '../documentNormalization';
import { formatCnpjOrCpf, parseFavorecidoField } from '../excelParser';
import {
  DEFAULT_CATEGORIES,
  getCategories,
  getSupplierOverrides,
  isRepasseInstitucional,
  migrateCategoriesFromCloudSnapshot,
  resolveSupplierCategoryWithOrigin,
  saveCategories,
  saveSupplierOverrideWithScope,
  mergeCategoryOverridesFromCloud,
} from '../categoryService';
import {
  computeInstitutionalSplit,
  getInstitutionalMoveSuggestion,
  INSTITUTIONAL_CATEGORY_ID,
} from '../institutionalTransfersService';
import {
  computeClassificationScoreboard,
  deduplicateSuppliersByCnpj,
} from '../supplierAliasService';
import { analyzeSupplierDataQuality } from '../dataQualityService';
import { buildAllSuppliersSixMonthOverview } from '../supplierDossierService';
import {
  buildSupplierMetaKey,
  MetasMensaisStore,
} from '../metasMensaisService';
import {
  clearPendenciaStates,
  computePagamentosPainelReconciliation,
  computePendencias,
  summarizeHeaderAlertBadge,
} from '../pendenciasService';

// Polyfill leve de localStorage caso o ambiente vitest rode em Node puro
const memoryStore = new Map<string, string>();
if (typeof globalThis.localStorage === 'undefined') {
  Object.defineProperty(globalThis, 'localStorage', {
    value: {
      getItem: (k: string) => (memoryStore.has(k) ? memoryStore.get(k)! : null),
      setItem: (k: string, v: string) => {
        memoryStore.set(k, String(v));
      },
      removeItem: (k: string) => {
        memoryStore.delete(k);
      },
      clear: () => {
        memoryStore.clear();
      },
    },
    configurable: true,
  });
}

function makeFile(
  overrides: Partial<FileData> & { id: string; fileName: string; stage: FileData['stage'] }
): FileData {
  return {
    headers: [],
    rows: [],
    detectedFavorecidoCol: 'Favorecido',
    detectedValorCol: 'Valor',
    rowCount: overrides.rows?.length ?? 0,
    totalCount: overrides.rows?.length ?? 0,
    ...overrides,
  };
}

function makeSupplier(partial: Partial<ConsolidatedSupplier> & { name: string; cnpj: string }): ConsolidatedSupplier {
  return {
    name: partial.name,
    cnpj: partial.cnpj,
    ppProntasValue: partial.ppProntasValue ?? 0,
    basePpsValue: partial.basePpsValue ?? partial.ppProntasValue ?? 0,
    liqObedeceValue: partial.liqObedeceValue ?? 0,
    liqNaoObedeceValue: partial.liqNaoObedeceValue ?? 0,
    outrosValue: partial.outrosValue ?? 0,
    totalValue:
      partial.totalValue ??
      (partial.ppProntasValue ?? 0) +
        (partial.liqObedeceValue ?? 0) +
        (partial.liqNaoObedeceValue ?? 0),
    totalCount: partial.totalCount ?? 1,
    valorPagoAno: partial.valorPagoAno ?? 0,
    pagoAguardandoPpValue: partial.pagoAguardandoPpValue ?? 0,
    pagoAguardandoPpCount: partial.pagoAguardandoPpCount ?? 0,
    pagamentosPorMes: partial.pagamentosPorMes,
    naturezasDespesa: partial.naturezasDespesa ?? [],
  };
}

describe('Repasses e obrigações institucionais', () => {
  beforeEach(() => {
    localStorage.clear();
    clearPendenciaStates(true);
  });

  it('1. Separa fornecedores e repasses sem alterar nenhum total (fornecedores + repasses === total)', () => {
    const categories = getCategories();
    const overrides = getSupplierOverrides();

    const suppliers: ConsolidatedSupplier[] = [
      makeSupplier({
        name: 'RN SEC DA ADMINISTRAÇÃO GAB SECRETARIO',
        cnpj: '08.241.788/0001-30',
        valorPagoAno: 825300000,
        pagoAguardandoPpValue: 400000000,
        ppProntasValue: 5000000,
        liqObedeceValue: 0,
        liqNaoObedeceValue: 1200000,
      }),
      makeSupplier({
        name: 'COORDENADORIA DE ADMINISTRAÇÃO FINANCEIRA / GESTÃO TESOURO',
        cnpj: '220500-00001',
        valorPagoAno: 153800000,
        pagoAguardandoPpValue: 120000000,
        ppProntasValue: 0,
        liqObedeceValue: 0,
        liqNaoObedeceValue: 0,
      }),
      makeSupplier({
        name: 'DISTRIBUIDORA HOSPITALAR POTIGUAR LTDA',
        cnpj: '12.345.678/0001-90',
        valorPagoAno: 1380000000,
        pagoAguardandoPpValue: 258000000,
        ppProntasValue: 45000000,
        liqObedeceValue: 200000000,
        liqNaoObedeceValue: 100000000,
      }),
    ];

    const split = computeInstitutionalSplit(
      suppliers,
      (s) => isRepasseInstitucional(s, categories, overrides),
      true
    );

    const expectedPago = 825300000 + 153800000 + 1380000000;
    const expectedEmAnd = 5000000 + 45000000;
    const expectedObedece = 200000000;
    const expectedNaoObedece = 1200000 + 100000000;
    const expectedPpnc = 400000000 + 120000000 + 258000000;

    expect(split.repassesCount).toBe(2);
    expect(split.fornecedoresCount).toBe(1);
    expect(split.fornecedoresCount + split.repassesCount).toBe(suppliers.length);

    expect(split.fornecedoresPagoAno + split.repassesPagoAno).toBeCloseTo(expectedPago, 2);
    expect(split.fornecedoresEmAndamento + split.repassesEmAndamento).toBeCloseTo(expectedEmAnd, 2);
    expect(split.fornecedoresObedece + split.repassesObedece).toBeCloseTo(expectedObedece, 2);
    expect(split.fornecedoresNaoObedece + split.repassesNaoObedece).toBeCloseTo(expectedNaoObedece, 2);
    expect(split.fornecedoresPpnc + split.repassesPpnc).toBeCloseTo(expectedPpnc, 2);
  });

  it('2. Reconhece código de Unidade Gestora (220500-00001) como UG, nunca como CPF nem Sem documento', () => {
    expect(normalizeUgCode('220500-00001')).toBe('220500-00001');
    expect(normalizeUgCode('UG 220500-00001')).toBe('220500-00001');

    const doc = normalizeCpfCnpj('220500-00001');
    expect(doc.type).toBe('ug');
    expect(doc.digits).toBe('220500-00001');
    expect(doc.formatted).toBe('UG 220500-00001');
    expect(doc.root8).toBe('');

    // Parser do excel não deve mascarar UG como CPF 220.500.000-01
    expect(formatCnpjOrCpf('220500-00001')).toBe('UG 220500-00001');
    const parsedFav = parseFavorecidoField('220500-00001 - COORDENADORIA DE ADMINISTRACAO FINANCEIRA');
    expect(parsedFav.cnpj).toBe('UG 220500-00001');
    expect(parsedFav.name).toContain('COORDENADORIA');

    // Entra automaticamente na categoria institucional
    const categories = getCategories();
    const resolved = resolveSupplierCategoryWithOrigin(
      'COORDENADORIA DE ADMINISTRAÇÃO FINANCEIRA',
      '220500-00001',
      categories,
      {}
    );
    expect(resolved.category.id).toBe(INSTITUTIONAL_CATEGORY_ID);
    expect(resolved.origin).toBe('padrao_sistema');

    // Não entra em "Sem documento" na deduplicação nem no relatório de qualidade
    const ugSupplier = makeSupplier({
      name: 'COORDENADORIA DE ADMINISTRAÇÃO FINANCEIRA',
      cnpj: '220500-00001',
      totalValue: 153800000,
    });
    const deduped = deduplicateSuppliersByCnpj([ugSupplier]);
    expect(deduped.ugCount).toBe(1);
    expect(deduped.semDocumentoCount).toBe(0);
    expect(deduped.withoutCnpjCount).toBe(0);

    const ugBaseFile = makeFile({
      id: 'base_ug',
      fileName: 'Base de PPs 09.12.2026.xlsx',
      stage: 'base_pps',
      rows: [
        {
          Favorecido: '220500-00001 - COORDENADORIA DE ADMINISTRAÇÃO FINANCEIRA',
          Valor: 153800000,
        },
      ],
    });
    const quality = analyzeSupplierDataQuality([ugBaseFile]);
    expect(quality.totalUg).toBe(1);
    expect(quality.totalWithoutDoc).toBe(0);
    expect(quality.suppliersWithoutDoc).toHaveLength(0);
  });

  it('3. Migração preserva categorias existentes, adiciona Repasses e mantém classificação manual prévia com sugestão de mover', () => {
    // Simula estado salvo no schema v2 (sem cat_repasses_institucionais) + categoria customizada
    const customCat: CategoryDefinition = {
      id: 'cat_custom_user',
      name: 'Categoria Personalizada SESAP',
      color: 'teal',
      description: 'Criada pelo administrador',
      keywords: [],
      isDefault: false,
    };
    const v2Categories = DEFAULT_CATEGORIES.filter((c) => c.id !== INSTITUTIONAL_CATEGORY_ID).concat(customCat);
    localStorage.setItem('sigecon_categories_config', JSON.stringify(v2Categories));
    localStorage.setItem('sigecon_categories_schema_v', '2');

    // Admin já tinha classificado o IPERN manualmente em 'cat_transf'
    saveSupplierOverrideWithScope('08242034000102', 'IPERN', 'cat_transf', 'exact14');

    const migrated = getCategories();
    // Preserva categoria customizada e todas as v2
    expect(migrated.some((c) => c.id === 'cat_custom_user')).toBe(true);
    // Adiciona cat_repasses_institucionais
    expect(migrated.some((c) => c.id === INSTITUTIONAL_CATEGORY_ID)).toBe(true);

    // Classificação manual prévia do IPERN NÃO é sobrescrita
    const overrides = getSupplierOverrides();
    const resIpern = resolveSupplierCategoryWithOrigin(
      'IPERN',
      '08.242.034/0001-02',
      migrated,
      overrides
    );
    expect(resIpern.category.id).toBe('cat_transf');
    expect(resIpern.origin).toBe('manual');

    // Mas o app oferece sugestão não-invasiva para mover para Repasses institucionais
    const suggestion = getInstitutionalMoveSuggestion({
      cnpj: '08.242.034/0001-02',
      effectiveCategory: resIpern.category,
      categories: migrated,
    });
    expect(suggestion).not.toBeNull();
    expect(suggestion?.categoryId).toBe(INSTITUTIONAL_CATEGORY_ID);
    expect(suggestion?.label).toBe('Mover para Repasses institucionais');

    // Merge de overrides do Drive respeita o timestamp mais recente por chave
    const mergeRes = mergeCategoryOverridesFromCloud(
      { '08242034000102': 'cat_outros', '99999999000199': 'cat_med' },
      {
        '08242034000102': new Date(1000).toISOString(),
        '99999999000199': new Date(Date.now() + 60_000).toISOString(),
      }
    );
    expect(mergeRes.merged['08242034000102']).toBe('cat_transf'); // local é mais novo
    expect(mergeRes.merged['99999999000199']).toBe('cat_med'); // remoto é mais novo
  });

  it('4. Metas e placar de classificação excluem órgãos de Repasses; ao definir meta manual, órgão entra nas metas', () => {
    const categories = getCategories();
    const overrides = {};

    const sead = makeSupplier({
      name: 'RN SEC DA ADMINISTRAÇÃO GAB SECRETARIO',
      cnpj: '08.241.788/0001-30',
      totalValue: 50000000,
      valorPagoAno: 600000000,
      pagamentosPorMes: {
        '2026-06': { total: 100000000, count: 5, porFonte: {} },
        '2026-07': { total: 100000000, count: 5, porFonte: {} },
        '2026-08': { total: 100000000, count: 5, porFonte: {} },
        '2026-09': { total: 100000000, count: 5, porFonte: {} },
        '2026-10': { total: 100000000, count: 5, porFonte: {} },
        '2026-11': { total: 100000000, count: 5, porFonte: {} },
      },
    });
    const forn = makeSupplier({
      name: 'MEDICA HOSPITALAR LTDA',
      cnpj: '11.222.333/0001-44',
      totalValue: 1000000,
      valorPagoAno: 600000,
      pagamentosPorMes: {
        '2026-06': { total: 100000, count: 2, porFonte: {} },
        '2026-07': { total: 100000, count: 2, porFonte: {} },
        '2026-08': { total: 100000, count: 2, porFonte: {} },
        '2026-09': { total: 100000, count: 2, porFonte: {} },
        '2026-10': { total: 100000, count: 2, porFonte: {} },
        '2026-11': { total: 100000, count: 2, porFonte: {} },
      },
    });

    // Placar de classificação PJ exclui SEAD (repasse institucional)
    const deduped = deduplicateSuppliersByCnpj([sead, forn]);
    const scoreboard = computeClassificationScoreboard(deduped.allUniqueSuppliers, (sup) => {
      const cnpjArg = sup.docType === 'pj' ? sup.cnpj14 : sup.docType === 'ug' ? sup.ugCode || '' : '';
      return resolveSupplierCategoryWithOrigin(sup.displayName, cnpjArg, categories, overrides);
    });
    expect(scoreboard.totalCount).toBe(1); // apenas MEDICA HOSPITALAR LTDA
    expect(scoreboard.repassesCount).toBe(1); // SEAD contabilizada à parte
    expect(scoreboard.repassesValue).toBe(50000000);

    // Visão de metas sem meta manual para SEAD: SEAD sai da tabela principal e vai para institutionalRows sem meta sugerida
    const metricsMock: DashboardMetrics = {
      grandTotalValue: 51000000,
      grandTotalCount: 2,
      totalPpProntas: 0,
      totalLiqObedece: 0,
      totalLiqNaoObedece: 0,
      totalOutros: 0,
      consolidatedSuppliers: [sead, forn],
      isProcessed: true,
    };

    const emptyMetas: MetasMensaisStore = {
      version: 1,
      updatedAt: Date.now(),
      entries: [],
      duplicidades: [],
      manualOverrides: {},
    };

    const overviewWithoutManual = buildAllSuppliersSixMonthOverview({
      metrics: metricsMock,
      files: [],
      ordensBancariasList: [],
      metasStore: emptyMetas,
      referenceMonthKey: '2026-11',
      referenceDate: new Date('2026-11-30T12:00:00Z'),
      categories,
      categoryOverrides: overrides,
    });

    expect(overviewWithoutManual.rows).toHaveLength(1);
    expect(overviewWithoutManual.rows[0].supplierName).toBe('MEDICA HOSPITALAR LTDA');
    expect(overviewWithoutManual.institutionalRows).toHaveLength(1);
    expect(overviewWithoutManual.institutionalRows[0].supplierName).toBe(
      'RN SEC DA ADMINISTRAÇÃO GAB SECRETARIO'
    );
    expect(overviewWithoutManual.institutionalRows[0].metaMensal).toBeNull();
    expect(overviewWithoutManual.institutionalRows[0].suggestedMeta).toBeNull();
    expect(overviewWithoutManual.grandTotalMetas).toBeCloseTo(100000, 2);

    // Definindo meta manual explícita para SEAD: ela entra nas metas normalmente
    const seadKey = buildSupplierMetaKey(sead.name, '08241788000130').key;
    const metasWithManualSead: MetasMensaisStore = {
      ...emptyMetas,
      manualOverrides: {
        [seadKey]: {
          key: seadKey,
          empresa: sead.name,
          cnpj14: '08241788000130',
          metaMensal: 90000000,
          origemValor: 'Definida',
          categoria: 'Repasses e obrigações institucionais',
          updatedAt: Date.now(),
        },
      },
    };

    const overviewWithManual = buildAllSuppliersSixMonthOverview({
      metrics: metricsMock,
      files: [],
      ordensBancariasList: [],
      metasStore: metasWithManualSead,
      referenceMonthKey: '2026-11',
      referenceDate: new Date('2026-11-30T12:00:00Z'),
      categories,
      categoryOverrides: overrides,
    });

    expect(overviewWithManual.rows).toHaveLength(2);
    expect(overviewWithManual.institutionalRows).toHaveLength(0);
    expect(overviewWithManual.grandTotalMetas).toBeCloseTo(90100000, 2);
  });

  it('5. Pendências excluem repasses item-a-item (resumo baixa gravidade por órgão), mantêm RJ e voltam ao desligar constante', () => {
    const refDate = new Date('2026-12-09T12:00:00Z');
    const basePpsFile = makeFile({
      id: 'base1',
      fileName: 'Base de PPs 09.12.2026.xlsx',
      stage: 'base_pps',
      detectedPpCol: 'PP',
      detectedObCol: 'OB',
      detectedSituacaoCol: 'Situação',
      detectedDataCol: 'Data',
      rows: [
        // 2 PPs PPNC antigas de órgão institucional (SEAD)
        {
          PP: '2026PP000001',
          OB: '2026OB000001',
          Situação: 'PPNC',
          Favorecido: '08.241.788/0001-30 - RN SEC DA ADMINISTRAÇÃO GAB SECRETARIO',
          Valor: 500000,
        },
        {
          PP: '2026PP000002',
          OB: '2026OB000002',
          Situação: 'PPNC',
          Favorecido: '08.241.788/0001-30 - RN SEC DA ADMINISTRAÇÃO GAB SECRETARIO',
          Valor: 300000,
        },
        // 1 PP em andamento parada (AO) de órgão institucional (IPERN)
        {
          PP: '2026PP000003',
          OB: '2026OB000003',
          Situação: 'AO',
          Data: '01/11/2026',
          Favorecido: '08.242.034/0001-02 - IPERN',
          Valor: 250000,
        },
        // 1 PP rejeitada pelo banco (RJ) de órgão institucional (TJRN) -> DEVE sempre alertar!
        {
          PP: '2026PP000004',
          OB: '2026OB000004',
          Situação: 'RJ',
          Data: '05/12/2026',
          Favorecido: '08.546.459/0001-05 - TRIBUNAL DE JUSTIÇA DO RN',
          Valor: 100000,
        },
        // 1 PP PPNC antiga de fornecedor normal -> aparece normalmente em ppnc_antiga
        {
          PP: '2026PP000005',
          OB: '2026OB000005',
          Situação: 'PPNC',
          Favorecido: '11.222.333/0001-44 - FORNECEDOR HOSPITALAR SA',
          Valor: 120000,
        },
      ],
    });

    const obs: OrdemBancariaItem[] = [
      {
        id: 'ob1',
        ob: '2026OB000001',
        pp: '2026PP000001',
        dataReferencia: '10/08/2026',
        dataIso: '2026-08-10',
        mesAnoKey: '2026-08',
        mesAnoLabel: 'Ago/2026',
        valor: 500000,
        situacao: '',
        fonteRecurso: '0500',
        favorecidoRaw: '08.241.788/0001-30 - RN SEC DA ADMINISTRAÇÃO GAB SECRETARIO',
        favorecidoCnpj: '08.241.788/0001-30',
        favorecidoName: 'RN SEC DA ADMINISTRAÇÃO GAB SECRETARIO',
        linhaOrigem: 1,
      },
      {
        id: 'ob2',
        ob: '2026OB000002',
        pp: '2026PP000002',
        dataReferencia: '10/10/2026',
        dataIso: '2026-10-10',
        mesAnoKey: '2026-10',
        mesAnoLabel: 'Out/2026',
        valor: 300000,
        situacao: '',
        fonteRecurso: '0500',
        favorecidoRaw: '08.241.788/0001-30 - RN SEC DA ADMINISTRAÇÃO GAB SECRETARIO',
        favorecidoCnpj: '08.241.788/0001-30',
        favorecidoName: 'RN SEC DA ADMINISTRAÇÃO GAB SECRETARIO',
        linhaOrigem: 2,
      },
      {
        id: 'ob5',
        ob: '2026OB000005',
        pp: '2026PP000005',
        dataReferencia: '01/11/2026',
        dataIso: '2026-11-01',
        mesAnoKey: '2026-11',
        mesAnoLabel: 'Nov/2026',
        valor: 120000,
        situacao: '',
        fonteRecurso: '0600',
        favorecidoRaw: '11.222.333/0001-44 - FORNECEDOR HOSPITALAR SA',
        favorecidoCnpj: '11.222.333/0001-44',
        favorecidoName: 'FORNECEDOR HOSPITALAR SA',
        linhaOrigem: 3,
      },
    ];

    // Com exclusão ativa (padrão = true)
    const pendComExclusao = computePendencias([basePpsFile], obs, {
      referenceDate: refDate,
      excluirRepassesDaLista: true,
    });

    // Apenas fornecedor normal em ppnc_antiga
    const ppncFornecedores = pendComExclusao.filter((p) => p.tipo === 'ppnc_antiga');
    expect(ppncFornecedores).toHaveLength(1);
    expect(ppncFornecedores[0].pp).toBe('2026PP000005');

    // SEAD aparece consolidada em 1 única linha de gravidade baixa
    const repassesResumo = pendComExclusao.filter((p) => p.tipo === 'repasses_aguardando_pp');
    expect(repassesResumo).toHaveLength(1);
    expect(repassesResumo[0].gravidade).toBe('baixa');
    expect(repassesResumo[0].quantidadeDocs).toBe(2);
    expect(repassesResumo[0].valor).toBe(800000);
    expect(repassesResumo[0].idadeDias).toBeGreaterThan(100);

    // AO do IPERN foi excluída da lista detalhada
    expect(pendComExclusao.filter((p) => p.tipo === 'pp_em_andamento_parada')).toHaveLength(0);

    // RJ do TJRN SEMPRE aparece!
    const rejeitadas = pendComExclusao.filter((p) => p.tipo === 'pp_rejeitada');
    expect(rejeitadas).toHaveLength(1);
    expect(rejeitadas[0].pp).toBe('2026PP000004');
    expect(rejeitadas[0].gravidade).toBe('alta');

    // Com excluirRepassesDaLista = false, volta a listar item por item
    const pendSemExclusao = computePendencias([basePpsFile], obs, {
      referenceDate: refDate,
      excluirRepassesDaLista: false,
    });
    expect(pendSemExclusao.filter((p) => p.tipo === 'ppnc_antiga')).toHaveLength(3);
    expect(pendSemExclusao.filter((p) => p.tipo === 'repasses_aguardando_pp')).toHaveLength(0);
    expect(pendSemExclusao.filter((p) => p.tipo === 'pp_em_andamento_parada')).toHaveLength(1);

    // Reconciliação por grupo separa corretamente Pagamentos por Fonte × Painel Geral
    const reconForn = computePagamentosPainelReconciliation([basePpsFile], obs, refDate, {
      groupFilter: 'fornecedores',
    });
    const reconRep = computePagamentosPainelReconciliation([basePpsFile], obs, refDate, {
      groupFilter: 'repasses',
    });
    const reconAll = computePagamentosPainelReconciliation([basePpsFile], obs, refDate, {
      groupFilter: 'all',
    });
    expect(reconForn.painelPagoAnoTotal + reconRep.painelPagoAnoTotal).toBeCloseTo(
      reconAll.painelPagoAnoTotal,
      2
    );
  });

  it('6. Contador do cabeçalho conta grupos abertos de gravidade alta/média e detalha itens no tooltip', () => {
    const summary = summarizeHeaderAlertBadge([
      {
        id: 'rj_1',
        tipo: 'pp_rejeitada',
        gravidade: 'alta',
        titulo: 'RJ 1',
        descricao: '',
        fornecedor: 'A',
        cnpj: '',
        valor: 1000,
        idadeDias: 2,
        status: 'aberta',
      },
      {
        id: 'ppnc_1',
        tipo: 'ppnc_antiga',
        gravidade: 'media',
        titulo: 'PPNC 1',
        descricao: '',
        fornecedor: 'B',
        cnpj: '',
        valor: 2000,
        idadeDias: 30,
        status: 'aberta',
      },
      {
        id: 'ppnc_2',
        tipo: 'ppnc_antiga',
        gravidade: 'alta',
        titulo: 'PPNC 2',
        descricao: '',
        fornecedor: 'C',
        cnpj: '',
        valor: 200000,
        idadeDias: 90,
        status: 'aberta',
      },
      {
        id: 'rep_1',
        tipo: 'repasses_aguardando_pp',
        gravidade: 'baixa',
        titulo: 'SEAD',
        descricao: '',
        fornecedor: 'SEAD',
        cnpj: '',
        valor: 800000,
        idadeDias: 120,
        status: 'aberta',
      },
      {
        id: 'nl_1',
        tipo: 'nl_exercicio_anterior',
        gravidade: 'media',
        titulo: 'NL antiga resolvida',
        descricao: '',
        fornecedor: 'D',
        cnpj: '',
        valor: 5000,
        idadeDias: 400,
        status: 'resolvida',
      },
    ]);

    // Apenas 2 grupos prioritários (pp_rejeitada e ppnc_antiga); repasses (baixa) e resolvida não somam no selo
    expect(summary.highMediumGroupCount).toBe(2);
    // Total de itens abertos inclui todos os abertos (4 itens)
    expect(summary.totalOpenItems).toBe(4);
    expect(summary.breakdownByType).toHaveLength(3);
    expect(summary.tooltipText).toContain('2 grupos prioritários');
    expect(summary.tooltipText).toContain('4 itens abertos');
    expect(summary.tooltipText).toContain('PPs rejeitadas pelo banco (RJ): 1');
  });

  it('7. Excluir a categoria Repasses e obrigações institucionais retorna o app ao comportamento anterior', () => {
    const categoriesWithoutInst = getCategories().filter(
      (c) => c.id !== INSTITUTIONAL_CATEGORY_ID
    );
    saveCategories(categoriesWithoutInst);

    // Recarregando do storage (schema v3), a exclusão intencional é preservada
    const reloaded = getCategories();
    expect(reloaded.some((c) => c.id === INSTITUTIONAL_CATEGORY_ID)).toBe(false);

    // Snapshot da nuvem em v3 também preserva a exclusão intencional
    const cloudSynced = migrateCategoriesFromCloudSnapshot(reloaded, '3');
    expect(cloudSynced.some((c) => c.id === INSTITUTIONAL_CATEGORY_ID)).toBe(false);

    // isRepasseInstitucional passa a retornar false para todos
    expect(
      isRepasseInstitucional(
        { name: 'RN SEC DA ADMINISTRAÇÃO', cnpj: '08.241.788/0001-30' },
        reloaded,
        {}
      )
    ).toBe(false);

    // Metas voltam a incluir o órgão normalmente com sugestão de meta
    const sead = makeSupplier({
      name: 'RN SEC DA ADMINISTRAÇÃO GAB SECRETARIO',
      cnpj: '08.241.788/0001-30',
      totalValue: 50000000,
      valorPagoAno: 600000000,
      pagamentosPorMes: {
        '2026-06': { total: 100000000, count: 5, porFonte: {} },
        '2026-07': { total: 100000000, count: 5, porFonte: {} },
      },
    });
    const overview = buildAllSuppliersSixMonthOverview({
      metrics: {
        grandTotalValue: 50000000,
        grandTotalCount: 1,
        totalPpProntas: 0,
        totalLiqObedece: 0,
        totalLiqNaoObedece: 0,
        totalOutros: 0,
        consolidatedSuppliers: [sead],
        isProcessed: true,
      },
      files: [],
      ordensBancariasList: [],
      referenceMonthKey: '2026-08',
      referenceDate: new Date('2026-08-31T12:00:00Z'),
      categories: reloaded,
      categoryOverrides: {},
    });
    expect(overview.institutionalRows).toHaveLength(0);
    expect(overview.rows).toHaveLength(1);
    expect(overview.rows[0].metaMensal).not.toBeNull();
  });
});
