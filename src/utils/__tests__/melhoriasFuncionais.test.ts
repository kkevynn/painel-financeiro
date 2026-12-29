import { describe, it, expect, beforeEach } from 'vitest';
import { FileData, ToastAlert, ConsolidatedSupplier } from '../../types';
import { OrdemBancariaItem } from '../ordemBancariaParser';
import { processUploadedFiles } from '../excelParser';
import {
  clearPendenciaStates,
  computePagamentosPainelReconciliation,
  computePendencias,
  countOpenPendencias,
  groupEventsByDayAndType,
  migrateLegacyAlerts,
  pruneEventsToRetentionWindow,
  setPendenciaState,
} from '../pendenciasService';
import {
  buildAutoBestNameDictionary,
  clearSupplierAliases,
  computeClassificationScoreboard,
  deduplicateSuppliersByCnpj,
  isTruncatedSupplierName,
  resolveOfficialSupplierDisplayName,
  saveSupplierAlias,
  setRuntimeAutoBestNameDict,
  suggestPublicEntityCategory,
} from '../supplierAliasService';
import {
  getCategories,
  getSupplierOverrides,
  resolveSupplierCategoryWithOrigin,
  saveSupplierOverrideWithScope,
} from '../categoryService';
import { analyzeNlQueueAging, classifyNlAgeBucket, parseNlYear } from '../nlAgingService';
import { buildSourcesFreshnessSummary } from '../sourceDateUtils';
import {
  analyzeSupplierDataQuality,
  computeDrivePayloadSizeBreakdown,
  DRIVE_PAYLOAD_WARNING_BYTES,
} from '../dataQualityService';
import {
  formatCompetenciaLabel,
  formatSpreadsheetDate,
  normalizeCompetencia,
  parseExcelSerialToUtcMs,
} from '../documentNormalization';
import { computeObAgeDays, parseObDateToUtcMs } from '../obPpStatus';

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

function makeOb(
  overrides: Partial<OrdemBancariaItem> & { id: string; ob: string; pp: string; valor: number }
): OrdemBancariaItem {
  return {
    dataReferencia: '01/11/2026',
    dataIso: '2026-11-01',
    mesAnoKey: '2026-11',
    mesAnoLabel: 'Novembro/2026',
    situacao: 'CB',
    fonteRecurso: '1500',
    favorecidoRaw: '11.111.111/0001-11 FORNECEDOR PADRAO LTDA',
    favorecidoCnpj: '11.111.111/0001-11',
    favorecidoName: 'FORNECEDOR PADRAO LTDA',
    ...overrides,
  };
}

function makeSupplier(
  overrides: Partial<ConsolidatedSupplier> & { name: string; cnpj: string; totalValue: number }
): ConsolidatedSupplier {
  return {
    basePpsValue: overrides.totalValue,
    ppProntasValue: overrides.totalValue,
    liqObedeceValue: 0,
    liqNaoObedeceValue: 0,
    outrosValue: 0,
    totalCount: 1,
    ...overrides,
  };
}

describe('Melhorias Funcionais — Pendências e Eventos', () => {
  beforeEach(() => {
    if (typeof localStorage !== 'undefined') {
      localStorage.clear();
    }
    clearPendenciaStates(true);
  });

  it('classifica PPNC > 15 dias como pendência, ignora PPNC de 10 dias e some quando vira PPCB', () => {
    const refDate = new Date('2026-12-10T12:00:00Z');
    const baseFile = makeFile({
      id: 'base-1',
      fileName: 'Relatorio_10_12_2026_10_00.xlsx',
      stage: 'base_pps',
      sourceExtractedAtIso: '2026-12-10T10:00:00Z',
      headers: ['PP', 'OB', 'Situação', 'Favorecido', 'CNPJ', 'Valor'],
      detectedPpCol: 'PP',
      detectedObCol: 'OB',
      detectedSituacaoCol: 'Situação',
      detectedFavorecidoCol: 'Favorecido',
      detectedCnpjCol: 'CNPJ',
      detectedValorCol: 'Valor',
      rows: [
        {
          PP: '2026PP000101',
          OB: '2026OB000101',
          Situação: 'PPNC',
          Favorecido: 'EMPRESA ANTIGA LTDA',
          CNPJ: '11.222.333/0001-44',
          Valor: 50000,
        },
        {
          PP: '2026PP000102',
          OB: '2026OB000102',
          Situação: 'PPNC',
          Favorecido: 'EMPRESA RECENTE LTDA',
          CNPJ: '22.333.444/0001-55',
          Valor: 20000,
        },
      ],
    });

    const obs: OrdemBancariaItem[] = [
      makeOb({
        id: 'ob-1',
        ob: '2026OB000101',
        pp: '2026PP000101',
        valor: 50000,
        dataReferencia: '20/11/2026', // 20 dias atrás
        dataIso: '2026-11-20',
        favorecidoName: 'EMPRESA ANTIGA LTDA',
        favorecidoCnpj: '11.222.333/0001-44',
      }),
      makeOb({
        id: 'ob-2',
        ob: '2026OB000102',
        pp: '2026PP000102',
        valor: 20000,
        dataReferencia: '30/11/2026', // 10 dias atrás
        dataIso: '2026-11-30',
        favorecidoName: 'EMPRESA RECENTE LTDA',
        favorecidoCnpj: '22.333.444/0001-55',
      }),
    ];

    const pendencias = computePendencias([baseFile], obs, {
      referenceDate: refDate,
      ordensBancariasFileName: 'OBs_10122026110000.xlsx',
    });
    const ppncItems = pendencias.filter((p) => p.tipo === 'ppnc_antiga');

    expect(ppncItems).toHaveLength(1);
    expect(ppncItems[0].pp).toBe('2026PP000101');
    expect(ppncItems[0].idadeDias).toBe(20);
    expect(countOpenPendencias(pendencias)).toBe(1);

    // Workflow: marcar como resolvida reduz o contador de pendências abertas para 0
    setPendenciaState(ppncItems[0].id, {
      status: 'resolvida',
      updatedBy: 'Admin Teste',
      observacao: 'Confirmado junto ao banco',
    });
    const afterResolve = computePendencias([baseFile], obs, {
      referenceDate: refDate,
      ordensBancariasFileName: 'OBs_10122026110000.xlsx',
    });
    expect(countOpenPendencias(afterResolve)).toBe(0);

    // Quando a PP muda para PPCB na próxima extração, a pendência some automaticamente
    const updatedBase: FileData = {
      ...baseFile,
      rows: [
        { ...baseFile.rows[0], Situação: 'PPCB' },
        baseFile.rows[1],
      ],
    };
    const afterPpcb = computePendencias([updatedBase], obs, {
      referenceDate: refDate,
      ordensBancariasFileName: 'OBs_10122026110000.xlsx',
    });
    expect(afterPpcb.filter((p) => p.tipo === 'ppnc_antiga')).toHaveLength(0);
  });

  it('gera pendências para AO > 5 dias, rejeitada RJ, NL de exercício anterior, reconciliação OB×PP e fonte > 24h', () => {
    const refDate = new Date('2026-12-10T12:00:00Z');
    const baseFile = makeFile({
      id: 'base-old',
      fileName: 'Relatorio_08_12_2026_08_00.xlsx',
      stage: 'base_pps',
      sourceExtractedAtIso: '2026-12-08T08:00:00Z', // > 24h desatualizada
      headers: ['PP', 'OB', 'Situação', 'Favorecido', 'CNPJ', 'Valor', 'Data'],
      detectedPpCol: 'PP',
      detectedObCol: 'OB',
      detectedSituacaoCol: 'Situação',
      detectedFavorecidoCol: 'Favorecido',
      detectedCnpjCol: 'CNPJ',
      detectedValorCol: 'Valor',
      detectedDataCol: 'Data',
      rows: [
        {
          PP: '2026PP000201',
          OB: '2026OB000201',
          Situação: 'AO',
          Favorecido: 'FORNECEDOR AO LTDA',
          CNPJ: '10.100.100/0001-10',
          Valor: 15000,
          Data: '01/12/2026', // 9 dias atrás
        },
        {
          PP: '2026PP000202',
          OB: '2026OB000202',
          Situação: 'RJ',
          Favorecido: 'FORNECEDOR REJEITADO LTDA',
          CNPJ: '20.200.200/0001-20',
          Valor: 8500,
          Data: '09/12/2026',
        },
        {
          PP: '2026PP000203',
          OB: '2026OB000203',
          Situação: 'PPCB',
          Favorecido: 'PAGO SEM OB NO RELATORIO LTDA',
          CNPJ: '30.300.300/0001-30',
          Valor: 42000,
          Data: '05/12/2026',
        },
      ],
    });

    const obedeceFile = makeFile({
      id: 'obedece-1',
      fileName: 'Listar_Obedece_10_12_2026.xlsx',
      stage: 'obedece',
      sourceExtractedAtIso: '2026-12-10T09:00:00Z',
      headers: ['NL', 'Favorecido', 'CNPJ', 'Valor', 'Data Aceite'],
      detectedNumeroCol: 'NL',
      detectedFavorecidoCol: 'Favorecido',
      detectedCnpjCol: 'CNPJ',
      detectedValorCol: 'Valor',
      detectedDataAceiteCol: 'Data Aceite',
      rows: [
        {
          NL: '2025NL004411',
          Favorecido: 'CREDOR EXERCICIO ANTERIOR SA',
          CNPJ: '40.400.400/0001-40',
          Valor: 75000,
          'Data Aceite': '15/06/2025',
        },
      ],
    });

    const obs: OrdemBancariaItem[] = [
      makeOb({
        id: 'ob-ao',
        ob: '2026OB000201',
        pp: '2026PP000201',
        valor: 15000,
        dataReferencia: '01/12/2026',
        dataIso: '2026-12-01',
        favorecidoName: 'FORNECEDOR AO LTDA',
        favorecidoCnpj: '10.100.100/0001-10',
      }),
    ];

    const pendencias = computePendencias([baseFile, obedeceFile], obs, {
      referenceDate: refDate,
      ordensBancariasFileName: 'OBs_10_12_2026_10_00.xlsx',
    });

    expect(pendencias.some((p) => p.tipo === 'pp_em_andamento_parada' && p.pp === '2026PP000201')).toBe(true);
    expect(pendencias.some((p) => p.tipo === 'pp_rejeitada' && p.pp === '2026PP000202')).toBe(true);
    expect(pendencias.some((p) => p.tipo === 'nl_exercicio_anterior')).toBe(true);
    expect(pendencias.some((p) => p.tipo === 'reconciliacao_ob_pp')).toBe(true);
    expect(pendencias.some((p) => p.tipo === 'fonte_desatualizada')).toBe(true);

    const recon = computePagamentosPainelReconciliation([baseFile], obs);
    expect(recon.paidPpsWithoutObCount).toBe(1);
    expect(recon.paidPpsWithoutObValue).toBeCloseTo(42000, 2);
  });

  it('agrupa eventos de rotina por dia+tipo, mantém rejeições individuais, migra legado preservando resolvido/observacao e aplica retenção de 90 dias', () => {
    const nowMs = new Date('2026-12-10T12:00:00Z').getTime();
    const legacyAlerts: ToastAlert[] = [
      {
        id: 'sync-noise',
        tipo: 'sucesso',
        titulo: 'Sincronização Concluída',
        mensagem: 'ok',
        dataHora: new Date('2026-12-10T10:00:00Z'),
      },
      {
        id: 'conf-1',
        tipo: 'sucesso',
        titulo: 'Pagamento Confirmado no Banco',
        mensagem: 'PP1 confirmada',
        pp: '2026PP000001',
        valor: 1000,
        dataHora: new Date('2026-12-10T09:00:00Z'),
        resolvido: true,
        observacao: 'Conferido',
      },
      {
        id: 'conf-2',
        tipo: 'sucesso',
        titulo: 'Pagamento Confirmado no Banco',
        mensagem: 'PP2 confirmada',
        pp: '2026PP000002',
        valor: 2500,
        dataHora: new Date('2026-12-10T11:00:00Z'),
      },
      {
        id: 'rej-1',
        tipo: 'critico',
        titulo: 'OB Rejeitada pelo Banco',
        mensagem: 'Rejeição',
        pp: '2026PP000003',
        valor: 900,
        dataHora: new Date('2026-12-10T11:30:00Z'),
      },
      {
        id: 'old-event',
        tipo: 'sucesso',
        titulo: 'Pagamento Confirmado no Banco',
        mensagem: 'Muito antigo',
        pp: '2026PP000099',
        valor: 500,
        dataHora: new Date('2026-08-01T10:00:00Z'), // > 90 dias
      },
    ];

    const migrated = migrateLegacyAlerts(legacyAlerts);
    expect(migrated.some((a) => a.id === 'sync-noise')).toBe(false);
    const keptConf1 = migrated.find((a) => a.id === 'conf-1');
    expect(keptConf1?.resolvido).toBe(true);
    expect(keptConf1?.observacao).toBe('Conferido');

    const pruned = pruneEventsToRetentionWindow(migrated, 90, nowMs);
    expect(pruned.some((a) => a.id === 'old-event')).toBe(false);
    expect(pruned).toHaveLength(3);

    const grouped = groupEventsByDayAndType(pruned);
    const confirmGroup = grouped.find((g) => g.isGrouped && g.categoria === 'confirmacao');
    const rejectionItem = grouped.find((g) => !g.isGrouped && g.categoria === 'rejeicao');
    expect(confirmGroup?.count).toBe(2);
    expect(confirmGroup?.totalValor).toBeCloseTo(3500, 2);
    expect(rejectionItem?.count).toBe(1);
  });
});

describe('Melhorias Funcionais — Classificação, Nomes Truncados, Raiz 8 Dígitos e Entes Públicos', () => {
  beforeEach(() => {
    if (typeof localStorage !== 'undefined') {
      localStorage.clear();
    }
    clearSupplierAliases();
    setRuntimeAutoBestNameDict({ byCnpj14: {}, resolvedTruncatedCount: 0 });
  });

  it('detecta nomes truncados, resolve via dicionário multi-fonte e aplica override manual com prioridade', () => {
    expect(isTruncatedSupplierName('CLINICA MED...')).toBe(true);
    expect(isTruncatedSupplierName('HOSP SAO LUCAS')).toBe(true); // <= 16 chars
    expect(isTruncatedSupplierName('HOSPITAL SAO LUCAS DE NATAL LTDA')).toBe(false);

    const dict = buildAutoBestNameDictionary({
      files: [
        makeFile({
          id: 'pub-1',
          fileName: 'Publicacao_Ordem_Cronologica.xlsx',
          stage: 'publicacao',
          headers: ['Interessado', 'CNPJ'],
          detectedFavorecidoCol: 'Interessado',
          detectedCnpjCol: 'CNPJ',
          rows: [
            {
              Interessado: 'CLINICA MEDICA CARDIOLOGICA POTIGUAR LTDA',
              CNPJ: '12.345.678/0001-90',
            },
          ],
        }),
      ],
      ordensBancariasList: [
        makeOb({
          id: 'ob-trunc',
          ob: '2026OB000900',
          pp: '2026PP000900',
          valor: 10000,
          favorecidoRaw: '12.345.678/0001-90 CLINICA MED...',
          favorecidoName: 'CLINICA MED...',
          favorecidoCnpj: '12.345.678/0001-90',
        }),
      ],
    });

    setRuntimeAutoBestNameDict(dict);
    expect(dict.resolvedTruncatedCount).toBe(1);
    const resolvedAuto = resolveOfficialSupplierDisplayName('CLINICA MED...', '12.345.678/0001-90');
    expect(resolvedAuto.displayName).toBe('CLINICA MEDICA CARDIOLOGICA POTIGUAR LTDA');
    expect(resolvedAuto.resolvedFromAutoDict).toBe(true);
    expect(resolvedAuto.hasManualAlias).toBe(false);

    saveSupplierAlias('12345678000190', 'CLINICA CARDIOLOGICA OFICIAL RN');
    const resolvedManual = resolveOfficialSupplierDisplayName('CLINICA MED...', '12.345.678/0001-90');
    expect(resolvedManual.displayName).toBe('CLINICA CARDIOLOGICA OFICIAL RN');
    expect(resolvedManual.hasManualAlias).toBe(true);
  });

  it('deduplica fornecedores em 3 grupos (PJ, PF e Sem documento) e calcula placar principal somente sobre PJ', () => {
    const suppliers: ConsolidatedSupplier[] = [
      makeSupplier({
        name: 'DISTRIBUIDORA FARMA...',
        cnpj: '12.345.678/0001-90',
        totalValue: 100000,
        totalCount: 2,
      }),
      makeSupplier({
        name: 'DISTRIBUIDORA FARMACEUTICA POTIGUAR LTDA',
        cnpj: '12345678000190',
        totalValue: 50000,
        totalCount: 1,
      }),
      makeSupplier({
        name: 'EMPRESA GENERICA PENDENTE LTDA',
        cnpj: '98.765.432/0001-10',
        totalValue: 40000,
        totalCount: 1,
      }),
      makeSupplier({
        name: 'MARIA JOSE DA SILVA',
        cnpj: '123.456.789-01',
        totalValue: 12000,
        totalCount: 2,
      }),
      makeSupplier({
        name: 'JOAO PEREIRA SANTOS',
        cnpj: '98765432100',
        totalValue: 8000,
        totalCount: 1,
      }),
      makeSupplier({
        name: 'FORNECEDOR AVULSO SEM DOCUMENTO',
        cnpj: '',
        totalValue: 25000,
        totalCount: 1,
      }),
    ];

    const dedup = deduplicateSuppliersByCnpj(suppliers);
    expect(dedup.uniqueCnpjCount).toBe(2);
    expect(dedup.pessoaFisicaCount).toBe(2);
    expect(dedup.semDocumentoCount).toBe(1);
    // CPF nunca entra na contagem de "sem CNPJ" / "sem documento"
    expect(dedup.withoutCnpjCount).toBe(1);
    expect(dedup.allUniqueSuppliers).toHaveLength(
      dedup.uniqueCnpjCount + dedup.pessoaFisicaCount + dedup.semDocumentoCount
    );
    expect(dedup.uniqueCnpjSuppliers[0].totalValue).toBeCloseTo(150000, 2);

    const categories = getCategories();
    const overrides = getSupplierOverrides();
    const scoreboard = computeClassificationScoreboard(
      dedup.allUniqueSuppliers,
      (row) => {
        const res = resolveSupplierCategoryWithOrigin(
          row.displayName,
          row.docType === 'pj' ? row.cnpj14 : row.docType === 'pf' ? row.cpf11 : '',
          categories,
          overrides
        );
        return {
          category: res.category,
          origin: res.origin,
          autoSubOrigin: res.autoSubOrigin,
          reason: res.reason,
        };
      }
    );

    // Placar principal considera SOMENTE Pessoas Jurídicas (150k + 40k = 190k)
    expect(scoreboard.totalCount).toBe(2);
    expect(scoreboard.allSuppliersCount).toBe(5);
    expect(scoreboard.totalValue).toBeCloseTo(190000, 2);
    expect(scoreboard.classifiedCount).toBe(1);
    expect(scoreboard.unclassifiedCount).toBe(1);
    expect(scoreboard.classifiedValue).toBeCloseTo(150000, 2);
    expect(scoreboard.unclassifiedValue).toBeCloseTo(40000, 2);
    expect(scoreboard.byOrigin.nome.count).toBe(1);
    expect(scoreboard.byOrigin.pendente.count).toBe(1);
    expect(scoreboard.byOrigin.pendente.value).toBeCloseTo(40000, 2);
    // Pessoas Físicas e Sem documento ficam nos contadores informativos (não entram como pendentes)
    expect(scoreboard.pfCount).toBe(2);
    expect(scoreboard.pfValue).toBeCloseTo(20000, 2);
    expect(scoreboard.semDocumentoCount).toBe(1);
    expect(scoreboard.semDocumentoValue).toBeCloseTo(25000, 2);
  });

  it('herda categoria pela raiz de 8 dígitos do CNPJ e permite sobrescrever filial específica (14 dígitos)', () => {
    const categories = getCategories();

    // Salva categoria na raiz (8 dígitos: 33445566)
    const overridesAfterRoot = saveSupplierOverrideWithScope(
      '33.445.566/0001-10',
      'GRUPO EMPRESARIAL MATRIZ',
      'cat_med',
      'root8'
    );

    // Filial /0002-91 herda cat_med pela raiz de 8 dígitos
    const branchInherited = resolveSupplierCategoryWithOrigin(
      'GRUPO EMPRESARIAL FILIAL',
      '33.445.566/0002-91',
      categories,
      overridesAfterRoot
    );
    expect(branchInherited.category.id).toBe('cat_med');
    expect(branchInherited.origin).toBe('manual');
    expect(branchInherited.inheritedFromRoot8).toBe(true);

    // Override exato na filial /0002-91 prevalece sobre a raiz
    const overridesAfterExact = saveSupplierOverrideWithScope(
      '33.445.566/0002-91',
      'GRUPO EMPRESARIAL FILIAL',
      'cat_alim',
      'exact14'
    );

    const branchExact = resolveSupplierCategoryWithOrigin(
      'GRUPO EMPRESARIAL FILIAL',
      '33.445.566/0002-91',
      categories,
      overridesAfterExact
    );
    expect(branchExact.category.id).toBe('cat_alim');
    expect(branchExact.inheritedFromRoot8).toBe(false);

    // Matriz continua com cat_med
    const matriz = resolveSupplierCategoryWithOrigin(
      'GRUPO EMPRESARIAL MATRIZ',
      '33.445.566/0001-10',
      categories,
      overridesAfterExact
    );
    expect(matriz.category.id).toBe('cat_med');
  });

  it('sugere categoria para entes públicos sem classificar automaticamente de forma cega', () => {
    const fms = suggestPublicEntityCategory('FUNDO MUNICIPAL DE SAUDE DE MOSSORO');
    expect(fms?.categoryId).toBe('cat_transf');

    const tj = suggestPublicEntityCategory('TRIBUNAL DE JUSTICA DO RN');
    expect(tj?.categoryId).toBe('cat_repasses_institucionais');

    const privado = suggestPublicEntityCategory('COMERCIAL ALFA LTDA');
    expect(privado).toBeNull();
  });
});

describe('Melhorias Funcionais — Exercício e Idade das NLs (sem alterar totais do painel)', () => {
  it('separa exercício atual vs anteriores, classifica nas 5 faixas e preserva totais do painel', () => {
    const refDate = new Date('2026-12-10T12:00:00Z');
    const obedeceFile = makeFile({
      id: 'obd-1',
      fileName: 'Obedece_10_12_2026.xlsx',
      stage: 'obedece',
      headers: ['NL', 'Favorecido', 'CNPJ', 'Valor', 'Data Aceite'],
      detectedNumeroCol: 'NL',
      detectedFavorecidoCol: 'Favorecido',
      detectedCnpjCol: 'CNPJ',
      detectedValorCol: 'Valor',
      detectedDataAceiteCol: 'Data Aceite',
      rows: [
        {
          NL: '2026NL000010',
          Favorecido: 'FORNECEDOR RECENTE',
          CNPJ: '11.111.111/0001-11',
          Valor: 10000,
          'Data Aceite': '25/11/2026', // 15 dias -> ate_30
        },
        {
          NL: '2025NL000020',
          Favorecido: 'FORNECEDOR ANTERIOR A',
          CNPJ: '22.222.222/0001-22',
          Valor: 80000,
          'Data Aceite': '01/06/2025', // > 1 ano -> 1_5_anos
        },
      ],
    });

    const naoObedeceFile = makeFile({
      id: 'nobd-1',
      fileName: 'NaoObedece_10_12_2026.xlsx',
      stage: 'nao_obedece',
      headers: ['NL', 'Favorecido', 'CNPJ', 'Valor', 'Data Aceite'],
      detectedNumeroCol: 'NL',
      detectedFavorecidoCol: 'Favorecido',
      detectedCnpjCol: 'CNPJ',
      detectedValorCol: 'Valor',
      detectedDataAceiteCol: 'Data Aceite',
      rows: [
        {
          NL: '2019NL000030',
          Favorecido: 'FORNECEDOR MUITO ANTIGO',
          CNPJ: '33.333.333/0001-33',
          Valor: 30000,
          'Data Aceite': '10/01/2019', // > 5 anos -> mais_5_anos
        },
      ],
    });

    expect(parseNlYear('2025NL000020')).toBe(2025);
    expect(classifyNlAgeBucket(15)).toBe('ate_30');
    expect(classifyNlAgeBucket(60)).toBe('31_90');
    expect(classifyNlAgeBucket(200)).toBe('91_365');
    expect(classifyNlAgeBucket(700)).toBe('1_5_anos');
    expect(classifyNlAgeBucket(2500)).toBe('mais_5_anos');

    const aging = analyzeNlQueueAging([obedeceFile, naoObedeceFile], refDate);
    expect(aging.referenceYear).toBe(2026);
    expect(aging.exercicioAtualCount).toBe(1);
    expect(aging.exercicioAtualValor).toBeCloseTo(10000, 2);
    expect(aging.exerciciosAnterioresCount).toBe(2);
    expect(aging.exerciciosAnterioresValor).toBeCloseTo(110000, 2);
    expect(aging.topPriorYearCreditors[0].fornecedor).toBe('FORNECEDOR ANTERIOR A');
    expect(aging.buckets.find((b) => b.key === 'ate_30')?.obedeceValor).toBeCloseTo(10000, 2);
    expect(aging.buckets.find((b) => b.key === 'mais_5_anos')?.naoObedeceValor).toBeCloseTo(30000, 2);

    // Confirma que os totais do painel principal continuam somando todas as NLs na fila (10k + 80k + 30k = 120k)
    const dashboard = processUploadedFiles([obedeceFile, naoObedeceFile]);
    expect(dashboard.totalLiqObedece).toBeCloseTo(90000, 2);
    expect(dashboard.totalLiqNaoObedece).toBeCloseTo(30000, 2);
    expect(dashboard.grandTotalValue).toBeCloseTo(120000, 2);
  });
});

describe('Melhorias Funcionais — Frescor de OBs, Qualidade dos Dados e Tamanho do Payload', () => {
  it('inclui a fonte OBs no resumo de frescor das fontes pela maior Data Referência ou nome do arquivo', () => {
    const refMs = new Date('2026-12-10T12:00:00Z').getTime();
    const summary = buildSourcesFreshnessSummary([], refMs, {
      ordensBancariasFileName: 'OBs - sigef - Principal.xlsx',
      ordensBancariasList: [
        makeOb({
          id: 'ob-f1',
          ob: '2026OB001',
          pp: '2026PP001',
          valor: 1000,
          dataReferencia: '09/12/2026',
          dataIso: '2026-12-09',
        }),
      ],
    });

    const obEntry = summary.entries.find((s) => s.stage === 'ordem_bancaria');
    expect(obEntry).toBeDefined();
    expect(obEntry?.label).toBe('OBs');
    expect(obEntry?.displayShort).toContain('09/12');
  });

  it('identifica CNPJs com nomes diferentes e fornecedores sem CNPJ na análise de qualidade', () => {
    const f1 = makeFile({
      id: 'q-1',
      fileName: 'Base.xlsx',
      stage: 'base_pps',
      headers: ['Favorecido', 'CNPJ'],
      detectedFavorecidoCol: 'Favorecido',
      detectedCnpjCol: 'CNPJ',
      rows: [
        { Favorecido: 'MEDICA POTIGUAR...', CNPJ: '55.666.777/0001-88' },
        { Favorecido: 'MEDICA POTIGUAR COMERCIO LTDA', CNPJ: '55666777000188' },
        { Favorecido: 'PRESTADOR SEM DOCUMENTO', CNPJ: '' },
      ],
    });

    const report = analyzeSupplierDataQuality([f1], [], {});
    expect(report.totalDuplicateCnpjs).toBe(1);
    expect(report.duplicateNameCnpjs[0].cnpj14).toBe('55666777000188');
    expect(report.duplicateNameCnpjs[0].names).toHaveLength(2);
    expect(report.duplicateNameCnpjs[0].suggestedOfficialName).toBe('MEDICA POTIGUAR COMERCIO LTDA');
    expect(report.totalWithoutCnpj).toBe(1);
    expect(report.suppliersWithoutCnpj[0].name).toBe('PRESTADOR SEM DOCUMENTO');
  });

  it('calcula tamanho do estado do Drive por parte e sinaliza aviso acima de 30 MB', () => {
    const small = computeDrivePayloadSizeBreakdown({
      filesSummary: [{ id: '1', rows: [1, 2, 3] }],
      compactObIndex: { v: 1, rows: [] },
      alerts: [],
      preferences: { a: 1 },
      other: { ok: true },
    });
    expect(small.totalBytes).toBeGreaterThan(0);
    expect(small.items).toHaveLength(5);
    expect(small.exceeds30Mb).toBe(false);

    const hugeChunk = 'x'.repeat(DRIVE_PAYLOAD_WARNING_BYTES + 1024 * 1024);
    const large = computeDrivePayloadSizeBreakdown({
      filesSummary: hugeChunk,
      compactObIndex: null,
      alerts: [],
      preferences: {},
      other: {},
    });
    expect(large.exceeds30Mb).toBe(true);
    expect(large.items.find((i) => i.key === 'arquivos')?.percent).toBeGreaterThan(99);
  });
});

describe('Correções — Datas em Número Serial do Excel, CPF vs Sem Documento e Conciliação OB × PP', () => {
  beforeEach(() => {
    if (typeof localStorage !== 'undefined') {
      localStorage.clear();
    }
    clearPendenciaStates(true);
  });

  it('converte números seriais do Excel (inteiro, decimal e texto) para data e competência sem exibir número cru', () => {
    // 46258 = 24/08/2026; 43435 = 01/12/2018 (dez./18)
    expect(parseExcelSerialToUtcMs(46258)).toBe(Date.UTC(2026, 7, 24));
    expect(parseExcelSerialToUtcMs('46258')).toBe(Date.UTC(2026, 7, 24));
    expect(parseExcelSerialToUtcMs('46258.75')).toBe(Date.UTC(2026, 7, 24));
    expect(parseExcelSerialToUtcMs('46258,25')).toBe(Date.UTC(2026, 7, 24));
    expect(parseExcelSerialToUtcMs(12345)).toBeNull();
    expect(parseExcelSerialToUtcMs(90000)).toBeNull();

    expect(parseObDateToUtcMs(46258)).toBe(Date.UTC(2026, 7, 24));
    expect(parseObDateToUtcMs('46258')).toBe(Date.UTC(2026, 7, 24));
    expect(formatSpreadsheetDate(46258)).toBe('24/08/2026');
    expect(formatSpreadsheetDate('46258,5')).toBe('24/08/2026');

    expect(normalizeCompetencia(43435)).toBe('2018-12');
    expect(normalizeCompetencia('43435')).toBe('2018-12');
    expect(formatCompetenciaLabel(null, 43435)).toBe('dez./18');
    expect(formatCompetenciaLabel('43435')).toBe('dez./18');
    expect(formatCompetenciaLabel('2018-12')).toBe('dez./18');

    const refDate = new Date('2026-12-09T12:00:00Z');
    expect(computeObAgeDays(46258, undefined, refDate)).toBe(107);
    expect(computeObAgeDays('24/08/2026', undefined, refDate)).toBe(107);
  });

  it('classifica idade das NLs na fila corretamente com seriais do Excel, dd/mm/aaaa e fallback sem alterar totais', () => {
    const refDate = new Date('2026-12-09T12:00:00Z');
    // 19/11/2026 = 20 dias antes de 09/12/2026 -> serial 46345
    const obedeceFile = makeFile({
      id: 'serial-obd',
      fileName: 'Obedece_09_12_2026.xlsx',
      stage: 'obedece',
      headers: ['NL', 'Favorecido', 'CNPJ', 'Valor', 'Data Aceite'],
      detectedNumeroCol: 'NL',
      detectedFavorecidoCol: 'Favorecido',
      detectedCnpjCol: 'CNPJ',
      detectedValorCol: 'Valor',
      detectedDataAceiteCol: 'Data Aceite',
      rows: [
        {
          NL: '2026NL000101',
          Favorecido: 'FORNECEDOR SERIAL 107 DIAS',
          CNPJ: '11.111.111/0001-11',
          Valor: 50000,
          'Data Aceite': 46258, // 24/08/2026 -> 107 dias -> 91_365
        },
        {
          NL: '2026NL000102',
          Favorecido: 'FORNECEDOR SERIAL 20 DIAS',
          CNPJ: '22.222.222/0001-22',
          Valor: 30000,
          'Data Aceite': '46345.5', // 19/11/2026 -> 20 dias -> ate_30
        },
        {
          NL: '2026NL000103',
          Favorecido: 'FORNECEDOR TEXTO 55 DIAS',
          CNPJ: '33.333.333/0001-33',
          Valor: 20000,
          'Data Aceite': '15/10/2026', // 55 dias -> 31_90
        },
        {
          NL: '2024NL000104',
          Favorecido: 'FORNECEDOR SEM DATA FALLBACK',
          CNPJ: '44.444.444/0001-44',
          Valor: 15000,
          'Data Aceite': '-', // fallback 01/07/2024 -> 1_5_anos
        },
      ],
    });

    const aging = analyzeNlQueueAging([obedeceFile], refDate);
    expect(aging.totalQueueValor).toBeCloseTo(115000, 2);
    expect(aging.exercicioAtualValor).toBeCloseTo(100000, 2);
    expect(aging.exerciciosAnterioresValor).toBeCloseTo(15000, 2);

    expect(aging.buckets.find((b) => b.key === 'ate_30')?.totalValor).toBeCloseTo(30000, 2);
    expect(aging.buckets.find((b) => b.key === '31_90')?.totalValor).toBeCloseTo(20000, 2);
    expect(aging.buckets.find((b) => b.key === '91_365')?.totalValor).toBeCloseTo(50000, 2);
    expect(aging.buckets.find((b) => b.key === '1_5_anos')?.totalValor).toBeCloseTo(15000, 2);

    // Total do painel permanece idêntico
    const dashboard = processUploadedFiles([obedeceFile]);
    expect(dashboard.totalLiqObedece).toBeCloseTo(115000, 2);
  });

  it('não inclui Pessoas Físicas (CPF) na lista de sem documento da análise de qualidade', () => {
    const f1 = makeFile({
      id: 'q-cpf',
      fileName: 'Base.xlsx',
      stage: 'base_pps',
      headers: ['Favorecido', 'CNPJ'],
      detectedFavorecidoCol: 'Favorecido',
      detectedCnpjCol: 'CNPJ',
      rows: [
        { Favorecido: 'EMPRESA VALIDA LTDA', CNPJ: '12.345.678/0001-90' },
        { Favorecido: 'ANA CLARA MEDEIROS', CNPJ: '123.456.789-01' },
        { Favorecido: 'CREDOR SEM IDENTIFICACAO', CNPJ: '' },
      ],
    });

    const report = analyzeSupplierDataQuality([f1], [], {});
    expect(report.totalPessoaFisica).toBe(1);
    expect(report.totalWithoutDoc).toBe(1);
    expect(report.totalWithoutCnpj).toBe(1);
    expect(report.suppliersWithoutDoc[0].name).toBe('CREDOR SEM IDENTIFICACAO');
  });

  it('conciliação OB × PP: calcula apenas PPs pagas ausentes quando relatório está completo e emite aviso com valor 0 quando ausente/incompleto', () => {
    const refDate = new Date('2026-12-10T12:00:00Z');
    const baseFile = makeFile({
      id: 'base-recon',
      fileName: 'Relatorio_10_12_2026_10_00.xlsx',
      stage: 'base_pps',
      sourceExtractedAtIso: '2026-12-10T10:00:00Z',
      headers: ['PP', 'OB', 'Situação', 'Favorecido', 'CNPJ', 'Valor'],
      detectedPpCol: 'PP',
      detectedObCol: 'OB',
      detectedSituacaoCol: 'Situação',
      detectedFavorecidoCol: 'Favorecido',
      detectedCnpjCol: 'CNPJ',
      detectedValorCol: 'Valor',
      rows: [
        { PP: '2026PP001001', OB: '2026OB001001', Situação: 'PPCB', Favorecido: 'EMP A', CNPJ: '11.111.111/0001-11', Valor: 100000 },
        { PP: '2026PP001002', OB: '2026OB001002', Situação: 'PPCB', Favorecido: 'EMP B', CNPJ: '22.222.222/0001-22', Valor: 100000 },
        { PP: '2026PP001003', OB: '2026OB001003', Situação: 'PPCB', Favorecido: 'EMP C', CNPJ: '33.333.333/0001-33', Valor: 100000 },
        { PP: '2026PP001004', OB: '2026OB001004', Situação: 'PPCB', Favorecido: 'EMP D', CNPJ: '44.444.444/0001-44', Valor: 12345.67 },
      ],
    });

    // Caso 1: Relatório de OB completo (3 de 4 = 75% >= 50%), apenas 1 PP paga faltando (R$ 12.345,67)
    const completeObs: OrdemBancariaItem[] = [
      makeOb({ id: 'o1', ob: '2026OB001001', pp: '2026PP001001', valor: 100000, dataReferencia: '05/12/2026', dataIso: '2026-12-05' }),
      makeOb({ id: 'o2', ob: '2026OB001002', pp: '2026PP001002', valor: 100000, dataReferencia: '05/12/2026', dataIso: '2026-12-05' }),
      makeOb({ id: 'o3', ob: '2026OB001003', pp: '2026PP001003', valor: 100000, dataReferencia: '05/12/2026', dataIso: '2026-12-05' }),
    ];

    const reconComplete = computePagamentosPainelReconciliation([baseFile], completeObs, refDate);
    expect(reconComplete.isObReportMissingOrIncomplete).toBe(false);
    expect(reconComplete.paidPpsWithoutObCount).toBe(1);
    expect(reconComplete.paidPpsWithoutObValue).toBeCloseTo(12345.67, 2);
    expect(reconComplete.diferencaPainelMenosOb).toBeCloseTo(
      reconComplete.painelPagoAnoTotal - reconComplete.obReportPagoTotal,
      2
    );

    const pendComplete = computePendencias([baseFile], completeObs, {
      referenceDate: refDate,
      ordensBancariasFileName: 'OBs_10_12_2026_10_00.xlsx',
    });
    const missingPend = pendComplete.find((p) => p.id === 'reconciliacao::pps_pagas_sem_ob');
    expect(missingPend).toBeDefined();
    expect(missingPend?.valor).toBeCloseTo(12345.67, 2);
    expect(missingPend?.titulo).toContain('1 PP paga não encontrada no relatório de OB');
    expect(pendComplete.some((p) => p.id === 'reconciliacao::ob_relatorio_incompleto')).toBe(false);

    // Caso 2a: Relatório de OB ausente ([]) -> aviso com valor 0, sem pendência bilionária
    const pendEmpty = computePendencias([baseFile], [], { referenceDate: refDate });
    const warnEmpty = pendEmpty.find((p) => p.id === 'reconciliacao::ob_relatorio_incompleto');
    expect(warnEmpty).toBeDefined();
    expect(warnEmpty?.titulo).toBe('Relatório de OB não carregado ou incompleto: reimporte');
    expect(warnEmpty?.valor).toBe(0);
    expect(pendEmpty.some((p) => p.id === 'reconciliacao::pps_pagas_sem_ob')).toBe(false);

    // Caso 2b: Relatório de OB incompleto (1 de 4 = 25% < 50%) -> aviso com valor 0
    const partialObs = [completeObs[0]];
    const reconPartial = computePagamentosPainelReconciliation([baseFile], partialObs, refDate);
    expect(reconPartial.isObReportMissingOrIncomplete).toBe(true);
    const pendPartial = computePendencias([baseFile], partialObs, { referenceDate: refDate });
    const warnPartial = pendPartial.find((p) => p.id === 'reconciliacao::ob_relatorio_incompleto');
    expect(warnPartial).toBeDefined();
    expect(warnPartial?.titulo).toBe('Relatório de OB não carregado ou incompleto: reimporte');
    expect(warnPartial?.valor).toBe(0);
    expect(pendPartial.some((p) => p.id === 'reconciliacao::pps_pagas_sem_ob')).toBe(false);
  });
});
