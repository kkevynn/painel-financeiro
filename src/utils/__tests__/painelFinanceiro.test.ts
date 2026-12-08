import { describe, it, expect } from 'vitest';
import {
  normalizeCompetencia,
  parseNfList,
  normalizeProcessoSei,
  normalizeCeCode,
  normalizeCpfCnpj,
} from '../documentNormalization';
import { processUploadedFiles, evaluatePPProntaAO, detectStageFromFileName } from '../excelParser';
import {
  buildCompanyAuditSummary,
  computeMonthlyPaymentsBreakdown,
} from '../auditCompanyService';
import {
  classifySituacaoSigef,
  contaComoPago,
  evaluatePPInProgress,
  PPNC_ALERTA_DIAS,
  PPNC_CONTA_COMO_PAGO,
  SITUACOES_PP,
  SITUACOES_OB,
} from '../situacoesSigef';
import {
  linkOrdensBancariasToBasePps,
  filterLinkedObsBySelector,
  invalidateObPpStatusCache,
} from '../obPpStatus';
import {
  encodeCompactObIndex,
  decodeCompactObIndex,
  isValidCompactObIndex,
} from '../compactObIndex';
import {
  buildSupplierSixMonthHistory,
  buildAllSuppliersSixMonthOverview,
  buildSupplierCompleteDossier,
  groupDossierItems,
} from '../supplierDossierService';
import {
  OrdemBancariaItem,
  enrichSuppliersWithOrdensBancarias,
} from '../ordemBancariaParser';
import {
  computeSuggestedMeta,
  computeProportionalMetaStatus,
} from '../metaCalculation';
import {
  mergeMetasStores,
  MetasMensaisStore,
} from '../metasMensaisService';
import {
  DEFAULT_CATEGORIES,
  extractNaturezaCodes,
  classifySingleEmpenhoSignal,
  classifySupplierByName,
  autoCategorizeSuppliersFromFiles,
  resolveSupplierCategoryWithOrigin,
  saveAutoSupplierCategories,
} from '../categoryService';
import { FileData } from '../../types';

describe('Normalização de documentos', () => {
  it('normaliza formatos de competência e ignora valores vazios/traços', () => {
    expect(normalizeCompetencia('set./26')).toBe('2026-09');
    expect(normalizeCompetencia('set/26')).toBe('2026-09');
    expect(normalizeCompetencia('SET./2026')).toBe('2026-09');
    expect(normalizeCompetencia('2026-09')).toBe('2026-09');
    expect(normalizeCompetencia('09/2026')).toBe('2026-09');
    expect(normalizeCompetencia('-')).toBe('');
    expect(normalizeCompetencia('')).toBe('');
  });

  it('separa listas de NFs e remove ponto separador de milhar', () => {
    expect(parseNfList('87174, 87219, 87285 e 87349')).toEqual([
      '87174',
      '87219',
      '87285',
      '87349',
    ]);
    expect(parseNfList('86.845, 87.044')).toEqual(['86845', '87044']);
    expect(parseNfList('1.234.567')).toEqual(['1234567']);
    expect(parseNfList('-')).toEqual([]);
    expect(parseNfList('')).toEqual([]);
  });

  it('normaliza processo SEI e código CE', () => {
    expect(normalizeProcessoSei('00610123.000456/2026-11')).toBe('00610123.000456/2026-11');
    expect(normalizeProcessoSei('-')).toBe('');
    expect(normalizeCeCode('2026ce001234')).toBe('2026CE001234');
    expect(normalizeCeCode('CE: 2026CE004567')).toBe('2026CE004567');
    expect(normalizeCeCode('-')).toBe('');
  });

  it('normaliza CNPJ (14 dígitos com raiz de 8) e CPF (11 dígitos sem raiz de 8)', () => {
    const cnpj = normalizeCpfCnpj('15.229.287/0001-01');
    expect(cnpj.type).toBe('cnpj');
    expect(cnpj.digits).toBe('15229287000101');
    expect(cnpj.root8).toBe('15229287');
    expect(cnpj.formatted).toBe('15.229.287/0001-01');

    const cnpjSemZero = normalizeCpfCnpj('5229287000101');
    expect(cnpjSemZero.type).toBe('cnpj');
    expect(cnpjSemZero.digits).toBe('05229287000101');
    expect(cnpjSemZero.root8).toBe('05229287');

    const cpfFormatado = normalizeCpfCnpj('123.456.789-01');
    expect(cpfFormatado.type).toBe('cpf');
    expect(cpfFormatado.digits).toBe('12345678901');
    expect(cpfFormatado.root8).toBe('');
    expect(cpfFormatado.formatted).toBe('123.456.789-01');

    const cpfPuro = normalizeCpfCnpj('12345678999');
    expect(cpfPuro.type).toBe('cpf');
    expect(cpfPuro.digits).toBe('12345678999');
    expect(cpfPuro.root8).toBe('');
  });
});

describe('Paridade de Em Andamento entre Painel Principal e Extrato do Fornecedor', () => {
  it('conta AO sem nota de empenho no Em andamento com aviso e rejeita apenas quando falta PP, OB ou favorecido', () => {
    const semNe = evaluatePPInProgress({
      situacaoRaw: 'AO',
      numeroPP: '2026PP024378',
      ordemBancaria: '2026OB085941',
      favorecido: 'VIVRE COMERCIO DE PRODUTOS HOSPITALARES LTDA',
      notaEmpenho: '',
      valor: 83608.27,
    });
    expect(semNe.classification.grupo).toBe('em_andamento');
    expect(semNe.countsAsEmAndamento).toBe(true);
    expect(semNe.valid).toBe(true);
    expect(semNe.warnings).toContain('Sem nota de empenho');

    const semNeCompat = evaluatePPProntaAO({
      situacaoRaw: 'AO',
      numeroRaw: '2026PP024378',
      obRaw: '2026OB085941',
      favorecidoRaw: 'VIVRE COMERCIO DE PRODUTOS HOSPITALARES LTDA',
      notaEmpenhoRaw: '2026',
      valor: 83608.27,
    });
    expect(semNeCompat.isValid).toBe(true);
    expect(semNeCompat.warnings).toContain('Sem nota de empenho');

    const semOb = evaluatePPInProgress({
      situacaoRaw: 'AO',
      numeroPP: '2026PP024378',
      ordemBancaria: '',
      favorecido: 'VIVRE COMERCIO DE PRODUTOS HOSPITALARES LTDA',
      notaEmpenho: '2026NE001111',
      valor: 83608.27,
    });
    expect(semOb.countsAsEmAndamento).toBe(false);
    expect(semOb.missingFields).toContain('OB');

    // AP (A pagar) não exige OB e vai para grupo a_pagar (fora de em_andamento)
    const aPagar = evaluatePPInProgress({
      situacaoRaw: 'AP',
      numeroPP: '2026PP024999',
      ordemBancaria: '',
      favorecido: 'VIVRE COMERCIO DE PRODUTOS HOSPITALARES LTDA',
      notaEmpenho: '',
      valor: 5000,
    });
    expect(aPagar.classification.grupo).toBe('a_pagar');
    expect(aPagar.countsAsEmAndamento).toBe(false);
    expect(aPagar.countsAsAPagar).toBe(true);
    expect(aPagar.missingFields).toEqual([]);
  });

  it('mantém paridade exata entre painel principal e extrato no caso da Vivre (AO com e sem NE somadas)', () => {
    const basePpsFile: FileData = {
      id: 'file-pp-1',
      fileName: 'Base_PPs_15032026_1000.xlsx',
      stage: 'base_pps',
      headers: ['Data', 'Número', 'OB', 'Situação', 'Favorecido', 'Nota de Empenho', 'Fonte', 'Valor'],
      detectedDataCol: 'Data',
      detectedNumeroCol: 'Número',
      detectedPpCol: 'Número',
      detectedObCol: 'OB',
      detectedSituacaoCol: 'Situação',
      detectedFavorecidoCol: 'Favorecido',
      detectedNotaEmpenhoCol: 'Nota de Empenho',
      detectedFonteCol: 'Fonte',
      detectedValorCol: 'Valor',
      rows: [
        {
          Data: '10/03/2026',
          Número: '2026PP024001',
          OB: '2026OB085100',
          Situação: 'AO',
          Favorecido: '15.229.287/0001-01 - VIVRE COMÉRCIO DE PRODUTOS HOSPITALARES LTDA',
          'Nota de Empenho': '2026NE001111',
          Fonte: '0500',
          Valor: '28.078,96',
        },
        {
          Data: '12/03/2026',
          Número: '2026PP024378',
          OB: '2026OB085941',
          Situação: 'AO',
          Favorecido: '15.229.287/0001-01 - VIVRE COMÉRCIO DE PRODUTOS HOSPITALARES LTDA',
          'Nota de Empenho': '',
          Fonte: '0500',
          Valor: '83.608,27',
        },
      ],
    };

    const obedeceFile: FileData = {
      id: 'file-obedece-1',
      fileName: 'Obedece_2026.xlsx',
      stage: 'obedece',
      headers: ['Data', 'NL', 'Favorecido', 'CE', 'Fonte', 'Valor'],
      detectedDataCol: 'Data',
      detectedNumeroCol: 'NL',
      detectedFavorecidoCol: 'Favorecido',
      detectedCeCol: 'CE',
      detectedFonteCol: 'Fonte',
      detectedValorCol: 'Valor',
      rows: [
        {
          Data: '15/03/2026',
          NL: '2026NL010001',
          Favorecido: '15.229.287/0001-01 - VIVRE COMÉRCIO DE PRODUTOS HOSPITALARES LTDA',
          CE: '2026CE005555',
          Fonte: '0500',
          Valor: '28.800,00',
        },
      ],
    };

    const metrics = processUploadedFiles([basePpsFile, obedeceFile]);
    const vivreMain = metrics.consolidatedSuppliers.find((s) =>
      s.cnpj.replace(/\D/g, '').includes('15229287000101')
    );
    expect(vivreMain).toBeDefined();

    const extract = buildCompanyAuditSummary(
      { name: 'VIVRE COMÉRCIO DE PRODUTOS HOSPITALARES LTDA', cnpj: '15.229.287/0001-01' },
      [basePpsFile, obedeceFile]
    );

    // Paridade exata entre painel principal e extrato: 28.078,96 + 83.608,27 = 111.687,23
    expect(vivreMain!.basePpsValue).toBeCloseTo(111687.23, 2);
    expect(extract.ppProntasAOValue).toBeCloseTo(111687.23, 2);
    expect(vivreMain!.liqObedeceValue).toBeCloseTo(28800, 2);
    expect(extract.liqObedeceValue).toBeCloseTo(28800, 2);
    expect(vivreMain!.liqNaoObedeceValue).toBeCloseTo(0, 2);
    expect(extract.liqNaoObedeceValue).toBeCloseTo(0, 2);
    expect(vivreMain!.totalValue).toBeCloseTo(140487.23, 2);
    expect(extract.totalConsolidatedValue).toBeCloseTo(140487.23, 2);

    // PP sem NE gera aviso explícito "Sem nota de empenho"
    const rowSemNe = extract.allRows.find((r) => r.pp === '2026PP024378');
    expect(rowSemNe).toBeDefined();
    expect(rowSemNe!.warnings).toContain('Sem nota de empenho');
  });

  it('atualiza PP de AO para PPCB entre dois relatórios de Base de PPs (mais recente prevalece) e sinaliza PPs só no antigo', () => {
    const fileOld: FileData = {
      id: 'pp-old',
      fileName: 'Relatorio_PPs_01032026_0900.xlsx',
      stage: 'base_pps',
      sourceExtractedAtIso: '2026-03-01T09:00:00.000Z',
      headers: ['Data', 'Número', 'OB', 'Situação', 'Favorecido', 'Nota de Empenho', 'Valor'],
      detectedDataCol: 'Data',
      detectedNumeroCol: 'Número',
      detectedPpCol: 'Número',
      detectedObCol: 'OB',
      detectedSituacaoCol: 'Situação',
      detectedFavorecidoCol: 'Favorecido',
      detectedNotaEmpenhoCol: 'Nota de Empenho',
      detectedValorCol: 'Valor',
      rows: [
        {
          Data: '01/03/2026',
          Número: '2026PP000500',
          OB: '2026OB000500',
          Situação: 'AO',
          Favorecido: '11.222.333/0001-44 - EMPRESA TESTE LTDA',
          'Nota de Empenho': '2026NE000100',
          Valor: '10.000,00',
        },
        {
          Data: '01/03/2026',
          Número: '2026PP000501',
          OB: '2026OB000501',
          Situação: 'AO',
          Favorecido: '11.222.333/0001-44 - EMPRESA TESTE LTDA',
          'Nota de Empenho': '2026NE000101',
          Valor: '5.000,00',
        },
      ],
    };

    const fileNew: FileData = {
      ...fileOld,
      id: 'pp-new',
      fileName: 'Relatorio_PPs_10032026_1400.xlsx',
      sourceExtractedAtIso: '2026-03-10T14:00:00.000Z',
      rows: [
        {
          Data: '01/03/2026',
          Número: '2026PP000500',
          OB: '2026OB000500',
          Situação: 'PPCB',
          Favorecido: '11.222.333/0001-44 - EMPRESA TESTE LTDA',
          'Nota de Empenho': '2026NE000100',
          Valor: '10.000,00',
        },
      ],
    };

    const metrics = processUploadedFiles([fileOld, fileNew]);
    const mainSup = metrics.consolidatedSuppliers.find((s) =>
      s.cnpj.replace(/\D/g, '').includes('11222333000144')
    );
    const extract = buildCompanyAuditSummary(
      { name: 'EMPRESA TESTE LTDA', cnpj: '11.222.333/0001-44' },
      [fileOld, fileNew]
    );

    // 2026PP000500 virou PPCB (pago) e 2026PP000501 só está no relatório antigo (fora dos totais)
    expect(mainSup?.basePpsValue || 0).toBe(0);
    expect(extract.ppProntasAOValue).toBe(0);
    expect(extract.totalConsolidatedValue).toBe(0);
    expect(extract.enviadasBancoValue).toBeCloseTo(10000, 2);
    expect(metrics.dataObservations?.onlyInOlderBasePpsCount).toBe(1);
    expect(extract.onlyInOlderBasePpsCount).toBe(1);
  });

  it('nunca mistura CPFs diferentes que compartilham os primeiros 8 dígitos', () => {
    const fileCpf: FileData = {
      id: 'file-cpf',
      fileName: 'Obedece_CPF.xlsx',
      stage: 'obedece',
      headers: ['Data', 'NL', 'Favorecido', 'Valor'],
      detectedDataCol: 'Data',
      detectedNumeroCol: 'NL',
      detectedFavorecidoCol: 'Favorecido',
      detectedValorCol: 'Valor',
      rows: [
        {
          Data: '05/03/2026',
          NL: '2026NL000101',
          Favorecido: '123.456.789-01 - PESSOA FISICA A',
          Valor: '1.500,00',
        },
        {
          Data: '06/03/2026',
          NL: '2026NL000102',
          Favorecido: '123.456.780-99 - PESSOA FISICA B',
          Valor: '4.000,00',
        },
      ],
    };

    const extractA = buildCompanyAuditSummary(
      { name: 'PESSOA FISICA A', cnpj: '123.456.789-01' },
      [fileCpf]
    );
    expect(extractA.liqObedeceValue).toBeCloseTo(1500, 2);
    expect(extractA.allRows.length).toBe(1);
  });
});

describe('Meta sugerida e status proporcional do mês', () => {
  it('calcula meta sugerida a partir do primeiro mês pago nos 6 meses fechados com toggle de meses zerados', () => {
    // Janela de 6 meses fechados: [0, 0, 10000, 0, 20000, 30000]
    // Primeiro mês pago está no índice 2 -> subjanela ativa: [10000, 0, 20000, 30000] (soma = 60000)
    const comZeros = computeSuggestedMeta({
      closedMonthValues: [0, 0, 10000, 0, 20000, 30000],
      countZeroMonths: true,
    });
    expect(comZeros.baseMonthsCount).toBe(4);
    expect(comZeros.suggestedMeta).toBeCloseTo(15000, 2);

    const semZeros = computeSuggestedMeta({
      closedMonthValues: [0, 0, 10000, 0, 20000, 30000],
      countZeroMonths: false,
    });
    expect(semZeros.baseMonthsCount).toBe(3);
    expect(semZeros.suggestedMeta).toBeCloseTo(20000, 2);

    const semHistorico = computeSuggestedMeta({
      closedMonthValues: [0, 0, 0, 0, 0, 0],
      countZeroMonths: true,
    });
    expect(semHistorico.suggestedMeta).toBeNull();
    expect(semHistorico.baseMonthsCount).toBe(0);
  });

  it('classifica proporcionalmente o mês atual (Atingida / No ritmo / Atrasada) e meses fechados (Atingiu / Não atingiu)', () => {
    // 15 de abril de 2026 (mês de 30 dias -> esperado até hoje = 50% de 100.000 = 50.000)
    const refDate = new Date(2026, 3, 15);

    const atingida = computeProportionalMetaStatus({
      metaMensal: 100000,
      valorPagoMes: 105000,
      monthKey: '2026-04',
      referenceDate: refDate,
    });
    expect(atingida.status).toBe('atingida');
    expect(atingida.statusLabel).toBe('Atingida');
    expect(atingida.faltaMeta).toBe(0);
    expect(atingida.esperadoAteHoje).toBeCloseTo(50000, 2);

    const noRitmo = computeProportionalMetaStatus({
      metaMensal: 100000,
      valorPagoMes: 55000,
      monthKey: '2026-04',
      referenceDate: refDate,
    });
    expect(noRitmo.status).toBe('no_ritmo');
    expect(noRitmo.statusLabel).toBe('No ritmo');
    expect(noRitmo.faltaMeta).toBeCloseTo(45000, 2);

    const atrasada = computeProportionalMetaStatus({
      metaMensal: 100000,
      valorPagoMes: 20000,
      monthKey: '2026-04',
      referenceDate: refDate,
    });
    expect(atrasada.status).toBe('atrasada');
    expect(atrasada.statusLabel).toBe('Atrasada');

    // Mês fechado (Março/2026)
    const atingiu = computeProportionalMetaStatus({
      metaMensal: 100000,
      valorPagoMes: 100000,
      monthKey: '2026-03',
      referenceDate: refDate,
    });
    expect(atingiu.status).toBe('atingiu');
    expect(atingiu.statusLabel).toBe('Atingiu');

    const naoAtingiu = computeProportionalMetaStatus({
      metaMensal: 100000,
      valorPagoMes: 80000,
      monthKey: '2026-03',
      referenceDate: refDate,
    });
    expect(naoAtingiu.status).toBe('nao_atingiu');
    expect(naoAtingiu.statusLabel).toBe('Não atingiu');

    const semMeta = computeProportionalMetaStatus({
      metaMensal: null,
      valorPagoMes: 50000,
      monthKey: '2026-04',
      referenceDate: refDate,
    });
    expect(semMeta.status).toBe('sem_meta');
    expect(semMeta.statusLabel).toBe('Sem meta');
  });
});

describe('Merge de metas por fornecedor (updatedAt)', () => {
  it('preserva edições simultâneas em fornecedores diferentes e vence o updatedAt mais recente no mesmo fornecedor', () => {
    const local: MetasMensaisStore = {
      version: 2,
      updatedAt: 2000,
      entries: [],
      duplicidades: [],
      manualOverrides: {
        '15229287000101': {
          key: '15229287000101',
          empresa: 'VIVRE',
          cnpj14: '15229287000101',
          metaMensal: 90000,
          origemValor: 'Definida',
          categoria: 'Medicamentos',
          updatedAt: 2000,
        },
        '11111111000111': {
          key: '11111111000111',
          empresa: 'FORNECEDOR CONFLITO',
          cnpj14: '11111111000111',
          metaMensal: 10000,
          origemValor: 'Definida',
          categoria: 'Geral',
          updatedAt: 1000,
        },
      },
    };

    const remote: MetasMensaisStore = {
      version: 2,
      updatedAt: 3000,
      entries: [],
      duplicidades: [],
      manualOverrides: {
        '22222222000122': {
          key: '22222222000122',
          empresa: 'OUTRO FORNECEDOR',
          cnpj14: '22222222000122',
          metaMensal: 45000,
          origemValor: 'Definida',
          categoria: 'Serviços',
          updatedAt: 2500,
        },
        '11111111000111': {
          key: '11111111000111',
          empresa: 'FORNECEDOR CONFLITO',
          cnpj14: '11111111000111',
          metaMensal: 25000,
          origemValor: 'Definida',
          categoria: 'Geral',
          updatedAt: 3000,
        },
      },
    };

    const { store, localHadNewer } = mergeMetasStores(local, remote);

    // Ambas edições em fornecedores distintos foram preservadas
    expect(store.manualOverrides['15229287000101']?.metaMensal).toBe(90000);
    expect(store.manualOverrides['22222222000122']?.metaMensal).toBe(45000);

    // No conflito do mesmo fornecedor, venceu o updatedAt mais recente (3000 -> 25000)
    expect(store.manualOverrides['11111111000111']?.metaMensal).toBe(25000);

    // Local tinha registro que o remoto não tinha -> sinaliza para subir merge
    expect(localHadNewer).toBe(true);
    expect(store.updatedAt).toBe(3000);
  });
});

describe('Categorização automática por "Imprimir Nota Empenho Célula (2)"', () => {
  it('detecta corretamente o estágio natureza_despesa pelo nome do arquivo', () => {
    expect(detectStageFromFileName('Imprimir Nota Empenho Célula (2).xls')).toBe('natureza_despesa');
    expect(detectStageFromFileName('Imprimir Nota Empenho Celula (2).xlsx')).toBe('natureza_despesa');
  });

  it('extrai códigos MCASP pontuados e compactos e classifica todos os 8 grupos ampliados', () => {
    expect(extractNaturezaCodes('3.3.90.30.09 - MATERIAL FARMACOLÓGICO')).toEqual(
      expect.arrayContaining(['33903009', '339030'])
    );
    expect(extractNaturezaCodes('Célula 24131.10.302.0100.2001.33903950.0500')).toEqual(
      expect.arrayContaining(['33903950', '339039'])
    );

    // 1. Medicamentos, Farmacêuticos e Insumos Terapêuticos (inclui gases medicinais)
    expect(
      classifySingleEmpenhoSignal({ naturezaText: '3.3.90.30.09 - Material Farmacológico' })?.categoryId
    ).toBe('cat_med');
    expect(
      classifySingleEmpenhoSignal({
        naturezaText: '3.3.90.30.04 - Gás e outros materiais engarrafados',
        historicoText: 'Fornecimento de oxigênio medicinal',
      })?.categoryId
    ).toBe('cat_med');

    // 2. Materiais, Insumos e Equipamentos Médico-Hospitalares
    expect(
      classifySingleEmpenhoSignal({ naturezaText: '3.3.90.30.36 - Material Hospitalar' })?.categoryId
    ).toBe('cat_hosp');
    expect(
      classifySingleEmpenhoSignal({
        naturezaText:
          '4.4.90.52.08 - Aparelhos, Equipamentos, Utensílios Médico-Odontológico, Laboratorial e Hospitalar',
      })?.categoryId
    ).toBe('cat_hosp');

    // 3. Serviços de Saúde, Assistência Médica e Diagnósticos
    expect(
      classifySingleEmpenhoSignal({
        naturezaText: '3.3.90.39.50 - Serviços Médico-Hospitalar, Odontológico e Laboratorial',
      })?.categoryId
    ).toBe('cat_saude');

    // 4. Alimentação, Nutrição e Hotelaria Hospitalar
    expect(
      classifySingleEmpenhoSignal({ naturezaText: '3.3.90.30.07 - Gêneros de Alimentação' })?.categoryId
    ).toBe('cat_alim');
    expect(
      classifySingleEmpenhoSignal({ naturezaText: '3.3.90.39.41 - Fornecimento de Alimentação' })?.categoryId
    ).toBe('cat_alim');

    // 5. Obras, Engenharia, Manutenção e Utilidades
    expect(
      classifySingleEmpenhoSignal({ naturezaText: '4.4.90.51 - Obras e Instalações' })?.categoryId
    ).toBe('cat_eng');
    expect(
      classifySingleEmpenhoSignal({ naturezaText: '3.3.90.39.43 - Serviços de Energia Elétrica' })?.categoryId
    ).toBe('cat_eng');

    // 6. Serviços Terceirizados, Logística, TI e Apoio Administrativo
    expect(
      classifySingleEmpenhoSignal({ naturezaText: '3.3.90.37.02 - Limpeza e Conservação' })?.categoryId
    ).toBe('cat_serv');
    expect(
      classifySingleEmpenhoSignal({
        naturezaText: '3.3.90.40 - Serviços de Tecnologia da Informação e Comunicação',
      })?.categoryId
    ).toBe('cat_serv');

    // 7. Convênios, Transferências e Parcerias
    expect(
      classifySingleEmpenhoSignal({ naturezaText: '3.3.50.43 - Subvenções Sociais' })?.categoryId
    ).toBe('cat_transf');
    expect(
      classifySingleEmpenhoSignal({
        naturezaText: '3.3.40.41 - Contribuições Fundo Municipal de Saúde',
      })?.categoryId
    ).toBe('cat_transf');

    // 8. Demandas Judiciais, Indenizações e Obrigações Legais
    expect(
      classifySingleEmpenhoSignal({ naturezaText: '3.3.90.91 - Sentenças Judiciais' })?.categoryId
    ).toBe('cat_jud');
    expect(
      classifySingleEmpenhoSignal({ naturezaText: '3.3.90.93 - Indenizações e Restituições' })?.categoryId
    ).toBe('cat_jud');
  });

  it('categoriza fornecedores automaticamente a partir da planilha de empenhos com peso por valor, cruzamento por NE e precedência do ajuste manual', () => {
    saveAutoSupplierCategories({}, true);

    const empenhoCelulaFile: FileData = {
      id: 'file-ne-celula-2',
      fileName: 'Imprimir Nota Empenho Célula (2).xls',
      stage: 'natureza_despesa',
      headers: ['__celula_natureza__', 'Nota de Empenho', 'Favorecido', 'Histórico', 'Valor'],
      detectedNumeroCol: 'Nota de Empenho',
      detectedNotaEmpenhoCol: 'Nota de Empenho',
      detectedFavorecidoCol: 'Favorecido',
      detectedNaturezaCol: '__celula_natureza__',
      detectedValorCol: 'Valor',
      rows: [
        // Fornecedor com dois empenhos: maior valor em Medicamentos vence
        {
          __celula_natureza__: '3.3.90.30.09 - MATERIAL FARMACOLOGICO',
          'Nota de Empenho': '2026NE001001',
          Favorecido: '11.111.111/0001-11 - FARMA POTIGUAR LTDA',
          Histórico: 'Aquisição de antibióticos e insumos',
          Valor: '180.000,00',
        },
        {
          __celula_natureza__: '3.3.90.30.36 - MATERIAL HOSPITALAR',
          'Nota de Empenho': '2026NE001002',
          Favorecido: '11.111.111/0001-11 - FARMA POTIGUAR LTDA',
          Histórico: 'Seringas descartáveis',
          Valor: '12.000,00',
        },
        // Fornecedor casado apenas via número da NE (nome diferente na outra planilha)
        {
          __celula_natureza__: '3.3.90.39.50 - SERVICOS MEDICO-HOSPITALARES',
          'Nota de Empenho': '2026NE002500',
          Favorecido: 'CLINICA DIAGNOSTICA RN',
          Histórico: 'Exames de tomografia e ressonância',
          Valor: '95.000,00',
        },
        // Pessoa física (CPF) em demanda judicial — não pode vazar para outro CPF com os mesmos 8 dígitos
        {
          __celula_natureza__: '3.3.90.91 - SENTENCAS JUDICIAIS',
          'Nota de Empenho': '2026NE009001',
          Favorecido: '123.456.789-01 - MARIA DA SILVA',
          Histórico: 'Cumprimento de decisão judicial',
          Valor: '5.000,00',
        },
      ],
    };

    const obedeceFile: FileData = {
      id: 'file-obedece-cat',
      fileName: 'Obedece_Teste_Cat.xlsx',
      stage: 'obedece',
      headers: ['Data', 'NL', 'Nota de Empenho', 'Favorecido', 'Valor'],
      detectedDataCol: 'Data',
      detectedNumeroCol: 'NL',
      detectedNotaEmpenhoCol: 'Nota de Empenho',
      detectedFavorecidoCol: 'Favorecido',
      detectedValorCol: 'Valor',
      rows: [
        {
          Data: '10/04/2026',
          NL: '2026NL0001',
          'Nota de Empenho': '2026NE001001',
          Favorecido: '11.111.111/0001-11 - FARMA POTIGUAR LTDA',
          Valor: '50.000,00',
        },
        {
          Data: '11/04/2026',
          NL: '2026NL0002',
          'Nota de Empenho': '2026NE002500',
          Favorecido: '22.222.222/0001-22 - CENTRO DE IMAGEM NATAL S/A',
          Valor: '30.000,00',
        },
        {
          Data: '12/04/2026',
          NL: '2026NL0003',
          'Nota de Empenho': '2026NE009001',
          Favorecido: '123.456.789-01 - MARIA DA SILVA',
          Valor: '5.000,00',
        },
        {
          Data: '12/04/2026',
          NL: '2026NL0004',
          'Nota de Empenho': '2026NE009999',
          Favorecido: '123.456.780-99 - JOAO OUTRO CPF',
          Valor: '2.000,00',
        },
      ],
    };

    const metrics = processUploadedFiles([empenhoCelulaFile, obedeceFile]);
    const res = autoCategorizeSuppliersFromFiles(
      [empenhoCelulaFile, obedeceFile],
      metrics.consolidatedSuppliers,
      { silent: true }
    );

    expect(res.sourceFilesCount).toBe(1);
    expect(res.matchedSuppliersCount).toBe(3);

    // 1. Farma Potiguar -> Medicamentos (venceu pelo maior valor empenhado)
    const farma = resolveSupplierCategoryWithOrigin(
      'FARMA POTIGUAR LTDA',
      '11.111.111/0001-11',
      DEFAULT_CATEGORIES,
      {}
    );
    expect(farma.origin).toBe('automatica');
    expect(farma.category.id).toBe('cat_med');

    // 2. Override manual sempre prevalece sobre a automática
    const farmaManual = resolveSupplierCategoryWithOrigin(
      'FARMA POTIGUAR LTDA',
      '11.111.111/0001-11',
      DEFAULT_CATEGORIES,
      { '11.111.111/0001-11': 'cat_hosp' }
    );
    expect(farmaManual.origin).toBe('manual');
    expect(farmaManual.category.id).toBe('cat_hosp');

    // 3. Cruzamento por Nota de Empenho (2026NE002500) classificou Centro de Imagem em Serviços de Saúde
    const centroImagem = resolveSupplierCategoryWithOrigin(
      'CENTRO DE IMAGEM NATAL S/A',
      '22.222.222/0001-22',
      DEFAULT_CATEGORIES,
      {}
    );
    expect(centroImagem.origin).toBe('automatica');
    expect(centroImagem.category.id).toBe('cat_saude');

    // 4. CPF exato classificado como judicial, e CPF diferente com mesma raiz de 8 dígitos permanece não classificado
    const maria = resolveSupplierCategoryWithOrigin(
      'MARIA DA SILVA',
      '123.456.789-01',
      DEFAULT_CATEGORIES,
      {}
    );
    expect(maria.origin).toBe('automatica');
    expect(maria.category.id).toBe('cat_jud');

    const joao = resolveSupplierCategoryWithOrigin(
      'JOAO OUTRO CPF',
      '123.456.780-99',
      DEFAULT_CATEGORIES,
      {}
    );
    expect(joao.origin).toBe('padrao');
    expect(joao.category.id).toBe('cat_outros');
  });

  it('prioriza classificação pelo nome do fornecedor sem precisar de planilha de empenho e usa empenho como apoio para nomes genéricos', () => {
    saveAutoSupplierCategories({}, true);

    // Sem nenhum arquivo de empenho carregado, classifica direto pela razão social
    expect(classifySupplierByName('VIVRE COMÉRCIO DE PRODUTOS HOSPITALARES LTDA')?.categoryId).toBe('cat_hosp');
    expect(classifySupplierByName('CIRÚRGICA ESTILO COMÉRCIO LTDA')?.categoryId).toBe('cat_hosp');
    expect(classifySupplierByName('WHITE MARTINS GASES INDUSTRIAIS DO NORDESTE LTDA')?.categoryId).toBe('cat_med');
    expect(classifySupplierByName('DROGARIA E DISTRIBUIDORA BIOFARMA LTDA')?.categoryId).toBe('cat_med');
    expect(classifySupplierByName('CRISTÁLIA PRODUTOS QUÍMICOS FARMACÊUTICOS LTDA')?.categoryId).toBe('cat_med');
    expect(classifySupplierByName('COOPMED - COOPERATIVA DOS MÉDICOS DO RN')?.categoryId).toBe('cat_saude');
    expect(classifySupplierByName('CLÍNICA DE HEMODIÁLISE DE NATAL LTDA')?.categoryId).toBe('cat_saude');
    expect(classifySupplierByName('LABORATÓRIO DE ANÁLISES CLÍNICAS POTIGUAR')?.categoryId).toBe('cat_saude');
    expect(classifySupplierByName('NUTRIMED ALIMENTAÇÃO E DIETAS HOSPITALARES LTDA')?.categoryId).toBe('cat_alim');
    expect(classifySupplierByName('LAVANDERIA HOSPITALAR NORTE LTDA')?.categoryId).toBe('cat_alim');
    expect(classifySupplierByName('NEOENERGIA COSERN S/A')?.categoryId).toBe('cat_eng');
    expect(classifySupplierByName('CONSTRUTORA E ENGENHARIA POTIGUAR LTDA')?.categoryId).toBe('cat_eng');
    expect(classifySupplierByName('VIGILÂNCIA E SEGURANÇA PATRIMONIAL RN LTDA')?.categoryId).toBe('cat_serv');
    expect(classifySupplierByName('BRISANET TELECOMUNICAÇÕES S/A')?.categoryId).toBe('cat_serv');
    expect(classifySupplierByName('FUNDO MUNICIPAL DE SAÚDE DE MOSSORÓ')?.categoryId).toBe('cat_transf');
    expect(classifySupplierByName('LIGA NORTE RIOGRANDENSE CONTRA O CÂNCER')?.categoryId).toBe('cat_transf');
    expect(classifySupplierByName('TRIBUNAL DE JUSTIÇA DO ESTADO DO RN')?.categoryId).toBe('cat_jud');

    // Nome genérico não dá falso positivo pelo nome
    expect(classifySupplierByName('ALFA COMÉRCIO E SERVIÇOS LTDA')).toBeNull();

    // Empenho entra como apoio para nome genérico
    const genericoComEmpenho = resolveSupplierCategoryWithOrigin(
      'ALFA COMÉRCIO E SERVIÇOS LTDA',
      '33.333.333/0001-33',
      DEFAULT_CATEGORIES,
      {},
      ['3.3.90.30.09 - MATERIAL FARMACOLOGICO']
    );
    expect(genericoComEmpenho.origin).toBe('automatica');
    expect(genericoComEmpenho.category.id).toBe('cat_med');

    // Nome do fornecedor tem prioridade sobre empenho quando ambos existem, e manual vence ambos
    const nomePrioritario = resolveSupplierCategoryWithOrigin(
      'NUTRIMED ALIMENTAÇÃO HOSPITALAR LTDA',
      '44.444.444/0001-44',
      DEFAULT_CATEGORIES,
      {},
      ['3.3.90.39 - SERVICOS DE TERCEIROS']
    );
    expect(nomePrioritario.origin).toBe('automatica');
    expect(nomePrioritario.category.id).toBe('cat_alim');

    const manualVenceNome = resolveSupplierCategoryWithOrigin(
      'NUTRIMED ALIMENTAÇÃO HOSPITALAR LTDA',
      '44.444.444/0001-44',
      DEFAULT_CATEGORIES,
      { '44.444.444/0001-44': 'cat_serv' }
    );
    expect(manualVenceNome.origin).toBe('manual');
    expect(manualVenceNome.category.id).toBe('cat_serv');
  });
});

describe('Dicionário único de situações SIGEF (PP e OB)', () => {
  it('classifica todas as siglas oficiais de PP e OB nos 6 grupos corretos e rejeita LI/LD/II/OB como pago', () => {
    // Pago: apenas PPCB, CB, CM em PP; CB, CM em OB
    for (const s of ['PPCB', 'CB', 'CM']) {
      expect(classifySituacaoSigef(s, 'PP').grupo).toBe('pago');
    }
    for (const s of ['CB', 'CM']) {
      expect(classifySituacaoSigef(s, 'OB').grupo).toBe('pago');
    }

    // Em andamento: LI, LD, II, OB NÃO são pagos!
    for (const s of ['AO', 'OB', 'LD', 'LI', 'II', 'EI', 'EN', 'SD', 'SI', 'OP', 'OS', 'LA', 'SA']) {
      const c = classifySituacaoSigef(s, 'PP');
      expect(c.grupo).toBe('em_andamento');
      expect(c.grupo).not.toBe('pago');
    }
    for (const s of ['AO', 'OP', 'OS', 'LA', 'LD', 'LI', 'II', 'EI', 'EN', 'SA', 'SD', 'SI']) {
      const c = classifySituacaoSigef(s, 'OB');
      expect(c.grupo).toBe('em_andamento');
      expect(c.grupo).not.toBe('pago');
    }

    // A pagar
    expect(classifySituacaoSigef('AP', 'PP').grupo).toBe('a_pagar');

    // Pago, PP aguardando confirmação (PPNC e CBNC)
    for (const s of ['PPNC', 'CBNC']) {
      const ppCls = classifySituacaoSigef(s, 'PP');
      const obCls = classifySituacaoSigef(s, 'OB');
      expect(ppCls.grupo).toBe('pago_aguardando_pp');
      expect(obCls.grupo).toBe('pago_aguardando_pp');
      expect(contaComoPago(ppCls, true)).toBe(true);
      expect(contaComoPago(ppCls, false)).toBe(false);
    }

    // Problema no banco: somente RJ
    expect(classifySituacaoSigef('RJ', 'PP').grupo).toBe('problema_banco');
    expect(classifySituacaoSigef('RJ', 'OB').grupo).toBe('problema_banco');
    expect(contaComoPago(classifySituacaoSigef('RJ', 'PP'), true)).toBe(false);

    // Encerrada
    for (const s of ['C', 'PPRJ', 'REPP', 'RENE']) {
      expect(classifySituacaoSigef(s, 'PP').grupo).toBe('encerrada');
    }
    expect(classifySituacaoSigef('C', 'OB').grupo).toBe('encerrada');

    // Sigla desconhecida (ex.: REE) nunca entra em pago ou em_andamento
    const ree = classifySituacaoSigef('REE', 'PP');
    expect(ree.grupo).toBe('desconhecida');
    expect(ree.sigla).toBe('REE');
    expect(ree.descricao).toContain('REE');

    // Cobertura dos dicionários oficiais
    expect(Object.keys(SITUACOES_PP).length).toBeGreaterThanOrEqual(19);
    expect(Object.keys(SITUACOES_OB).length).toBeGreaterThanOrEqual(15);
  });
});

describe('Uma OB pagando várias PPs (chave pela PP, nunca descarta por OB)', () => {
  it('soma todas as 3 PPs de uma mesma OB (inclusive de fornecedores diferentes) sem duplicar com relatório de OB', () => {
    const basePpsLote: FileData = {
      id: 'pp-lote-1',
      fileName: 'Relatorio_PPs_20032026_1100.xlsx',
      stage: 'base_pps',
      headers: ['Número', 'OB', 'Situação', 'Favorecido', 'Valor'],
      detectedNumeroCol: 'Número',
      detectedPpCol: 'Número',
      detectedObCol: 'OB',
      detectedSituacaoCol: 'Situação',
      detectedFavorecidoCol: 'Favorecido',
      detectedValorCol: 'Valor',
      rows: [
        {
          Número: '2026PP010001',
          OB: '2026OB099001',
          Situação: 'PPCB',
          Favorecido: '08.241.747/0001-43 - SMS NATAL',
          Valor: '100.000,00',
        },
        {
          Número: '2026PP010002',
          OB: '2026OB099001',
          Situação: 'PPCB',
          Favorecido: '08.241.747/0001-43 - SMS NATAL',
          Valor: '250.000,00',
        },
        {
          Número: '2026PP010003',
          OB: '2026OB099001',
          Situação: 'PPCB',
          Favorecido: '08.241.754/0001-45 - SMS MOSSORO',
          Valor: '75.000,00',
        },
      ],
    };

    const obsList: OrdemBancariaItem[] = [
      {
        id: 'ob-lote-1',
        ob: '2026OB099001',
        pp: '2026PP010001',
        favorecidoRaw: '08.241.747/0001-43 - SMS NATAL',
        favorecidoCnpj: '08.241.747/0001-43',
        favorecidoName: 'SMS NATAL',
        valor: 100000,
        dataReferencia: '20/03/2026',
        dataIso: '2026-03-20',
        mesAnoKey: '2026-03',
        mesAnoLabel: 'Março/2026',
        fonteRecurso: '0600',
        situacao: 'CB',
      },
      {
        id: 'ob-lote-2',
        ob: '2026OB099001',
        pp: '2026PP010002',
        favorecidoRaw: '08.241.747/0001-43 - SMS NATAL',
        favorecidoCnpj: '08.241.747/0001-43',
        favorecidoName: 'SMS NATAL',
        valor: 250000,
        dataReferencia: '20/03/2026',
        dataIso: '2026-03-20',
        mesAnoKey: '2026-03',
        mesAnoLabel: 'Março/2026',
        fonteRecurso: '0600',
        situacao: 'CB',
      },
      {
        id: 'ob-lote-3',
        ob: '2026OB099001',
        pp: '2026PP010003',
        favorecidoRaw: '08.241.754/0001-45 - SMS MOSSORO',
        favorecidoCnpj: '08.241.754/0001-45',
        favorecidoName: 'SMS MOSSORO',
        valor: 75000,
        dataReferencia: '20/03/2026',
        dataIso: '2026-03-20',
        mesAnoKey: '2026-03',
        mesAnoLabel: 'Março/2026',
        fonteRecurso: '0600',
        situacao: 'CB',
      },
    ];

    const natalSummary = buildCompanyAuditSummary(
      { name: 'SMS NATAL', cnpj: '08.241.747/0001-43' },
      [basePpsLote],
      [],
      [],
      obsList
    );
    const mossoroSummary = buildCompanyAuditSummary(
      { name: 'SMS MOSSORO', cnpj: '08.241.754/0001-45' },
      [basePpsLote],
      [],
      [],
      obsList
    );

    // Ambas PPs de SMS Natal contam (100k + 250k = 350k), sem duplicar pela OB
    expect(natalSummary.enviadasBancoValue).toBeCloseTo(350000, 2);
    expect(mossoroSummary.enviadasBancoValue).toBeCloseTo(75000, 2);

    // Dossiê e agrupamento "Por OB" preservam ambas PPs e mostram a OB compartilhada
    const dossier = buildSupplierCompleteDossier({
      supplierName: 'SMS NATAL',
      supplierCnpj: '08.241.747/0001-43',
      files: [basePpsLote],
      ordensBancariasList: obsList,
    });
    expect(dossier.valorTotal).toBeCloseTo(350000, 2);
    const obGroups = groupDossierItems(dossier.items, 'ob');
    const sharedObGroup = obGroups.find((g) => g.groupKey === '2026OB099001');
    expect(sharedObGroup).toBeDefined();
    expect(sharedObGroup!.items.length).toBe(2);
    expect(sharedObGroup!.totalValue).toBeCloseTo(350000, 2);
  });
});

describe('Pagamentos sem data de OB (nunca inventa mês pelo nome do arquivo Base de PPs)', () => {
  it('coloca PPCB sem data de OB no balde "Sem data" fora das colunas mensais', () => {
    const basePpsSemData: FileData = {
      id: 'pp-sem-data',
      fileName: 'Base_PPs_25032026_1500.xlsx',
      stage: 'base_pps',
      headers: ['Número', 'OB', 'Situação', 'Favorecido', 'Valor'],
      detectedNumeroCol: 'Número',
      detectedPpCol: 'Número',
      detectedObCol: 'OB',
      detectedSituacaoCol: 'Situação',
      detectedFavorecidoCol: 'Favorecido',
      detectedValorCol: 'Valor',
      rows: [
        {
          Número: '2026PP055501',
          OB: '2026OB055501',
          Situação: 'PPCB',
          Favorecido: '55.555.555/0001-55 - FORNECEDOR SEM DATA OB LTDA',
          Valor: '42.000,00',
        },
      ],
    };

    const history = buildSupplierSixMonthHistory({
      supplierName: 'FORNECEDOR SEM DATA OB LTDA',
      supplierCnpj: '55.555.555/0001-55',
      files: [basePpsSemData],
      ordensBancariasList: [],
      referenceMonthKey: '2026-03',
    });

    // Não inventou Março/2026 a partir do nome do arquivo Base_PPs_25032026_1500.xlsx
    expect(history.row.valoresPorMes['2026-03'] || 0).toBe(0);
    expect(history.row.total6Meses).toBe(0);
    // Foi corretamente contabilizado no balde "Sem data"
    expect(history.row.semDataCount).toBe(1);
    expect(history.row.semDataTotal).toBeCloseTo(42000, 2);
  });
});

describe('Fila Obedece desatualizada (NL já convertida em PP/OB)', () => {
  it('exclui NL da fila quando já existe PP gerada para a mesma NL e registra observação', () => {
    const basePpsWithNl: FileData = {
      id: 'pp-nl-check',
      fileName: 'Base_PPs_20032026_1000.xlsx',
      stage: 'base_pps',
      headers: ['Número', 'OB', 'NL', 'Situação', 'Favorecido', 'Valor'],
      detectedNumeroCol: 'Número',
      detectedPpCol: 'Número',
      detectedObCol: 'OB',
      detectedSituacaoCol: 'Situação',
      detectedFavorecidoCol: 'Favorecido',
      detectedValorCol: 'Valor',
      rows: [
        {
          Número: '2026PP070001',
          OB: '2026OB070001',
          NL: '2026NL070001',
          Situação: 'AO',
          Favorecido: '77.777.777/0001-77 - EMPRESA FILA LTDA',
          Valor: '15.000,00',
        },
      ],
    };

    const obedeceStale: FileData = {
      id: 'obedece-stale',
      fileName: 'Obedece_19032026_1800.xlsx',
      stage: 'obedece',
      headers: ['Data', 'NL', 'Favorecido', 'Valor'],
      detectedDataCol: 'Data',
      detectedNumeroCol: 'NL',
      detectedFavorecidoCol: 'Favorecido',
      detectedValorCol: 'Valor',
      rows: [
        {
          Data: '18/03/2026',
          NL: '2026NL070001',
          Favorecido: '77.777.777/0001-77 - EMPRESA FILA LTDA',
          Valor: '15.000,00',
        },
        {
          Data: '19/03/2026',
          NL: '2026NL070002',
          Favorecido: '77.777.777/0001-77 - EMPRESA FILA LTDA',
          Valor: '8.000,00',
        },
      ],
    };

    const metrics = processUploadedFiles([basePpsWithNl, obedeceStale]);
    const sup = metrics.consolidatedSuppliers.find((s) => s.cnpj.includes('77.777.777'));
    expect(sup).toBeDefined();
    // 2026NL070001 saiu da fila Obedece (já tem PP); só 2026NL070002 fica em Obedece
    expect(sup!.basePpsValue).toBeCloseTo(15000, 2);
    expect(sup!.liqObedeceValue).toBeCloseTo(8000, 2);
    expect(sup!.totalValue).toBeCloseTo(23000, 2);
    expect(metrics.dataObservations?.staleQueueNlCount).toBe(1);

    const extract = buildCompanyAuditSummary(
      { name: 'EMPRESA FILA LTDA', cnpj: '77.777.777/0001-77' },
      [basePpsWithNl, obedeceStale]
    );
    expect(extract.ppProntasAOValue).toBeCloseTo(15000, 2);
    expect(extract.liqObedeceValue).toBeCloseTo(8000, 2);
    expect(extract.staleQueueNlCount).toBe(1);
  });
});

describe('Índice compacto de OBs (CompactObIndexV1) e recarga limpa do histórico de 6 meses', () => {
  it('preserva 100% das OBs no roundtrip e gera o mesmo histórico de 6 meses com payload muito menor', () => {
    const sampleObs: OrdemBancariaItem[] = [];
    const months = [
      { key: '2025-11', date: '15/11/2025', label: 'Novembro/2025' },
      { key: '2025-12', date: '15/12/2025', label: 'Dezembro/2025' },
      { key: '2026-01', date: '15/01/2026', label: 'Janeiro/2026' },
      { key: '2026-02', date: '15/02/2026', label: 'Fevereiro/2026' },
      { key: '2026-03', date: '15/03/2026', label: 'Março/2026' },
      { key: '2026-04', date: '10/04/2026', label: 'Abril/2026' },
    ];

    for (let i = 0; i < 60; i++) {
      const m = months[i % months.length];
      const supplierIdx = i % 3;
      const cnpj =
        supplierIdx === 0
          ? '15.229.287/0001-01'
          : supplierIdx === 1
          ? '08.241.747/0001-43'
          : '11.222.333/0001-44';
      const name =
        supplierIdx === 0
          ? 'VIVRE COMÉRCIO DE PRODUTOS HOSPITALARES LTDA'
          : supplierIdx === 1
          ? 'SMS NATAL'
          : 'FORNECEDOR GAMMA LTDA';
      sampleObs.push({
        id: `ob-sample-${i}`,
        ob: `2026OB${String(100000 + i)}`,
        pp: `2026PP${String(200000 + i)}`,
        favorecidoRaw: `${cnpj} - ${name}`,
        favorecidoCnpj: cnpj,
        favorecidoName: name,
        valor: 10000 + i * 250.5,
        dataReferencia: m.date,
        dataIso: `${m.key}-${m.date.slice(0, 2)}`,
        mesAnoKey: m.key,
        mesAnoLabel: m.label,
        fonteRecurso: supplierIdx === 0 ? '0500' : '0600',
        situacao: 'CB',
      });
    }

    const encoded = encodeCompactObIndex(sampleObs);
    expect(isValidCompactObIndex(encoded)).toBe(true);

    const rawJsonSize = JSON.stringify(sampleObs).length;
    const compactJson = JSON.stringify(encoded);
    expect(compactJson.length).toBeLessThan(rawJsonSize * 0.65);

    const decoded = decodeCompactObIndex(JSON.parse(compactJson));
    expect(decoded.length).toBe(sampleObs.length);
    expect(decoded[0].ob).toBe(sampleObs[0].ob);
    expect(decoded[0].pp).toBe(sampleObs[0].pp);
    expect(decoded[0].valor).toBeCloseTo(sampleObs[0].valor, 2);
    expect(decoded[0].mesAnoKey).toBe(sampleObs[0].mesAnoKey);

    const emptyMetrics = processUploadedFiles([]);
    const overviewOriginal = buildAllSuppliersSixMonthOverview({
      metrics: emptyMetrics,
      files: [],
      ordensBancariasList: sampleObs,
      referenceMonthKey: '2026-04',
    });
    const overviewReloaded = buildAllSuppliersSixMonthOverview({
      metrics: emptyMetrics,
      files: [],
      ordensBancariasList: decoded,
      referenceMonthKey: '2026-04',
    });

    expect(overviewReloaded.rows.length).toBe(overviewOriginal.rows.length);
    const totalOriginal = overviewOriginal.rows.reduce((acc, r) => acc + r.total6Meses, 0);
    const totalReloaded = overviewReloaded.rows.reduce((acc, r) => acc + r.total6Meses, 0);
    expect(totalReloaded).toBeCloseTo(totalOriginal, 2);
    expect(totalReloaded).toBeGreaterThan(0);
    for (const m of overviewOriginal.months) {
      const mOrig = overviewOriginal.rows.reduce((acc, r) => acc + (r.valoresPorMes[m.key] || 0), 0);
      const mReload = overviewReloaded.rows.reduce((acc, r) => acc + (r.valoresPorMes[m.key] || 0), 0);
      expect(mReload).toBeCloseTo(mOrig, 2);
    }
  });
});

// Helper para criar FileData de Base de PPs nos testes de PPNC/CBNC e vínculo OB ↔ Base de PPs
function makeBasePpsFile(
  id: string,
  fileName: string,
  rows: Array<{ pp: string; ob: string; situacao: string; favorecido: string; valor: string }>
): FileData {
  return {
    id,
    fileName,
    stage: 'base_pps',
    headers: ['Número', 'OB', 'Situação', 'Favorecido', 'Valor'],
    detectedNumeroCol: 'Número',
    detectedPpCol: 'Número',
    detectedObCol: 'OB',
    detectedSituacaoCol: 'Situação',
    detectedFavorecidoCol: 'Favorecido',
    detectedValorCol: 'Valor',
    rows: rows.map((r) => ({
      Número: r.pp,
      OB: r.ob,
      Situação: r.situacao,
      Favorecido: r.favorecido,
      Valor: r.valor,
    })),
  };
}

function makeObItem(params: {
  id: string;
  ob: string;
  pp: string;
  valor: number;
  dataReferencia?: string;
  dataIso?: string;
  mesAnoKey?: string;
  mesAnoLabel?: string;
  fonteRecurso?: string;
  situacao?: string;
  cnpj?: string;
  name?: string;
}): OrdemBancariaItem {
  const cnpj = params.cnpj ?? '12.345.678/0001-90';
  const name = params.name ?? 'FORNECEDOR TESTE SA';
  return {
    id: params.id,
    ob: params.ob,
    pp: params.pp,
    favorecidoRaw: `${cnpj} - ${name}`,
    favorecidoCnpj: cnpj,
    favorecidoName: name,
    valor: params.valor,
    dataReferencia: params.dataReferencia ?? '10/03/2026',
    dataIso: params.dataIso ?? '2026-03-10',
    mesAnoKey: params.mesAnoKey ?? '2026-03',
    mesAnoLabel: params.mesAnoLabel ?? 'Março/2026',
    fonteRecurso: params.fonteRecurso ?? '0500',
    situacao: params.situacao ?? '',
  };
}

describe('Reclassificação PPNC/CBNC e vínculo OB ↔ Base de PPs (Pagamentos por Fonte)', () => {
  it('1) classifica PPCB, PPNC, CBNC, RJ, encerradas (PPRJ/REPP/RENE/REE/C) e AO corretamente nos filtros', () => {
    invalidateObPpStatusCache();
    expect(PPNC_CONTA_COMO_PAGO).toBe(true);
    expect(PPNC_ALERTA_DIAS).toBe(15);

    const fav = '12.345.678/0001-90 - FORNECEDOR TESTE SA';
    const basePps = makeBasePpsFile('bp-1', 'Base_PPs_07122026_1000.xlsx', [
      { pp: '2026PP000001', ob: '2026OB000001', situacao: 'PPCB', favorecido: fav, valor: '1.000,00' },
      { pp: '2026PP000002', ob: '2026OB000002', situacao: 'PPNC', favorecido: fav, valor: '2.000,00' },
      { pp: '2026PP000003', ob: '2026OB000003', situacao: 'CBNC', favorecido: fav, valor: '3.000,00' },
      { pp: '2026PP000004', ob: '2026OB000004', situacao: 'RJ', favorecido: fav, valor: '4.000,00' },
      { pp: '2026PP000005', ob: '2026OB000005', situacao: 'PPRJ', favorecido: fav, valor: '5.000,00' },
      { pp: '2026PP000006', ob: '2026OB000006', situacao: 'REPP', favorecido: fav, valor: '6.000,00' },
      { pp: '2026PP000007', ob: '2026OB000007', situacao: 'RENE', favorecido: fav, valor: '7.000,00' },
      { pp: '2026PP000008', ob: '2026OB000008', situacao: 'REE', favorecido: fav, valor: '8.000,00' },
      { pp: '2026PP000009', ob: '2026OB000009', situacao: 'C', favorecido: fav, valor: '9.000,00' },
      { pp: '2026PP000010', ob: '2026OB000010', situacao: 'AO', favorecido: fav, valor: '10.000,00' },
    ]);

    const obs: OrdemBancariaItem[] = [
      makeObItem({ id: 'o1', ob: '2026OB000001', pp: '2026PP000001', valor: 1000 }),
      makeObItem({ id: 'o2', ob: '2026OB000002', pp: '2026PP000002', valor: 2000 }),
      makeObItem({ id: 'o3', ob: '2026OB000003', pp: '2026PP000003', valor: 3000 }),
      makeObItem({ id: 'o4', ob: '2026OB000004', pp: '2026PP000004', valor: 4000 }),
      makeObItem({ id: 'o5', ob: '2026OB000005', pp: '2026PP000005', valor: 5000 }),
      makeObItem({ id: 'o6', ob: '2026OB000006', pp: '2026PP000006', valor: 6000 }),
      makeObItem({ id: 'o7', ob: '2026OB000007', pp: '2026PP000007', valor: 7000 }),
      makeObItem({ id: 'o8', ob: '2026OB000008', pp: '2026PP000008', valor: 8000 }),
      makeObItem({ id: 'o9', ob: '2026OB000009', pp: '2026PP000009', valor: 9000 }),
      makeObItem({ id: 'o10', ob: '2026OB000010', pp: '2026PP000010', valor: 10000 }),
    ];

    const linked = linkOrdensBancariasToBasePps(obs, [basePps], new Date(2026, 2, 20));
    expect(linked.hasBasePps).toBe(true);
    expect(linked.rejeitadasCount).toBe(1);
    expect(linked.rejeitadasValue).toBeCloseTo(4000, 2);
    expect(linked.aguardandoPpCount).toBe(2);
    expect(linked.aguardandoPpValue).toBeCloseTo(5000, 2);
    expect(linked.encerradasCount).toBe(5);

    const sum = (arr: typeof linked.items) => arr.reduce((a, b) => a + b.valor, 0);

    // Padrão "Pago (OB confirmada)" com incluirAguardandoPp=true: PPCB (1k) + PPNC (2k) + CBNC (3k) = 6k
    expect(sum(filterLinkedObsBySelector(linked.items, 'pago_confirmado', true))).toBeCloseTo(6000, 2);
    // Se incluirAguardandoPp=false: só PPCB (1k)
    expect(sum(filterLinkedObsBySelector(linked.items, 'pago_confirmado', false))).toBeCloseTo(1000, 2);
    // "Somente PP confirmada (PPCB, CB e CM)": só PPCB (1k)
    expect(sum(filterLinkedObsBySelector(linked.items, 'somente_pp_confirmada'))).toBeCloseTo(1000, 2);
    // "Pago + em andamento": PPCB (1k) + PPNC (2k) + CBNC (3k) + AO (10k) = 16k
    expect(sum(filterLinkedObsBySelector(linked.items, 'pago_e_em_andamento'))).toBeCloseTo(16000, 2);
    // "Todas, exceto encerradas": entra RJ (4k) também -> 20k; PPRJ, REPP, RENE, REE, C ficam SEMPRE fora
    expect(sum(filterLinkedObsBySelector(linked.items, 'todas_exceto_encerradas'))).toBeCloseTo(20000, 2);

    // Nunca sobrescreve item.situacao original
    expect(linked.items[0].situacao).toBe('');
    expect(linked.items[0].situacaoPp).toBe('PPCB');
  });

  it('2) marca OB com PP ausente na Base de PPs como sem_vinculo, fora de Pago/Em andamento e com aviso', () => {
    invalidateObPpStatusCache();
    const fav = '12.345.678/0001-90 - FORNECEDOR TESTE SA';
    const basePps = makeBasePpsFile('bp-2', 'Base_PPs_07122026_1000.xlsx', [
      { pp: '2026PP010001', ob: '2026OB010001', situacao: 'PPCB', favorecido: fav, valor: '5.000,00' },
    ]);
    const obs = [
      makeObItem({ id: 'ok', ob: '2026OB010001', pp: '2026PP010001', valor: 5000 }),
      makeObItem({ id: 'missing', ob: '2026OB010002', pp: '2026PP999999', valor: 12500 }),
    ];

    const linked = linkOrdensBancariasToBasePps(obs, [basePps]);
    expect(linked.semVinculoCount).toBe(1);
    expect(linked.semVinculoValue).toBeCloseTo(12500, 2);

    const missing = linked.items.find((i) => i.pp === '2026PP999999');
    expect(missing?.grupoSituacaoPp).toBe('sem_vinculo');

    expect(filterLinkedObsBySelector(linked.items, 'pago_confirmado').length).toBe(1);
    expect(filterLinkedObsBySelector(linked.items, 'pago_e_em_andamento').length).toBe(1);
    expect(filterLinkedObsBySelector(linked.items, 'todas_exceto_encerradas').length).toBe(2);
  });

  it('3) separa corretamente 3 PPs de uma mesma OB (PPCB, PPNC e AO) com seus valores individuais', () => {
    invalidateObPpStatusCache();
    const fav = '12.345.678/0001-90 - FORNECEDOR TESTE SA';
    const basePps = makeBasePpsFile('bp-3', 'Base_PPs_07122026_1000.xlsx', [
      { pp: '2026PP020001', ob: '2026OB055555', situacao: 'PPCB', favorecido: fav, valor: '10.000,00' },
      { pp: '2026PP020002', ob: '2026OB055555', situacao: 'PPNC', favorecido: fav, valor: '20.000,00' },
      { pp: '2026PP020003', ob: '2026OB055555', situacao: 'AO', favorecido: fav, valor: '30.000,00' },
    ]);
    const obs = [
      makeObItem({ id: 'l1', ob: '2026OB055555', pp: '2026PP020001', valor: 10000 }),
      makeObItem({ id: 'l2', ob: '2026OB055555', pp: '2026PP020002', valor: 20000 }),
      makeObItem({ id: 'l3', ob: '2026OB055555', pp: '2026PP020003', valor: 30000 }),
    ];

    const linked = linkOrdensBancariasToBasePps(obs, [basePps]);
    expect(linked.items.length).toBe(3);
    expect(linked.items.find((i) => i.pp === '2026PP020001')?.grupoSituacaoPp).toBe('pago');
    expect(linked.items.find((i) => i.pp === '2026PP020002')?.grupoSituacaoPp).toBe('pago_aguardando_pp');
    expect(linked.items.find((i) => i.pp === '2026PP020003')?.grupoSituacaoPp).toBe('em_andamento');

    const pagoConfirmado = filterLinkedObsBySelector(linked.items, 'pago_confirmado');
    expect(pagoConfirmado.reduce((a, b) => a + b.valor, 0)).toBeCloseTo(30000, 2); // 10k + 20k

    const somentePp = filterLinkedObsBySelector(linked.items, 'somente_pp_confirmada');
    expect(somentePp.reduce((a, b) => a + b.valor, 0)).toBeCloseTo(10000, 2); // só 10k

    const pagoEAndamento = filterLinkedObsBySelector(linked.items, 'pago_e_em_andamento');
    expect(pagoEAndamento.reduce((a, b) => a + b.valor, 0)).toBeCloseTo(60000, 2); // 10k + 20k + 30k
  });

  it('4) mudar uma PP de PPNC para PPCB mantém total pago igual e remove de aguardando confirmação (cache atualizado)', () => {
    invalidateObPpStatusCache();
    const fav = '12.345.678/0001-90 - FORNECEDOR TESTE SA';
    const baseAntes = makeBasePpsFile('bp-4', 'Base_PPs_07122026_1000.xlsx', [
      { pp: '2026PP030001', ob: '2026OB030001', situacao: 'PPCB', favorecido: fav, valor: '10.000,00' },
      { pp: '2026PP030002', ob: '2026OB030002', situacao: 'PPNC', favorecido: fav, valor: '15.000,00' },
    ]);
    const obs = [
      makeObItem({ id: 'c1', ob: '2026OB030001', pp: '2026PP030001', valor: 10000 }),
      makeObItem({ id: 'c2', ob: '2026OB030002', pp: '2026PP030002', valor: 15000 }),
    ];

    const antes = linkOrdensBancariasToBasePps(obs, [baseAntes]);
    const pagoAntes = filterLinkedObsBySelector(antes.items, 'pago_confirmado').reduce((a, b) => a + b.valor, 0);
    expect(pagoAntes).toBeCloseTo(25000, 2);
    expect(antes.aguardandoPpCount).toBe(1);
    expect(antes.aguardandoPpValue).toBeCloseTo(15000, 2);

    // Mesma Base de PPs atualizada (mesmo ID, situação mudou de PPNC -> PPCB)
    const baseDepois = makeBasePpsFile('bp-4', 'Base_PPs_07122026_1000.xlsx', [
      { pp: '2026PP030001', ob: '2026OB030001', situacao: 'PPCB', favorecido: fav, valor: '10.000,00' },
      { pp: '2026PP030002', ob: '2026OB030002', situacao: 'PPCB', favorecido: fav, valor: '15.000,00' },
    ]);
    const depois = linkOrdensBancariasToBasePps(obs, [baseDepois]);
    const pagoDepois = filterLinkedObsBySelector(depois.items, 'pago_confirmado').reduce((a, b) => a + b.valor, 0);
    expect(pagoDepois).toBeCloseTo(pagoAntes, 2);
    expect(depois.aguardandoPpCount).toBe(0);
    expect(depois.aguardandoPpValue).toBe(0);

    // Também no painel principal (processUploadedFiles)
    const mAntes = processUploadedFiles([baseAntes], obs);
    const mDepois = processUploadedFiles([baseDepois], obs);
    expect(mAntes.totalPagoAno).toBeCloseTo(25000, 2);
    expect(mDepois.totalPagoAno).toBeCloseTo(25000, 2);
    expect(mAntes.countPagoAguardandoPp).toBe(1);
    expect(mDepois.countPagoAguardandoPp).toBe(0);
  });

  it('5) alerta de PPNC > 15 dias inclui antigas, exclui <= 15 dias e agrupa PPNC sem data de OB em semData', () => {
    invalidateObPpStatusCache();
    const refDate = new Date(2026, 2, 25); // 25/03/2026
    const fav = '12.345.678/0001-90 - FORNECEDOR TESTE SA';
    const basePps = makeBasePpsFile('bp-5', 'Base_PPs_25032026_1000.xlsx', [
      { pp: '2026PP040001', ob: '2026OB040001', situacao: 'PPNC', favorecido: fav, valor: '11.000,00' }, // 20 dias (> 15)
      { pp: '2026PP040002', ob: '2026OB040002', situacao: 'PPNC', favorecido: fav, valor: '22.000,00' }, // 15 dias (<= 15)
      { pp: '2026PP040003', ob: '2026OB040003', situacao: 'PPNC', favorecido: fav, valor: '33.000,00' }, // 5 dias (<= 15)
      { pp: '2026PP040004', ob: '2026OB040004', situacao: 'CBNC', favorecido: fav, valor: '44.000,00' }, // sem OB / sem data
    ]);

    const obs = [
      makeObItem({
        id: 'd1',
        ob: '2026OB040001',
        pp: '2026PP040001',
        valor: 11000,
        dataReferencia: '05/03/2026',
        dataIso: '2026-03-05',
      }),
      makeObItem({
        id: 'd2',
        ob: '2026OB040002',
        pp: '2026PP040002',
        valor: 22000,
        dataReferencia: '10/03/2026',
        dataIso: '2026-03-10',
      }),
      makeObItem({
        id: 'd3',
        ob: '2026OB040003',
        pp: '2026PP040003',
        valor: 33000,
        dataReferencia: '20/03/2026',
        dataIso: '2026-03-20',
      }),
    ];

    // 5a) Painel principal
    const dash = processUploadedFiles([basePps], obs, refDate);
    expect(dash.totalPagoAno).toBeCloseTo(110000, 2);
    expect(dash.countPagoAguardandoPp).toBe(4);
    expect(dash.totalPagoAguardandoPp).toBeCloseTo(110000, 2);
    expect(dash.dataObservations?.ppncAntigasCount).toBe(1);
    expect(dash.dataObservations?.ppncAntigasValue).toBeCloseTo(11000, 2);
    expect(dash.dataObservations?.ppncSemDataCount).toBe(1);
    expect(dash.dataObservations?.ppncSemDataValue).toBeCloseTo(44000, 2);

    // 5b) Extrato (auditCompanyService)
    const audit = buildCompanyAuditSummary(
      { name: 'FORNECEDOR TESTE SA', cnpj: '12.345.678/0001-90' },
      [basePps],
      [],
      [],
      obs,
      refDate
    );
    expect(audit.ppncAntigasCount).toBe(1);
    expect(audit.ppncAntigasValue).toBeCloseTo(11000, 2);
    expect(audit.ppncSemDataCount).toBe(1);
    expect(audit.ppncSemDataValue).toBeCloseTo(44000, 2);
    const breakdown = computeMonthlyPaymentsBreakdown(audit);
    expect(breakdown.totalPago).toBeCloseTo(110000, 2);
    expect(breakdown.pagoAguardandoPpCount).toBe(4);
    expect(breakdown.pagoAguardandoPpTotal).toBeCloseTo(110000, 2);

    // 5c) Dossiê de documentos
    const dossier = buildSupplierCompleteDossier({
      supplierName: 'FORNECEDOR TESTE SA',
      supplierCnpj: '12.345.678/0001-90',
      files: [basePps],
      ordensBancariasList: obs,
      referenceDate: refDate,
    });
    const oldItem = dossier.items.find((i) => i.ppNumero === '2026PP040001');
    const exact15Item = dossier.items.find((i) => i.ppNumero === '2026PP040002');
    const recentItem = dossier.items.find((i) => i.ppNumero === '2026PP040003');
    const noDateItem = dossier.items.find((i) => i.ppNumero === '2026PP040004');
    expect(oldItem?.isPpncAntiga).toBe(true);
    expect(oldItem?.ppncIdadeDias).toBe(20);
    expect(exact15Item?.isPpncAntiga).toBe(false);
    expect(recentItem?.isPpncAntiga).toBe(false);
    expect(noDateItem?.isPpncSemData).toBe(true);
    expect(noDateItem?.isPpncAntiga).toBe(false);
  });

  it('6) coluna Situação contraditória na planilha de OBs não altera nenhum total quando há Base de PPs', () => {
    invalidateObPpStatusCache();
    const fav = '12.345.678/0001-90 - FORNECEDOR TESTE SA';
    const basePps = makeBasePpsFile('bp-6', 'Base_PPs_25032026_1000.xlsx', [
      { pp: '2026PP050001', ob: '2026OB050001', situacao: 'PPCB', favorecido: fav, valor: '50.000,00' },
      { pp: '2026PP050002', ob: '2026OB050002', situacao: 'RJ', favorecido: fav, valor: '25.000,00' },
      { pp: '2026PP050003', ob: '2026OB050003', situacao: 'C', favorecido: fav, valor: '15.000,00' },
      { pp: '2026PP050004', ob: '2026OB050004', situacao: 'AO', favorecido: fav, valor: '12.000,00' },
    ]);

    // Planilha de OBs com coluna Situação propositalmente CONTRADITÓRIA
    const obsContradictory = [
      makeObItem({ id: 'x1', ob: '2026OB050001', pp: '2026PP050001', valor: 50000, situacao: 'RJ' }), // real: PPCB
      makeObItem({ id: 'x2', ob: '2026OB050002', pp: '2026PP050002', valor: 25000, situacao: 'CB' }), // real: RJ
      makeObItem({ id: 'x3', ob: '2026OB050003', pp: '2026PP050003', valor: 15000, situacao: 'CB' }), // real: C
      makeObItem({ id: 'x4', ob: '2026OB050004', pp: '2026PP050004', valor: 12000, situacao: 'CB' }), // real: AO
    ];

    // Pagamentos por Fonte (via obPpStatus)
    const linked = linkOrdensBancariasToBasePps(obsContradictory, [basePps]);
    const paidLinked = filterLinkedObsBySelector(linked.items, 'pago_confirmado');
    expect(paidLinked.length).toBe(1);
    expect(paidLinked[0].pp).toBe('2026PP050001');
    expect(paidLinked[0].valor).toBeCloseTo(50000, 2);
    // item.situacao original preservado intacto (apenas informativo)
    expect(paidLinked[0].situacao).toBe('RJ');
    expect(paidLinked[0].situacaoPp).toBe('PPCB');

    // Extrato (auditCompanyService)
    const audit = buildCompanyAuditSummary(
      { name: 'FORNECEDOR TESTE SA', cnpj: '12.345.678/0001-90' },
      [basePps],
      [],
      [],
      obsContradictory
    );
    expect(audit.enviadasBancoValue).toBeCloseTo(50000, 2);
    expect(audit.ppProntasAOValue).toBeCloseTo(12000, 2);
    expect(audit.problemaBancoValue).toBeCloseTo(25000, 2);

    // Histórico 6 meses (supplierDossierService)
    const hist = buildSupplierSixMonthHistory({
      supplierName: 'FORNECEDOR TESTE SA',
      supplierCnpj: '12.345.678/0001-90',
      files: [basePps],
      ordensBancariasList: obsContradictory,
      referenceMonthKey: '2026-03',
    });
    expect(hist.row.valoresPorMes['2026-03']).toBeCloseTo(50000, 2);

    // Enriquecimento de fornecedores (ordemBancariaParser)
    const metrics = processUploadedFiles([basePps], obsContradictory);
    enrichSuppliersWithOrdensBancarias(metrics.consolidatedSuppliers, obsContradictory, [basePps]);
    const sup = metrics.consolidatedSuppliers.find((s) => s.cnpj.includes('12.345.678'));
    expect(sup?.pagamentosDetalhePorFonte?.['0500']).toBeCloseTo(50000, 2);
    expect(sup?.pagamentosPorMes?.['2026-03']?.total).toBeCloseTo(50000, 2);
  });
});


