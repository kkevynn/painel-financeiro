import fs from 'node:fs';
import path from 'node:path';
import { describe, it, expect } from 'vitest';
import { FileData } from '../../types';
import { processUploadedFiles } from '../excelParser';
import { buildCompanyAuditSummary, filterAuditSummaryByPeriod } from '../auditCompanyService';
import {
  isAoValida,
  isOutraObEmTransitoValida,
  LABEL_OB_AO,
  LABEL_OB_AO_UPPER,
  OUTRAS_OBS_EM_TRANSITO_SIGLAS,
} from '../situacoesSigef';
import {
  computeInstitutionalSplit,
  matchSeededInstitutionalAgency,
} from '../institutionalTransfersService';
import { calculateManualRecurringMetrics } from '../recorrenciaService';

function makeBasePpsFile(
  rows: Record<string, any>[],
  opts?: { hasSituacao?: boolean; id?: string; fileName?: string }
): FileData {
  const hasSituacao = opts?.hasSituacao !== false;
  return {
    id: opts?.id || 'base-pps-test',
    fileName: opts?.fileName || 'Base_PPs_07122026_1000.xlsx',
    stage: 'base_pps',
    headers: hasSituacao
      ? ['Data', 'Número', 'OB', 'Situação', 'Favorecido', 'Nota de Empenho', 'Fonte', 'Valor']
      : ['Data', 'Número', 'OB', 'Favorecido', 'Nota de Empenho', 'Fonte', 'Valor'],
    detectedDataCol: 'Data',
    detectedNumeroCol: 'Número',
    detectedPpCol: 'Número',
    detectedObCol: 'OB',
    detectedSituacaoCol: hasSituacao ? 'Situação' : undefined,
    detectedFavorecidoCol: 'Favorecido',
    detectedNotaEmpenhoCol: 'Nota de Empenho',
    detectedFonteCol: 'Fonte',
    detectedValorCol: 'Valor',
    rows,
  };
}

function makeQueueFile(stage: 'obedece' | 'nao_obedece', rows: Record<string, any>[]): FileData {
  return {
    id: `queue-${stage}`,
    fileName: stage === 'obedece' ? 'Obedece_07122026.xlsx' : 'Nao_Obedece_07122026.xlsx',
    stage,
    headers: ['Data', 'NL', 'Favorecido', 'Valor'],
    detectedDataCol: 'Data',
    detectedNumeroCol: 'NL',
    detectedFavorecidoCol: 'Favorecido',
    detectedValorCol: 'Valor',
    rows,
  };
}

describe('Ordens bancárias - AO: regra de soma exclusiva de AO', () => {
  it('isAoValida aceita apenas sigla AO com PP, OB, favorecido e valor > 0 (NE e fonte opcionais)', () => {
    expect(
      isAoValida({
        situacaoRaw: 'AO',
        numeroPP: '2026PP000001',
        ordemBancaria: '2026OB000001',
        favorecido: 'EMPRESA A',
        notaEmpenho: '',
        fonteRecurso: '',
        valor: 1000,
      })
    ).toBe(true);

    expect(
      isAoValida({
        situacaoRaw: 'Com OB associada dois ordenadores',
        numeroPP: '2026PP000002',
        ordemBancaria: '2026OB000002',
        favorecido: 'EMPRESA A',
        valor: 500,
      })
    ).toBe(true);

    // Outras situações em trânsito NÃO entram em isAoValida, mas entram em isOutraObEmTransitoValida
    for (const sigla of OUTRAS_OBS_EM_TRANSITO_SIGLAS) {
      const input = {
        situacaoRaw: sigla,
        numeroPP: `2026PP1000${sigla}`,
        ordemBancaria: `2026OB1000${sigla}`,
        favorecido: 'EMPRESA A',
        valor: 250,
      };
      expect(isAoValida(input)).toBe(false);
      expect(isOutraObEmTransitoValida(input)).toBe(true);
    }

    // AP e PPCB não são AO nem outras OBs em trânsito
    expect(
      isAoValida({
        situacaoRaw: 'AP',
        numeroPP: '2026PP000010',
        ordemBancaria: '',
        favorecido: 'EMPRESA A',
        valor: 300,
      })
    ).toBe(false);
    expect(
      isAoValida({
        situacaoRaw: 'PPCB',
        numeroPP: '2026PP000011',
        ordemBancaria: '2026OB000011',
        favorecido: 'EMPRESA A',
        valor: 300,
      })
    ).toBe(false);

    // AO sem OB ou sem valor > 0 não conta
    expect(
      isAoValida({
        situacaoRaw: 'AO',
        numeroPP: '2026PP000012',
        ordemBancaria: '',
        favorecido: 'EMPRESA A',
        valor: 300,
      })
    ).toBe(false);
    expect(
      isAoValida({
        situacaoRaw: 'AO',
        numeroPP: '2026PP000013',
        ordemBancaria: '2026OB000013',
        favorecido: 'EMPRESA A',
        valor: 0,
      })
    ).toBe(false);
  });

  it('conjunto sintético com AO, OB, LD, AP e PPCB soma apenas AO no cartão, separa OB/LD em outras OBs em trânsito e AP em a pagar sem OB', () => {
    const basePps = makeBasePpsFile([
      {
        Número: '2026PP000001',
        OB: '2026OB000001',
        Situação: 'AO',
        Favorecido: '11.111.111/0001-11 - FORNECEDOR ALFA LTDA',
        'Nota de Empenho': '2026NE000001',
        Fonte: '0500',
        Valor: '10.000,00',
      },
      {
        Número: '2026PP000002',
        OB: '2026OB000002',
        Situação: 'AO',
        Favorecido: '11.111.111/0001-11 - FORNECEDOR ALFA LTDA',
        'Nota de Empenho': '',
        Fonte: '',
        Valor: '5.500,50',
      },
      {
        Número: '2026PP000003',
        OB: '2026OB000003',
        Situação: 'OB',
        Favorecido: '11.111.111/0001-11 - FORNECEDOR ALFA LTDA',
        'Nota de Empenho': '2026NE000003',
        Fonte: '0500',
        Valor: '2.000,00',
      },
      {
        Número: '2026PP000004',
        OB: '2026OB000004',
        Situação: 'LD',
        Favorecido: '11.111.111/0001-11 - FORNECEDOR ALFA LTDA',
        'Nota de Empenho': '2026NE000004',
        Fonte: '0500',
        Valor: '1.250,00',
      },
      {
        Número: '2026PP000005',
        OB: '',
        Situação: 'AP',
        Favorecido: '11.111.111/0001-11 - FORNECEDOR ALFA LTDA',
        'Nota de Empenho': '2026NE000005',
        Fonte: '0500',
        Valor: '800,00',
      },
      {
        Número: '2026PP000006',
        OB: '2026OB000006',
        Situação: 'PPCB',
        Favorecido: '11.111.111/0001-11 - FORNECEDOR ALFA LTDA',
        'Nota de Empenho': '2026NE000006',
        Fonte: '0500',
        Valor: '40.000,00',
      },
    ]);

    const obedece = makeQueueFile('obedece', [
      {
        Data: '01/12/2026',
        NL: '2026NL000100',
        Favorecido: '11.111.111/0001-11 - FORNECEDOR ALFA LTDA',
        Valor: '4.000,00',
      },
    ]);

    const naoObedece = makeQueueFile('nao_obedece', [
      {
        Data: '02/12/2026',
        NL: '2026NL000200',
        Favorecido: '11.111.111/0001-11 - FORNECEDOR ALFA LTDA',
        Valor: '1.500,00',
      },
    ]);

    const metrics = processUploadedFiles([basePps, obedece, naoObedece]);

    // Somente AO entra em Ordens bancárias - AO (10.000 + 5.500,50 = 15.500,50)
    expect(metrics.totalBasePps).toBeCloseTo(15500.5, 2);
    expect(metrics.totalPpProntas).toBeCloseTo(15500.5, 2);
    expect(metrics.countPpProntasAO).toBe(2);

    // Outras OBs em trânsito: OB (2.000) + LD (1.250) = 3.250
    expect(metrics.totalOutrasObsEmTransito).toBeCloseTo(3250, 2);
    expect(metrics.countOutrasObsEmTransito).toBe(2);

    // A pagar, sem OB: AP (800)
    expect(metrics.totalAPagarSemOb).toBeCloseTo(800, 2);
    expect(metrics.countAPagarSemOb).toBe(1);

    // Valor total = AO + Obedece + Não obedece = 15.500,50 + 4.000 + 1.500 = 21.000,50
    expect(metrics.grandTotalValue).toBeCloseTo(21000.5, 2);

    // Pago no ano continua somando PPCB (40.000)
    expect(metrics.totalPagoAno).toBeCloseTo(40000, 2);

    // Fornecedor consolidado reflete exatamente as mesmas métricas
    const sup = metrics.consolidatedSuppliers[0];
    expect(sup.basePpsValue).toBeCloseTo(15500.5, 2);
    expect(sup.ppProntasValue).toBeCloseTo(15500.5, 2);
    expect(sup.countPpProntasAO).toBe(2);
    expect(sup.outrasObsEmTransitoValue).toBeCloseTo(3250, 2);
    expect(sup.outrasObsEmTransitoCount).toBe(2);
    expect(sup.aPagarSemObValue).toBeCloseTo(800, 2);
    expect(sup.totalValue).toBeCloseTo(21000.5, 2);
  });

  it('reproduz a aritmética exata do cenário de 07/12/2026 (AO vs outras OBs em trânsito vs AP)', () => {
    const basePps = makeBasePpsFile([
      {
        Número: '2026PP010001',
        OB: '2026OB010001',
        Situação: 'AO',
        Favorecido: '22.222.222/0001-22 - CREDOR CONSOLIDADO A',
        Valor: '160.895.497,75',
      },
      {
        Número: '2026PP010002',
        OB: '2026OB010002',
        Situação: 'OB',
        Favorecido: '22.222.222/0001-22 - CREDOR CONSOLIDADO A',
        Valor: '5.380.881,23',
      },
      {
        Número: '2026PP010003',
        OB: '2026OB010003',
        Situação: 'LD',
        Favorecido: '22.222.222/0001-22 - CREDOR CONSOLIDADO A',
        Valor: '1.518.138,76',
      },
      {
        Número: '2026PP010004',
        OB: '2026OB010004',
        Situação: 'OP',
        Favorecido: '22.222.222/0001-22 - CREDOR CONSOLIDADO A',
        Valor: '200.000,00',
      },
      {
        Número: '2026PP010005',
        OB: '2026OB010005',
        Situação: 'OS',
        Favorecido: '22.222.222/0001-22 - CREDOR CONSOLIDADO A',
        Valor: '279.626,76',
      },
      {
        Número: '2026PP010006',
        OB: '',
        Situação: 'AP',
        Favorecido: '22.222.222/0001-22 - CREDOR CONSOLIDADO A',
        Valor: '394.851,86',
      },
    ]);

    const obedece = makeQueueFile('obedece', [
      {
        Data: '07/12/2026',
        NL: '2026NL050001',
        Favorecido: '22.222.222/0001-22 - CREDOR CONSOLIDADO A',
        Valor: '400.000.000,00',
      },
    ]);
    const naoObedece = makeQueueFile('nao_obedece', [
      {
        Data: '07/12/2026',
        NL: '2026NL050002',
        Favorecido: '22.222.222/0001-22 - CREDOR CONSOLIDADO A',
        Valor: '137.686.268,43',
      },
    ]);

    const metrics = processUploadedFiles([basePps, obedece, naoObedece]);
    expect(metrics.totalBasePps).toBeCloseTo(160895497.75, 2);
    expect(metrics.totalOutrasObsEmTransito).toBeCloseTo(7378646.75, 2);
    expect(metrics.totalAPagarSemOb).toBeCloseTo(394851.86, 2);
    expect(metrics.grandTotalValue).toBeCloseTo(698581766.18, 2);
  });

  it('arquivo Base de PPs sem situação não soma nada no cartão AO e ativa o aviso em dataObservations', () => {
    const fileWithoutSit = makeBasePpsFile(
      [
        {
          Número: '2026PP090001',
          OB: '2026OB090001',
          Favorecido: '33.333.333/0001-33 - EMPRESA SEM SITUACAO LTDA',
          Valor: '50.000,00',
        },
        {
          Número: '2026PP090002',
          OB: '2026OB090002',
          Favorecido: '33.333.333/0001-33 - EMPRESA SEM SITUACAO LTDA',
          Valor: '25.000,00',
        },
      ],
      { hasSituacao: false }
    );

    const metrics = processUploadedFiles([fileWithoutSit]);
    expect(metrics.totalBasePps).toBe(0);
    expect(metrics.totalPpProntas).toBe(0);
    expect(metrics.countPpProntasAO).toBe(0);
    expect(metrics.totalOutrasObsEmTransito).toBe(0);
    expect(metrics.grandTotalValue).toBe(0);
    expect(metrics.dataObservations?.basePpsSemSituacao).toBe(true);

    const extract = buildCompanyAuditSummary(
      { name: 'EMPRESA SEM SITUACAO LTDA', cnpj: '33.333.333/0001-33' },
      [fileWithoutSit]
    );
    expect(extract.ppProntasAOValue).toBe(0);
    expect(extract.ppProntasAOCount).toBe(0);
    expect(extract.totalConsolidatedValue).toBe(0);
    expect(extract.basePpsSemSituacao).toBe(true);
  });

  it('mantém paridade entre Painel, Extrato, Recorrência e divisão Fornecedores × Repasses', () => {
    const basePps = makeBasePpsFile([
      // Fornecedor privado: 1 AO + 1 OB + 1 LD + 1 AP
      {
        Número: '2026PP020001',
        OB: '2026OB020001',
        Situação: 'AO',
        Favorecido: '44.444.444/0001-44 - HOSPITAL PRIVADO LTDA',
        Valor: '12.000,00',
      },
      {
        Número: '2026PP020002',
        OB: '2026OB020002',
        Situação: 'OB',
        Favorecido: '44.444.444/0001-44 - HOSPITAL PRIVADO LTDA',
        Valor: '3.500,00',
      },
      {
        Número: '2026PP020003',
        OB: '2026OB020003',
        Situação: 'LD',
        Favorecido: '44.444.444/0001-44 - HOSPITAL PRIVADO LTDA',
        Valor: '1.500,00',
      },
      {
        Número: '2026PP020004',
        OB: '',
        Situação: 'AP',
        Favorecido: '44.444.444/0001-44 - HOSPITAL PRIVADO LTDA',
        Valor: '700,00',
      },
      // Órgão público institucional (IPERN): 1 AO + 1 OB
      {
        Número: '2026PP020005',
        OB: '2026OB020005',
        Situação: 'AO',
        Favorecido: '08.242.034/0001-02 - IPERN',
        Valor: '80.000,00',
      },
      {
        Número: '2026PP020006',
        OB: '2026OB020006',
        Situação: 'OB',
        Favorecido: '08.242.034/0001-02 - IPERN',
        Valor: '9.000,00',
      },
    ]);

    const obedece = makeQueueFile('obedece', [
      {
        Data: '05/12/2026',
        NL: '2026NL020001',
        Favorecido: '44.444.444/0001-44 - HOSPITAL PRIVADO LTDA',
        Valor: '6.000,00',
      },
    ]);

    const files = [basePps, obedece];
    const metrics = processUploadedFiles(files);

    // Paridade Painel × Extrato para o fornecedor privado
    const supPrivado = metrics.consolidatedSuppliers.find((s) =>
      s.cnpj.replace(/\D/g, '').includes('44444444000144')
    );
    expect(supPrivado).toBeDefined();

    const extractPrivado = buildCompanyAuditSummary(
      { name: 'HOSPITAL PRIVADO LTDA', cnpj: '44.444.444/0001-44' },
      files
    );
    expect(supPrivado!.basePpsValue).toBeCloseTo(12000, 2);
    expect(extractPrivado.ppProntasAOValue).toBeCloseTo(12000, 2);
    expect(extractPrivado.ppProntasAOCount).toBe(1);
    expect(supPrivado!.outrasObsEmTransitoValue).toBeCloseTo(5000, 2);
    expect(extractPrivado.outrasObsEmTransitoValue).toBeCloseTo(5000, 2);
    expect(extractPrivado.outrasObsEmTransitoCount).toBe(2);
    expect(supPrivado!.aPagarSemObValue).toBeCloseTo(700, 2);
    expect(extractPrivado.aPagarSemObValue).toBeCloseTo(700, 2);
    expect(supPrivado!.totalValue).toBeCloseTo(18000, 2);
    expect(extractPrivado.totalConsolidatedValue).toBeCloseTo(18000, 2);

    // Paridade após filtro de período "completo" no extrato
    const filteredExtract = filterAuditSummaryByPeriod(extractPrivado, {
      mode: 'completo',
      label: 'Todos os períodos',
    });
    expect(filteredExtract.ppProntasAOValue).toBeCloseTo(12000, 2);
    expect(filteredExtract.outrasObsEmTransitoValue).toBeCloseTo(5000, 2);
    expect(filteredExtract.totalConsolidatedValue).toBeCloseTo(18000, 2);

    // Divisão Fornecedores × Repasses: soma === total AO (92.000, sem OB/LD)
    const split = computeInstitutionalSplit(
      metrics.consolidatedSuppliers,
      (sup) => Boolean(matchSeededInstitutionalAgency(sup.cnpj)),
      true
    );
    expect(split.fornecedoresEmAndamento).toBeCloseTo(12000, 2);
    expect(split.repassesEmAndamento).toBeCloseTo(80000, 2);
    expect(split.fornecedoresEmAndamento + split.repassesEmAndamento).toBeCloseTo(
      metrics.totalBasePps || 0,
      2
    );
    expect(
      split.fornecedoresEmAndamento +
        split.repassesEmAndamento +
        split.fornecedoresObedece +
        split.repassesObedece +
        split.fornecedoresNaoObedece +
        split.repassesNaoObedece
    ).toBeCloseTo(metrics.grandTotalValue, 2);

    // Recorrência também soma somente AO quando calcula a partir dos arquivos
    const rec = calculateManualRecurringMetrics(files, [
      {
        id: 'rec-1',
        name: 'HOSPITAL PRIVADO LTDA',
        cnpj: '44.444.444/0001-44',
        createdAt: '2026-12-01T00:00:00.000Z',
      },
    ]);
    expect(rec.suppliers[0].basePpsValue).toBeCloseTo(12000, 2);
    expect(rec.suppliers[0].totalValue).toBeCloseTo(18000, 2);
  });

  it('uma OB com várias PPs em AO soma cada PP uma vez sem duplicar nem descartar itens do lote', () => {
    const basePps = makeBasePpsFile([
      {
        Número: '2026PP030001',
        OB: '2026OB099999',
        Situação: 'AO',
        Favorecido: '55.555.555/0001-55 - LOTE FORNECEDOR A',
        Valor: '1.000,00',
      },
      {
        Número: '2026PP030002',
        OB: '2026OB099999',
        Situação: 'AO',
        Favorecido: '55.555.555/0001-55 - LOTE FORNECEDOR A',
        Valor: '2.500,00',
      },
      {
        Número: '2026PP030003',
        OB: '2026OB099999',
        Situação: 'AO',
        Favorecido: '66.666.666/0001-66 - LOTE FORNECEDOR B',
        Valor: '3.250,75',
      },
      // Mesma OB mas uma PP em situação OB (não-AO) não entra na soma AO
      {
        Número: '2026PP030004',
        OB: '2026OB099999',
        Situação: 'OB',
        Favorecido: '66.666.666/0001-66 - LOTE FORNECEDOR B',
        Valor: '999,00',
      },
    ]);

    const metrics = processUploadedFiles([basePps]);
    expect(metrics.countPpProntasAO).toBe(3);
    expect(metrics.totalBasePps).toBeCloseTo(6750.75, 2);
    expect(metrics.countOutrasObsEmTransito).toBe(1);
    expect(metrics.totalOutrasObsEmTransito).toBeCloseTo(999, 2);
    expect(metrics.grandTotalValue).toBeCloseTo(6750.75, 2);
  });
});

describe('Auditoria de rótulos: nenhum rótulo de valor AO usa "Base de PPs"', () => {
  const SRC_ROOT = path.resolve(__dirname, '../..');

  /**
   * Lista explícita de arquivos onde "Base de PPs" é mantido propositalmente
   * por nomear o RELATÓRIO/ARQUIVO do SIGEF (e nunca o valor consolidado de AO).
   */
  const ALLOWED_REPORT_NAME_FILES = new Set<string>([
    'App.tsx',
    'types.ts',
    'components/ColumnMappingModal.tsx',
    'components/DataQualityAndStorageSection.tsx',
    'components/KpiCards.tsx', // apenas na observação "A Base de PPs importada não tem situação: valores de AO não calculados"
    'components/PagamentosReconciliationModal.tsx',
    'components/UploadSection.tsx',
    'components/views/PagamentosPorFonteView.tsx',
    'utils/auditCompanyService.ts', // apenas sourceLabel e avisos de OB sem vínculo na Base de PPs
    'utils/dataQualityService.ts',
    'utils/obPpStatus.ts',
    'utils/pendenciasConfig.ts',
    'utils/pendenciasService.ts',
    'utils/sourceDateUtils.ts',
    'utils/supplierAliasService.ts',
    'utils/supplierDossierService.ts',
  ]);

  function walkSourceFiles(dir: string, acc: string[] = []): string[] {
    for (const entry of fs.readdirSync(dir, { withFileTypes: true })) {
      const full = path.join(dir, entry.name);
      if (entry.isDirectory()) {
        if (entry.name === '__tests__') continue;
        walkSourceFiles(full, acc);
      } else if (/\.(ts|tsx)$/.test(entry.name)) {
        acc.push(full);
      }
    }
    return acc;
  }

  it('constantes oficiais possuem os textos exatos exigidos', () => {
    expect(LABEL_OB_AO).toBe('Ordens bancárias - AO');
    expect(LABEL_OB_AO_UPPER).toBe('ORDENS BANCÁRIAS - AO');
  });

  it('telas e exportações de valor AO usam LABEL_OB_AO e nunca "Base de PPs" ou "PPS PRONTAS"', () => {
    const kpiSrc = fs.readFileSync(path.join(SRC_ROOT, 'components/KpiCards.tsx'), 'utf8');
    expect(kpiSrc).toContain('label={LABEL_OB_AO}');
    expect(kpiSrc).toContain('Soma de {LABEL_OB_AO}, Liquidado (Obedece) e Liquidado (Não obedece).');
    expect(kpiSrc).toContain('A Base de PPs importada não tem situação: valores de AO não calculados');
    expect(kpiSrc).not.toMatch(/label\s*=\s*["']Base de PPs["']/i);
    expect(kpiSrc).not.toMatch(/Soma de Base de PPs/i);

    const tableSrc = fs.readFileSync(
      path.join(SRC_ROOT, 'components/DetailedConsolidationTable.tsx'),
      'utf8'
    );
    expect(tableSrc).toContain('<span>{LABEL_OB_AO}</span>');
    expect(tableSrc).toContain('[`${LABEL_OB_AO_UPPER} (R$)`]');
    expect(tableSrc).not.toMatch(/<span>\s*Base de PPs\s*<\/span>/i);
    expect(tableSrc).not.toMatch(/PPS PRONTAS \(R\$\)/i);

    const recSrc = fs.readFileSync(
      path.join(SRC_ROOT, 'components/views/RecorrenciaView.tsx'),
      'utf8'
    );
    expect(recSrc).toContain('<span>{LABEL_OB_AO}</span>');
    expect(recSrc).toContain('[`${LABEL_OB_AO_UPPER} (R$)`]');
    expect(recSrc).not.toMatch(/<span>\s*Base de PPs\s*<\/span>/i);
    expect(recSrc).not.toMatch(/BASE DE PPS \(R\$\)/i);

    const auditSrc = fs.readFileSync(
      path.join(SRC_ROOT, 'utils/auditCompanyService.ts'),
      'utf8'
    );
    expect(auditSrc).toContain('doc.text(LABEL_OB_AO_UPPER');
    expect(auditSrc).not.toMatch(/BASE DE PPS \(AO\)/i);
  });

  it('todas as ocorrências restantes de "Base de PP(s)" em código executável pertencem exclusivamente à lista explícita de nomes do relatório', () => {
    const files = walkSourceFiles(SRC_ROOT);
    const unexpected: string[] = [];

    for (const fullPath of files) {
      const rel = path.relative(SRC_ROOT, fullPath).replace(/\\/g, '/');
      const lines = fs.readFileSync(fullPath, 'utf8').split('\n');
      lines.forEach((line, idx) => {
        const trimmed = line.trim();
        // Ignora linhas puramente de comentário
        if (
          trimmed.startsWith('//') ||
          trimmed.startsWith('*') ||
          trimmed.startsWith('/*') ||
          trimmed.startsWith('{/*')
        ) {
          return;
        }
        if (/base\s+de\s+pp/i.test(line)) {
          if (!ALLOWED_REPORT_NAME_FILES.has(rel)) {
            unexpected.push(`${rel}:${idx + 1}: ${trimmed}`);
          }
          // Mesmo em KpiCards.tsx, a única ocorrência permitida é a observação sobre arquivo sem situação
          if (
            rel === 'components/KpiCards.tsx' &&
            !trimmed.includes('A Base de PPs importada não tem situação')
          ) {
            unexpected.push(`${rel}:${idx + 1}: ${trimmed}`);
          }
        }
      });
    }

    expect(unexpected).toEqual([]);
  });
});
