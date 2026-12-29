import { describe, it, expect, afterEach } from 'vitest';
import {
  buildObNlCrossRefIndex,
  findObForNl,
  normalizeNfMatchToken,
} from '../obNlCrossRefService';
import { buildGeneratedPpNlIndex, checkNlAlreadyConvertedToPp } from '../nlQueueDedupe';
import {
  ObDetalheSigefStore,
  setObDetalheStoreInMemory,
} from '../obDetalheSigefService';
import { buildSupplierCompleteDossier } from '../supplierDossierService';
import { FileData } from '../../types';

function makeStore(): ObDetalheSigefStore {
  return {
    version: 1,
    updatedAt: '2026-01-31T12:00:00.000Z',
    batches: [
      {
        id: 'batch_jan',
        fileName: 'Detalhe_OBs_Janeiro.xlsx',
        importedAt: '2026-01-31T12:00:00.000Z',
        emissaoRelatorio: '31/01/2026',
        months: ['2026-01'],
        obCount: 3,
        ppCount: 3,
        hasPpsSheet: true,
        totalValorObs: 85000,
      },
    ],
    obs: [
      {
        ob: '2026OB000100',
        dataReferencia: '15/01/2026',
        dataReferenciaIso: '2026-01-15',
        mesAnoKey: '2026-01',
        mesAnoLabel: 'Jan/2026',
        dataLancamento: '14/01/2026',
        situacao: 'CB',
        situacaoTexto: 'Confirmada Banco',
        dataSituacao: '16/01/2026',
        valorTotal: 50000,
        unidadeGestora: '240131',
        recursosFederais: 'Sim',
        processoSei: '00610034.000123/2026-45',
        nfs: '0004567',
        credorObservacao: 'MEDICA ALFA LTDA',
        arp: '',
        contrato: '012/2026',
        vigenciaAte: '31/12/2026',
        descricao: 'Fornecimento de medicamentos hospitalares',
        motivoCancelamento: '',
        qtdPps: 1,
        emissaoRelatorio: '31/01/2026',
        emissaoTs: 1769860800000,
        batchId: 'batch_jan',
      },
      {
        ob: '2026OB000200',
        dataReferencia: '20/01/2026',
        dataReferenciaIso: '2026-01-20',
        mesAnoKey: '2026-01',
        mesAnoLabel: 'Jan/2026',
        dataLancamento: '19/01/2026',
        situacao: 'C',
        situacaoTexto: 'Cancelada',
        dataSituacao: '21/01/2026',
        valorTotal: 15000,
        unidadeGestora: '240131',
        recursosFederais: 'Não',
        processoSei: '00610034.000999/2026-11',
        nfs: '9988',
        credorObservacao: 'MEDICA ALFA LTDA',
        arp: '',
        contrato: '',
        vigenciaAte: '',
        descricao: 'OB cancelada',
        motivoCancelamento: 'Erro de domicílio',
        qtdPps: 1,
        emissaoRelatorio: '31/01/2026',
        emissaoTs: 1769860800000,
        batchId: 'batch_jan',
      },
      {
        ob: '2026OB000300',
        dataReferencia: '22/01/2026',
        dataReferenciaIso: '2026-01-22',
        mesAnoKey: '2026-01',
        mesAnoLabel: 'Jan/2026',
        dataLancamento: '21/01/2026',
        situacao: 'CM',
        situacaoTexto: 'Confirmada Manual',
        dataSituacao: '23/01/2026',
        valorTotal: 20000,
        unidadeGestora: '240131',
        recursosFederais: 'Não',
        processoSei: '00610034.000555/2026-88',
        nfs: '1234, 1235',
        credorObservacao: 'SERVICOS BETA LTDA',
        arp: 'ARP 05/2026',
        contrato: '',
        vigenciaAte: '30/06/2026',
        descricao: 'Manutenção preventiva',
        motivoCancelamento: '',
        qtdPps: 1,
        emissaoRelatorio: '31/01/2026',
        emissaoTs: 1769860800000,
        batchId: 'batch_jan',
      },
    ],
    pps: [
      {
        key: '2026OB000100|2026PP000101',
        ob: '2026OB000100',
        pp: '2026PP000101',
        tipo: 'Despesa Empenhada',
        nl: '2026NL000801',
        ne: '2026NE000010',
        favorecido: 'MEDICA ALFA LTDA',
        cnpj: '12.345.678/0001-90',
        fonteRecurso: '0.6.00',
        domicilioOrigem: '',
        domicilioDestino: '',
        valor: 47600,
        situacao: 'CB',
        situacaoTexto: 'Confirmada Banco',
        dataReferencia: '15/01/2026',
        processoSei: '00610034.000123/2026-45',
        nfs: '0004567',
        descricao: 'Fornecimento de medicamentos hospitalares',
        emissaoTs: 1769860800000,
        batchId: 'batch_jan',
      },
      {
        key: '2026OB000200|2026PP000201',
        ob: '2026OB000200',
        pp: '2026PP000201',
        tipo: 'Despesa Empenhada',
        nl: '2026NL000802',
        ne: '2026NE000011',
        favorecido: 'MEDICA ALFA LTDA',
        cnpj: '12.345.678/0001-90',
        fonteRecurso: '0.5.00',
        domicilioOrigem: '',
        domicilioDestino: '',
        valor: 15000,
        situacao: 'C',
        situacaoTexto: 'Cancelada',
        dataReferencia: '20/01/2026',
        processoSei: '00610034.000999/2026-11',
        nfs: '9988',
        descricao: 'OB cancelada',
        emissaoTs: 1769860800000,
        batchId: 'batch_jan',
      },
      {
        key: '2026OB000300|2026PP000301',
        ob: '2026OB000300',
        pp: '2026PP000301',
        tipo: 'Despesa Empenhada',
        nl: '',
        ne: '2026NE000012',
        favorecido: 'SERVICOS BETA LTDA',
        cnpj: '98.765.432/0001-10',
        fonteRecurso: '0.5.00',
        domicilioOrigem: '',
        domicilioDestino: '',
        valor: 19000,
        situacao: 'CM',
        situacaoTexto: 'Confirmada Manual',
        dataReferencia: '22/01/2026',
        processoSei: '00610034.000555/2026-88',
        nfs: '001234',
        descricao: 'Manutenção preventiva',
        emissaoTs: 1769860800000,
        batchId: 'batch_jan',
      },
    ],
  };
}

describe('obNlCrossRefService — cruzamento silencioso OBs <-> NLs', () => {
  afterEach(() => {
    setObDetalheStoreInMemory({
      version: 1,
      updatedAt: '',
      batches: [],
      obs: [],
      pps: [],
    });
  });

  it('normaliza tokens de NF removendo zeros à esquerda', () => {
    expect(normalizeNfMatchToken('0004567')).toBe('4567');
    expect(normalizeNfMatchToken('NF 001234')).toBe('1234');
    expect(normalizeNfMatchToken('-')).toBe('');
  });

  it('casa NL diretamente via aba PPs e ignora OBs canceladas (C)', () => {
    const idx = buildObNlCrossRefIndex(makeStore());

    const direct = findObForNl(idx, { nl: '2026NL000801' });
    expect(direct).not.toBeNull();
    expect(direct?.ob).toBe('2026OB000100');
    expect(direct?.pp).toBe('2026PP000101');
    expect(direct?.matchSource).toBe('nl_direta');

    // OB 2026OB000200 está Cancelada (C) -> não deve contar como NL convertida/paga
    expect(findObForNl(idx, { nl: '2026NL000802' })).toBeNull();
    expect(
      findObForNl(idx, {
        processoSei: '00610034.000999/2026-11',
        nfs: '9988',
        cnpj: '12.345.678/0001-90',
      })
    ).toBeNull();
  });

  it('casa NL por Processo SEI + NF quando a aba PPs não tem NL preenchida e valida CNPJ', () => {
    const idx = buildObNlCrossRefIndex(makeStore());

    const seiNfMatch = findObForNl(idx, {
      nl: '2026NL009999',
      processoSei: '00610034.000555/2026-88',
      nfs: ['1234'],
      cnpj: '98.765.432/0001-10',
    });
    expect(seiNfMatch).not.toBeNull();
    expect(seiNfMatch?.ob).toBe('2026OB000300');
    expect(seiNfMatch?.pp).toBe('2026PP000301');
    expect(seiNfMatch?.matchSource).toBe('sei_nf');

    // Guarda de CNPJ: CNPJ diferente não pode casar mesmo com SEI + NF iguais
    const wrongCnpj = findObForNl(idx, {
      nl: '2026NL009999',
      processoSei: '00610034.000555/2026-88',
      nfs: ['1234'],
      cnpj: '11.111.111/0001-11',
    });
    expect(wrongCnpj).toBeNull();
  });

  it('buildGeneratedPpNlIndex remove da fila NLs já vinculadas via Detalhamento de OBs/PPs', () => {
    const store = makeStore();
    const obedeceFile: FileData = {
      id: 'f_obedece',
      fileName: 'Obedece.xlsx',
      stage: 'obedece',
      headers: ['NL', 'Favorecido', 'CNPJ', 'Processo SEI', 'NF', 'Valor'],
      rows: [
        {
          NL: '2026NL000801',
          Favorecido: 'MEDICA ALFA LTDA',
          CNPJ: '12.345.678/0001-90',
          'Processo SEI': '00610034.000123/2026-45',
          NF: '4567',
          Valor: '50000,00',
        },
        {
          NL: '2026NL000803',
          Favorecido: 'SERVICOS BETA LTDA',
          CNPJ: '98.765.432/0001-10',
          'Processo SEI': '00610034.000555/2026-88',
          NF: '1234',
          Valor: '20000,00',
        },
        {
          NL: '2026NL000802',
          Favorecido: 'MEDICA ALFA LTDA',
          CNPJ: '12.345.678/0001-90',
          'Processo SEI': '00610034.000999/2026-11',
          NF: '9988',
          Valor: '15000,00',
        },
      ],
      detectedNumeroCol: 'NL',
      detectedFavorecidoCol: 'Favorecido',
      detectedCnpjCol: 'CNPJ',
      detectedProcessoCol: 'Processo SEI',
      detectedNfCol: 'NF',
      detectedValorCol: 'Valor',
    };

    const idx = buildGeneratedPpNlIndex([obedeceFile], null, store);
    const l1 = checkNlAlreadyConvertedToPp('2026NL000801', idx);
    expect(l1?.origin).toBe('ob_detalhe');
    expect(l1?.obNumber).toBe('2026OB000100');

    const l3 = checkNlAlreadyConvertedToPp('2026NL000803', idx);
    expect(l3?.origin).toBe('ob_detalhe');
    expect(l3?.obNumber).toBe('2026OB000300');

    // Cancelada não sai da fila
    expect(checkNlAlreadyConvertedToPp('2026NL000802', idx)).toBeNull();
  });

  it('Extrato do Fornecedor enriquece silenciosamente uma NL com sua OB/PP do Detalhamento SIGEF', () => {
    setObDetalheStoreInMemory(makeStore());

    const obedeceFile: FileData = {
      id: 'f_obedece_ext',
      fileName: 'Obedece.xlsx',
      stage: 'obedece',
      headers: ['NL', 'Favorecido', 'CNPJ', 'Processo SEI', 'NF', 'Valor', 'Competência'],
      rows: [
        {
          NL: '2026NL000801',
          Favorecido: 'MEDICA ALFA LTDA',
          CNPJ: '12.345.678/0001-90',
          'Processo SEI': '00610034.000123/2026-45',
          NF: '4567',
          Valor: '50000,00',
          Competência: '01/2026',
        },
      ],
      detectedNumeroCol: 'NL',
      detectedFavorecidoCol: 'Favorecido',
      detectedCnpjCol: 'CNPJ',
      detectedProcessoCol: 'Processo SEI',
      detectedNfCol: 'NF',
      detectedValorCol: 'Valor',
      detectedCompetenciaCol: 'Competência',
    };

    const dossier = buildSupplierCompleteDossier({
      supplierName: 'MEDICA ALFA LTDA',
      supplierCnpj: '12.345.678/0001-90',
      files: [obedeceFile],
      ordensBancariasList: null,
    });

    const nlItem = dossier.items.find((it) => it.nlNumero === '2026NL000801');
    expect(nlItem).toBeDefined();
    expect(nlItem?.obNumero).toBe('2026OB000100');
    expect(nlItem?.ppNumero).toBe('2026PP000101');
    expect(nlItem?.situacaoObSigla).toBe('CB');
    expect(nlItem?.contrato).toBe('012/2026');
    expect(nlItem?.valor).toBe(50000);
  });
});
