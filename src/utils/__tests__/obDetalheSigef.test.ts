import { describe, it, expect, afterEach } from 'vitest';
import fs from 'node:fs';
import path from 'node:path';
import * as XLSX from 'xlsx';
import {
  buildObDetalheLookup,
  createEmptyObDetalheStore,
  decodeCompactObDetalheStore,
  encodeCompactObDetalheStore,
  extractSupplierContractsFromItems,
  isDetalheObSigefHeaders,
  isValidCompactObDetalheStore,
  lookupObDetalheForDocument,
  mergeObDetalheBatchIntoStore,
  parseCsvText,
  parseDetalheObSigefBuffer,
  setObDetalheStoreInMemory,
  summarizeObDetalheStore,
} from '../obDetalheSigefService';
import { buildSupplierCompleteDossier } from '../supplierDossierService';
import { FileData } from '../../types';

afterEach(() => {
  setObDetalheStoreInMemory(createEmptyObDetalheStore());
});

describe('obDetalheSigefService — CSV UTF-8, moedas BR e arquivo real de Janeiro/2026', () => {
  it('faz parsing RFC-4180 preservando acentos, vírgulas internas e valores BR', () => {
    const csv = [
      'OB,Data Referência,Data Lançamento,Situação,Situação (texto),Data da situação,Valor Total,Unidade Gestora,Recursos Federais,Processo SEI,NFs,Credor (texto da observação),ARP,Contrato,Vigência até,Descrição,Motivo do cancelamento,Qtd PPs,Emissão do relatório',
      '2026OB000001,15/01/2026,15/01/2026,CB,Confirmada Banco,16/01/2026,"1.620,37",240131 Fundo de Saúde do RN - FUSERN,Sim,00611150.000327/2025-18,"6381, 6382",FORNECEDOR SAÚDE LTDA,90014-2024,165/2022,22/10/2025,"Aquisição de insumos, medicamentos e materiais hospitalares",,2,16/12/2026 às 08:39',
      '2026OB000002,16/01/2026,16/01/2026,C,Cancelada,17/01/2026,"19,68",240131 Fundo de Saúde do RN - FUSERN,Não,00610999.000111/2026-10,87242,OUTRO CREDOR,,, ,"Pagamento em duplicidade",OB emitida com domicílio bancário incorreto,1,16/12/2026 às 08:39',
    ].join('\n');

    const rows = parseCsvText(csv);
    expect(rows.length).toBe(3);
    expect(isDetalheObSigefHeaders(rows[0])).toBe(true);

    const buf = new TextEncoder().encode(csv).buffer;
    return parseDetalheObSigefBuffer(buf, 'Detalhe_OBs_Janeiro.csv').then((parsed) => {
      expect(parsed.obs).toHaveLength(2);
      expect(parsed.obs[0].ob).toBe('2026OB000001');
      expect(parsed.obs[0].valorTotal).toBe(1620.37);
      expect(parsed.obs[0].recursosFederais).toBe('Sim');
      expect(parsed.obs[0].processoSei).toBe('00611150.000327/2025-18');
      expect(parsed.obs[0].nfs).toBe('6381, 6382');
      expect(parsed.obs[0].contrato).toBe('165/2022');
      expect(parsed.obs[0].arp).toBe('90014-2024');
      expect(parsed.obs[0].vigenciaAte).toBe('22/10/2025');
      expect(parsed.obs[0].descricao).toContain('insumos, medicamentos');
      expect(parsed.obs[0].qtdPps).toBe(2);

      expect(parsed.obs[1].ob).toBe('2026OB000002');
      expect(parsed.obs[1].valorTotal).toBe(19.68);
      expect(parsed.obs[1].situacao).toBe('C');
      expect(parsed.obs[1].motivoCancelamento).toBe('OB emitida com domicílio bancário incorreto');
    });
  });

  it('lê corretamente o arquivo real Detalhe_OBs_Janeiro_2afe52d7 com totais e contagens exatas', async () => {
    const samplePath = path.resolve(
      process.cwd(),
      'public/assets/aistudio/Detalhe_OBs_Janeiro_2afe52d7'
    );
    if (!fs.existsSync(samplePath)) {
      return;
    }

    const fileBuf = fs.readFileSync(samplePath);
    const arrayBuffer = fileBuf.buffer.slice(
      fileBuf.byteOffset,
      fileBuf.byteOffset + fileBuf.byteLength
    );

    const parsed = await parseDetalheObSigefBuffer(arrayBuffer, 'Detalhe_OBs_Janeiro.csv');
    const merged = mergeObDetalheBatchIntoStore(createEmptyObDetalheStore(), parsed);
    const summary = summarizeObDetalheStore(merged.store);

    expect(summary.totalObs).toBe(1568);
    expect(summary.bySituacao.CB.count).toBe(1415);
    expect(summary.bySituacao.CM.count).toBe(122);
    expect(summary.bySituacao.C.count).toBe(29);
    expect(summary.bySituacao.C.comMotivo).toBe(24);
    expect(summary.bySituacao.ASS.count).toBe(2);
    expect(summary.recursosFederais.count).toBe(705);
    expect(summary.recursosEstaduais.count).toBe(863);
    expect(summary.comProcessoSei).toBe(1362);
    expect(summary.comNfs).toBe(1182);
    expect(summary.comContrato).toBe(482);
    expect(summary.comArp).toBe(103);
    expect(summary.totalValorObs).toBeCloseTo(195138064.65, 2);
    expect(summary.months.map((m) => m.key)).toEqual(['2026-01']);
  });
});

describe('obDetalheSigefService — Excel multi-abas (OBs + PPs), merge multi-mês e compactação', () => {
  it('lê workbook .xlsx com abas OBs e PPs, vincula PPs e faz round-trip compacto', async () => {
    const wb = XLSX.utils.book_new();
    const obsSheet = XLSX.utils.aoa_to_sheet([
      [
        'OB',
        'Data Referência',
        'Data Lançamento',
        'Situação',
        'Situação (texto)',
        'Data da situação',
        'Valor Total',
        'Unidade Gestora',
        'Recursos Federais',
        'Processo SEI',
        'NFs',
        'Credor (texto da observação)',
        'ARP',
        'Contrato',
        'Vigência até',
        'Descrição',
        'Motivo do cancelamento',
        'Qtd PPs',
        'Emissão do relatório',
      ],
      [
        '2026OB001251',
        '21/01/2026',
        '21/01/2026',
        'CB',
        'Confirmada Banco',
        '22/01/2026',
        1620.37,
        '240131 Fundo de Saúde do RN - FUSERN',
        'Sim',
        '00611150.000327/2025-18',
        '87242',
        'FARMÁCIA CENTRAL LTDA',
        '90014-2024',
        '165/2022',
        '22/10/2025',
        'Fornecimento de medicamentos oncológicos',
        '',
        1,
        '16/12/2026 às 08:39',
      ],
      [
        '2026OB001999',
        '28/01/2026',
        '28/01/2026',
        'ASS',
        'Assinada dois Ordenadores',
        '',
        5000,
        '240131 Fundo de Saúde do RN - FUSERN',
        'Não',
        '00611150.000999/2026-01',
        '9901',
        'LABORATÓRIO POTIGUAR LTDA',
        '',
        '040/2025',
        '31/12/2027',
        'Exames laboratoriais',
        '',
        1,
        '16/12/2026 às 08:39',
      ],
    ]);

    const ppsSheet = XLSX.utils.aoa_to_sheet([
      ['OB', 'PP', 'NL', 'NE', 'Favorecido', 'CNPJ', 'Fonte Recurso', 'Valor', 'Situação'],
      [
        '2026OB001251',
        '2026PP000501',
        '2026NL010101',
        '2026NE000222',
        'FARMÁCIA CENTRAL LTDA',
        '12.345.678/0001-90',
        '0.6.00.000600',
        1620.37,
        'PPCB',
      ],
    ]);

    XLSX.utils.book_append_sheet(wb, obsSheet, 'OBs');
    XLSX.utils.book_append_sheet(wb, ppsSheet, 'PPs');
    const xlsxBytes = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;

    const janParsed = await parseDetalheObSigefBuffer(xlsxBytes, 'Detalhe_OBs_Jan_2026.xlsx');
    expect(janParsed.obs).toHaveLength(2);
    expect(janParsed.pps).toHaveLength(1);
    expect(janParsed.batch.hasPpsSheet).toBe(true);

    let store = mergeObDetalheBatchIntoStore(createEmptyObDetalheStore(), janParsed).store;

    // Importa Fevereiro + atualização mais recente de 2026OB001999 (ASS -> CB)
    const febCsv = [
      'OB,Data Referência,Data Lançamento,Situação,Situação (texto),Data da situação,Valor Total,Unidade Gestora,Recursos Federais,Processo SEI,NFs,Credor (texto da observação),ARP,Contrato,Vigência até,Descrição,Motivo do cancelamento,Qtd PPs,Emissão do relatório',
      '2026OB001999,28/01/2026,28/01/2026,CB,Confirmada Banco,02/02/2026,"5.000,00",240131 Fundo de Saúde do RN - FUSERN,Não,00611150.000999/2026-01,9901,LABORATÓRIO POTIGUAR LTDA,,040/2025,31/12/2027,Exames laboratoriais,,1,20/12/2026 às 10:00',
      '2026OB002100,10/02/2026,10/02/2026,CB,Confirmada Banco,11/02/2026,"12.500,50",240131 Fundo de Saúde do RN - FUSERN,Sim,00611150.000444/2026-22,1022,CLÍNICA NORTE LTDA,,088/2025,30/06/2027,Serviços de imagem,,1,20/12/2026 às 10:00',
    ].join('\n');
    const febParsed = await parseDetalheObSigefBuffer(
      new TextEncoder().encode(febCsv).buffer,
      'Detalhe_OBs_Fev_2026.csv'
    );

    const mergeRes = mergeObDetalheBatchIntoStore(store, febParsed);
    store = mergeRes.store;

    expect(mergeRes.addedObs).toBe(1);
    expect(mergeRes.updatedObs).toBe(1);
    expect(store.obs).toHaveLength(3);

    const lookup = buildObDetalheLookup(store);
    const ob1999 = lookupObDetalheForDocument(lookup, { ob: '2026OB001999' });
    expect(ob1999?.situacaoOb).toBe('CB');
    expect(ob1999?.dataSituacao).toBe('02/02/2026');

    const byPp = lookupObDetalheForDocument(lookup, { pp: '2026PP000501' });
    expect(byPp?.obDetail?.ob).toBe('2026OB001251');
    expect(byPp?.nl).toBe('2026NL010101');
    expect(byPp?.ne).toBe('2026NE000222');
    expect(byPp?.fonteRecurso).toBe('0.6.00.000600');
    expect(byPp?.contrato).toBe('165/2022');

    // Round-trip compacto para Google Drive
    const compact = encodeCompactObDetalheStore(store);
    expect(isValidCompactObDetalheStore(compact)).toBe(true);
    const decoded = decodeCompactObDetalheStore(compact);
    expect(decoded.obs).toHaveLength(3);
    expect(decoded.pps).toHaveLength(1);
    expect(decoded.obs.find((o) => o.ob === '2026OB002100')?.valorTotal).toBe(12500.5);
    expect(decoded.pps[0].nl).toBe('2026NL010101');

    // Extração de contratos e vigência expirada
    const contracts = extractSupplierContractsFromItems(
      decoded.obs.map((o) => ({
        contrato: o.contrato,
        arp: o.arp,
        vigenciaAte: o.vigenciaAte,
        valor: o.valorTotal,
        ob: o.ob,
        processoSei: o.processoSei,
      })),
      new Date('2026-12-16T00:00:00Z')
    );
    const ctr165 = contracts.find((c) => c.tipo === 'Contrato' && c.numero === '165/2022');
    const ctr040 = contracts.find((c) => c.tipo === 'Contrato' && c.numero === '040/2025');
    expect(ctr165?.isVencido).toBe(true);
    expect(ctr040?.isVencido).toBe(false);
  });
});

describe('Enriquecimento do dossiê do fornecedor sem alterar totais nem situação da Base de PPs', () => {
  it('preenche Processo SEI, NF, Contrato, ARP, Descrição e Recursos Federais preservando valorTotal e PPCB/PPNC', async () => {
    const csv = [
      'OB,Data Referência,Data Lançamento,Situação,Situação (texto),Data da situação,Valor Total,Unidade Gestora,Recursos Federais,Processo SEI,NFs,Credor (texto da observação),ARP,Contrato,Vigência até,Descrição,Motivo do cancelamento,Qtd PPs,Emissão do relatório',
      '2026OB005555,15/01/2026,15/01/2026,CB,Confirmada Banco,16/01/2026,"9.500,00",240131 Fundo de Saúde do RN - FUSERN,Sim,00611150.000777/2025-88,"4410, 4411",EMPRESA TESTE LTDA,90099-2025,210/2024,31/12/2026,Aquisição de equipamentos hospitalares,,1,16/12/2026 às 08:39',
    ].join('\n');
    const parsed = await parseDetalheObSigefBuffer(
      new TextEncoder().encode(csv).buffer,
      'Detalhe_OBs_Jan.csv'
    );
    const store = mergeObDetalheBatchIntoStore(createEmptyObDetalheStore(), parsed).store;
    setObDetalheStoreInMemory(store);

    const basePpsFile: FileData = {
      id: 'base_pps_1',
      fileName: 'Relatorio_07_12_2026.xls',
      stage: 'base_pps',
      headers: ['PP', 'OB', 'Credor', 'Valor', 'Situação'],
      detectedPpCol: 'PP',
      detectedObCol: 'OB',
      detectedFavorecidoCol: 'Credor',
      detectedValorCol: 'Valor',
      detectedSituacaoCol: 'Situação',
      rows: [
        {
          PP: '2026PP009999',
          OB: '2026OB005555',
          Credor: '11.222.333/0001-44 EMPRESA TESTE LTDA',
          Valor: 9500,
          Situação: 'PPNC',
        },
      ],
    };

    const dossier = buildSupplierCompleteDossier({
      supplierName: 'EMPRESA TESTE LTDA',
      supplierCnpj: '11.222.333/0001-44',
      files: [basePpsFile],
      ordensBancariasList: [],
    });

    expect(dossier.items).toHaveLength(1);
    const item = dossier.items[0];
    // Valor e situação oficial da Base de PPs permanecem INTACTOS
    expect(dossier.valorTotal).toBe(9500);
    expect(item.valor).toBe(9500);
    expect(item.situacaoSigla).toBe('PPNC');
    expect(item.situacaoGrupo).toBe('pago_aguardando_pp');
    // Campos ausentes foram enriquecidos pela extração detalhada de OBs
    expect(item.processoSei).toBe('00611150.000777/2025-88');
    expect(item.nfs).toEqual(['4410', '4411']);
    expect(item.contrato).toBe('210/2024');
    expect(item.arp).toBe('90099-2025');
    expect(item.vigenciaAte).toBe('31/12/2026');
    expect(item.recursosFederais).toBe('Sim');
    expect(item.descricaoOb).toBe('Aquisição de equipamentos hospitalares');
    expect(item.origens).toContain('Detalhe OB SIGEF');
  });
});

describe('Regras de OBs finalizadas vs provisórias, aba Resumo, Tipo PP, CSV e compactação', () => {
  it('reimportar lote com 1.566 finalizadas (CB/CM/C) e 2 ASS retorna 0 novas, 1.566 finalizadasMantidas e 2 atualizadas', async () => {
    const header =
      'OB,Data Referência,Data Lançamento,Situação,Situação (texto),Data da situação,Valor Total,Unidade Gestora,Recursos Federais,Processo SEI,NFs,Credor (texto da observação),ARP,Contrato,Vigência até,Descrição,Motivo do cancelamento,Qtd PPs,Emissão do relatório';
    const lines: string[] = [header];
    let seq = 1;
    const pushRows = (count: number, sit: string, sitTxt: string, desc: string, emissao: string) => {
      for (let i = 0; i < count; i++) {
        const ob = `2026OB${String(seq++).padStart(6, '0')}`;
        lines.push(
          `${ob},15/01/2026,15/01/2026,${sit},${sitTxt},16/01/2026,"1.000,00",240131 FUSERN,Sim,00611150.000100/2026-01,1001,CREDOR TESTE,,, ,${desc},,1,${emissao}`
        );
      }
    };

    pushRows(1415, 'CB', 'Confirmada Banco', 'Desc original', '14/12/2026 às 07:40');
    pushRows(122, 'CM', 'Confirmada Manual', 'Desc original', '14/12/2026 às 07:40');
    pushRows(29, 'C', 'Cancelada', 'Desc original', '14/12/2026 às 07:40');
    pushRows(2, 'ASS', 'Assinada dois Ordenadores', 'Desc provisoria', '14/12/2026 às 07:40');

    const firstParsed = await parseDetalheObSigefBuffer(
      new TextEncoder().encode(lines.join('\n')).buffer,
      'Detalhe_OBs_Jan.csv'
    );
    const firstMerge = mergeObDetalheBatchIntoStore(createEmptyObDetalheStore(), firstParsed);
    expect(firstMerge.addedObs).toBe(1568);
    expect(firstMerge.updatedObs).toBe(0);
    expect(firstMerge.finalizadasMantidas).toBe(0);

    // Reimporta o mesmo conjunto com emissão mais recente tentando alterar finalizadas e provisórias
    const reimportCsvLines: string[] = [header];
    let rSeq = 1;
    const pushReimport = (count: number, sit: string, sitTxt: string, desc: string, emissao: string) => {
      for (let i = 0; i < count; i++) {
        const ob = `2026OB${String(rSeq++).padStart(6, '0')}`;
        reimportCsvLines.push(
          `${ob},15/01/2026,15/01/2026,${sit},${sitTxt},16/01/2026,"1.000,00",240131 FUSERN,Sim,00611150.000100/2026-01,1001,CREDOR TESTE,,, ,${desc},,1,${emissao}`
        );
      }
    };
    pushReimport(1415, 'CB', 'Confirmada Banco', 'TENTATIVA SOBRESCRITA', '16/12/2026 às 10:00');
    pushReimport(122, 'CM', 'Confirmada Manual', 'TENTATIVA SOBRESCRITA', '16/12/2026 às 10:00');
    pushReimport(29, 'C', 'Cancelada', 'TENTATIVA SOBRESCRITA', '16/12/2026 às 10:00');
    pushReimport(2, 'CB', 'Confirmada Banco', 'Atualizada para CB', '16/12/2026 às 10:00');

    const secondParsed = await parseDetalheObSigefBuffer(
      new TextEncoder().encode(reimportCsvLines.join('\n')).buffer,
      'Detalhe_OBs_Jan_v2.csv'
    );
    const secondMerge = mergeObDetalheBatchIntoStore(firstMerge.store, secondParsed);

    expect(secondMerge.addedObs).toBe(0);
    expect(secondMerge.finalizadasMantidas).toBe(1566);
    expect(secondMerge.updatedObs).toBe(2);

    // Finalizada manteve a descrição original intacta
    const cb1 = secondMerge.store.obs.find((o) => o.ob === '2026OB000001');
    expect(cb1?.descricao).toBe('Desc original');

    // Provisória ASS foi atualizada para CB
    const ass1 = secondMerge.store.obs.find((o) => o.ob === '2026OB001567');
    expect(ass1?.situacao).toBe('CB');
    expect(ass1?.descricao).toBe('Atualizada para CB');
  });

  it('OB provisória não é sobrescrita por relatório mais antigo e finalizada nunca muda', async () => {
    const header =
      'OB,Data Referência,Data Lançamento,Situação,Situação (texto),Data da situação,Valor Total,Unidade Gestora,Recursos Federais,Processo SEI,NFs,Credor (texto da observação),ARP,Contrato,Vigência até,Descrição,Motivo do cancelamento,Qtd PPs,Emissão do relatório';

    const newerProvisional = [
      header,
      '2026OB009001,20/01/2026,20/01/2026,ASS,Assinada dois Ordenadores,,5000,240131 FUSERN,Não,00611150.000001/2026-01,100,FORNECEDOR A,,,,Versao mais recente,,1,16/12/2026 às 12:00',
      '2026OB009002,20/01/2026,20/01/2026,C,Cancelada,21/01/2026,3000,240131 FUSERN,Não,00611150.000002/2026-01,101,FORNECEDOR B,,,,Cancelada original,Erro banco,1,14/12/2026 às 08:00',
    ].join('\n');

    const olderAndAttempt = [
      header,
      '2026OB009001,20/01/2026,20/01/2026,AO,Assinada Ordenador,,5000,240131 FUSERN,Não,00611150.000001/2026-01,100,FORNECEDOR A,,,,Versao mais antiga,,1,10/12/2026 às 08:00',
      '2026OB009002,20/01/2026,20/01/2026,CB,Confirmada Banco,22/01/2026,3000,240131 FUSERN,Não,00611150.000002/2026-01,101,FORNECEDOR B,,,,Tentativa alterar cancelada,,1,20/12/2026 às 15:00',
    ].join('\n');

    const p1 = await parseDetalheObSigefBuffer(
      new TextEncoder().encode(newerProvisional).buffer,
      'lote1.csv'
    );
    const m1 = mergeObDetalheBatchIntoStore(createEmptyObDetalheStore(), p1);

    const p2 = await parseDetalheObSigefBuffer(
      new TextEncoder().encode(olderAndAttempt).buffer,
      'lote2.csv'
    );
    const m2 = mergeObDetalheBatchIntoStore(m1.store, p2);

    expect(m2.addedObs).toBe(0);
    expect(m2.updatedObs).toBe(0);
    expect(m2.finalizadasMantidas).toBe(1);

    const ob1 = m2.store.obs.find((o) => o.ob === '2026OB009001');
    const ob2 = m2.store.obs.find((o) => o.ob === '2026OB009002');
    expect(ob1?.situacao).toBe('ASS');
    expect(ob1?.descricao).toBe('Versao mais recente');
    expect(ob2?.situacao).toBe('C');
    expect(ob2?.motivoCancelamento).toBe('Erro banco');
  });

  it('ignora aba Resumo no .xlsx, lê coluna Tipo da aba PPs, gera CSV de OBs em andamento e limita descrição (120) e NFs (5) no modo compacto', async () => {
    const { exportOngoingObsToCsv, isRetencaoOuRepassePp } = await import('../obDetalheSigefService');
    const wb = XLSX.utils.book_new();

    // Aba Resumo com dezenas de linhas vazias (deve ser ignorada)
    const resumoRows: any[][] = [['Resumo Geral'], [], [], ['Total OBs', 2]];
    for (let i = 0; i < 20; i++) resumoRows.push([]);
    XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(resumoRows), 'Resumo');

    const longDesc =
      'Aquisição contínua de medicamentos oncológicos, materiais médico-hospitalares e insumos estratégicos para abastecimento da rede SESAP/RN durante o exercício financeiro vigente.';
    const manyNfs = '101, 102, 103, 104, 105, 106, 107, 108';

    const obsSheet = XLSX.utils.aoa_to_sheet([
      [
        'OB',
        'Data Referência',
        'Data Lançamento',
        'Situação',
        'Situação (texto)',
        'Data da situação',
        'Valor Total',
        'Unidade Gestora',
        'Recursos Federais',
        'Processo SEI',
        'NFs',
        'Credor (texto da observação)',
        'ARP',
        'Contrato',
        'Vigência até',
        'Descrição',
        'Motivo do cancelamento',
        'Qtd PPs',
        'Emissão do relatório',
      ],
      [
        '2026OB003001',
        '10/01/2026',
        '10/01/2026',
        'CB',
        'Confirmada Banco',
        '11/01/2026',
        10000,
        '240131 FUSERN',
        'Sim',
        '00611150.000301/2026-10',
        manyNfs,
        'DISTRIBUIDORA MEDICA LTDA',
        '',
        '010/2026',
        '31/12/2026',
        longDesc,
        '',
        2,
        '14/12/2026 às 07:40',
      ],
      [
        '2026OB003002',
        '29/01/2026',
        '29/01/2026',
        'ASS',
        'Assinada dois Ordenadores',
        '',
        2500.5,
        '240131 FUSERN',
        'Não',
        '00611150.000302/2026-11',
        '501',
        'CLINICA EXAMES LTDA',
        '',
        '',
        '',
        'Serviço pendente de confirmação',
        '',
        1,
        '14/12/2026 às 07:40',
      ],
    ]);

    const ppsSheet = XLSX.utils.aoa_to_sheet([
      ['OB', 'PP', 'Tipo', 'NL', 'NE', 'Favorecido', 'CNPJ', 'Fonte Recurso', 'Valor', 'Situação'],
      [
        '2026OB003001',
        '2026PP001001',
        'Despesa Empenhada',
        '2026NL000001',
        '2026NE000001',
        'DISTRIBUIDORA MEDICA LTDA',
        '12.345.678/0001-90',
        '0.6.00.000600',
        9500,
        'PPCB',
      ],
      [
        '2026OB003001',
        '2026PP001002',
        'IRRF',
        '2026NL000001',
        '',
        'RECEITA FEDERAL',
        '00.394.460/0001-41',
        '0.6.00.000600',
        500,
        'PPCB',
      ],
    ]);

    XLSX.utils.book_append_sheet(wb, obsSheet, 'OBs');
    XLSX.utils.book_append_sheet(wb, ppsSheet, 'PPs');
    const bytes = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;

    const parsed = await parseDetalheObSigefBuffer(bytes, 'Jan_Conversor.xlsx');
    expect(parsed.obs).toHaveLength(2);
    expect(parsed.pps).toHaveLength(2);
    expect(parsed.pps[0].tipo).toBe('Despesa Empenhada');
    expect(parsed.pps[1].tipo).toBe('IRRF');
    expect(isRetencaoOuRepassePp('Despesa Empenhada')).toBe(false);
    expect(isRetencaoOuRepassePp('IRRF')).toBe(true);
    expect(isRetencaoOuRepassePp('ISS')).toBe(true);
    expect(isRetencaoOuRepassePp('Extra-Orçamentária')).toBe(true);
    expect(isRetencaoOuRepassePp('Outras Retenções')).toBe(true);
    expect(isRetencaoOuRepassePp('Repasse')).toBe(true);
    expect(isRetencaoOuRepassePp('GRU')).toBe(true);

    const merged = mergeObDetalheBatchIntoStore(createEmptyObDetalheStore(), parsed);

    // CSV de OBs em andamento contém apenas 2026OB003002 (ASS)
    const ongoingCsv = exportOngoingObsToCsv(merged.store);
    expect(ongoingCsv.count).toBe(1);
    expect(ongoingCsv.csv).toContain('OB,Situação,Valor,Data');
    expect(ongoingCsv.csv).toContain('2026OB003002,ASS,"2500,50",29/01/2026');
    expect(ongoingCsv.csv).not.toContain('2026OB003001');

    // Codificação compacta: descrição <= 120 caracteres, NFs <= 5 números, dicionário inclui tiposPp
    const compact = encodeCompactObDetalheStore(merged.store);
    expect(compact).not.toBeNull();
    expect(compact!.dict.tiposPp).toContain('Despesa Empenhada');
    expect(compact!.dict.tiposPp).toContain('IRRF');

    const decoded = decodeCompactObDetalheStore(compact);
    const ob3001 = decoded.obs.find((o) => o.ob === '2026OB003001');
    expect(ob3001?.descricao.length).toBeLessThanOrEqual(120);
    expect(ob3001?.nfs.split(',').map((s) => s.trim())).toHaveLength(5);
    expect(decoded.pps.find((p) => p.pp === '2026PP001002')?.tipo).toBe('IRRF');
  });
});

