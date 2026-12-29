import { describe, it, expect, beforeEach } from 'vitest';
import {
  clearAllIgnoredImports,
  filterOutIgnoredFiles,
  getIgnoredImportsList,
  getIgnoredImportsStore,
  ignoreImport,
  isImportIgnored,
  mergeIgnoredImportsFromCloud,
  normalizeImportFileKey,
  resetIgnoredImportsForTests,
  unignoreImport,
} from '../ignoredImportsService';
import { encodeFilesForCloud } from '../cloudSyncService';
import { filterIgnoredObDetalheStore, ObDetalheSigefStore } from '../obDetalheSigefService';
import { FileData } from '../../types';

function makeFile(id: string, fileName: string, stage: FileData['stage'] = 'outros'): FileData {
  return {
    id,
    fileName,
    stage,
    headers: ['Favorecido', 'Valor'],
    rows: [{ Favorecido: 'EMPRESA TESTE', Valor: '100,00' }],
    detectedFavorecidoCol: 'Favorecido',
    detectedValorCol: 'Valor',
  };
}

describe('ignoredImportsService', () => {
  beforeEach(() => {
    resetIgnoredImportsForTests();
  });

  it('normaliza nomes com/sem extensão, acentos e maiúsculas para casar Drive e XLSX', () => {
    expect(normalizeImportFileKey('Publicação - 02/03.xlsx')).toBe('publicacao - 02/03');
    expect(normalizeImportFileKey('Publicacao - 02/03')).toBe('publicacao - 02/03');
    expect(normalizeImportFileKey('  RELATORIO_OLD.XLS  ')).toBe('relatorio_old');
    expect(normalizeImportFileKey('Detalhe_OBs_Janeiro.csv')).toBe('detalhe_obs_janeiro');
  });

  it('marca importação removida como ignorada e permite correspondência entre Google Sheet e .xlsx', () => {
    ignoreImport('Publicação - 02/03.xlsx', 'publicacao', 1000);

    expect(isImportIgnored('Publicação - 02/03.xlsx')).toBe(true);
    expect(isImportIgnored('Publicação - 02/03')).toBe(true);
    expect(isImportIgnored('publicacao - 02/03.xls')).toBe(true);
    expect(isImportIgnored('Publicação - 03/03.xlsx')).toBe(false);
    expect(getIgnoredImportsList()).toHaveLength(1);
  });

  it('ignorar apenas uma aba específica não bloqueia a planilha-mãe nem as demais abas', () => {
    ignoreImport('Processamento de dados - Resumo.xlsx', 'outros', 1000);

    expect(isImportIgnored('Processamento de dados - Resumo.xlsx')).toBe(true);
    expect(isImportIgnored('Processamento de dados')).toBe(false);
    expect(isImportIgnored('Processamento de dados - Obedece - 06/11.xlsx')).toBe(false);
    expect(isImportIgnored('Processamento de dados - Não Obedece - 06/11.xlsx')).toBe(false);
  });

  it('filtra arquivos ignorados de listas de arquivos e permite reativação com unignoreImport', () => {
    ignoreImport('Planilha_Inutil.xlsx', 'outros', 1000);
    const f1 = makeFile('1', 'Planilha_Inutil.xlsx');
    const f2 = makeFile('2', 'Relatorio_07122026143012.xls', 'base_pps');

    const { kept, ignored } = filterOutIgnoredFiles([f1, f2]);
    expect(kept.map((f) => f.id)).toEqual(['2']);
    expect(ignored.map((f) => f.id)).toEqual(['1']);

    expect(unignoreImport('Planilha_Inutil.xlsx', 2000)).toBe(true);
    expect(isImportIgnored('Planilha_Inutil.xlsx')).toBe(false);
    expect(getIgnoredImportsList()).toHaveLength(0);
  });

  it('mescla lista da nuvem com resolução determinística por updatedAt (tombstones)', () => {
    // Dispositivo A ignorou arquivo X em t=1000 e reativou arquivo Y em t=3000
    ignoreImport('Arquivo_X.xlsx', 'outros', 1000);
    ignoreImport('Arquivo_Y.xlsx', 'outros', 1500);
    unignoreImport('Arquivo_Y.xlsx', 3000);

    // Nuvem ainda tinha Y ignorado em t=2000 e Z ignorado em t=2500
    const cloudSnapshot = JSON.stringify({
      version: 1,
      entries: {
        arquivo_y: {
          key: 'arquivo_y',
          fileName: 'Arquivo_Y.xlsx',
          ignored: true,
          updatedAt: 2000,
        },
        arquivo_z: {
          key: 'arquivo_z',
          fileName: 'Arquivo_Z.xlsx',
          ignored: true,
          updatedAt: 2500,
        },
      },
    });

    const mergeRes = mergeIgnoredImportsFromCloud(cloudSnapshot);
    expect(mergeRes.localHadNewer).toBe(true);
    // X continua ignorado (apenas local)
    expect(isImportIgnored('Arquivo_X.xlsx')).toBe(true);
    // Y continua permitido porque t=3000 > t=2000
    expect(isImportIgnored('Arquivo_Y.xlsx')).toBe(false);
    // Z veio da nuvem e passou a ser ignorado
    expect(isImportIgnored('Arquivo_Z.xlsx')).toBe(true);
  });

  it('clearAllIgnoredImports cria tombstones para propagar limpeza para a nuvem', () => {
    ignoreImport('A.xlsx', 'outros', 1000);
    ignoreImport('B.xlsx', 'outros', 1000);

    const cleared = clearAllIgnoredImports(5000);
    expect(cleared).toBe(2);
    expect(getIgnoredImportsList()).toHaveLength(0);

    const store = getIgnoredImportsStore();
    expect(store.entries['a']?.ignored).toBe(false);
    expect(store.entries['a']?.updatedAt).toBe(5000);
    expect(store.entries['b']?.ignored).toBe(false);
  });

  it('encodeFilesForCloud exclui arquivos marcados como ignorados', () => {
    ignoreImport('Planilha_Descartada.xlsx', 'outros', 1000);
    const encoded = encodeFilesForCloud([
      makeFile('1', 'Planilha_Descartada.xlsx', 'outros'),
      makeFile('2', 'Obedece_Atual.xlsx', 'obedece'),
    ]);

    expect(encoded).toHaveLength(1);
    expect(encoded[0].fileName).toBe('Obedece_Atual.xlsx');
  });

  it('filterIgnoredObDetalheStore descarta extrações de OBs/PPs removidas pelo usuário', () => {
    ignoreImport('Detalhe_OBs_Teste.xlsx', 'ob_detalhe', 1000);

    const store: ObDetalheSigefStore = {
      version: 1,
      updatedAt: '2026-01-31T12:00:00.000Z',
      batches: [
        {
          id: 'b1',
          fileName: 'Detalhe_OBs_Teste.xlsx',
          importedAt: '2026-01-31T12:00:00.000Z',
          emissaoRelatorio: '31/01/2026',
          hasPpsSheet: true,
          obCount: 1,
          ppCount: 1,
          totalValorObs: 1000,
          months: ['2026-01'],
        },
        {
          id: 'b2',
          fileName: 'Detalhe_OBs_Janeiro.xlsx',
          importedAt: '2026-01-31T12:00:00.000Z',
          emissaoRelatorio: '31/01/2026',
          hasPpsSheet: true,
          obCount: 1,
          ppCount: 1,
          totalValorObs: 2000,
          months: ['2026-01'],
        },
      ],
      obs: [
        {
          ob: '2026OB000001',
          situacao: 'CB',
          valorTotal: 1000,
          batchId: 'b1',
          importedAt: '2026-01-31T12:00:00.000Z',
          sourceFileName: 'Detalhe_OBs_Teste.xlsx',
        } as any,
        {
          ob: '2026OB000002',
          situacao: 'CB',
          valorTotal: 2000,
          batchId: 'b2',
          importedAt: '2026-01-31T12:00:00.000Z',
          sourceFileName: 'Detalhe_OBs_Janeiro.xlsx',
        } as any,
      ],
      pps: [
        { pp: '2026PP000001', ob: '2026OB000001', batchId: 'b1' } as any,
        { pp: '2026PP000002', ob: '2026OB000002', batchId: 'b2' } as any,
      ],
    };

    const filtered = filterIgnoredObDetalheStore(store);
    expect(filtered.batches.map((b) => b.id)).toEqual(['b2']);
    expect(filtered.obs.map((o) => o.ob)).toEqual(['2026OB000002']);
    expect(filtered.pps.map((p) => p.pp)).toEqual(['2026PP000002']);
  });
});
