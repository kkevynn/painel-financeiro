import { describe, expect, it, vi } from 'vitest';
import { toastAlertService } from '../toastAlertService';
import {
  DEFAULT_CATEGORIES,
  INSTITUTIONAL_CATEGORY_ID,
  isRepasseInstitucional,
  notifyCategoriesChanged,
  subscribeToCategories,
} from '../categoryService';
import { computePendencias } from '../pendenciasService';
import { FileData } from '../../types';

describe('Alertas — performance e correções de bugs', () => {
  it('getEventsForDriveSync remove eventos com mais de 90 dias (não passa nowMs como retentionDays)', () => {
    const nowMs = new Date('2026-12-23T12:00:00Z').getTime();
    const recentDate = new Date(nowMs - 10 * 24 * 60 * 60 * 1000);
    const oldDate = new Date(nowMs - 120 * 24 * 60 * 60 * 1000);

    toastAlertService.clearAlertsHistory();
    toastAlertService.restoreAlertsHistory([
      {
        id: 'evt_recent',
        tipo: 'sucesso',
        titulo: 'Pagamento Confirmado',
        mensagem: 'PP recente confirmada',
        pp: '2026PP000100',
        situacaoNova: 'PPCB',
        dataHora: recentDate,
        resolvido: false,
        read: false,
      },
      {
        id: 'evt_old',
        tipo: 'sucesso',
        titulo: 'Pagamento Confirmado',
        mensagem: 'PP antiga confirmada',
        pp: '2026PP000001',
        situacaoNova: 'PPCB',
        dataHora: oldDate,
        resolvido: false,
        read: true,
      },
    ]);

    const forDrive = toastAlertService.getEventsForDriveSync(nowMs);
    expect(forDrive.map((e) => e.id)).toEqual(['evt_recent']);

    toastAlertService.clearAlertsHistory();
  });

  it('batchAddToasts ignora alertas de ruído e inicializa read como false', () => {
    toastAlertService.clearAlertsHistory();
    toastAlertService.batchAddToasts([
      {
        tipo: 'sucesso',
        titulo: 'Sincronização Concluída',
        mensagem: 'Ruído de sistema',
      },
      {
        tipo: 'critico',
        titulo: 'PP Rejeitada pelo Banco',
        mensagem: 'Rejeição bancária real',
        pp: '2026PP009999',
        situacaoNova: 'PPRJ',
      },
    ]);

    const history = toastAlertService.getAlertsHistory();
    expect(history).toHaveLength(1);
    expect(history[0].pp).toBe('2026PP009999');
    expect(history[0].read).toBe(false);

    toastAlertService.clearAlertsHistory();
  });

  it('notifyCategoriesChanged dispara cada ouvinte de subscribeToCategories apenas uma vez', () => {
    if (typeof window === 'undefined') return;
    const spy = vi.fn();
    const unsub = subscribeToCategories(spy);
    try {
      notifyCategoriesChanged();
      expect(spy).toHaveBeenCalledTimes(1);
    } finally {
      unsub();
    }
  });

  it('isRepasseInstitucional preserva regras exatas (UG, órgãos padrão e overrides manuais)', () => {
    // Órgão semeado (IPERN)
    expect(
      isRepasseInstitucional(
        { name: 'IPERN', cnpj: '08.242.034/0001-02' },
        DEFAULT_CATEGORIES,
        {}
      )
    ).toBe(true);

    // Unidade Gestora (UG)
    expect(
      isRepasseInstitucional(
        { name: 'GESTAO TESOURO', cnpj: '220500-00001' },
        DEFAULT_CATEGORIES,
        {}
      )
    ).toBe(true);

    // Override manual tirando um órgão padrão de Repasses
    expect(
      isRepasseInstitucional(
        { name: 'IPERN', cnpj: '08.242.034/0001-02' },
        DEFAULT_CATEGORIES,
        { '08.242.034/0001-02': 'cat_outros' }
      )
    ).toBe(false);

    // Override manual movendo um fornecedor comum para Repasses
    expect(
      isRepasseInstitucional(
        { name: 'ENTIDADE X', cnpj: '11.222.333/0001-81' },
        DEFAULT_CATEGORIES,
        { '11.222.333/0001-81': INSTITUTIONAL_CATEGORY_ID }
      )
    ).toBe(true);

    // Fornecedor comum
    expect(
      isRepasseInstitucional(
        { name: 'DISTRIBUIDORA DE MEDICAMENTOS LTDA', cnpj: '11.222.333/0001-81' },
        DEFAULT_CATEGORIES,
        {}
      )
    ).toBe(false);
  });

  it('computePendencias processa rapidamente uma Base de PPs grande sem travar', () => {
    const rows: Record<string, any>[] = [];
    for (let i = 0; i < 4000; i++) {
      rows.push({
        PP: `2026PP${String(100000 + i)}`,
        Situacao: i === 0 ? 'RJ' : 'PPCB',
        Favorecido: `11.222.333/0001-81 - DISTRIBUIDORA HOSPITALAR ${i % 50} LTDA`,
        Valor: '1.500,00',
        OB: `2026OB${String(100000 + i)}`,
        Data: '10/01/2026',
      });
    }

    const baseFile: FileData = {
      id: 'base_perf_test',
      fileName: 'Base de PPs 2026.xlsx',
      stage: 'base_pps',
      headers: ['PP', 'Situacao', 'Favorecido', 'Valor', 'OB', 'Data'],
      rows,
      detectedPpCol: 'PP',
      detectedNumeroCol: 'PP',
      detectedSituacaoCol: 'Situacao',
      detectedFavorecidoCol: 'Favorecido',
      detectedValorCol: 'Valor',
      detectedObCol: 'OB',
      detectedDataCol: 'Data',
    };

    const t0 = performance.now();
    const pendencias = computePendencias([baseFile], [], {
      referenceDate: new Date('2026-12-23T12:00:00Z'),
      categories: DEFAULT_CATEGORIES,
      overrides: {},
    });
    const elapsedMs = performance.now() - t0;

    expect(pendencias.some((p) => p.tipo === 'pp_rejeitada' && p.pp === '2026PP100000')).toBe(true);
    expect(elapsedMs).toBeLessThan(1500);
  });
});
