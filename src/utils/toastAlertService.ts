import { ToastAlert, ToastAlertType, FileData } from '../types';
import {
  formatBRL,
  isSituacaoAO,
  parseCurrencyValue,
  parseFavorecidoField,
  isSituacaoConclusivaPagamento,
  isFonteHeader,
  isFonteString,
} from './excelParser';
import {
  OrdemBancariaItem,
  parseDateToMonthInfo,
  isFonte600OuDerivada,
  findFonteRecursoInRow,
} from './ordemBancariaParser';
import { conciliacaoNlPpService } from './conciliacaoNlPpService';
import { saveKVToDB, loadKVFromDB, deleteKVFromDB } from './storageService';
import { classifySituacaoSigef, contaComoPago } from './situacoesSigef';
import { selectAuthoritativeBasePps, isManualPpsXlsx } from './sourceDateUtils';
import {
  isNoiseSystemAlert,
  migrateLegacyAlerts,
  pruneEventsToRetentionWindow,
} from './pendenciasService';

const TOAST_STORAGE_KEY = 'painel_pp_status_history';
const ALERTS_HISTORY_KEY = 'painel_all_alerts_history';
const BASELINE_SNAPSHOT_KEY = 'painel_base_files_snapshot';
const ALERTS_HISTORY_IDB_KEY = 'alerts_history_v1';
const BASELINE_SNAPSHOT_IDB_KEY = 'baseline_snapshot_v1';
const ACTIVE_TOASTS_MAX = 5;

export function getAlertUniqueKey(a: {
  pp?: string;
  ob?: string;
  ne?: string;
  nl?: string;
  cnpj?: string;
  fornecedor?: string;
  situacaoAnterior?: string;
  situacaoNova?: string;
  tipo?: string;
  valor?: number;
}): string {
  const ppClean = (a.pp || '').trim().toUpperCase().replace(/[\s\.\-\/]/g, '');
  const obClean = (a.ob || '').trim().toUpperCase().replace(/[\s\.\-\/]/g, '');
  const neClean = (a.ne || '').trim().toUpperCase().replace(/[\s\.\-\/]/g, '');
  const nlClean = (a.nl || '').trim().toUpperCase().replace(/[\s\.\-\/]/g, '');
  const cnpjClean = (a.cnpj || '').replace(/\D/g, '');
  const valKey = a.valor !== undefined && a.valor > 0 ? `_${a.valor.toFixed(0)}` : '';

  const doc = ppClean || obClean || nlClean || neClean || (cnpjClean ? `${cnpjClean}${valKey}` : 'DOC');
  const rawPrevSit = (a.situacaoAnterior || '').trim().toUpperCase();
  const rawSit = (a.situacaoNova || '').trim().toUpperCase();

  // Agrupa CB, PPCB, CM e PAGO sob a mesma chave lógica para nunca duplicar alerta entre planilhas diferentes
  const sitGroup = isSituacaoConfirmadaBanco(rawSit).isMatch
    ? 'CONF_BANCO'
    : isSituacaoRejeitadaBanco(rawSit).isMatch
    ? 'REJ_BANCO'
    : rawSit;

  const prevGroup = rawPrevSit
    ? isSituacaoConfirmadaBanco(rawPrevSit).isMatch
      ? 'CONF_BANCO'
      : isSituacaoRejeitadaBanco(rawPrevSit).isMatch
      ? 'REJ_BANCO'
      : rawPrevSit
    : '';

  return prevGroup ? `${doc}__FROM_${prevGroup}__${sitGroup}` : `${doc}__${sitGroup}`;
}

function isValidOBString(s?: string): boolean {
  if (!s) return false;
  const c = s.trim().toUpperCase();
  if (
    !c ||
    c === '-' ||
    c === '0' ||
    c === 'N/I' ||
    c === 'NULL' ||
    c === 'UNDEFINED' ||
    c === 'NÃO INFORMADO' ||
    c === 'NAO INFORMADO'
  ) {
    return false;
  }
  if (/^(OB|ORDEM|TOTAL|VALOR|DOCUMENTO)$/i.test(c)) return false;
  return c.length >= 3;
}

function cleanDocStr(s?: any): string {
  if (!s) return '';
  return String(s).trim().toUpperCase().replace(/[\s\.\-\/]/g, '');
}

/**
 * Extracts a Date object and formatted DD/MM/YYYY date from any spreadsheet row,
 * prioritizing payment/OB/confirmation resolution dates over older emission dates.
 */
function extractRowDate(row: Record<string, any>): { dateObj: Date; dateStr: string } | null {
  let bestPaymentDate: { dateObj: Date; dateStr: string } | null = null;
  let latestAnyDate: { dateObj: Date; dateStr: string } | null = null;

  for (const [k, v] of Object.entries(row)) {
    if (v === null || v === undefined || v === '') continue;
    const lk = k.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');

    const isPaymentDateCol =
      lk.includes('pagamento') ||
      lk.includes('pgto') ||
      lk.includes('ob') ||
      lk.includes('confirm') ||
      lk.includes('situac') ||
      lk.includes('baixa') ||
      lk.includes('efetiv');

    const isDateCol =
      isPaymentDateCol ||
      lk.includes('data') ||
      lk.includes('dt') ||
      lk.includes('emiss') ||
      lk.includes('refer') ||
      lk.includes('liquid');

    if (isDateCol) {
      const dateInfo = parseDateToMonthInfo(v);
      if (dateInfo.dateIso) {
        const d = new Date(dateInfo.dateIso + 'T12:00:00');
        if (!isNaN(d.getTime())) {
          const [y, m, day] = dateInfo.dateIso.split('-');
          const cand = { dateObj: d, dateStr: `${day}/${m}/${y}` };

          if (isPaymentDateCol) {
            if (!bestPaymentDate || d.getTime() > bestPaymentDate.dateObj.getTime()) {
              bestPaymentDate = cand;
            }
          }
          if (!latestAnyDate || d.getTime() > latestAnyDate.dateObj.getTime()) {
            latestAnyDate = cand;
          }
        }
      }
    }
  }

  return bestPaymentDate || latestAnyDate;
}

export function isSituacaoRejeitada(situacaoRaw: any): boolean {
  if (situacaoRaw === null || situacaoRaw === undefined) return false;
  const cls = classifySituacaoSigef(situacaoRaw, 'PP');
  return cls.grupo === 'problema_banco' || cls.grupo === 'encerrada';
}

/**
 * Checks if a PP or OB is currently in an unpaid situation (open, pending, authorising, etc.)
 */
export function isSituacaoNaoPaga(situacaoRaw: any): boolean {
  if (situacaoRaw === null || situacaoRaw === undefined) return true;
  const cls = classifySituacaoSigef(situacaoRaw, 'PP');
  if (!cls.sigla) return true;
  return !contaComoPago(cls) && cls.grupo !== 'problema_banco' && cls.grupo !== 'encerrada';
}

/**
 * Checks if a situation represents "AO" (Associada 2 Ordenadores) or is empty/unspecified.
 */
export function isSituacaoAOOuVazia(situacaoRaw: any): boolean {
  if (situacaoRaw === null || situacaoRaw === undefined) return true;
  const str = String(situacaoRaw)
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .trim()
    .toUpperCase();
  if (
    !str ||
    str === '-' ||
    str === '0' ||
    str === 'N/I' ||
    str === 'NULL' ||
    str === 'UNDEFINED' ||
    str === 'NAO INFORMADO' ||
    str === 'NÃO INFORMADO'
  ) {
    return true;
  }
  return isSituacaoAO(str) || str === 'AO' || str.startsWith('AO ') || str.startsWith('AO-') || str.startsWith('AO/');
}

/**
 * Checks if a situation counts as confirmed payment via `contaComoPago` (PPCB, CB, CM e PPNC/CBNC).
 * Nunca classifica LI, LD, II ou OB como pago/confirmado.
 */
export function isSituacaoConfirmadaBanco(situacaoRaw: any): { isMatch: boolean; normalized: string } {
  if (situacaoRaw === null || situacaoRaw === undefined) return { isMatch: false, normalized: '' };
  const cls = classifySituacaoSigef(situacaoRaw, 'PP');
  if (contaComoPago(cls)) {
    return { isMatch: true, normalized: cls.sigla || 'PPCB' };
  }
  return { isMatch: false, normalized: '' };
}

/**
 * Checks if a situation represents a bank rejection or cancelled/closed status (RJ, PPRJ, C, REPP, RENE).
 */
export function isSituacaoRejeitadaBanco(situacaoRaw: any): { isMatch: boolean; normalized: string } {
  if (situacaoRaw === null || situacaoRaw === undefined) return { isMatch: false, normalized: '' };
  const cls = classifySituacaoSigef(situacaoRaw, 'PP');
  if (cls.grupo === 'problema_banco' || cls.grupo === 'encerrada') {
    return { isMatch: true, normalized: cls.sigla || 'RJ' };
  }
  return { isMatch: false, normalized: '' };
}

/**
 * Determines whether all 4 base files have been uploaded into the system:
 * 1. Base de PPs (stage 'base_pps' / 'pp_prontas')
 * 2. Liquidações - Obedece (stage 'obedece')
 * 3. Liquidações - Não Obedece (stage 'nao_obedece')
 * 4. Relatório de Ordens Bancárias / Pagamentos (ordensBancariasList)
 */
export function hasAll4BaseUploads(
  files: FileData[],
  ordensBancariasList?: OrdemBancariaItem[] | null
): boolean {
  if (!files || files.length === 0) return false;
  const hasBasePPs = files.some(
    (f) => f.stage === 'base_pps' || f.stage === 'pp_prontas' || Boolean(f.detectedPpCol)
  );
  const hasObedece = files.some((f) => f.stage === 'obedece');
  const hasNaoObedece = files.some((f) => f.stage === 'nao_obedece');
  const hasOBs = Boolean(
    (ordensBancariasList && ordensBancariasList.length > 0) ||
    files.some(
      (f) =>
        f.stage === 'ordem_bancaria' ||
        f.stage === 'outros' ||
        Boolean(f.detectedObCol && f.detectedSituacaoCol)
    )
  );

  return hasBasePPs && hasObedece && hasNaoObedece && hasOBs;
}

type ToastListener = (toasts: ToastAlert[]) => void;

class ToastAlertManager {
  private activeToasts: ToastAlert[] = [];
  private alertsHistory: ToastAlert[] = [];
  private baselineCache: Record<string, any> | null = null;
  private listeners: Set<ToastListener> = new Set();

  constructor() {
    this.activeToasts = [];
    this.loadAlertsHistory();
    void this.hydrateFromIndexedDB();
  }

  private normalizeLoadedAlerts(parsed: any[]): ToastAlert[] {
    const migrated = migrateLegacyAlerts(parsed);
    const seen = new Set<string>();
    const unique: ToastAlert[] = [];

    for (const item of migrated) {
      if (!item || typeof item !== 'object') continue;
      if (isNoiseSystemAlert(item)) continue;

      // Filter out legacy "Virou OB" alerts from previous versions
      if (
        item.situacaoNova === 'Virou OB' ||
        (item.titulo && item.titulo.toLowerCase().includes('virou ob')) ||
        (item.titulo && item.titulo.toLowerCase().includes('ordem bancária gerada')) ||
        (item.titulo && item.titulo.toLowerCase().includes('ordem bancaria gerada'))
      ) {
        continue;
      }

      // Descarta alertas de regressão impossível no SIGEF (ex: Cancelada/Rejeitada/Confirmada -> AO/AP/Pendente)
      const prevSitLoaded = (item.situacaoAnterior || '').trim().toUpperCase();
      const newSitLoaded = (item.situacaoNova || '').trim().toUpperCase();
      if (prevSitLoaded && newSitLoaded) {
        const prevWasTerminal =
          isSituacaoRejeitada(prevSitLoaded) ||
          isSituacaoRejeitadaBanco(prevSitLoaded).isMatch ||
          isSituacaoConfirmadaBanco(prevSitLoaded).isMatch;
        const newIsOpen =
          isSituacaoAOOuVazia(newSitLoaded) ||
          (!isSituacaoConfirmadaBanco(newSitLoaded).isMatch &&
            !isSituacaoRejeitadaBanco(newSitLoaded).isMatch &&
            !isSituacaoRejeitada(newSitLoaded) &&
            isSituacaoNaoPaga(newSitLoaded));
        if (prevWasTerminal && newIsOpen) {
          continue;
        }
      }

      const key = getAlertUniqueKey(item);
      if (!seen.has(key)) {
        seen.add(key);
        const d = item.dataHora ? new Date(item.dataHora) : new Date();

        // Sanitize item.valor and item.mensagem if it was corrupted by a Fonte code (e.g. 600, 500, 0.60, etc.)
        let itemVal = typeof item.valor === 'number' ? item.valor : 0;
        if (
          isFonteString(itemVal) ||
          itemVal === 600 ||
          itemVal === 500 ||
          itemVal === 1500 ||
          itemVal === 1600 ||
          itemVal === 0.6 ||
          itemVal === 0.5
        ) {
          itemVal = 0;
        }
        let itemMsg = item.mensagem || '';
        if (itemVal === 0 && itemMsg) {
          // Strip corrupted (R$ 600,00), (R$ 500,00), (R$ 0,60), etc. from alert message text
          itemMsg = itemMsg
            .replace(/\s*\(\s*R\$\s*600(?:,00)?\s*\)/gi, '')
            .replace(/\s*\(\s*R\$\s*500(?:,00)?\s*\)/gi, '')
            .replace(/\s*\(\s*R\$\s*1\.?500(?:,00)?\s*\)/gi, '')
            .replace(/\s*\(\s*R\$\s*1\.?600(?:,00)?\s*\)/gi, '')
            .replace(/\s*\(\s*R\$\s*0,[56]0?\s*\)/gi, '');
        }

        // Preserva resolvido, observacao e read exatamente como salvos (nunca força resolvido: true)
        unique.push({
          ...item,
          valor: itemVal,
          mensagem: itemMsg,
          read: Boolean(item.read),
          resolvido: Boolean(item.resolvido),
          dataHora: !isNaN(d.getTime()) ? d : new Date(),
        });
      }
    }

    unique.sort((a, b) => new Date(b.dataHora).getTime() - new Date(a.dataHora).getTime());
    return unique;
  }

  private async hydrateFromIndexedDB() {
    try {
      const storedAlerts = await loadKVFromDB<any[]>(ALERTS_HISTORY_IDB_KEY);
      if (Array.isArray(storedAlerts) && storedAlerts.length > 0) {
        const normalized = this.normalizeLoadedAlerts(storedAlerts);
        if (normalized.length > 0) {
          const existingKeys = new Set(this.alertsHistory.map((t) => getAlertUniqueKey(t)));
          const missing = normalized.filter((item) => !existingKeys.has(getAlertUniqueKey(item)));
          if (missing.length > 0) {
            this.alertsHistory = [...this.alertsHistory, ...missing].sort(
              (a, b) => new Date(b.dataHora).getTime() - new Date(a.dataHora).getTime()
            );
            this.notify();
          }
        }
      }
    } catch {
      // safe IndexedDB fallback
    }

    try {
      if (!this.baselineCache) {
        const storedBaseline = await loadKVFromDB<Record<string, any>>(BASELINE_SNAPSHOT_IDB_KEY);
        if (storedBaseline && typeof storedBaseline === 'object' && !Array.isArray(storedBaseline)) {
          const parsed: Record<string, any> = {};
          for (const [k, v] of Object.entries(storedBaseline)) {
            if (!v || typeof v !== 'object') continue;
            parsed[k] = {
              situacao: v.s || v.situacao || '',
              ob: v.ob || '',
              isConclusivo: v.c !== undefined ? v.c : !!v.isConclusivo,
              isRejected: v.r !== undefined ? v.r : !!v.isRejected,
            };
          }
          if (Object.keys(parsed).length > 0) {
            this.baselineCache = parsed;
          }
        }
      }
    } catch {
      // safe IndexedDB fallback
    }
  }

  private loadAlertsHistory() {
    try {
      const raw = localStorage.getItem(ALERTS_HISTORY_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed)) {
          // Sem limite de 100 alertas e sem descarte por idade
          this.alertsHistory = this.normalizeLoadedAlerts(parsed);
        }
      }
    } catch (e) {
      this.alertsHistory = [];
    }
  }

  private saveAlertsHistory() {
    // Persiste histórico completo sem limite no IndexedDB
    void saveKVToDB(ALERTS_HISTORY_IDB_KEY, this.alertsHistory);
    try {
      localStorage.setItem(ALERTS_HISTORY_KEY, JSON.stringify(this.alertsHistory));
    } catch (e) {
      // Caso ultrapasse o limite do localStorage (~5MB), o IndexedDB mantém o histórico completo
    }
  }

  public subscribe(listener: ToastListener): () => void {
    this.listeners.add(listener);
    return () => {
      this.listeners.delete(listener);
    };
  }

  private notify() {
    setTimeout(() => {
      this.listeners.forEach((fn) => {
        try {
          fn(this.activeToasts);
        } catch (e) {
          console.error('Toast listener notification error:', e);
        }
      });
    }, 0);
  }

  public addToast(
    toast: Omit<ToastAlert, 'id' | 'dataHora' | 'resolvido'> & {
      id?: string;
      dataHora?: Date;
      resolvido?: boolean;
      read?: boolean;
      showPopup?: boolean;
    }
  ) {
    const fullToast: ToastAlert = {
      ...toast,
      id: toast.id || `toast_${Date.now()}_${Math.random().toString(36).substr(2, 6)}`,
      dataHora: toast.dataHora || new Date(),
      read: toast.read ?? false,
      resolvido: toast.resolvido ?? false,
    };

    // Mensagens transitórias de sistema (ex.: "Sincronização Concluída") podem exibir popup,
    // mas não poluem o histórico persistente de eventos.
    if (isNoiseSystemAlert(fullToast)) {
      const showPopup = toast.showPopup ?? true;
      if (showPopup) {
        this.activeToasts = [fullToast, ...this.activeToasts.slice(0, ACTIVE_TOASTS_MAX - 1)];
        setTimeout(() => {
          this.dismissToast(fullToast.id);
        }, 5000);
        this.notify();
      }
      return;
    }

    const uniqueKey = getAlertUniqueKey(toast);
    const existingIndex = this.alertsHistory.findIndex((t) => getAlertUniqueKey(t) === uniqueKey);

    if (existingIndex !== -1) {
      const existing = this.alertsHistory[existingIndex];
      const isDocumentAlert = Boolean(
        existing.pp || existing.ob || existing.ne || existing.nl || existing.situacaoNova
      );
      if (isDocumentAlert) {
        // Nunca altera nem sobrescreve a data/hora de uma notificação de situação já exibida
        return;
      }
      // Apenas toasts genéricos de sistema (sem PP/OB/situação) atualizam no histórico
      this.alertsHistory[existingIndex] = {
        ...existing,
        ...fullToast,
        dataHora: fullToast.dataHora,
      };
      this.saveAlertsHistory();
      this.notify();
      return;
    }

    this.alertsHistory.unshift(fullToast);
    this.saveAlertsHistory();

    const showInToastPopup = toast.showPopup ?? (toast.tipo === 'critico');
    if (showInToastPopup) {
      const alreadyActive = this.activeToasts.some((t) => getAlertUniqueKey(t) === uniqueKey);
      if (!alreadyActive) {
        this.activeToasts = [fullToast, ...this.activeToasts.slice(0, ACTIVE_TOASTS_MAX - 1)];
      }

      const timeoutMs = toast.tipo === 'critico' ? 12000 : 7000;
      setTimeout(() => {
        this.dismissToast(fullToast.id);
      }, timeoutMs);
    }

    this.notify();
  }

  public batchAddToasts(
    toasts: Array<
      Omit<ToastAlert, 'id' | 'dataHora' | 'resolvido'> & {
        id?: string;
        dataHora?: Date;
        resolvido?: boolean;
        showPopup?: boolean;
      }
    >
  ) {
    if (!toasts || toasts.length === 0) return;
    const existingKeys = new Set(this.alertsHistory.map((t) => getAlertUniqueKey(t)));
    const newItems: ToastAlert[] = [];

    for (const toast of toasts) {
      if (isNoiseSystemAlert(toast)) continue;
      const uniqueKey = getAlertUniqueKey(toast);
      if (!existingKeys.has(uniqueKey)) {
        existingKeys.add(uniqueKey);
        const fullToast: ToastAlert = {
          ...toast,
          id: toast.id || `toast_${Date.now()}_${Math.random().toString(36).substr(2, 6)}`,
          dataHora: toast.dataHora || new Date(),
          read: toast.read ?? false,
          resolvido: toast.resolvido || false,
        };
        newItems.push(fullToast);
      }
    }

    if (newItems.length > 0) {
      // Sem limite máximo de alertas: preserva todas as alterações detectadas
      this.alertsHistory = [...newItems, ...this.alertsHistory];
      const toPopup = newItems.filter((t) => (t as any).showPopup).slice(0, ACTIVE_TOASTS_MAX);
      if (toPopup.length > 0) {
        this.activeToasts = [...toPopup, ...this.activeToasts].slice(0, ACTIVE_TOASTS_MAX);
        toPopup.forEach((p) => {
          setTimeout(() => this.dismissToast(p.id), 7000);
        });
      }
      this.saveAlertsHistory();
      this.notify();
    }
  }

  public dismissToast(id: string) {
    this.activeToasts = this.activeToasts.filter((t) => t.id !== id);
    this.notify();
  }

  public clearActiveToasts() {
    this.activeToasts = [];
    this.notify();
  }

  public clearAlertsHistory() {
    this.alertsHistory = [];
    this.activeToasts = [];
    void deleteKVFromDB(ALERTS_HISTORY_IDB_KEY);
    try {
      localStorage.setItem(ALERTS_HISTORY_KEY, '[]');
    } catch {
      // ignore storage errors
    }
    this.notify();
  }

  public clearAll() {
    this.activeToasts = [];
    this.notify();
  }

  public getActiveToasts(): ToastAlert[] {
    return [...this.activeToasts];
  }

  public getAlertsHistory(): ToastAlert[] {
    return [...this.alertsHistory];
  }

  /**
   * Retorna somente os eventos dentro da janela de retenção (90 dias) para persistência no Drive.
   */
  public getEventsForDriveSync(nowMs: number = Date.now()): ToastAlert[] {
    return pruneEventsToRetentionWindow(this.alertsHistory, undefined, nowMs);
  }

  /**
   * Marca eventos como vistos (`read = true`) sem alterar o estado de resolução (`resolvido`).
   */
  public markAllAsRead() {
    let changed = false;
    this.alertsHistory = this.alertsHistory.map((a) => {
      if (!a.read) {
        changed = true;
        return { ...a, read: true };
      }
      return a;
    });
    if (changed) {
      this.saveAlertsHistory();
      this.notify();
    }
  }

  public markAlertAsRead(id: string) {
    let changed = false;
    this.alertsHistory = this.alertsHistory.map((a) => {
      if (a.id === id && !a.read) {
        changed = true;
        return { ...a, read: true };
      }
      return a;
    });
    if (changed) {
      this.saveAlertsHistory();
      this.notify();
    }
  }

  public markAlertsAsRead(ids: string[]) {
    if (!ids || ids.length === 0) return;
    const set = new Set(ids);
    let changed = false;
    this.alertsHistory = this.alertsHistory.map((a) => {
      if (set.has(a.id) && !a.read) {
        changed = true;
        return { ...a, read: true };
      }
      return a;
    });
    if (changed) {
      this.saveAlertsHistory();
      this.notify();
    }
  }

  public markAlertResolved(id: string, resolvido: boolean, observacao?: string) {
    let changed = false;
    this.alertsHistory = this.alertsHistory.map((a) => {
      if (a.id !== id) return a;
      changed = true;
      return {
        ...a,
        resolvido,
        read: true,
        ...(observacao !== undefined ? { observacao } : {}),
      };
    });
    if (changed) {
      this.saveAlertsHistory();
      this.notify();
    }
  }

  public restoreAlertsHistory(alerts: ToastAlert[]) {
    if (!Array.isArray(alerts) || alerts.length === 0) return;
    const sanitizedAlerts = this.normalizeLoadedAlerts(alerts);
    if (sanitizedAlerts.length === 0) return;

    const existingByKey = new Map<string, number>();
    this.alertsHistory.forEach((t, idx) => existingByKey.set(getAlertUniqueKey(t), idx));

    const newItems: ToastAlert[] = [];
    let updatedExisting = false;

    for (const a of sanitizedAlerts) {
      if (!a || typeof a !== 'object') continue;
      const key = getAlertUniqueKey(a);
      const existingIdx = existingByKey.get(key);
      if (existingIdx !== undefined) {
        const cur = this.alertsHistory[existingIdx];
        const mergedResolvido = Boolean(cur.resolvido || a.resolvido);
        const mergedRead = Boolean(cur.read || a.read);
        const mergedObs = cur.observacao || a.observacao;
        if (
          mergedResolvido !== Boolean(cur.resolvido) ||
          mergedRead !== Boolean(cur.read) ||
          mergedObs !== cur.observacao
        ) {
          this.alertsHistory[existingIdx] = {
            ...cur,
            resolvido: mergedResolvido,
            read: mergedRead,
            ...(mergedObs ? { observacao: mergedObs } : {}),
          };
          updatedExisting = true;
        }
      } else {
        existingByKey.set(key, -1);
        newItems.push({
          ...a,
          read: Boolean(a.read),
          resolvido: Boolean(a.resolvido),
          dataHora: a.dataHora ? new Date(a.dataHora) : new Date(),
        });
      }
    }

    if (newItems.length === 0 && !updatedExisting) return;

    this.alertsHistory = [...this.alertsHistory, ...newItems].sort(
      (a, b) => new Date(b.dataHora).getTime() - new Date(a.dataHora).getTime()
    );
    this.saveAlertsHistory();
    this.notify();
  }

  public updateToast(id: string, updates: Partial<ToastAlert>) {
    this.activeToasts = this.activeToasts.map((t) => (t.id === id ? { ...t, ...updates } : t));
    this.alertsHistory = this.alertsHistory.map((t) => (t.id === id ? { ...t, ...updates } : t));
    this.saveAlertsHistory();
    this.notify();
  }

  public resolveToast(id: string, observacao?: string) {
    this.updateToast(id, { resolvido: true, observacao });
    this.dismissToast(id);
  }

  public confirmTransition(id: string) {
    const toast = this.alertsHistory.find((t) => t.id === id);
    if (!toast) return;

    toast.resolvido = true;
    toast.requerValidacao = false;
    toast.situacaoNova = 'Confirmado pelo Usuário';
    toast.tipo = 'sucesso';
    toast.titulo = `Transição Confirmada: NL ${toast.nl || ''} → PP ${toast.pp || ''}`;

    if (toast.conciliacaoMatchId) {
      conciliacaoNlPpService.confirmarVinculo(toast.conciliacaoMatchId);
    }

    this.saveAlertsHistory();
    this.dismissToast(id);
    this.notify();
  }

  public rejectTransition(id: string) {
    const toast = this.alertsHistory.find((t) => t.id === id);
    if (!toast) return;

    toast.resolvido = true;
    toast.requerValidacao = false;
    toast.situacaoNova = 'Descartado pelo Usuário';
    toast.tipo = 'info';
    toast.titulo = `Transição Descartada: NL ${toast.nl || ''}`;

    if (toast.conciliacaoMatchId) {
      conciliacaoNlPpService.rejeitarVinculo(toast.conciliacaoMatchId);
    }

    this.saveAlertsHistory();
    this.dismissToast(id);
    this.notify();
  }

  /**
   * Resets baseline snapshot so the next upload will establish a fresh baseline
   */
  public resetBaseline() {
    try {
      this.baselineCache = null;
      localStorage.removeItem(BASELINE_SNAPSHOT_KEY);
      void deleteKVFromDB(BASELINE_SNAPSHOT_IDB_KEY);
      void deleteKVFromDB(ALERTS_HISTORY_IDB_KEY);
      this.alertsHistory = [];
      this.activeToasts = [];
      this.saveAlertsHistory();
      this.notify();
    } catch (e) {
      // safe
    }
  }

  public hasBaseline(): boolean {
    if (this.baselineCache && Object.keys(this.baselineCache).length > 0) {
      return true;
    }
    try {
      return !!localStorage.getItem(BASELINE_SNAPSHOT_KEY);
    } catch (e) {
      return false;
    }
  }

  public ensureBaseline(files: FileData[], ordensBancariasList?: OrdemBancariaItem[] | null) {
    if (
      !this.hasBaseline() &&
      ((files && files.length > 0) || (ordensBancariasList && ordensBancariasList.length > 0))
    ) {
      const records = this.extractAllCurrentRecords(files, ordensBancariasList);
      this.saveBaselineSnapshot(records);
    }
  }

  public forceUpdateBaseline(files: FileData[], ordensBancariasList?: OrdemBancariaItem[] | null) {
    try {
      if ((!files || files.length === 0) && (!ordensBancariasList || ordensBancariasList.length === 0)) {
        return;
      }
      const records = this.extractAllCurrentRecords(files, ordensBancariasList);
      this.saveBaselineSnapshot(records);
    } catch (e) {
      console.warn('Erro ao atualizar baseline silenciosamente:', e);
    }
  }

  private loadBaselineSnapshot(): Record<string, any> | null {
    if (this.baselineCache && Object.keys(this.baselineCache).length > 0) {
      return this.baselineCache;
    }
    try {
      const raw = localStorage.getItem(BASELINE_SNAPSHOT_KEY);
      if (!raw) return null;
      const parsed = JSON.parse(raw);
      if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) return null;
      const res: Record<string, any> = {};
      for (const [k, v] of Object.entries(parsed as Record<string, any>)) {
        if (!v || typeof v !== 'object') continue;
        res[k] = {
          situacao: v.s || v.situacao || '',
          ob: v.ob || '',
          isConclusivo: v.c !== undefined ? v.c : !!v.isConclusivo,
          isRejected: v.r !== undefined ? v.r : !!v.isRejected,
        };
      }
      this.baselineCache = res;
      return res;
    } catch (e) {
      return null;
    }
  }

  private saveBaselineSnapshot(records: Record<string, any>) {
    try {
      // Sem limite artificial de registros: armazena todas as chaves em memória + IndexedDB + espelho no localStorage
      const compact: Record<string, { s: string; ob?: string; c: boolean; r: boolean }> = {};
      const cache: Record<string, { situacao: string; ob: string; isConclusivo: boolean; isRejected: boolean }> = {};
      for (const [k, item] of Object.entries(records)) {
        const sit = item.situacao || '';
        const ob = item.ob || '';
        const isConclusivo = !!item.isConclusivo;
        const isRejected = !!item.isRejected;
        compact[k] = {
          s: sit,
          ob,
          c: isConclusivo,
          r: isRejected,
        };
        cache[k] = {
          situacao: sit,
          ob,
          isConclusivo,
          isRejected,
        };
      }
      this.baselineCache = cache;
      void saveKVToDB(BASELINE_SNAPSHOT_IDB_KEY, compact);
      try {
        localStorage.setItem(BASELINE_SNAPSHOT_KEY, JSON.stringify(compact));
      } catch {
        // Caso ultrapasse a cota do localStorage, o IndexedDB e a memória preservam a base completa
      }
    } catch (e) {
      // safe catch
    }
  }

  /**
   * Exporta o baseline compacto para persistência no estado compartilhado do Drive,
   * garantindo comparações idênticas entre aparelhos diferentes.
   */
  public exportBaselineSnapshot(): Record<string, { s: string; ob?: string; c: boolean; r: boolean }> | null {
    const snap = this.loadBaselineSnapshot();
    if (!snap || Object.keys(snap).length === 0) return null;
    const compact: Record<string, { s: string; ob?: string; c: boolean; r: boolean }> = {};
    for (const [k, v] of Object.entries(snap)) {
      if (!v || typeof v !== 'object') continue;
      compact[k] = {
        s: v.situacao || v.s || '',
        ...(v.ob ? { ob: v.ob } : {}),
        c: Boolean(v.isConclusivo ?? v.c),
        r: Boolean(v.isRejected ?? v.r),
      };
    }
    return compact;
  }

  /**
   * Restaura o baseline vindo do Drive para alinhar a referência de transições neste navegador.
   */
  public restoreBaselineSnapshot(raw: Record<string, any> | null | undefined) {
    if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return;
    const entries = Object.entries(raw);
    if (entries.length === 0) return;
    const parsed: Record<string, { situacao: string; ob: string; isConclusivo: boolean; isRejected: boolean }> = {};
    for (const [k, v] of entries) {
      if (!v || typeof v !== 'object') continue;
      parsed[k] = {
        situacao: v.s || v.situacao || '',
        ob: v.ob || '',
        isConclusivo: v.c !== undefined ? Boolean(v.c) : Boolean(v.isConclusivo),
        isRejected: v.r !== undefined ? Boolean(v.r) : Boolean(v.isRejected),
      };
    }
    if (Object.keys(parsed).length > 0) {
      this.saveBaselineSnapshot(parsed);
    }
  }

  /**
   * Extracts normalized records from current files and ordens bancarias
   */
  private extractAllCurrentRecords(
    files: FileData[],
    ordensBancariasList?: OrdemBancariaItem[] | null
  ): Record<
    string,
    {
      key: string;
      ob: string;
      pp: string;
      ne: string;
      cnpj: string;
      fornecedor: string;
      valor: number;
      situacao: string;
      isConclusivo: boolean;
      isRejected: boolean;
      fonteRecurso: string;
      isFonte600: boolean;
      stage?: string;
      etapaOrigem?: string;
      dataReferencia?: string;
      fileName?: string;
    }
  > {
    const records: Record<string, any> = {};
    const obFonteByOb = new Map<string, string>();
    const obFonteByPp = new Map<string, string>();

    // 1. Extract from Ordens Bancárias (itens marcados como isFonteProviderOnly apenas fornecem Fonte, sem gerar/sobrescrever status)
    if (ordensBancariasList && ordensBancariasList.length > 0) {
      ordensBancariasList.forEach((obItem) => {
        const obNum = isValidOBString(obItem.ob) ? obItem.ob.trim().toUpperCase() : '';
        const ppNum = cleanDocStr(obItem.pp);
        const fonteClean = (obItem.fonteRecurso || '').trim();
        if (fonteClean && fonteClean !== 'OUTRAS' && !fonteClean.toLowerCase().includes('não identificada')) {
          if (obNum) obFonteByOb.set(cleanDocStr(obNum), fonteClean);
          if (ppNum) obFonteByPp.set(ppNum, fonteClean);
        }

        if (obItem.isFonteProviderOnly) {
          return;
        }

        const sitStr = (obItem.situacao || '').trim().toUpperCase();
        if (!sitStr) {
          return;
        }

        const cnpjNum = (obItem.favorecidoCnpj || '').replace(/\D/g, '');
        let valNum = typeof obItem.valor === 'number' ? obItem.valor : 0;
        if (
          isFonteString(valNum) ||
          valNum === 600 ||
          valNum === 500 ||
          valNum === 1500 ||
          valNum === 1600 ||
          valNum === 0.6 ||
          valNum === 0.5
        ) {
          valNum = 0;
        }
        const isRejected = isSituacaoRejeitada(sitStr);
        const isConclusivo = isSituacaoConclusivaPagamento(sitStr) || isSituacaoConfirmadaBanco(sitStr).isMatch;

        const fonteRecurso = fonteClean || 'OUTRAS';
        const isFonte600 = isFonte600OuDerivada(fonteRecurso);

        const key = ppNum
          ? `PP_${ppNum}`
          : obNum
          ? `OB_${obNum}`
          : cnpjNum
          ? `CNPJ_${cnpjNum}_${Math.round(valNum)}`
          : `FORN_${cleanDocStr(obItem.favorecidoName)}_${Math.round(valNum)}`;

        const itemRecord = {
          key,
          ob: obNum,
          pp: ppNum,
          ne: '',
          cnpj: obItem.favorecidoCnpj || '',
          fornecedor: obItem.favorecidoName || '',
          valor: valNum,
          situacao: sitStr,
          isConclusivo,
          isRejected,
          fonteRecurso,
          isFonte600,
          stage: 'pagamentos_emitidos',
          dataReferencia: obItem.dataReferencia,
          fileName: 'Listar Ordem Bancária',
        };

        const existingObRec = records[key];
        if (existingObRec) {
          const existingIsTerminal = existingObRec.isConclusivo || existingObRec.isRejected;
          const incomingIsTerminal = isConclusivo || isRejected;
          const incomingIsOpen =
            isSituacaoAOOuVazia(sitStr) || (!incomingIsTerminal && isSituacaoNaoPaga(sitStr));
          if (existingIsTerminal && incomingIsOpen) {
            return;
          }
          if (!incomingIsTerminal && existingIsTerminal) {
            return;
          }
        }
        records[key] = itemRecord;
      });
    }

    const findFonteInObj = (r: Record<string, any>): string => {
      const vals: any[] = [];
      for (const k in r) {
        const v = r[k];
        if (v !== null && v !== undefined && v !== '') vals.push(v);
      }
      return vals.length > 0 ? findFonteRecursoInRow(vals) : '';
    };

    // Pré-indexa Fontes das planilhas stage === 'ordem_bancaria' sem alterar situações oficiais
    files.forEach((file) => {
      if (file.stage !== 'ordem_bancaria') return;
      const numCol = file.detectedNumeroCol || file.detectedPpCol;
      const obCol = file.detectedObCol;
      const fonteCol = file.detectedFonteCol || file.headers?.find((k) => isFonteHeader(k));
      (file.rows || []).forEach((row) => {
        let rawFonte = fonteCol ? String(row[fonteCol] || '').trim() : '';
        if (!rawFonte || rawFonte === '-' || rawFonte === '0') {
          rawFonte = findFonteInObj(row);
        }
        if (!rawFonte || rawFonte === 'OUTRAS') return;
        const obKey = obCol ? cleanDocStr(row[obCol]) : '';
        const ppKey = numCol ? cleanDocStr(row[numCol]) : '';
        if (obKey) obFonteByOb.set(obKey, rawFonte);
        if (ppKey) obFonteByPp.set(ppKey, rawFonte);
      });
    });

    // 2. Extract from Files (ignora ordem_bancaria, PPs.xlsx manual e relatórios antigos de Base de PPs)
    const { latestFile: authoritativeBasePps, olderFiles: olderBasePps } = selectAuthoritativeBasePps(files || []);
    const olderBaseIds = new Set(olderBasePps.map((f) => f.id));

    files.forEach((file) => {
      if (
        file.stage === 'ordem_bancaria' ||
        file.isIgnoredManualFile ||
        isManualPpsXlsx(file.fileName) ||
        olderBaseIds.has(file.id) ||
        (file.stage === 'base_pps' && authoritativeBasePps && file.id !== authoritativeBasePps.id) ||
        !file.rows ||
        file.rows.length === 0
      ) {
        return;
      }
      const sitCol = file.detectedSituacaoCol;
      const sitObCol = file.detectedSituacaoObCol;
      const numCol = file.detectedNumeroCol || file.detectedPpCol;
      const headers = (file.headers && file.headers.length > 0)
        ? file.headers
        : Object.keys(file.rows[0] || {});
      const fonteCol = file.detectedFonteCol || headers.find((k) => isFonteHeader(k));
      let valCol = file.detectedValorCol;
      if (valCol && (isFonteHeader(valCol) || valCol === fonteCol)) {
        valCol = '';
      }
      if (!valCol) {
        valCol = headers.find((k) => {
          if (isFonteHeader(k) || k === fonteCol) return false;
          const lk = k.toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '');
          return (
            lk.includes('valor liquidado') ||
            lk.includes('valor da liquidacao') ||
            lk.includes('valor pago') ||
            lk.includes('valor doc') ||
            lk.includes('valor') ||
            lk.includes('vlr')
          );
        });
      }
      const favCol = file.detectedFavorecidoCol;
      const obCol = file.detectedObCol;
      const neCol = file.detectedNotaEmpenhoCol;

      // Pre-compute fallback keys once per file
      const sitFallbackCols: string[] = [];
      const obStatusFallbackCols: string[] = [];
      const obFallbackCols: string[] = [];
      const numFallbackCols: string[] = [];
      const neFallbackCols: string[] = [];
      const valFallbackCols: string[] = [];

      for (let hIdx = 0; hIdx < headers.length; hIdx++) {
        const k = headers[hIdx];
        const lk = k.toLowerCase();
        const normLk = lk.normalize('NFD').replace(/[\u0300-\u036f]/g, '');
        if (lk.includes('situa') || lk.includes('status') || lk === 'sigla' || lk === 'sit') {
          sitFallbackCols.push(k);
        }
        if (normLk.includes('ob') || normLk.includes('pagamento') || normLk.includes('status') || normLk.includes('situac')) {
          obStatusFallbackCols.push(k);
        }
        if (normLk.includes('ob') || normLk.includes('ordem bancaria')) {
          obFallbackCols.push(k);
        }
        if (lk.includes('documento') || lk.includes('número') || lk.includes('numero') || lk.includes('pp') || lk.includes('processo') || lk.includes('nl')) {
          numFallbackCols.push(k);
        }
        if (lk.includes('empenho') || lk.includes('ne')) {
          neFallbackCols.push(k);
        }
        if (!isFonteHeader(k) && k !== fonteCol && k !== valCol && (normLk.includes('valor') || normLk.includes('liquid') || normLk.includes('pago') || normLk.includes('total'))) {
          valFallbackCols.push(k);
        }
      }

      file.rows.forEach((row) => {
        let rawSit = '';
        if (sitObCol && row[sitObCol] !== undefined && row[sitObCol] !== null && String(row[sitObCol]).trim() !== '') {
          rawSit = String(row[sitObCol]).trim().toUpperCase();
        }
        if (!rawSit && sitCol && row[sitCol] !== undefined && row[sitCol] !== null) {
          rawSit = String(row[sitCol]).trim().toUpperCase();
        }
        if (!rawSit && sitFallbackCols.length > 0) {
          for (let i = 0; i < sitFallbackCols.length; i++) {
            const v = row[sitFallbackCols[i]];
            if (v) {
              rawSit = String(v).trim().toUpperCase();
              if (rawSit) break;
            }
          }
        }

        // Check if any cell in pre-filtered columns explicitly indicates OB status (CONFIRMADA, CB, PPCB, RJ, etc.)
        if ((!rawSit || isSituacaoAOOuVazia(rawSit)) && obStatusFallbackCols.length > 0) {
          for (let i = 0; i < obStatusFallbackCols.length; i++) {
            const v = row[obStatusFallbackCols[i]];
            if (!v) continue;
            const vStr = String(v).trim().toUpperCase();
            if (isSituacaoConfirmadaBanco(vStr).isMatch || isSituacaoRejeitadaBanco(vStr).isMatch) {
              rawSit = vStr;
              break;
            }
          }
        }

        let rawOB = obCol ? String(row[obCol] || '').trim() : '';
        if (!isValidOBString(rawOB) && obFallbackCols.length > 0) {
          for (let i = 0; i < obFallbackCols.length; i++) {
            const v = row[obFallbackCols[i]];
            if (!v) continue;
            const valStr = String(v).trim();
            if (isValidOBString(valStr)) {
              rawOB = valStr;
              break;
            }
          }
        }

        let rawNum = numCol ? String(row[numCol] || '').trim() : '';
        if (!rawNum && numFallbackCols.length > 0) {
          for (let i = 0; i < numFallbackCols.length; i++) {
            const v = row[numFallbackCols[i]];
            if (!v) continue;
            const valStr = String(v).trim();
            if (valStr && valStr !== '-' && valStr !== '0') {
              rawNum = valStr;
              break;
            }
          }
        }

        let rawNE = neCol ? String(row[neCol] || '').trim() : '';
        if (!rawNE && neFallbackCols.length > 0) {
          for (let i = 0; i < neFallbackCols.length; i++) {
            const v = row[neFallbackCols[i]];
            if (!v) continue;
            const valStr = String(v).trim();
            if (valStr && valStr !== '-' && valStr !== '0') {
              rawNE = valStr;
              break;
            }
          }
        }

        // Fonte extraction
        let rawFonte = fonteCol ? String(row[fonteCol] || '').trim() : '';
        if (!rawFonte || rawFonte === '-' || rawFonte === '0') {
          rawFonte = findFonteInObj(row);
        }

        const isFonte600 = isFonte600OuDerivada(rawFonte);

        let rawVal = valCol ? row[valCol] : 0;
        if (
          isFonteString(rawVal) ||
          rawVal === rawFonte ||
          (typeof rawVal === 'number' && (rawVal === 600 || rawVal === 500 || rawVal === 1500 || rawVal === 1600 || rawVal === 0.6 || rawVal === 0.5))
        ) {
          rawVal = 0;
        }
        let val = typeof rawVal === 'number' ? rawVal : parseCurrencyValue(rawVal);
        if (
          val >= 1e11 ||
          isFonteString(val) ||
          val === 600 ||
          val === 500 ||
          val === 1500 ||
          val === 1600 ||
          val === 0.6 ||
          val === 0.5
        ) {
          val = 0;
        }

        // If val is 0, find genuine monetary value from pre-filtered columns
        if (val <= 0 && valFallbackCols.length > 0) {
          for (let i = 0; i < valFallbackCols.length; i++) {
            const v = row[valFallbackCols[i]];
            if (!v || isFonteString(v)) continue;
            const pv = parseCurrencyValue(v);
            if (pv > 0 && pv < 1e11 && pv !== 600 && pv !== 500 && pv !== 1500 && pv !== 1600 && pv !== 0.6 && pv !== 0.5) {
              val = pv;
              break;
            }
          }
        }

        const rawFav = favCol ? row[favCol] : '';
        const { name: favName, cnpj: favCnpj } = parseFavorecidoField(rawFav);
        const cnpjNum = (favCnpj || '').replace(/\D/g, '');
        const obNum = isValidOBString(rawOB) ? rawOB.trim().toUpperCase() : '';
        const ppNum = cleanDocStr(rawNum);
        const neNum = cleanDocStr(rawNE);

        // Enriquecimento opcional de Fonte via OBs quando o arquivo oficial não traz coluna Fonte
        const enrichedFonte =
          (rawFonte && rawFonte !== 'OUTRAS' ? rawFonte : '') ||
          (ppNum ? obFonteByPp.get(ppNum) : '') ||
          (obNum ? obFonteByOb.get(cleanDocStr(obNum)) : '') ||
          '';
        if (enrichedFonte) {
          rawFonte = enrichedFonte;
        }
        const resolvedIsFonte600 = isFonte600OuDerivada(rawFonte);

        const isRejected = isSituacaoRejeitada(rawSit) || isSituacaoRejeitadaBanco(rawSit).isMatch;
        const isConclusivo = isSituacaoConclusivaPagamento(rawSit) || isSituacaoConfirmadaBanco(rawSit).isMatch;

        const rowDateInfo = extractRowDate(row);

        const key = ppNum
          ? `PP_${ppNum}`
          : obNum
          ? `OB_${obNum}`
          : neNum
          ? `NE_${neNum}`
          : cnpjNum
          ? `CNPJ_${cnpjNum}_${Math.round(val)}`
          : `FORN_${cleanDocStr(favName)}_${Math.round(val)}`;

        const fileRecord = {
          key,
          ob: obNum,
          pp: ppNum,
          ne: neNum,
          cnpj: favCnpj,
          fornecedor: favName,
          valor: val,
          situacao: rawSit,
          isConclusivo,
          isRejected,
          fonteRecurso: rawFonte || 'OUTRAS',
          isFonte600: resolvedIsFonte600,
          stage: file.stage,
          dataReferencia: rowDateInfo?.dateStr,
          fileName: file.fileName,
        };

        const mergeRecord = (existing?: any) => {
          if (!existing) return fileRecord;
          // Never overwrite real expense value with 0 or a fonte code
          const trueVal = val > 0 ? val : (existing.valor > 0 ? existing.valor : 0);
          const trueOb = obNum || existing.ob || '';
          const truePP = ppNum || existing.pp || '';
          const trueNE = neNum || existing.ne || '';
          const trueFav = favName || existing.fornecedor || '';
          const trueCnpj = favCnpj || existing.cnpj || '';
          const trueFonte = (rawFonte && rawFonte !== 'OUTRAS') ? rawFonte : (existing.fonteRecurso || 'OUTRAS');
          const trueIsF600 = resolvedIsFonte600 || existing.isFonte600;

          const existingIsTerminal = existing.isConclusivo || existing.isRejected;
          const incomingIsTerminal = isConclusivo || isRejected;
          const incomingIsOpen =
            isSituacaoAOOuVazia(rawSit) || (!incomingIsTerminal && isSituacaoNaoPaga(rawSit));

          // Jamais permite que uma situação pendente/aberta (AO, AP, vazia) sobrescreva uma situação
          // terminal (Cancelada/Rejeitada C/RJ/PPRJ ou Confirmada/Paga PPCB/CB/PAGO)
          const isBetterSit =
            !(existingIsTerminal && incomingIsOpen) &&
            ((isSituacaoAOOuVazia(existing.situacao) && !isSituacaoAOOuVazia(rawSit)) ||
              (incomingIsTerminal && !existingIsTerminal) ||
              (!existingIsTerminal &&
                Boolean(rawSit && rawSit !== existing.situacao && !isSituacaoAOOuVazia(rawSit))));

          return {
            ...existing,
            ...fileRecord,
            valor: trueVal,
            ob: trueOb,
            pp: truePP,
            ne: trueNE,
            fornecedor: trueFav,
            cnpj: trueCnpj,
            fonteRecurso: trueFonte,
            isFonte600: trueIsF600,
            situacao: isBetterSit ? rawSit : (existing.situacao || rawSit),
            isConclusivo: existing.isConclusivo || isConclusivo,
            isRejected: existing.isRejected || isRejected,
          };
        };

        records[key] = mergeRecord(records[key]);
      });
    });

    return records;
  }

  /**
   * Analisa transições reais entre a última importação e a nova importação,
   * sem jamais alterar notificações já exibidas nem sobrescrever suas datas.
   */
  public syncConfirmations(
    files: FileData[],
    ordensBancariasList?: OrdemBancariaItem[] | null
  ): number {
    this.analyzeFileTransitions(files, ordensBancariasList);
    return this.alertsHistory.filter((a) => a.tipo === 'sucesso').length;
  }

  /**
   * Monitora TODAS as mudanças reais de situação ocorridas entre a última importação (baseline)
   * e a nova importação, sem limite de quantidade de alertas e sem descarte por data antiga do documento:
   * 1. Alerta verde (Sucesso): transição para Confirmada no Banco (PPCB, CB, CM, PAGO).
   * 2. Alerta vermelho (Crítico): transição para Rejeitada / Cancelada (PPRJ, RJ, C).
   * 3. Alerta azul (Info): qualquer outra mudança de situação (ex: AO → EN, AO → LI, AP → AO, etc.).
   */
  public analyzeFileTransitions(
    files: FileData[],
    ordensBancariasList?: OrdemBancariaItem[] | null
  ) {
    if ((!files || files.length === 0) && (!ordensBancariasList || ordensBancariasList.length === 0)) {
      return;
    }

    const currentRecords = this.extractAllCurrentRecords(files, ordensBancariasList);
    const previousSnapshot = this.loadBaselineSnapshot();

    // Se ainda não existia um snapshot prévio gravado, salva o estado atual como ponto de partida
    // e não dispara notificações retroativas no primeiro carregamento
    if (!previousSnapshot) {
      this.saveBaselineSnapshot(currentRecords);
      return;
    }

    const toastsToBatch: Array<
      Omit<ToastAlert, 'id' | 'dataHora' | 'resolvido'> & {
        id?: string;
        dataHora?: Date;
        resolvido?: boolean;
        showPopup?: boolean;
      }
    > = [];
    const batchNotifiedKeys = new Set<string>();
    const batchTimestamp = new Date();
    let countUpdates = 0;

    // Ordenar as chaves para que os registros com data mais recente apareçam primeiro
    const currentKeys = Object.keys(currentRecords);
    currentKeys.sort((kA, kB) => {
      const rA = currentRecords[kA];
      const rB = currentRecords[kB];
      const isoA = rA?.dataReferencia ? parseDateToMonthInfo(rA.dataReferencia).dateIso || '' : '';
      const isoB = rB?.dataReferencia ? parseDateToMonthInfo(rB.dataReferencia).dateIso || '' : '';
      if (isoA && isoB) {
        return isoB.localeCompare(isoA); // Data mais recente primeiro
      }
      if (isoB) return 1;
      if (isoA) return -1;
      return 0;
    });

    // Pré-indexação O(1) das transições exatas já existentes no histórico (evita duplicidade sem bloquear novas mudanças reais)
    const existingTransitionKeys = new Set<string>(
      this.alertsHistory.map((h) => getAlertUniqueKey(h))
    );

    for (const key of currentKeys) {
      const curr = currentRecords[key];
      if (!curr || typeof curr !== 'object') continue;

      const currPP = cleanDocStr(curr.pp);
      const currOB = cleanDocStr(curr.ob);

      // É necessário ter ao menos identificação de OB ou PP para monitorar a mudança de situação
      if (!currOB && !currPP) continue;

      let prev = previousSnapshot[key];
      if (!prev && currPP) prev = previousSnapshot[`PP_${currPP}`];
      if (!prev && currOB) prev = previousSnapshot[`OB_${currOB}`];

      // Somente detecta mudanças reais em relação à importação anterior
      if (!prev) continue;

      const prevSituacao = (prev.situacao || '').trim().toUpperCase();
      const currSit = (curr.situacao || '').trim().toUpperCase();
      if (!currSit) continue;

      const confInfo = isSituacaoConfirmadaBanco(currSit);
      const rejInfo = isSituacaoRejeitadaBanco(currSit);
      const prevConf = isSituacaoConfirmadaBanco(prevSituacao);
      const prevRej = isSituacaoRejeitadaBanco(prevSituacao);

      // Se já estava confirmada no banco antes e continua confirmada (ex: CB -> PPCB), não alertar novamente
      if (prevConf.isMatch && confInfo.isMatch) continue;
      if (prevRej.isMatch && rejInfo.isMatch) continue;

      // Exige mudança real da situação entre a importação anterior e a nova importação
      if (prevSituacao === currSit) continue;

      // Bloqueio de regressão impossível no SIGEF:
      // Uma OB/PP já Cancelada/Rejeitada (C, RJ, PPRJ) ou já Confirmada/Paga (PPCB, CB, CM, PAGO)
      // jamais pode voltar para situação pendente/aberta (AO, AP, LI, PENDENTE, etc.)
      const prevIsTerminal = prevRej.isMatch || isSituacaoRejeitada(prevSituacao) || prevConf.isMatch;
      const currIsOpenOrPending =
        isSituacaoAOOuVazia(currSit) ||
        (!confInfo.isMatch && !rejInfo.isMatch && !isSituacaoRejeitada(currSit) && isSituacaoNaoPaga(currSit));
      if (prevIsTerminal && currIsOpenOrPending) {
        // Preserva o status terminal no snapshot para não rebaixar o baseline para AO em importações futuras
        currentRecords[key] = {
          ...curr,
          situacao: prev.situacao,
          isConclusivo: Boolean(prevConf.isMatch || prev.isConclusivo),
          isRejected: Boolean(prevRej.isMatch || isSituacaoRejeitada(prevSituacao) || prev.isRejected),
        };
        continue;
      }

      const situacaoNova = confInfo.isMatch
        ? currSit || confInfo.normalized
        : rejInfo.isMatch
        ? currSit || rejInfo.normalized
        : currSit;
      const situacaoNovaNorm = situacaoNova.trim().toUpperCase();
      const sitAnteriorLabel = prevSituacao || 'AO';

      const candidateKey = getAlertUniqueKey({
        pp: curr.pp,
        ob: curr.ob,
        ne: curr.ne,
        cnpj: curr.cnpj,
        fornecedor: curr.fornecedor,
        situacaoAnterior: sitAnteriorLabel,
        situacaoNova,
        valor: curr.valor,
      });
      if (existingTransitionKeys.has(candidateKey)) continue;

      const batchGroup = confInfo.isMatch ? 'CONF_BANCO' : rejInfo.isMatch ? 'REJ_BANCO' : situacaoNovaNorm;
      const bKeyOB = currOB ? `${currOB}__${sitAnteriorLabel}__${batchGroup}` : '';
      const bKeyPP = currPP ? `${currPP}__${sitAnteriorLabel}__${batchGroup}` : '';

      if ((bKeyOB && batchNotifiedKeys.has(bKeyOB)) || (bKeyPP && batchNotifiedKeys.has(bKeyPP))) continue;
      if (bKeyOB) batchNotifiedKeys.add(bKeyOB);
      if (bKeyPP) batchNotifiedKeys.add(bKeyPP);

      const docDesc = curr.ob && curr.pp ? `OB ${curr.ob} (PP ${curr.pp})` : curr.ob ? `OB ${curr.ob}` : `PP ${curr.pp}`;
      const isValidExpenseVal =
        typeof curr.valor === 'number' &&
        curr.valor > 0 &&
        curr.valor < 1e11 &&
        !isFonteString(curr.valor) &&
        ![600, 500, 1500, 1600, 0.6, 0.5].includes(curr.valor);

      const valorFormatado = isValidExpenseVal ? ` (${formatBRL(curr.valor)})` : '';
      const finalValor = isValidExpenseVal ? curr.valor : 0;
      const alertId = `toast_${batchTimestamp.getTime()}_${countUpdates}_${Math.random().toString(36).substr(2, 6)}`;

      if (confInfo.isMatch) {
        toastsToBatch.push({
          id: alertId,
          tipo: 'sucesso' as const,
          titulo: 'Pagamento Confirmado no Banco',
          mensagem: `${docDesc} de ${curr.fornecedor || 'Credor'}${valorFormatado} mudou de ${sitAnteriorLabel} para ${situacaoNova}.`,
          fornecedor: curr.fornecedor,
          cnpj: curr.cnpj,
          ob: curr.ob,
          pp: curr.pp,
          ne: curr.ne,
          valor: finalValor,
          fonteRecurso: curr.fonteRecurso,
          isFonte600: curr.isFonte600,
          etapaOrigem: curr.etapaOrigem,
          situacaoAnterior: sitAnteriorLabel,
          situacaoNova,
          dataReferencia: curr.dataReferencia,
          dataHora: batchTimestamp,
          showPopup: countUpdates < 5,
        });
        countUpdates++;
        continue;
      }

      if (rejInfo.isMatch) {
        toastsToBatch.push({
          id: alertId,
          tipo: 'critico' as const,
          titulo: 'Pagamento Rejeitado / Cancelado',
          mensagem: `Atenção: ${docDesc} de ${curr.fornecedor || 'Credor'}${valorFormatado} mudou de ${sitAnteriorLabel} para ${situacaoNova}.`,
          fornecedor: curr.fornecedor,
          cnpj: curr.cnpj,
          ob: curr.ob,
          pp: curr.pp,
          ne: curr.ne,
          valor: finalValor,
          fonteRecurso: curr.fonteRecurso,
          isFonte600: curr.isFonte600,
          etapaOrigem: curr.etapaOrigem,
          situacaoAnterior: sitAnteriorLabel,
          situacaoNova,
          dataReferencia: curr.dataReferencia,
          dataHora: batchTimestamp,
          showPopup: countUpdates < 5,
        });
        countUpdates++;
        continue;
      }

      // Qualquer outra alteração de situação (AO -> LI, EI, LD, EN, II, SD, SI, PPNC, AP -> AO, REPP, RENE, etc.)
      toastsToBatch.push({
        id: alertId,
        tipo: 'info' as const,
        titulo: 'Alteração de Situação da PP / OB',
        mensagem: `${docDesc} de ${curr.fornecedor || 'Credor'}${valorFormatado} mudou de situação: ${sitAnteriorLabel} → ${situacaoNova}.`,
        fornecedor: curr.fornecedor,
        cnpj: curr.cnpj,
        ob: curr.ob,
        pp: curr.pp,
        ne: curr.ne,
        valor: finalValor,
        fonteRecurso: curr.fonteRecurso,
        isFonte600: curr.isFonte600,
        etapaOrigem: curr.etapaOrigem,
        situacaoAnterior: sitAnteriorLabel,
        situacaoNova,
        dataReferencia: curr.dataReferencia,
        dataHora: batchTimestamp,
        showPopup: countUpdates < 5,
      });
      countUpdates++;
    }

    if (toastsToBatch.length > 0) {
      this.batchAddToasts(toastsToBatch);
    }

    // Salva o snapshot atual para a próxima verificação
    this.saveBaselineSnapshot(currentRecords);
    this.notify();
  }
}

export const toastAlertService = new ToastAlertManager();
