import React, { useState, useEffect, useRef, useCallback, useMemo, startTransition, Suspense } from 'react';
import { FileSpreadsheet, ArrowRight } from 'lucide-react';
import { FileData, DashboardMetrics, StageKey, ColumnMappingConfig, ConsolidatedSupplier } from './types';
import { autoCategorizeSuppliersFromFiles } from './utils/categoryService';
import {
  parseExcelFile,
  parseWorkbookIntoFileDatas,
  processUploadedFiles,
  generateSampleFiles,
  detectStageFromFileName,
  hydrateDetectedColumnsOnFiles,
} from './utils/excelParser';
import { downloadStandaloneHtmlFile } from './utils/standaloneExporter';
import { loadAppState, saveAppState, clearAppState } from './utils/storageService';

import { Sidebar } from './components/Sidebar';
import { Header } from './components/Header';
import { KpiCards } from './components/KpiCards';
import { DetailedConsolidationTable } from './components/DetailedConsolidationTable';
import { NlAgingCollapsibleCard } from './components/NlAgingCollapsibleCard';
import { ColumnMappingModal } from './components/ColumnMappingModal';
import { ErrorBoundary } from './components/ErrorBoundary';
import { ToastAlertContainer } from './components/ToastAlertContainer';
import { EmptyState, PageSkeleton, UiButton } from './components/common/ui';
import type { ExtratoObsFilterParam } from './components/ModalHistoricoNotificacoes';
import { lazyWithRetry } from './utils/lazyWithRetry';

const ImportacoesView = lazyWithRetry(
  () => import('./components/views/ImportacoesView').then((m) => ({ default: m.ImportacoesView })),
  'ImportacoesView'
);
const CategoriasView = lazyWithRetry(
  () => import('./components/views/CategoriasView').then((m) => ({ default: m.CategoriasView })),
  'CategoriasView'
);
const RecorrenciaView = lazyWithRetry(
  () => import('./components/views/RecorrenciaView').then((m) => ({ default: m.RecorrenciaView })),
  'RecorrenciaView'
);
const FornecedoresMesView = lazyWithRetry(
  () => import('./components/views/FornecedoresMesView').then((m) => ({ default: m.FornecedoresMesView })),
  'FornecedoresMesView'
);
const PagamentosPorFonteView = lazyWithRetry(
  () => import('./components/views/PagamentosPorFonteView').then((m) => ({ default: m.PagamentosPorFonteView })),
  'PagamentosPorFonteView'
);
const ConsultaObsView = lazyWithRetry(
  () => import('./components/views/ConsultaObsView').then((m) => ({ default: m.ConsultaObsView })),
  'ConsultaObsView'
);
import type { ConsultaObsInitialFilter } from './components/views/ConsultaObsView';
const PublicacaoView = lazyWithRetry(
  () => import('./components/views/PublicacaoView').then((m) => ({ default: m.PublicacaoView })),
  'PublicacaoView'
);
const ParaPublicarView = lazyWithRetry(
  () => import('./components/views/ParaPublicarView').then((m) => ({ default: m.ParaPublicarView })),
  'ParaPublicarView'
);
const HistoricoMetasView = lazyWithRetry(
  () => import('./components/views/HistoricoMetasView').then((m) => ({ default: m.HistoricoMetasView })),
  'HistoricoMetasView'
);
const ExtratoAuditoriaEmpresaModal = lazyWithRetry(
  () => import('./components/ExtratoAuditoriaEmpresaModal').then((m) => ({ default: m.ExtratoAuditoriaEmpresaModal })),
  'ExtratoAuditoriaEmpresaModal'
);
const ModalVerificacaoNotificacao = lazyWithRetry(
  () => import('./components/ModalVerificacaoNotificacao').then((m) => ({ default: m.ModalVerificacaoNotificacao })),
  'ModalVerificacaoNotificacao'
);
const ModalHistoricoNotificacoes = lazyWithRetry(
  () => import('./components/ModalHistoricoNotificacoes').then((m) => ({ default: m.ModalHistoricoNotificacoes })),
  'ModalHistoricoNotificacoes'
);
import { toastAlertService } from './utils/toastAlertService';
import { ToastAlert } from './types';
import {
  OrdemBancariaItem,
  enrichSuppliersWithOrdensBancarias,
  saveOrdensBancariasToStorage,
  loadOrdensBancariasFromStorage,
  loadOrdensBancariasAsync,
  isObFileName,
  extractOrdensBancariasFromFileData,
  isValidFonteRecursoCode,
} from './utils/ordemBancariaParser';
import {
  invalidateObPpStatusCache,
  PagamentosPorFonteSituacaoFiltro,
} from './utils/obPpStatus';
import { googleDriveService, GoogleDriveState } from './utils/googleDriveService';
import {
  cloudSyncService,
  CloudSyncState,
  filterCleanFiles,
  isMetricsCorruptedWithTildeTokens,
  isDatasetCorruptedWithTildeTokens,
} from './utils/cloudSyncService';
import { indexAppKnowledge } from './utils/appKnowledgeDirectory';
import { paraPublicarService } from './utils/paraPublicarService';
import {
  filterOutIgnoredFiles,
  ignoreImport,
  IGNORED_IMPORTS_CHANGED_EVENT,
  isImportIgnored,
} from './utils/ignoredImportsService';
import {
  authService,
  getCurrentSession,
  AuthSession,
  LAST_ACTIVITY_STORAGE_KEY,
} from './utils/authService';
import { LoginScreen } from './components/LoginScreen';
import { AppLoadingScreen } from './components/AppLoadingScreen';
import {
  backgroundDelay,
  scheduleBackgroundTimeout,
  scheduleBackgroundInterval,
  withActiveProcessingLock,
} from './utils/backgroundScheduler';
import {
  computePendencias,
  PENDENCIAS_STATE_CHANGED_EVENT,
  summarizeHeaderAlertBadge,
} from './utils/pendenciasService';
import { subscribeToCategories } from './utils/categoryService';
import {
  buildAutoBestNameDictionary,
  setRuntimeAutoBestNameDict,
} from './utils/supplierAliasService';
import { getMetasStore } from './utils/metasMensaisService';
import {
  clearObDetalheStore,
  detectDetalheObSigefFile,
  formatMonthKeyShort,
  importObDetalheFile,
  loadObDetalheStoreAsync,
} from './utils/obDetalheSigefService';

const initialMetrics: DashboardMetrics = {
  grandTotalValue: 0,
  grandTotalCount: 0,
  totalPpProntas: 0,
  totalLiqObedece: 0,
  totalLiqNaoObedece: 0,
  totalOutros: 0,
  consolidatedSuppliers: [],
  isProcessed: false,
};

export function App() {
  const [activeTab, setActiveTab] = useState('painel');
  const [isSidebarOpen, setIsSidebarOpen] = useState(false);
  const [lastProcessedAt, setLastProcessedAt] = useState<Date | null>(null);

  const [session, setSession] = useState<AuthSession | null>(() => getCurrentSession());
  const [isAuthReady, setIsAuthReady] = useState<boolean>(() => authService.isAuthReady());
  const sessionRef = useRef<AuthSession | null>(session);
  useEffect(() => {
    sessionRef.current = session;
  }, [session]);

  useEffect(() => {
    return authService.subscribeAuthSession((nextSession, ready) => {
      setSession(nextSession);
      setIsAuthReady(ready);
    });
  }, []);

  const handleLogout = useCallback(() => {
    setSession(null);
    void authService.logout();
  }, []);

  // Timer oculto de 4 horas para logout automático (admin e consulta)
  useEffect(() => {
    if (!session) return;

    let lastTouchTs = Date.now();
    const TOUCH_THROTTLE_MS = 30 * 1000;

    const verifySessionExpiration = () => {
      const current = authService.getCurrentSession();
      if (!current || authService.isSessionExpired(current)) {
        handleLogout();
        return true;
      }
      return false;
    };

    const handleUserActivity = () => {
      // Verifica antes se o computador ficou suspenso ou inativo além de 4 horas
      if (verifySessionExpiration()) return;
      const now = Date.now();
      if (now - lastTouchTs < TOUCH_THROTTLE_MS) return;
      lastTouchTs = now;
      if (!authService.touchSessionActivity()) {
        handleLogout();
      }
    };

    const handleVisibility = () => {
      if (document.visibilityState === 'visible') {
        verifySessionExpiration();
      }
    };

    const handleWindowFocus = () => {
      verifySessionExpiration();
    };

    const handleStorageChange = (e: StorageEvent) => {
      if (e.key === LAST_ACTIVITY_STORAGE_KEY && !e.newValue) {
        handleLogout();
      }
    };

    // Verifica validade da sessão antes de registrar atividade inicial
    if (verifySessionExpiration()) return;
    authService.touchSessionActivity();

    const activityEvents: (keyof WindowEventMap)[] = [
      'mousemove',
      'mousedown',
      'keydown',
      'scroll',
      'touchstart',
      'click',
    ];
    activityEvents.forEach((evt) => {
      window.addEventListener(evt, handleUserActivity, { passive: true });
    });
    document.addEventListener('visibilitychange', handleVisibility);
    window.addEventListener('focus', handleWindowFocus);
    window.addEventListener('storage', handleStorageChange);

    const cancelInterval = scheduleBackgroundInterval(() => {
      verifySessionExpiration();
    }, 15000);

    return () => {
      activityEvents.forEach((evt) => {
        window.removeEventListener(evt, handleUserActivity);
      });
      document.removeEventListener('visibilitychange', handleVisibility);
      window.removeEventListener('focus', handleWindowFocus);
      window.removeEventListener('storage', handleStorageChange);
      cancelInterval();
    };
  }, [session, handleLogout]);

  // Viewer cannot stay on importacoes tab: redirect to painel
  useEffect(() => {
    if (session?.role === 'viewer' && activeTab === 'importacoes') {
      setActiveTab('painel');
    }
  }, [session?.role, activeTab]);

  const handleTabChange = useCallback((newTab: string) => {
    if (session?.role === 'viewer' && newTab === 'importacoes') {
      return;
    }
    startTransition(() => {
      setActiveTab(newTab);
    });
  }, [session?.role]);

  // Filtro de navegação para "Consulta de OBs" (passado via estado React sem alterar a URL)
  const [consultaObsFilter, setConsultaObsFilter] = useState<ConsultaObsInitialFilter | null>(null);

  const handleOpenConsultaObs = useCallback(
    (filter: ConsultaObsInitialFilter) => {
      setConsultaObsFilter(filter);
      setAuditedSupplier(null);
      handleTabChange('consulta_obs');
    },
    [handleTabChange]
  );

  // Array of loaded files
  const [files, setFiles] = useState<FileData[]>([]);

  // Consolidated dashboard metrics
  const [metrics, setMetrics] = useState<DashboardMetrics>(initialMetrics);

  const [isProcessing, setIsProcessing] = useState(false);
  const [processingProgress, setProcessingProgress] = useState<number>(0);
  const [processingMessage, setProcessingMessage] = useState<string>('Processando dados...');
  const [activeMappingFileId, setActiveMappingFileId] = useState<string | null>(null);
  const [isStorageLoaded, setIsStorageLoaded] = useState(false);
  const [isInitialBootLoading, setIsInitialBootLoading] = useState(true);
  const [bootLoadingMessage, setBootLoadingMessage] = useState<string>('Carregando base de dados financeira...');

  // State for Relatório "Listar Ordem Bancária" (Pagos / Detalhamento por Fonte e Mês)
  const [ordensBancariasList, setOrdensBancariasList] = useState<OrdemBancariaItem[] | null>(null);
  const [ordensBancariasFileName, setOrdensBancariasFileName] = useState<string>('');

  // Google Drive & Sheets Integration State
  const [driveState, setDriveState] = useState<GoogleDriveState>(googleDriveService.getState());
  const [isDriveSyncing, setIsDriveSyncing] = useState(false);

  // Cloud Multi-Device Synchronization State (Tablet & PC)
  const [cloudSyncState, setCloudSyncState] = useState<CloudSyncState>(cloudSyncService.getState());



  // Helper to re-enrich metrics whenever files or OB list changes
  const applyEnrichment = useCallback(
    (
      baseMetrics: DashboardMetrics,
      obList: OrdemBancariaItem[] | null,
      currentFiles?: FileData[]
    ): DashboardMetrics => {
      if (!baseMetrics || !baseMetrics.consolidatedSuppliers || baseMetrics.consolidatedSuppliers.length === 0) {
        return baseMetrics;
      }
      if (!obList || obList.length === 0) {
        return baseMetrics;
      }
      enrichSuppliersWithOrdensBancarias(
        baseMetrics.consolidatedSuppliers,
        obList,
        currentFiles ?? filesRef.current
      );
      return { ...baseMetrics };
    },
    []
  );

  // Ref to always access latest ordensBancariasList and fileName inside async handlers
  const ordensBancariasListRef = useRef<OrdemBancariaItem[] | null>(ordensBancariasList);
  useEffect(() => {
    ordensBancariasListRef.current = ordensBancariasList;
  }, [ordensBancariasList]);

  const ordensBancariasFileNameRef = useRef<string>(ordensBancariasFileName);
  useEffect(() => {
    ordensBancariasFileNameRef.current = ordensBancariasFileName;
  }, [ordensBancariasFileName]);

  // Update ordens bancarias handler
  const handleUpdateOrdensBancariasList = (list: OrdemBancariaItem[] | null, fileName?: string) => {
    // Proteção: nunca sobrescrever um ordensBancariasList com fontes identificadas por uma lista 100% sem fontes válidas
    if (
      list !== null &&
      list.length > 0 &&
      ordensBancariasListRef.current &&
      ordensBancariasListRef.current.some((it) => isValidFonteRecursoCode(it.fonteRecurso)) &&
      !list.some((it) => isValidFonteRecursoCode(it.fonteRecurso))
    ) {
      return;
    }

    if (
      filesRef.current.length > 0 ||
      (ordensBancariasListRef.current && ordensBancariasListRef.current.length > 0)
    ) {
      toastAlertService.ensureBaseline(filesRef.current, ordensBancariasListRef.current);
    }

    invalidateObPpStatusCache();
    ordensBancariasListRef.current = list;
    setOrdensBancariasList(list);
    if (fileName !== undefined) {
      ordensBancariasFileNameRef.current = fileName;
      setOrdensBancariasFileName(fileName);
    }
    saveOrdensBancariasToStorage(list, fileName);

    // Immediately re-process/re-enrich current metrics (atualiza também alertas de PPNC > 15 dias)
    if (filesRef.current.length > 0) {
      const latestMetrics = applyEnrichment(
        processUploadedFiles(filesRef.current, list),
        list,
        filesRef.current
      );
      setMetrics(latestMetrics);
      if (queuedUploadsCountRef.current === 0 && !isBatchDriveSyncRef.current) {
        triggerAlertAnalysis(filesRef.current, list);
        if (sessionRef.current?.role === 'admin') {
          cloudSyncService
            .pushToCloud(filesRef.current, list, fileName ?? ordensBancariasFileNameRef.current, latestMetrics)
            .catch((e) => console.warn('Auto-save na nuvem pós-OB:', e));
        }
      }
    } else {
      setMetrics((prev) => {
        const cloned = { ...prev, consolidatedSuppliers: [...prev.consolidatedSuppliers] };
        return applyEnrichment(cloned, list, filesRef.current);
      });
      if (queuedUploadsCountRef.current === 0 && !isBatchDriveSyncRef.current) {
        triggerAlertAnalysis(filesRef.current, list);
      }
    }
  };

  // State for Extrato Geral de Auditoria da Empresa
  const [auditedSupplier, setAuditedSupplier] = useState<{
    name: string;
    cnpj: string;
    initialSituacaoFiltro?: PagamentosPorFonteSituacaoFiltro;
    initialObsFilter?: ExtratoObsFilterParam;
    initialDocSearch?: string;
  } | null>(null);

  // State for Toast Notification Verification / Alteration Modal
  const [selectedToastForVerification, setSelectedToastForVerification] = useState<ToastAlert | null>(null);
  const [isModalNotificacoesOpen, setIsModalNotificacoesOpen] = useState(false);
  const [pendenciasRevision, setPendenciasRevision] = useState(0);

  // Mantém o dicionário automático de melhores nomes por CNPJ sincronizado para todas as telas
  useEffect(() => {
    const dict = buildAutoBestNameDictionary({
      files,
      ordensBancariasList,
      metasStore: getMetasStore(),
    });
    setRuntimeAutoBestNameDict(dict);
  }, [files, ordensBancariasList]);

  // Pendências determinísticas calculadas uma única vez (reaproveitadas no selo do cabeçalho e na Central de Alertas)
  const computedPendencias = useMemo(() => {
    void pendenciasRevision;
    if (files.length === 0 && (!ordensBancariasList || ordensBancariasList.length === 0)) {
      return [];
    }
    return computePendencias(files, ordensBancariasList, {
      ordensBancariasFileName,
    });
  }, [files, ordensBancariasList, ordensBancariasFileName, pendenciasRevision]);

  // Contador do cabeçalho mostra grupos de pendências abertas de gravidade alta/média (com tooltip detalhando itens por tipo)
  const alertBadgeSummary = useMemo(
    () => summarizeHeaderAlertBadge(computedPendencias),
    [computedPendencias]
  );

  useEffect(() => {
    const handlePendenciasChanged = () => {
      setPendenciasRevision((r) => r + 1);
    };
    window.addEventListener(PENDENCIAS_STATE_CHANGED_EVENT, handlePendenciasChanged);
    const unsubCategories = subscribeToCategories(handlePendenciasChanged);

    return () => {
      window.removeEventListener(PENDENCIAS_STATE_CHANGED_EVENT, handlePendenciasChanged);
      unsubCategories();
    };
  }, []);

  // Save alteration made directly via notification verification modal
  const handleSaveToastAlteration = (
    toast: ToastAlert,
    changes: { situacao: string; valor?: number; observacao?: string }
  ) => {
    if (session?.role !== 'admin') {
      toastAlertService.addToast({
        tipo: 'aviso',
        titulo: 'Acesso Restrito',
        mensagem: 'Modo Consulta: apenas Administradores podem alterar registros.',
      });
      return;
    }

    const ppTarget = (toast.pp || '').trim().toLowerCase();
    const obTarget = (toast.ob || '').trim().toLowerCase();

    // Update all occurrences in loaded files
    const updatedFiles = files.map((file) => {
      const numCol = file.detectedNumeroCol || file.detectedPpCol;
      const obCol = file.detectedObCol;
      const valCol = file.detectedValorCol;
      const sitCol = file.detectedSituacaoCol;

      let fileModified = false;
      const updatedRows = file.rows.map((row) => {
        const rawNum = numCol ? String(row[numCol] || '').trim().toLowerCase() : '';
        const rawOb = obCol ? String(row[obCol] || '').trim().toLowerCase() : '';

        const matchesPP = ppTarget && rawNum.includes(ppTarget);
        const matchesOB = obTarget && rawOb.includes(obTarget);

        if (matchesPP || matchesOB) {
          fileModified = true;
          const newRow = { ...row };
          if (sitCol) {
            newRow[sitCol] = changes.situacao;
          }
          if (valCol && typeof changes.valor === 'number' && !isNaN(changes.valor)) {
            newRow[valCol] = changes.valor;
          }
          return newRow;
        }
        return row;
      });

      if (fileModified) {
        return {
          ...file,
          rows: updatedRows,
        };
      }
      return file;
    });

    invalidateObPpStatusCache();
    hasUserChangesRef.current = true;
    filesRef.current = updatedFiles;
    setFiles(updatedFiles);
    const newMetrics = applyEnrichment(
      processUploadedFiles(updatedFiles, ordensBancariasListRef.current),
      ordensBancariasListRef.current,
      updatedFiles
    );
    setMetrics(newMetrics);
    saveAppState(updatedFiles, lastProcessedAt || new Date());
    if (sessionRef.current?.role === 'admin') {
      cloudSyncService
        .pushToCloud(updatedFiles, ordensBancariasListRef.current, ordensBancariasFileNameRef.current, newMetrics)
        .catch((e) => console.warn('Auto-save na nuvem alteração de notificação:', e));
    }

    // Update alert status in service
    toastAlertService.updateToast(toast.id, {
      situacaoNova: changes.situacao,
      valor: typeof changes.valor === 'number' && !isNaN(changes.valor) ? changes.valor : toast.valor,
      observacao: changes.observacao,
      resolvido: true,
      dataHora: new Date(),
    });

    setSelectedToastForVerification((prev) =>
      prev && prev.id === toast.id
        ? {
            ...prev,
            situacaoNova: changes.situacao,
            valor: typeof changes.valor === 'number' && !isNaN(changes.valor) ? changes.valor : toast.valor,
            observacao: changes.observacao,
            resolvido: true,
          }
        : prev
    );
  };

  // Track if user performed real changes to avoid auto-saving on initial load
  const hasUserChangesRef = useRef(false);

  // Load saved state on mount
  useEffect(() => {
    async function initStorage() {
      let stored: any = null;
      let obStored: { items: OrdemBancariaItem[] | null; fileName: string } = { items: null, fileName: '' };
      try {

        try {
          stored = await loadAppState();
        } catch (e) {
          console.warn('Falha ao ler loadAppState:', e);
        }

        try {
          obStored = await loadOrdensBancariasAsync();
        } catch (e) {
          console.warn('Falha ao ler loadOrdensBancariasAsync:', e);
        }

        try {
          await loadObDetalheStoreAsync();
        } catch (e) {
          console.warn('Falha ao ler loadObDetalheStoreAsync:', e);
        }

        const storedHasValidFonte = Boolean(
          obStored?.items &&
            obStored.items.length > 0 &&
            obStored.items.some((it) => isValidFonteRecursoCode(it.fonteRecurso))
        );

        if (obStored && obStored.items && obStored.items.length > 0 && storedHasValidFonte) {
          ordensBancariasListRef.current = obStored.items;
          setOrdensBancariasList(obStored.items);
          ordensBancariasFileNameRef.current = obStored.fileName || '';
          setOrdensBancariasFileName(obStored.fileName || '');
        }

        const rawRealFiles = (stored?.files || []).filter(
          (f: any) => {
            if (!f || f.id === 'sample_file_1' || f.fileName?.includes('Relatorio_Credores_Valor_Total.xlsx')) return false;
            if (isImportIgnored(f.fileName)) return false;
            // Purge extraneous auxiliary tabs from "Processamento de dados": only keep 'obedece' and 'nao_obedece'
            const lower = (f.fileName || '').toLowerCase();
            if (lower.includes('processamento') && lower.includes('dados')) {
              const isOb = f.stage === 'obedece' || (lower.includes('obedece') && !lower.includes('nao') && !lower.includes('não'));
              const isNaoOb = f.stage === 'nao_obedece' || lower.includes('nao obedece') || lower.includes('não obedece');
              if (!isOb && !isNaoOb) return false;
            }
            return true;
          }
        );

        const { cleanFiles: rawCleanFiles, corruptedCount: localCorruptedCount } = filterCleanFiles(rawRealFiles);
        const realFiles = hydrateDetectedColumnsOnFiles(rawCleanFiles);
        let hadCorruptedCache = localCorruptedCount > 0;
        if (localCorruptedCount > 0) {
          console.warn(
            localCorruptedCount === 1
              ? '[InitStorage] Removido 1 arquivo corrompido do cache local (códigos ~).'
              : `[InitStorage] Removidos ${localCorruptedCount} arquivos corrompidos do cache local (códigos ~).`
          );
          try {
            localStorage.removeItem('painel_fes_metrics_cache_v1');
          } catch (_) {}
          try {
            if (realFiles.length > 0) {
              await saveAppState(realFiles, stored?.lastProcessedAt ? new Date(stored.lastProcessedAt) : new Date());
            } else {
              await clearAppState();
            }
          } catch (_) {}
        }

        // Auto-extract OBs EXCLUSIVAMENTE de planilhas de Ordem Bancária se ordensBancariasList não tiver fontes válidas
        if ((!obStored?.items || obStored.items.length === 0 || !storedHasValidFonte) && realFiles.length > 0) {
          const obMap = new Map<string, OrdemBancariaItem>();
          let extractedObFileName = '';
          realFiles.forEach((f: any) => {
            if (f.stage !== 'base_pps' && (f.stage === 'ordem_bancaria' || isObFileName(f.fileName))) {
              const extracted = extractOrdensBancariasFromFileData(f).filter((item) =>
                isValidFonteRecursoCode(item.fonteRecurso)
              );
              if (extracted.length > 0) {
                extractedObFileName = f.fileName || extractedObFileName;
                extracted.forEach((item, idx) => {
                  const obPart = (item.ob || '').trim().toUpperCase();
                  const ppPart = (item.pp || '').trim().toUpperCase();
                  const k =
                    obPart && ppPart
                      ? `OB_${obPart}_PP_${ppPart}`
                      : ppPart
                      ? `PP_${ppPart}`
                      : obPart
                      ? `OB_${obPart}_${item.valor}_${idx}`
                      : item.id;
                  obMap.set(k, item);
                });
              }
            }
          });
          const allExtracted = Array.from(obMap.values());
          if (allExtracted.length > 0) {
            const finalObFileName = extractedObFileName || 'Consolidado de Arquivos';
            ordensBancariasListRef.current = allExtracted;
            setOrdensBancariasList(allExtracted);
            ordensBancariasFileNameRef.current = finalObFileName;
            setOrdensBancariasFileName(finalObFileName);
            saveOrdensBancariasToStorage(allExtracted, finalObFileName);
            obStored = { items: allExtracted, fileName: finalObFileName };
          } else if (obStored?.items && obStored.items.length > 0) {
            ordensBancariasListRef.current = obStored.items;
            setOrdensBancariasList(obStored.items);
            ordensBancariasFileNameRef.current = obStored.fileName || '';
            setOrdensBancariasFileName(obStored.fileName || '');
          }
        }

        if (realFiles.length > 0) {
          setFiles(realFiles);
          const ts = stored?.lastProcessedAt ? new Date(stored.lastProcessedAt) : new Date();
          setLastProcessedAt(ts);
          try {
            const hasPartialFiles = realFiles.some(
              (f: any) =>
                f.isSummaryOnly === true ||
                (typeof f.rowCount === 'number' && (f.rows?.length || 0) < f.rowCount)
            );
            let restoredMetricsFromCache = false;
            if (hasPartialFiles) {
              try {
                const cachedRaw = localStorage.getItem('painel_fes_metrics_cache_v1');
                if (cachedRaw) {
                  const cached = JSON.parse(cachedRaw);
                  if (cached?.metrics?.isProcessed && !isMetricsCorruptedWithTildeTokens(cached.metrics)) {
                    setMetrics(cached.metrics);
                    restoredMetricsFromCache = true;
                  } else if (cached?.metrics && isMetricsCorruptedWithTildeTokens(cached.metrics)) {
                    hadCorruptedCache = true;
                    localStorage.removeItem('painel_fes_metrics_cache_v1');
                  }
                }
              } catch (_) {}
            }
            if (!restoredMetricsFromCache) {
              invalidateObPpStatusCache();
              const processed = processUploadedFiles(realFiles, obStored?.items || null);
              const enriched = applyEnrichment(processed, obStored?.items || null, realFiles);
              try {
                autoCategorizeSuppliersFromFiles(realFiles, enriched.consolidatedSuppliers, { silent: true });
              } catch (_) {}
              setMetrics(enriched);
            } else {
              try {
                autoCategorizeSuppliersFromFiles(realFiles, undefined, { silent: true });
              } catch (_) {}
            }
          } catch (procErr) {
            console.error('Erro ao reprocessar dados salvos:', procErr);
          }

          try {
            toastAlertService.forceUpdateBaseline(realFiles, obStored?.items || null);
          } catch (tErr) {
            console.warn('Erro ao atualizar baseline no boot:', tErr);
          }
        } else if (obStored?.items && obStored.items.length > 0) {
          try {
            toastAlertService.forceUpdateBaseline([], obStored.items);
          } catch (_) {}
          try {
            const cachedRaw = localStorage.getItem('painel_fes_metrics_cache_v1');
            if (cachedRaw) {
              const cached = JSON.parse(cachedRaw);
              if (cached?.metrics && isMetricsCorruptedWithTildeTokens(cached.metrics)) {
                hadCorruptedCache = true;
                localStorage.removeItem('painel_fes_metrics_cache_v1');
              }
            }
          } catch (_) {}
        } else {
          let restoredFromCache = false;
          try {
            const cachedRaw = localStorage.getItem('painel_fes_metrics_cache_v1');
            if (cachedRaw) {
              const cached = JSON.parse(cachedRaw);
              if (cached?.metrics?.isProcessed && !isMetricsCorruptedWithTildeTokens(cached.metrics)) {
                setMetrics(cached.metrics);
                if (cached.lastSyncAt) {
                  setLastProcessedAt(new Date(cached.lastSyncAt));
                }
                if (cached.obFileName) {
                  ordensBancariasFileNameRef.current = cached.obFileName;
                  setOrdensBancariasFileName(cached.obFileName);
                }
                restoredFromCache = true;
              } else if (cached?.metrics && isMetricsCorruptedWithTildeTokens(cached.metrics)) {
                hadCorruptedCache = true;
                localStorage.removeItem('painel_fes_metrics_cache_v1');
              }
            }
          } catch (_) {}
          if (!restoredFromCache) {
            setFiles([]);
            setMetrics(initialMetrics);
          }
        }

        if (hadCorruptedCache && sessionRef.current?.role === 'admin') {
          if (googleDriveService.isConnected() && !hasAutoHealedCorruptionRef.current) {
            hasAutoHealedCorruptionRef.current = true;
            scheduleBackgroundTimeout(() => {
              handleSyncDriveNowRef.current().catch((e) =>
                console.warn('Ressincronização automática pós-limpeza de cache:', e)
              );
            }, 400);
          } else if (!hasShownCorruptionToastRef.current) {
            hasShownCorruptionToastRef.current = true;
            toastAlertService.addToast({
              tipo: 'aviso',
              titulo: 'Cache corrompido limpo automaticamente',
              mensagem:
                'Os registros com códigos inválidos (ex: ~~3396) foram removidos. Clique em "Sincronizar" com o Google Drive para recarregar as planilhas originais.',
              showPopup: true,
            });
          }
        }
      } catch (err) {
        console.error('Erro ao carregar do armazenamento:', err);
      } finally {
        setIsStorageLoaded(true);
        // Index app knowledge across loaded files and OBs
        let hasLocalData = false;
        try {
          const { cleanFiles: cleanForIndex } = filterCleanFiles(stored?.files || []);
          indexAppKnowledge(cleanForIndex, obStored?.items || null);
          hasLocalData = cleanForIndex.length > 0 || (obStored?.items && obStored.items.length > 0);
        } catch (_) {}

        if (hasLocalData) {
          setIsInitialBootLoading(false);
          // Verifica atualizações na nuvem em segundo plano sem bloquear a visualização
          cloudSyncService.checkAndAutoSync().catch((e) => {
            console.warn('Auto-sync na inicialização:', e);
          });
        } else {
          // Sem dados locais ainda: mantém a tela de carregamento elegante enquanto busca na nuvem
          setBootLoadingMessage('Sincronizando dados atualizados da nuvem...');
          const safetyTimeout = new Promise<void>((resolve) => {
            scheduleBackgroundTimeout(resolve, 10000);
          });
          try {
            await Promise.race([
              cloudSyncService.checkAndAutoSync().catch((e) => {
                console.warn('Auto-sync na inicialização:', e);
              }),
              safetyTimeout,
            ]);
          } finally {
            setIsInitialBootLoading(false);
          }
        }
      }
    }
    initStorage();
  }, []);

  // Auto-save to local storage (IndexedDB) ONLY when user actually makes changes (unthrottled in background tabs)
  useEffect(() => {
    if (!isStorageLoaded) return;
    if (!hasUserChangesRef.current) return;

    const cancelTimer = scheduleBackgroundTimeout(() => {
      saveAppState(files, lastProcessedAt);
      hasUserChangesRef.current = false;
    }, 1000);
    return () => cancelTimer();
  }, [files, lastProcessedAt, isStorageLoaded]);

  const filesRef = useRef<FileData[]>(files);
  useEffect(() => {
    filesRef.current = files;
  }, [files]);
  const queuedUploadsCountRef = useRef(0);
  const uploadQueueRef = useRef<Promise<void>>(Promise.resolve());
  const isBatchDriveSyncRef = useRef(false);
  const isDriveSyncingRef = useRef(false);
  const hasAutoHealedCorruptionRef = useRef(false);
  const hasShownCorruptionToastRef = useRef(false);
  const handleSyncDriveNowRef = useRef<() => Promise<void>>(async () => {});

  // Trigger alert and analysis whenever files are uploaded, changed, or processed
  const alertAnalysisTimeoutRef = useRef<(() => void) | null>(null);
  const triggerAlertAnalysis = (currentFiles: FileData[], currentOBs?: OrdemBancariaItem[] | null) => {
    if (alertAnalysisTimeoutRef.current) {
      alertAnalysisTimeoutRef.current();
      alertAnalysisTimeoutRef.current = null;
    }
    alertAnalysisTimeoutRef.current = scheduleBackgroundTimeout(() => {
      alertAnalysisTimeoutRef.current = null;
      const targetOBs = currentOBs !== undefined ? currentOBs : ordensBancariasListRef.current;
      toastAlertService.analyzeFileTransitions(currentFiles, targetOBs);
    }, 250);
  };

  // Categoriza fornecedores automaticamente a partir das planilhas de empenho/célula (ex: "Imprimir Nota Empenho Célula (2)")
  const runAutoCategorization = useCallback(
    (
      targetFiles: FileData[],
      targetSuppliers?: ConsolidatedSupplier[],
      notifyToast: boolean = false
    ) => {
      try {
        const res = autoCategorizeSuppliersFromFiles(targetFiles, targetSuppliers, { silent: true });
        if (notifyToast && res.sourceFilesCount > 0 && res.matchedSuppliersCount > 0) {
          toastAlertService.addToast({
            tipo: 'sucesso',
            titulo: 'Fornecedores categorizados automaticamente',
            mensagem: `${res.matchedSuppliersCount} ${
              res.matchedSuppliersCount === 1 ? 'fornecedor classificado' : 'fornecedores classificados'
            } a partir ${
              res.sourceFilesCount === 1 ? 'da planilha de empenhos' : `das ${res.sourceFilesCount} planilhas de empenhos`
            }.`,
          });
        }
      } catch (catErr) {
        console.warn('Erro na categorização automática por empenhos:', catErr);
      }
    },
    []
  );

  // Run final dashboard consolidation, indexing, alert analysis, and cloud sync once per batch
  const finalizeDataConsolidation = async (syncToCloud: boolean = true): Promise<boolean> => {
    invalidateObPpStatusCache();
    const finalFiles = filesRef.current;
    const finalOBs = ordensBancariasListRef.current;
    const finalMetrics = processUploadedFiles(finalFiles, finalOBs);
    const finalEnriched = applyEnrichment(finalMetrics, finalOBs, finalFiles);
    const hasNaturezaFiles = finalFiles.some((f) => f.stage === 'natureza_despesa');
    runAutoCategorization(finalFiles, finalEnriched.consolidatedSuppliers, hasNaturezaFiles);
    setMetrics(finalEnriched);
    const now = new Date();
    setLastProcessedAt(now);
    try {
      indexAppKnowledge(finalFiles, finalOBs);
    } catch (_) {}
    if (alertAnalysisTimeoutRef.current) {
      alertAnalysisTimeoutRef.current();
      alertAnalysisTimeoutRef.current = null;
    }
    toastAlertService.analyzeFileTransitions(finalFiles, finalOBs);
    saveAppState(finalFiles, now);
    if (syncToCloud && sessionRef.current?.role === 'admin') {
      try {
        const ok = await cloudSyncService.pushToCloud(
          finalFiles,
          finalOBs,
          ordensBancariasFileNameRef.current,
          finalEnriched
        );
        if (!ok) {
          const errDetail = cloudSyncService.getState().errorMessage;
          toastAlertService.addToast({
            tipo: 'aviso',
            titulo: 'Sincronização em nuvem pendente',
            mensagem: errDetail
              ? `Os dados foram salvos localmente, mas não chegaram à nuvem: ${errDetail}`
              : 'Os dados foram salvos neste dispositivo, mas não foi possível publicar na nuvem. Clique em "Salvar Dados" para tentar novamente.',
            showPopup: true,
          });
        }
        return ok;
      } catch (e) {
        console.warn('Auto-save na nuvem pós-upload:', e);
        return false;
      }
    }
    return true;
  };

  // Upload file action (serialized sequentially to prevent concurrent SheetJS Out-of-Memory spikes)
  const handleFileUpload = (file: File, stage?: StageKey): Promise<void> => {
    if (sessionRef.current?.role !== 'admin') {
      toastAlertService.addToast({
        tipo: 'aviso',
        titulo: 'Acesso Restrito',
        mensagem: 'Apenas Administradores podem importar planilhas.',
      });
      return Promise.resolve();
    }

    queuedUploadsCountRef.current++;
    setIsProcessing(true);

    const task = async () =>
      withActiveProcessingLock('file-upload', async () => {
        setProcessingProgress(20);
        setProcessingMessage(`Lendo e processando "${file.name}"...`);

        let handledAsObDetalhe = false;
        let skippedIgnored = false;
        try {
          await backgroundDelay(30);

          if (isImportIgnored(file.name)) {
            skippedIgnored = true;
            if (!isBatchDriveSyncRef.current) {
              toastAlertService.addToast({
                tipo: 'info',
                titulo: 'Importação ignorada',
                mensagem: `"${file.name}" foi removida anteriormente e está na lista de ignoradas. Para usá-la novamente, remova-a da lista de importações ignoradas.`,
              });
            }
            return;
          }

          // Auto-detecção das extrações mensais detalhadas de OBs/PPs do SIGEF (abas "OBs" e "PPs" ou CSV)
          if (!stage || stage === 'ordem_bancaria') {
            const isDetalheOb = await detectDetalheObSigefFile(file);
            if (isDetalheOb) {
              setProcessingProgress(55);
              setProcessingMessage(`Importando detalhamento de OBs/PPs "${file.name}"...`);
              const res = await importObDetalheFile(file);
              handledAsObDetalhe = true;
              const monthsTxt =
                res.batch.months.length > 0
                  ? ` (${res.batch.months.map(formatMonthKeyShort).join(', ')})`
                  : '';
              const ppTxt =
                res.batch.ppCount > 0
                  ? ` · ${res.batch.ppCount.toLocaleString('pt-BR')} PPs`
                  : '';
              toastAlertService.addToast({
                tipo: 'sucesso',
                titulo: 'Detalhamento de OBs/PPs Importado',
                mensagem: `${res.addedObs.toLocaleString('pt-BR')} OBs novas, ${res.updatedObs.toLocaleString('pt-BR')} atualizadas e ${res.finalizadasMantidas.toLocaleString('pt-BR')} finalizadas mantidas${monthsTxt}${ppTxt}.`,
              });
              if (sessionRef.current?.role === 'admin' && !isBatchDriveSyncRef.current) {
                cloudSyncService
                  .pushToCloud(
                    filesRef.current,
                    ordensBancariasListRef.current,
                    ordensBancariasFileNameRef.current
                  )
                  .catch((e) => console.warn('Auto-save na nuvem Detalhe OBs:', e));
              }
              return;
            }
          }

          const rawParsedFiles = await parseWorkbookIntoFileDatas(file, stage);
          const { kept: parsedFiles, ignored: skippedTabs } = filterOutIgnoredFiles(rawParsedFiles);
          if (parsedFiles.length === 0) {
            skippedIgnored = true;
            if (!isBatchDriveSyncRef.current) {
              toastAlertService.addToast({
                tipo: 'info',
                titulo: 'Importação ignorada',
                mensagem: `Todas as abas de "${file.name}" estão marcadas como ignoradas.`,
              });
            }
            return;
          }
          if (skippedTabs.length > 0 && !isBatchDriveSyncRef.current) {
            toastAlertService.addToast({
              tipo: 'info',
              titulo: 'Abas removidas ignoradas',
              mensagem: `${skippedTabs.length} ${
                skippedTabs.length === 1 ? 'aba removida anteriormente foi ignorada' : 'abas removidas anteriormente foram ignoradas'
              }.`,
            });
          }
          setProcessingProgress(60);

        hasUserChangesRef.current = true;

        // Ensure baseline captures current state before updating/replacing files
        if (
          filesRef.current.length > 0 ||
          (ordensBancariasListRef.current && ordensBancariasListRef.current.length > 0)
        ) {
          toastAlertService.ensureBaseline(filesRef.current, ordensBancariasListRef.current);
        }

        const { cleanFiles: baseCleanFiles } = filterCleanFiles(filesRef.current);
        let updated = [...baseCleanFiles];

        for (const parsedFileData of parsedFiles) {
          const parsedLower = (parsedFileData.fileName || '').toLowerCase();
          const isProcStageTab =
            parsedLower.includes('processamento') &&
            parsedLower.includes('dados') &&
            (parsedFileData.stage === 'obedece' || parsedFileData.stage === 'nao_obedece');

          // Se for uma nova aba datada de "Processamento de dados" (Obedece ou Não Obedece),
          // substitui a aba anterior da mesma etapa para nunca somar dias antigos com o dia atual
          if (isProcStageTab) {
            updated = updated.filter((f) => {
              const fl = (f.fileName || '').toLowerCase();
              const sameProc = fl.includes('processamento') && fl.includes('dados');
              return !(sameProc && f.stage === parsedFileData.stage);
            });
            updated = [...updated, parsedFileData];
          } else {
            // If a file with the same name already exists, replace it instead of duplicating
            const existingIdx = updated.findIndex((f) => f.fileName === parsedFileData.fileName);
            if (existingIdx >= 0) {
              updated = updated.map((f, i) => (i === existingIdx ? parsedFileData : f));
            } else {
              updated = [...updated, parsedFileData];
            }
          }

          // Extrai ordensBancariasList EXCLUSIVAMENTE de planilhas de Ordem Bancária (jamais de base_pps),
          // priorizando sempre "OBs - sigef - Principal" (Página3) para nunca ser sobrescrita por planilhas secundárias
          if (
            parsedFileData.stage !== 'base_pps' &&
            (parsedFileData.stage === 'ordem_bancaria' || isObFileName(parsedFileData.fileName))
          ) {
            const isIncomingPrincipal =
              parsedLower.includes('sigef') && parsedLower.includes('principal');
            const currentObLower = (ordensBancariasFileNameRef.current || '').toLowerCase();
            const hasPrincipalAlready =
              currentObLower.includes('sigef') &&
              currentObLower.includes('principal') &&
              (ordensBancariasListRef.current?.length || 0) > 0;

            if (isIncomingPrincipal || !hasPrincipalAlready) {
              const extracted = extractOrdensBancariasFromFileData(parsedFileData);
              if (extracted.length > 0) {
                handleUpdateOrdensBancariasList(extracted, parsedFileData.fileName);
              }
            }
          }
        }

        invalidateObPpStatusCache();
        filesRef.current = updated;
        setFiles(updated);
      } catch (error: any) {
        toastAlertService.addToast({
          tipo: 'critico',
          titulo: 'Erro ao carregar arquivo',
          mensagem: error?.message || 'Arquivo corrompido ou formato inválido.',
        });
      } finally {
        queuedUploadsCountRef.current = Math.max(0, queuedUploadsCountRef.current - 1);
        if (queuedUploadsCountRef.current === 0 && !isBatchDriveSyncRef.current) {
          if (!handledAsObDetalhe && !skippedIgnored) {
            setProcessingMessage('Consolidando e publicando dados na nuvem...');
            setProcessingProgress(85);
            await backgroundDelay(30);
            await finalizeDataConsolidation(true);
          }
          setProcessingProgress(100);
          scheduleBackgroundTimeout(() => {
            setIsProcessing(false);
            setProcessingProgress(0);
          }, 300);
        }
      }
      });

    const queuedPromise = uploadQueueRef.current.then(task, task);
    uploadQueueRef.current = queuedPromise;
    return queuedPromise;
  };

  // Google Drive Integration: register file delivery callback and subscription
  useEffect(() => {
    const unsubscribe = googleDriveService.subscribe((state) => {
      setDriveState(state);
    });

    // When Google Drive delivers a file (either manual sync or 20-minute background auto-polling)
    googleDriveService.registerNewFileCallback(async (file: File, isAuto: boolean) => {
      if (isAuto) {
        toastAlertService.addToast({
          tipo: 'info',
          titulo: 'Atualização Automática do Google Drive',
          mensagem: `Nova versão da planilha "${file.name}" detectada e sincronizada.`,
        });
      }
      await handleFileUpload(file);
    });

    return () => {
      unsubscribe();
      googleDriveService.stopAutoPolling();
    };
  }, []);

  // Cloud Multi-Device Sync: subscribe and register dataset reload handler
  useEffect(() => {
    const unsubscribe = cloudSyncService.subscribe((state) => {
      setCloudSyncState(state);
    });

    cloudSyncService.registerDatasetReloadCallback((reloadedFiles, reloadedOBs, syncDate, reloadedMetrics) => {
      if (isDatasetCorruptedWithTildeTokens(reloadedFiles, reloadedMetrics)) {
        console.warn('[App] Bloqueada aplicação de dataset corrompido com tokens (~).');
        return;
      }

      invalidateObPpStatusCache();
      const filteredReloaded = filterOutIgnoredFiles(reloadedFiles || []).kept;
      if (filteredReloaded.length > 0) {
        const hydratedReloaded = hydrateDetectedColumnsOnFiles(filteredReloaded);
        filesRef.current = hydratedReloaded;
        setFiles(hydratedReloaded);

        if (reloadedOBs && reloadedOBs.length > 0) {
          ordensBancariasListRef.current = reloadedOBs;
          setOrdensBancariasList(reloadedOBs);
        } else if (reloadedOBs === null) {
          ordensBancariasListRef.current = null;
          setOrdensBancariasList(null);
        }
        if (syncDate) {
          setLastProcessedAt(syncDate);
        }
        try {
          indexAppKnowledge(hydratedReloaded, reloadedOBs || ordensBancariasListRef.current);
        } catch (_) {}

        // Se reloadedMetrics vier da nuvem, aplica DIRETAMENTE sem recalcular
        if (reloadedMetrics && reloadedMetrics.isProcessed) {
          runAutoCategorization(hydratedReloaded, reloadedMetrics.consolidatedSuppliers, false);
          setMetrics(reloadedMetrics);
        } else {
          try {
            const effectiveObs = reloadedOBs || ordensBancariasListRef.current;
            const processed = processUploadedFiles(hydratedReloaded, effectiveObs);
            const enriched = applyEnrichment(processed, effectiveObs, hydratedReloaded);
            runAutoCategorization(hydratedReloaded, enriched.consolidatedSuppliers, false);
            setMetrics(enriched);
          } catch (e) {
            console.warn('Erro ao processar dados recarregados da nuvem:', e);
          }
        }
      } else if (Array.isArray(reloadedFiles) && reloadedFiles.length === 0 && !reloadedMetrics?.isProcessed) {
        filesRef.current = [];
        setFiles([]);
        ordensBancariasListRef.current = null;
        setOrdensBancariasList(null);
        ordensBancariasFileNameRef.current = '';
        setOrdensBancariasFileName('');
        setMetrics(initialMetrics);
        setLastProcessedAt(null);
      }
    });

    const handleCloudCorruptedDetected = (ev: Event) => {
      const detail = (ev as CustomEvent)?.detail || {};
      if (
        Array.isArray(detail.restoredOBs) &&
        detail.restoredOBs.length > 0 &&
        (!ordensBancariasListRef.current || ordensBancariasListRef.current.length === 0)
      ) {
        ordensBancariasListRef.current = detail.restoredOBs;
        setOrdensBancariasList(detail.restoredOBs);
        if (detail.obFileName) {
          ordensBancariasFileNameRef.current = detail.obFileName;
          setOrdensBancariasFileName(detail.obFileName);
        }
      }

      if (sessionRef.current?.role === 'admin') {
        if (googleDriveService.isConnected() && !hasAutoHealedCorruptionRef.current && !isDriveSyncingRef.current) {
          hasAutoHealedCorruptionRef.current = true;
          handleSyncDriveNowRef.current().catch((e) =>
            console.warn('Ressincronização automática para corrigir snapshot na nuvem:', e)
          );
        } else if (!hasShownCorruptionToastRef.current) {
          hasShownCorruptionToastRef.current = true;
          toastAlertService.addToast({
            tipo: 'aviso',
            titulo: 'Ressincronização Necessária',
            mensagem:
              'A cópia anterior na nuvem contém nomes corrompidos (ex: ~~3396). Clique em "Sincronizar" com o Google Drive para restaurar todas as planilhas originais e atualizar a nuvem.',
            showPopup: true,
          });
        }
      } else if (!hasShownCorruptionToastRef.current) {
        hasShownCorruptionToastRef.current = true;
        toastAlertService.addToast({
          tipo: 'aviso',
          titulo: 'Aguardando atualização do Administrador',
          mensagem:
            'A última cópia na nuvem precisa ser ressincronizada pelo Administrador no Google Drive para restaurar os nomes corretos dos fornecedores.',
          showPopup: true,
        });
      }
    };
    window.addEventListener('finance_cloud_corrupted_detected', handleCloudCorruptedDetected);

    // Auto-sincroniza alterações administrativas de preferências/filas (Para Publicar, Atendimentos, Categorias, Recorrentes)
    let cancelPrefPushTimer: (() => void) | null = null;
    const scheduleAdminPreferencesPush = () => {
      if (sessionRef.current?.role !== 'admin') return;
      if (cloudSyncService.isRestoringFromCloud()) return;
      if (filesRef.current.length === 0) return;
      if (cancelPrefPushTimer) cancelPrefPushTimer();
      cancelPrefPushTimer = scheduleBackgroundTimeout(() => {
        cancelPrefPushTimer = null;
        if (sessionRef.current?.role !== 'admin' || cloudSyncService.isRestoringFromCloud()) return;
        const currentFiles = filesRef.current;
        if (currentFiles.length === 0) return;
        const currentOBs = ordensBancariasListRef.current;
        const currentMetrics = applyEnrichment(
          processUploadedFiles(currentFiles, currentOBs),
          currentOBs,
          currentFiles
        );
        cloudSyncService
          .pushToCloud(currentFiles, currentOBs, ordensBancariasFileNameRef.current, currentMetrics)
          .catch((e) => console.warn('Auto-save na nuvem de preferências:', e));
      }, 2000);
    };

    paraPublicarService.registerCloudSyncCallback(scheduleAdminPreferencesPush);
    const prefEvents = [
      'finance_atendimento_mensal_changed',
      'finance_metas_mensais_changed',
      'sigecon_categories_changed',
      'finance_recurring_changed',
      IGNORED_IMPORTS_CHANGED_EVENT,
      PENDENCIAS_STATE_CHANGED_EVENT,
    ];
    prefEvents.forEach((ev) => window.addEventListener(ev, scheduleAdminPreferencesPush));

    return () => {
      unsubscribe();
      paraPublicarService.registerCloudSyncCallback(() => {});
      window.removeEventListener('finance_cloud_corrupted_detected', handleCloudCorruptedDetected);
      prefEvents.forEach((ev) => window.removeEventListener(ev, scheduleAdminPreferencesPush));
      if (cancelPrefPushTimer) cancelPrefPushTimer();
    };
  }, [applyEnrichment]);

  const handleConnectDrive = async () => {
    try {
      const ok = await googleDriveService.connectGoogleDrive();
      if (ok) {
        // Sincroniza estado em nuvem sem abrir uma segunda janela de login do Google
        try {
          await cloudSyncService.checkAndAutoSync();
        } catch (cloudErr) {
          console.warn('Sincronização em nuvem automática:', cloudErr);
        }

        toastAlertService.addToast({
          tipo: 'sucesso',
          titulo: 'Conta Google Conectada',
          mensagem: 'Sincronização em nuvem (Tablet/PC) e Google Drive ativadas com sucesso.',
        });
        // Immediately fetch the latest financial report from Drive and sync cloud state
        await handleSyncDriveNow();
      }
    } catch (err: any) {
      toastAlertService.addToast({
        tipo: 'critico',
        titulo: 'Falha ao Conectar Conta Google',
        mensagem: err?.message || 'Verifique as permissões de acesso ao Google Cloud.',
      });
    }
  };

  const handleDisconnectDrive = async () => {
    googleDriveService.disconnectGoogleDrive();
    toastAlertService.addToast({
      tipo: 'info',
      titulo: 'Conta Google Desconectada',
      mensagem: 'A sincronização com o Google Drive foi desconectada.',
    });
  };

  const handleSyncDriveNow = async () => {
    if (isDriveSyncing || isDriveSyncingRef.current) return;
    isDriveSyncingRef.current = true;
    setIsDriveSyncing(true);
    setIsProcessing(true);
    setProcessingProgress(20);
    setProcessingMessage('Sincronizando com Google Drive e Nuvem...');
    isBatchDriveSyncRef.current = true;
    try {
      // Remove eventuais planilhas corrompidas com tokens (~) antes de baixar os arquivos originais do Drive
      const { cleanFiles, corruptedCount } = filterCleanFiles(filesRef.current);
      if (corruptedCount > 0) {
        filesRef.current = cleanFiles;
        setFiles(cleanFiles);
        try {
          localStorage.removeItem('painel_fes_metrics_cache_v1');
        } catch (_) {}
      }

      await withActiveProcessingLock('drive-sync-batch', async () => {
        setProcessingProgress(40);
        const result = await googleDriveService.syncNow(true);
        await uploadQueueRef.current;

        if (result.hasUpdate) {
          setProcessingMessage('Consolidando e publicando dados sincronizados na nuvem...');
          setProcessingProgress(70);
          await backgroundDelay(30);
          await finalizeDataConsolidation(true);
        } else {
          // Sem novos arquivos no Drive pessoal: puxa eventuais atualizações da nuvem compartilhada
          try {
            setProcessingProgress(75);
            await cloudSyncService.checkAndAutoSync();
          } catch (cloudErr) {
            console.warn('Sincronização em nuvem:', cloudErr);
          }
        }

        setProcessingProgress(90);
        if (result.success) {
          toastAlertService.addToast({
            tipo: 'sucesso',
            titulo: 'Sincronização Concluída',
            mensagem: `${result.message} Dados em nuvem atualizados para todos os seus dispositivos.`,
          });
        } else {
          toastAlertService.addToast({
            tipo: 'sucesso',
            titulo: 'Nuvem e Dispositivos Atualizados',
            mensagem: 'Planilhas e dados sincronizados com sucesso entre Tablet e PC.',
          });
        }
      });
    } catch (err: any) {
      toastAlertService.addToast({
        tipo: 'critico',
        titulo: 'Erro ao Sincronizar',
        mensagem: err?.message || 'Falha ao buscar planilhas no Google Drive.',
      });
    } finally {
      isBatchDriveSyncRef.current = false;
      isDriveSyncingRef.current = false;
      setIsDriveSyncing(false);
      setProcessingProgress(100);
      scheduleBackgroundTimeout(() => {
        setIsProcessing(false);
        setProcessingProgress(0);
      }, 400);
    }
  };
  handleSyncDriveNowRef.current = handleSyncDriveNow;

  // Change file stage tag
  const handleChangeFileStage = (fileId: string, stage: StageKey) => {
    if (session?.role !== 'admin') return;

    hasUserChangesRef.current = true;
    let targetUpdatedFile: FileData | null = null;
    const updated = filesRef.current.map((f) => {
      if (f.id === fileId) {
        const up = { ...f, stage };
        targetUpdatedFile = up;
        return up;
      }
      return f;
    });
    filesRef.current = updated;
    setFiles(updated);

    let targetOBs = ordensBancariasListRef.current;
    if (stage === 'ordem_bancaria' && targetUpdatedFile) {
      const extracted = extractOrdensBancariasFromFileData(targetUpdatedFile);
      if (extracted.length > 0) {
        targetOBs = extracted;
        handleUpdateOrdensBancariasList(extracted, (targetUpdatedFile as FileData).fileName);
      }
    }

    invalidateObPpStatusCache();
    const newMetrics = processUploadedFiles(updated, targetOBs);
    const enriched = applyEnrichment(newMetrics, targetOBs, updated);
    runAutoCategorization(updated, enriched.consolidatedSuppliers, stage === 'natureza_despesa');
    setMetrics(enriched);
    triggerAlertAnalysis(updated, targetOBs);
    cloudSyncService.pushToCloud(updated, targetOBs, ordensBancariasFileNameRef.current, enriched).catch((e) => {
      console.warn('Auto-save na nuvem alteração de etapa:', e);
    });
  };

  // Remove file action
  const handleRemoveFile = (fileId: string) => {
    if (session?.role !== 'admin') {
      toastAlertService.addToast({
        tipo: 'aviso',
        titulo: 'Acesso Restrito',
        mensagem: 'Modo Consulta: apenas Administradores podem remover arquivos.',
      });
      return;
    }

    hasUserChangesRef.current = true;
    const removed = filesRef.current.find((f) => f.id === fileId);
    if (removed?.fileName) {
      ignoreImport(removed.fileName, removed.stage);
    }

    const updated = filesRef.current.filter((f) => f.id !== fileId);
    filesRef.current = updated;
    setFiles(updated);

    // Delete directly from Cloud Firestore to keep all devices in sync
    cloudSyncService.deleteFileFromCloud(fileId);

    let targetOBs = ordensBancariasListRef.current;
    if (
      removed &&
      (removed.stage === 'ordem_bancaria' ||
        removed.fileName === ordensBancariasFileNameRef.current ||
        isObFileName(removed.fileName))
    ) {
      const remainingOb = updated.find((f) => f.stage === 'ordem_bancaria' || isObFileName(f.fileName));
      if (remainingOb) {
        const extracted = extractOrdensBancariasFromFileData(remainingOb);
        targetOBs = extracted.length > 0 ? extracted : null;
        handleUpdateOrdensBancariasList(targetOBs, remainingOb.fileName);
      } else {
        targetOBs = null;
        handleUpdateOrdensBancariasList(null, '');
      }
    }

    if (removed?.fileName) {
      toastAlertService.addToast({
        tipo: 'info',
        titulo: 'Importação removida e ignorada',
        mensagem: `"${removed.fileName}" foi removida e será ignorada nas próximas sincronizações.`,
      });
    }

    invalidateObPpStatusCache();
    // Use non-blocking schedule for consolidation so UI never stutters or freezes (unthrottled in background)
    scheduleBackgroundTimeout(() => {
      const newMetrics = processUploadedFiles(updated, targetOBs);
      const enriched = applyEnrichment(newMetrics, targetOBs, updated);
      setMetrics(enriched);
      if (updated.length === 0) {
        try {
          localStorage.removeItem('painel_fes_metrics_cache_v1');
        } catch (_) {}
      }
      try {
        indexAppKnowledge(updated, targetOBs);
        toastAlertService.forceUpdateBaseline(updated, targetOBs);
      } catch (_) {}
      saveAppState(updated, lastProcessedAt);
      if (sessionRef.current?.role === 'admin') {
        cloudSyncService.pushToCloud(updated, targetOBs, ordensBancariasFileNameRef.current, enriched).catch((e) => {
          console.warn('Auto-save na nuvem remoção de arquivo:', e);
        });
      }
    }, 10);
  };

  // Process data button handler
  const handleProcessData = () => {
    setIsProcessing(true);
    setProcessingMessage('Consolidando planilhas e métricas gerais...');
    withActiveProcessingLock('manual-process', async () => {
      await backgroundDelay(50);
      try {
        invalidateObPpStatusCache();
        const currentFiles = filesRef.current;
        const currentOBs = ordensBancariasListRef.current;
        const newMetrics = processUploadedFiles(currentFiles, currentOBs);
        const enriched = applyEnrichment(newMetrics, currentOBs, currentFiles);
        runAutoCategorization(
          currentFiles,
          enriched.consolidatedSuppliers,
          currentFiles.some((f) => f.stage === 'natureza_despesa')
        );
        setMetrics(enriched);
        const now = new Date();
        setLastProcessedAt(now);
        saveAppState(currentFiles, now);
        if (sessionRef.current?.role === 'admin') {
          cloudSyncService.pushToCloud(currentFiles, currentOBs, ordensBancariasFileNameRef.current, enriched).catch((e) => {
            console.warn('Auto-save na nuvem processamento de dados:', e);
          });
        }
        toastAlertService.analyzeFileTransitions(currentFiles, currentOBs);
      } catch (err: any) {
        toastAlertService.addToast({
          tipo: 'critico',
          titulo: 'Erro ao processar dados',
          mensagem: err.message || 'Falha ao processar e consolidar arquivos.',
        });
      } finally {
        setIsProcessing(false);
      }
    });
  };

  // Explicit Save Data handler
  const handleSaveData = async () => {
    if (session?.role !== 'admin') {
      toastAlertService.addToast({
        tipo: 'aviso',
        titulo: 'Acesso Restrito',
        mensagem: 'Modo Consulta: alterações não podem ser salvas na nuvem.',
      });
      return;
    }

    setIsProcessing(true);
    setProcessingMessage('Salvando alterações e sincronizando com o Google Drive...');
    try {
      await withActiveProcessingLock('save-data', async () => {
        const currentFiles = filesRef.current;
        const currentOBs = ordensBancariasListRef.current;
        const currentOBFileName = ordensBancariasFileNameRef.current;
        const now = new Date();
        setLastProcessedAt(now);
        invalidateObPpStatusCache();
        const newMetrics = processUploadedFiles(currentFiles, currentOBs);
        const enriched = applyEnrichment(newMetrics, currentOBs, currentFiles);
        runAutoCategorization(currentFiles, enriched.consolidatedSuppliers, false);
        setMetrics(enriched);

        // 1. Salva no armazenamento local primeiro (garantia imediata)
        await saveAppState(currentFiles, now);

        // 2. Analisa transições de alertas
        toastAlertService.analyzeFileTransitions(currentFiles, currentOBs);

        // 3. Aguarda sincronização completa no Google Drive antes de notificar sucesso
        const ok = await cloudSyncService.pushToCloud(
          currentFiles,
          currentOBs,
          currentOBFileName,
          enriched
        );

        if (ok) {
          toastAlertService.addToast({
            tipo: 'sucesso',
            titulo: 'Salvo e Sincronizado!',
            mensagem: 'Dados gravados localmente e sincronizados com o Google Drive.',
          });
        } else {
          toastAlertService.addToast({
            tipo: 'aviso',
            titulo: 'Salvo localmente',
            mensagem: 'Dados gravados no navegador, mas não foi possível confirmar o envio ao Google Drive.',
          });
        }

        // Breve pausa para visualização da confirmação (sem travar em aba inativa)
        await backgroundDelay(150);
      });
    } finally {
      setIsProcessing(false);
    }
  };

  // Clear all data
  const handleClearData = async () => {
    if (session?.role !== 'admin') {
      toastAlertService.addToast({
        tipo: 'aviso',
        titulo: 'Acesso Restrito',
        mensagem: 'Modo Consulta: apenas Administradores podem limpar o painel.',
      });
      return;
    }

    setIsProcessing(true);
    setProcessingMessage('Limpando dados e redefinindo painel...');
    try {
      await withActiveProcessingLock('clear-data', async () => {
        invalidateObPpStatusCache();
        filesRef.current = [];
        setFiles([]);
        ordensBancariasListRef.current = null;
        setOrdensBancariasList(null);
        ordensBancariasFileNameRef.current = '';
        setOrdensBancariasFileName('');
        saveOrdensBancariasToStorage(null, '');
        setMetrics(initialMetrics);
        setLastProcessedAt(null);
        await clearAppState();
        await clearObDetalheStore();
        try {
          localStorage.removeItem('painel_fes_metrics_cache_v1');
        } catch (_) {}
        await cloudSyncService.clearCloudWorkspace();
        await backgroundDelay(200);
      });
    } finally {
      setIsProcessing(false);
    }
  };

  // Save custom column mapping from modal
  const handleSaveColumnMapping = (
    fileId: string,
    mappingOrFav: ColumnMappingConfig | string,
    maybeValor?: string
  ) => {
    const mapping: ColumnMappingConfig = typeof mappingOrFav === 'string'
      ? { favorecidoCol: mappingOrFav, valorCol: maybeValor || '' }
      : mappingOrFav;

    hasUserChangesRef.current = true;
    let targetUpdatedFile: FileData | null = null;
    const updated = filesRef.current.map((f) => {
      if (f.id === fileId) {
        const up: FileData = {
          ...f,
          detectedFavorecidoCol: mapping.favorecidoCol,
          detectedValorCol: mapping.valorCol,
          stage: mapping.stage || f.stage,
          detectedCnpjCol: mapping.cnpjCol || undefined,
          detectedSituacaoCol: mapping.situacaoCol || undefined,
          detectedSituacaoObCol: mapping.situacaoObCol || (f as any).detectedSituacaoObCol || undefined,
          detectedNumeroCol: mapping.numeroCol || undefined,
          detectedPpCol: mapping.numeroCol || undefined,
          detectedObCol: mapping.obCol || undefined,
          detectedNotaEmpenhoCol: mapping.notaEmpenhoCol || undefined,
          detectedFavorecidoNECol: mapping.favorecidoNECol || undefined,
          detectedProcessoCol: mapping.processoCol || undefined,
          detectedFonteCol: mapping.fonteCol || undefined,
          detectedNaturezaCol: mapping.naturezaCol || undefined,
          detectedDataCol: mapping.dataCol || undefined,
          detectedCompetenciaCol: mapping.competenciaCol || undefined,
          detectedCeCol: mapping.ceCol || undefined,
          detectedCategorizacaoCol: mapping.categorizacaoCol || undefined,
          detectedDataAceiteCol: mapping.dataAceiteCol || undefined,
          detectedDataVencimentoCol: mapping.dataVencimentoCol || undefined,
          detectedIdJustificativaCol: mapping.idJustificativaCol || undefined,
          detectedNfCol: mapping.nfCol || undefined,
        };
        targetUpdatedFile = up;
        return up;
      }
      return f;
    });
    filesRef.current = updated;
    setFiles(updated);

    // Re-extrai OB items EXCLUSIVAMENTE se o arquivo atualizado for planilha de Ordem Bancária (nunca base_pps)
    let targetOBs = ordensBancariasList;
    if (targetUpdatedFile) {
      const uf: FileData = targetUpdatedFile;
      if (
        uf.stage !== 'base_pps' &&
        (uf.stage === 'ordem_bancaria' || isObFileName(uf.fileName))
      ) {
        const reExtracted = extractOrdensBancariasFromFileData(uf);
        if (reExtracted.length > 0) {
          targetOBs = reExtracted;
          handleUpdateOrdensBancariasList(reExtracted, uf.fileName);
        }
      }
    }

    invalidateObPpStatusCache();
    const newMetrics = processUploadedFiles(updated, targetOBs);
    const enriched = applyEnrichment(newMetrics, targetOBs, updated);
    setMetrics(enriched);
    saveAppState(updated, lastProcessedAt || new Date());
    triggerAlertAnalysis(updated, targetOBs);
    if (session?.role === 'admin') {
      cloudSyncService.pushToCloud(updated, targetOBs, ordensBancariasFileNameRef.current, enriched).catch((e) => {
        console.warn('Auto-save na nuvem mapeamento de colunas:', e);
      });
    }
  };

  const activeMappingFile = files.find((f) => f.id === activeMappingFileId) || null;

  // Aguarda verificação inicial da autenticação Firebase e do papel no servidor
  if (!isAuthReady) {
    return <AppLoadingScreen message="Verificando autenticação de acesso..." />;
  }

  // Se não houver sessão ativa, renderiza tela institucional de login
  if (!session) {
    return (
      <LoginScreen
        onLoginSuccess={async (newSession) => {
          setSession(newSession);
          setIsInitialBootLoading(true);
          setBootLoadingMessage('Sincronizando informações do painel...');
          setIsProcessing(true);
          setProcessingMessage('Carregando dados atualizados...');
          try {
            await cloudSyncService.pullFromCloud(false);
          } catch (err) {
            console.warn('Erro ao sincronizar dados após login:', err);
          } finally {
            setIsProcessing(false);
            setIsInitialBootLoading(false);
          }
        }}
      />
    );
  }

  // Tela de carregamento institucional enquanto busca dados iniciais locais ou da nuvem
  if (!isStorageLoaded || isInitialBootLoading) {
    return (
      <AppLoadingScreen
        message={bootLoadingMessage || processingMessage || 'Carregando base de dados financeira...'}
        progress={processingProgress > 0 ? processingProgress : undefined}
      />
    );
  }

  return (
    <div className="min-h-screen bg-slate-50 text-slate-900 font-sans flex flex-col overflow-x-clip antialiased">
      {/* Global Processing Animated Indicator */}
      {isProcessing && (
        <div className="fixed top-4 left-1/2 -translate-x-1/2 z-[99999] pointer-events-none animate-in fade-in slide-in-from-top-3 duration-200">
          <div className="flex items-center gap-2.5 px-4 py-2 bg-white text-slate-800 rounded-xl shadow-lg border border-emerald-200 text-xs font-medium">
            <div className="w-3.5 h-3.5 border-2 border-emerald-200 border-t-emerald-600 rounded-full animate-spin shrink-0" />
            <span>{processingMessage || 'Processando dados...'}</span>
          </div>
        </div>
      )}

      {/* 1. Retractable Left Sidebar (Drawer) */}
      <Sidebar
        isOpen={isSidebarOpen}
        onClose={() => setIsSidebarOpen(false)}
        activeTab={activeTab}
        setActiveTab={handleTabChange}
        userRole={session?.role}
        userName={session?.displayName}
      />

      {/* 2. Main Content Area (100% Width) */}
      <div className="flex-1 flex flex-col min-w-0 w-full min-h-screen">
        
        {/* Header */}
        <Header
          activeTab={activeTab}
          onToggleSidebar={() => setIsSidebarOpen((prev) => !prev)}
          onExportStandaloneHtml={downloadStandaloneHtmlFile}
          onClearData={handleClearData}
          onSaveData={handleSaveData}
          onOpenNotifications={() => setIsModalNotificacoesOpen(true)}
          unreadAlertsCount={alertBadgeSummary.highMediumGroupCount}
          alertsTooltip={alertBadgeSummary.tooltipText}
          isProcessed={metrics.isProcessed}
          lastProcessedAt={lastProcessedAt}
          driveState={driveState}
          onConnectDrive={handleConnectDrive}
          onDisconnectDrive={handleDisconnectDrive}
          onSyncDriveNow={handleSyncDriveNow}
          isDriveSyncing={isDriveSyncing}
          cloudSyncState={cloudSyncState}
          isProcessing={isProcessing}
          processingProgress={processingProgress}
          processingMessage={processingMessage}
          userRole={session?.role}
          userName={session?.displayName}
          onLogout={handleLogout}
        />

        {/* Dynamic Workspace */}
        <main className="p-4 sm:p-6 md:p-8 space-y-6 w-full max-w-[1600px] mx-auto flex-1 cls-stable">
          <ErrorBoundary key={activeTab} fallbackTitle="Falha ao carregar o módulo selecionado">
            <div className="space-y-6 cls-stable">
              {activeTab === 'painel' && (
                <div className="space-y-6 animate-in fade-in-50 duration-150">
                  {!metrics.isProcessed ? (
                    <EmptyState
                      className="max-w-2xl mx-auto my-8"
                      icon={<FileSpreadsheet className="w-6 h-6 text-emerald-700" />}
                      title="Nenhuma planilha importada"
                      description="Importe a Base de PPs, as filas de liquidação (Obedece e Não obedece) e o relatório de Ordens Bancárias para visualizar o consolidado."
                      action={
                        session?.role === 'admin' ? (
                          <UiButton
                            variant="primary"
                            onClick={() => handleTabChange('importacoes')}
                          >
                            <span>Ir para Importações</span>
                            <ArrowRight className="w-4 h-4" />
                          </UiButton>
                        ) : (
                          <span className="text-xs text-slate-500">
                            Aguardando publicação de dados pelo administrador.
                          </span>
                        )
                      }
                    />
                  ) : (
                    <>
                      {/* KPI Cards */}
                      <KpiCards
                        metrics={metrics}
                        files={files}
                        ordensBancariasList={ordensBancariasList}
                        ordensBancariasFileName={ordensBancariasFileName}
                      />

                      {/* Idade das liquidações na fila (colapsável) */}
                      <NlAgingCollapsibleCard
                        files={files}
                        onOpenCompanyAudit={(s) => setAuditedSupplier(s)}
                      />

                      {/* Clean Main Creditors Table */}
                      <DetailedConsolidationTable
                        metrics={metrics}
                        files={files}
                        ordensBancariasList={ordensBancariasList}
                        onOpenCompanyAudit={(s) => setAuditedSupplier(s)}
                      />
                    </>
                  )}
                </div>
              )}

              <Suspense fallback={<PageSkeleton />}>
                {activeTab === 'historico_metas' && (
                  <div className="space-y-8 animate-in fade-in-50 duration-150">
                    <HistoricoMetasView
                      metrics={metrics}
                      files={files}
                      ordensBancariasList={ordensBancariasList}
                      onOpenCompanyAudit={(s) => setAuditedSupplier(s)}
                      onNavigateToTab={handleTabChange}
                    />
                  </div>
                )}

                {activeTab === 'pagamentos_fonte' && (
                  <div className="space-y-8 animate-in fade-in-50 duration-150">
                    <PagamentosPorFonteView
                      files={files}
                      ordensBancariasList={ordensBancariasList}
                      ordensBancariasFileName={ordensBancariasFileName}
                      onUpdateOrdensBancariasList={handleUpdateOrdensBancariasList}
                      onOpenCompanyAudit={(s) => setAuditedSupplier(s)}
                      onOpenConsultaObs={handleOpenConsultaObs}
                      onNavigateToImportacoes={() => handleTabChange('importacoes')}
                      onOpenColumnMapModal={(fileId) => setActiveMappingFileId(fileId)}
                      onFileUpload={handleFileUpload}
                    />
                  </div>
                )}

                {activeTab === 'consulta_obs' && (
                  <div className="space-y-8 animate-in fade-in-50 duration-150">
                    <ConsultaObsView
                      isAdmin={session?.role === 'admin'}
                      initialFilter={consultaObsFilter}
                      onClearInitialFilter={() => setConsultaObsFilter(null)}
                      onNavigateToImportacoes={() => handleTabChange('importacoes')}
                    />
                  </div>
                )}

                {activeTab === 'publicacao' && (
                  <div className="space-y-8 animate-in fade-in-50 duration-150">
                    <PublicacaoView
                      files={files}
                      ordensBancariasList={ordensBancariasList}
                      onFileUpload={handleFileUpload}
                      onNavigateToImportacoes={() => handleTabChange('importacoes')}
                    />
                  </div>
                )}

                {activeTab === 'para_publicar' && (
                  <div className="space-y-8 animate-in fade-in-50 duration-150">
                    <ParaPublicarView />
                  </div>
                )}

                {activeTab === 'recorrencia' && (
                  <div className="space-y-8 animate-in fade-in-50 duration-150">
                    <RecorrenciaView metrics={metrics} files={files} />
                  </div>
                )}

                {activeTab === 'fornecedores_mes' && (
                  <div className="space-y-8 animate-in fade-in-50 duration-150">
                    <FornecedoresMesView
                      metrics={metrics}
                      files={files}
                      ordensBancariasList={ordensBancariasList}
                      onOpenCompanyAudit={(s) => setAuditedSupplier(s)}
                      onNavigateToTab={(tab) => handleTabChange(tab)}
                    />
                  </div>
                )}

                {activeTab === 'categorias' && (
                  <div className="space-y-8 animate-in fade-in-50 duration-150">
                    <CategoriasView
                      metrics={metrics}
                      files={files}
                      ordensBancariasList={ordensBancariasList}
                    />
                  </div>
                )}

                {activeTab === 'importacoes' && (
                  <div className="space-y-8 animate-in fade-in-50 duration-150">
                    <ImportacoesView
                      files={files}
                      onFileUpload={handleFileUpload}
                      onRemoveFile={handleRemoveFile}
                      onChangeFileStage={handleChangeFileStage}
                      onProcessData={handleProcessData}
                      onSaveData={handleSaveData}
                      onOpenColumnMapModal={(fileId) => setActiveMappingFileId(fileId)}
                      isProcessing={isProcessing}
                      metrics={metrics}
                      onNavigateToTab={(tab) => handleTabChange(tab)}
                      ordensBancariasList={ordensBancariasList}
                      ordensBancariasFileName={ordensBancariasFileName}
                      onUpdateOrdensBancariasList={handleUpdateOrdensBancariasList}
                      onObDetalheChanged={() => {
                        if (sessionRef.current?.role === 'admin') {
                          cloudSyncService
                            .pushToCloud(
                              filesRef.current,
                              ordensBancariasListRef.current,
                              ordensBancariasFileNameRef.current
                            )
                            .catch((e) => console.warn('Sync nuvem Detalhe OBs:', e));
                        }
                      }}
                    />
                  </div>
                )}
              </Suspense>
            </div>
          </ErrorBoundary>
        </main>

        {/* Footer */}
        <footer className="bg-white border-t border-slate-200 py-4 px-8 text-xs text-slate-500 flex flex-col sm:flex-row items-center justify-between gap-2">
          <span>
            <strong>Painel Financeiro - FES/SESAP</strong> — Governo do Estado do Rio Grande do Norte
          </span>
        </footer>

      </div>

      {/* Column Mapping Modal */}
      {activeMappingFileId && (
        <ColumnMappingModal
          fileData={activeMappingFile}
          onClose={() => setActiveMappingFileId(null)}
          onSaveMapping={handleSaveColumnMapping}
        />
      )}

      {/* Extrato Geral de Auditoria da Empresa Modal */}
      {auditedSupplier && (
        <Suspense fallback={null}>
          <ExtratoAuditoriaEmpresaModal
            supplier={auditedSupplier}
            initialSituacaoFiltro={auditedSupplier.initialSituacaoFiltro}
            initialObsFilter={auditedSupplier.initialObsFilter}
            initialDocSearch={auditedSupplier.initialDocSearch}
            onClose={() => setAuditedSupplier(null)}
            onOpenConsultaObs={handleOpenConsultaObs}
            files={files}
            ordensBancariasList={ordensBancariasList}
          />
        </Suspense>
      )}

      {/* Toast Alert Notification System */}
      <ToastAlertContainer onSelectToast={(t) => setSelectedToastForVerification(t)} />

      {/* Modal de Verificação / Alteração do Registro Notificado */}
      {selectedToastForVerification && (
        <Suspense fallback={null}>
          <ModalVerificacaoNotificacao
            isOpen={!!selectedToastForVerification}
            toast={selectedToastForVerification}
            files={files}
            onClose={() => setSelectedToastForVerification(null)}
            onSaveAlteration={handleSaveToastAlteration}
            onOpenCompanyAudit={(supplier) => setAuditedSupplier(supplier)}
          />
        </Suspense>
      )}

      {/* Central de Notificações / Histórico Modal */}
      {isModalNotificacoesOpen && (
        <Suspense fallback={null}>
          <ModalHistoricoNotificacoes
            isOpen={isModalNotificacoesOpen}
            onClose={() => setIsModalNotificacoesOpen(false)}
            onSelectToast={(t) => setSelectedToastForVerification(t)}
            onOpenCompanyAudit={(supplier, initialObsFilter, initialDocSearch) => {
              setIsModalNotificacoesOpen(false);
              setAuditedSupplier({
                ...supplier,
                initialObsFilter,
                initialDocSearch,
              });
            }}
            files={files}
            ordensBancariasList={ordensBancariasList}
            ordensBancariasFileName={ordensBancariasFileName}
            pendencias={computedPendencias}
          />
        </Suspense>
      )}

    </div>
  );
}

export default App;
