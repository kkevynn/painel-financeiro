import React, { useEffect, useRef, useState } from 'react';
import {
  Bell,
  Calendar,
  Check,
  ChevronDown,
  Cloud,
  CloudOff,
  Loader2,
  LogOut,
  Menu,
  RefreshCw,
  Save,
  Settings2,
  Trash2,
  User,
} from 'lucide-react';
import { GoogleDriveState } from '../utils/googleDriveService';
import { CloudSyncState } from '../utils/cloudSyncService';
import { UserRole } from '../utils/authService';
import { Badge, StatusDot } from './common/ui';

interface HeaderProps {
  activeTab: string;
  onToggleSidebar?: () => void;
  onExportStandaloneHtml: () => void;
  onClearData: () => void;
  onSaveData?: () => Promise<void> | void;
  onOpenNotifications?: () => void;
  unreadAlertsCount?: number;
  alertsTooltip?: string;
  isProcessed: boolean;
  lastProcessedAt?: Date | string | null;

  // Google Drive & Sheets Integration
  driveState?: GoogleDriveState;
  onConnectDrive?: () => Promise<void> | void;
  onDisconnectDrive?: () => void;
  onSyncDriveNow?: () => Promise<void> | void;
  isDriveSyncing?: boolean;

  // Cloud Multi-Device Synchronization (Tablet & PC)
  cloudSyncState?: CloudSyncState;

  // Discreet Progress Bar
  isProcessing?: boolean;
  processingProgress?: number;
  processingMessage?: string;

  // RBAC Profile & Session
  userRole?: UserRole;
  userName?: string;
  onLogout?: () => void;
}

const TAB_TITLES: Record<string, string> = {
  painel: 'Painel Geral',
  historico_metas: 'Histórico 6 Meses & Metas',
  pagamentos_fonte: 'Pagamentos por Fonte',
  consulta_obs: 'Consulta de OBs',
  publicacao: 'Publicação',
  para_publicar: 'Para Publicar',
  fornecedores_mes: 'Fornecedores do Mês',
  recorrencia: 'Fornecedores Recorrentes',
  categorias: 'Categorias & Classificação',
  importacoes: 'Importações',
};

export const Header: React.FC<HeaderProps> = ({
  activeTab,
  onToggleSidebar,
  onClearData,
  onSaveData,
  onOpenNotifications,
  unreadAlertsCount,
  alertsTooltip,
  isProcessed,
  lastProcessedAt,
  driveState,
  onConnectDrive,
  onDisconnectDrive,
  onSyncDriveNow,
  isDriveSyncing,
  isProcessing,
  processingProgress,
  processingMessage,
  userRole,
  userName,
  onLogout,
}) => {
  const [isSaving, setIsSaving] = useState(false);
  const [savedNotification, setSavedNotification] = useState(false);
  const [confirmClear, setConfirmClear] = useState(false);
  const [dataMenuOpen, setDataMenuOpen] = useState(false);
  const [userMenuOpen, setUserMenuOpen] = useState(false);

  const dataMenuRef = useRef<HTMLDivElement>(null);
  const userMenuRef = useRef<HTMLDivElement>(null);

  const isAdmin = userRole !== 'viewer';
  const activeTitle = TAB_TITLES[activeTab] || TAB_TITLES.painel;

  useEffect(() => {
    const handleOutside = (e: MouseEvent) => {
      if (dataMenuRef.current && !dataMenuRef.current.contains(e.target as Node)) {
        setDataMenuOpen(false);
        setConfirmClear(false);
      }
      if (userMenuRef.current && !userMenuRef.current.contains(e.target as Node)) {
        setUserMenuOpen(false);
      }
    };
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        setDataMenuOpen(false);
        setUserMenuOpen(false);
        setConfirmClear(false);
      }
    };
    document.addEventListener('mousedown', handleOutside);
    document.addEventListener('keydown', handleKey);
    return () => {
      document.removeEventListener('mousedown', handleOutside);
      document.removeEventListener('keydown', handleKey);
    };
  }, []);

  const formattedUpdateDate = React.useMemo(() => {
    if (!lastProcessedAt) return 'Sem atualização';
    const d = typeof lastProcessedAt === 'string' ? new Date(lastProcessedAt) : lastProcessedAt;
    if (isNaN(d.getTime())) return 'Sem atualização';
    const datePart = d.toLocaleDateString('pt-BR', {
      day: '2-digit',
      month: '2-digit',
      year: '2-digit',
    });
    const timePart = d.toLocaleTimeString('pt-BR', {
      hour: '2-digit',
      minute: '2-digit',
    });
    return `${datePart} ${timePart}`;
  }, [lastProcessedAt]);

  const handleSaveClick = async () => {
    if (onSaveData && !isSaving) {
      setIsSaving(true);
      try {
        await onSaveData();
        setSavedNotification(true);
        setTimeout(() => setSavedNotification(false), 2500);
      } finally {
        setIsSaving(false);
      }
    }
  };

  const displayName = userName || (userRole === 'admin' ? 'Administrador' : 'Modo Consulta');
  const roleLabel = userRole === 'admin' ? 'Administrador' : 'Consulta';

  return (
    <header className="bg-white border-b border-slate-200 sticky top-0 z-30 px-4 sm:px-6 h-16 flex items-center cls-stable">
      <div className="w-full flex items-center justify-between gap-3 min-w-0">
        {/* Esquerda: menu lateral + título em linha única */}
        <div className="flex items-center gap-3 min-w-0">
          {onToggleSidebar && (
            <button
              type="button"
              onClick={onToggleSidebar}
              className="p-2 rounded-lg text-slate-600 hover:text-slate-900 hover:bg-slate-100 border border-slate-200 transition-colors cursor-pointer shrink-0 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600/40"
              title="Abrir menu de navegação"
              aria-label="Abrir menu de navegação"
            >
              <Menu className="w-5 h-5" />
            </button>
          )}

          <h1 className="text-base sm:text-lg font-semibold text-slate-900 tracking-tight truncate">
            {activeTitle}
          </h1>
        </div>

        {/* Direita: apenas o essencial em linha única até 1024px */}
        <div className="flex items-center gap-2 lg:gap-3 shrink-0">
          {/* Selo discreto de atualização */}
          {isProcessing ? (
            <div className="hidden lg:flex items-center gap-2 px-3 py-1.5 rounded-lg bg-emerald-50 border border-emerald-200 text-xs font-medium text-emerald-800 whitespace-nowrap tabular-nums">
              <RefreshCw className="w-3.5 h-3.5 animate-spin text-emerald-600 shrink-0" />
              <span className="max-w-[200px] truncate">
                {processingMessage || 'Atualizando...'}
              </span>
              {typeof processingProgress === 'number' && (
                <span>{processingProgress}%</span>
              )}
            </div>
          ) : (
            <div
              className="hidden lg:flex items-center gap-1.5 text-xs text-slate-500 whitespace-nowrap tabular-nums px-2 py-1"
              title={`Atualizado em: ${formattedUpdateDate}`}
            >
              <Calendar className="w-3.5 h-3.5 text-slate-400 shrink-0" />
              <span>Atualizado em {formattedUpdateDate}</span>
            </div>
          )}

          {/* Drive conectado (pequeno ponto verde com texto — somente admin em telas >= 1024px) */}
          {isAdmin && driveState && (
            <div className="hidden lg:flex items-center">
              {driveState.isConnected ? (
                <StatusDot
                  tone="emerald"
                  label="Drive conectado"
                  title={`Conta Google conectada: ${driveState.userEmail || 'ativa'}`}
                  className="px-2 py-1 text-slate-600"
                />
              ) : (
                <button
                  type="button"
                  onClick={onConnectDrive}
                  disabled={driveState.status === 'connecting'}
                  className="inline-flex items-center gap-1.5 px-2.5 py-1.5 rounded-lg text-xs font-medium text-slate-600 hover:text-slate-900 hover:bg-slate-100 transition-colors cursor-pointer whitespace-nowrap focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600/40"
                  title="Conectar Conta Google para sincronização"
                >
                  {driveState.status === 'connecting' ? (
                    <Loader2 className="w-3.5 h-3.5 animate-spin text-emerald-600" />
                  ) : (
                    <Cloud className="w-3.5 h-3.5 text-slate-500" />
                  )}
                  <span>{driveState.status === 'connecting' ? 'Conectando...' : 'Conectar Drive'}</span>
                </button>
              )}
            </div>
          )}

          {/* Pendências abertas e histórico de alertas */}
          {onOpenNotifications && (
            <button
              type="button"
              onClick={onOpenNotifications}
              className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-200 transition-colors cursor-pointer whitespace-nowrap focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600/40"
              title={alertsTooltip || 'Central de pendências abertas e histórico de eventos'}
              aria-label="Abrir central de pendências e alertas"
            >
              <Bell className="w-4 h-4 text-slate-600 shrink-0" />
              <span className="hidden sm:inline">Alertas</span>
              {typeof unreadAlertsCount === 'number' && unreadAlertsCount > 0 && (
                <Badge tone="amber">{unreadAlertsCount}</Badge>
              )}
            </button>
          )}

          {/* Menu "Dados" (ações administrativas: Salvar, Conciliação, Drive, Limpar tudo) */}
          {isAdmin && (
            <div ref={dataMenuRef} className="relative">
              <button
                type="button"
                onClick={() => {
                  setDataMenuOpen((v) => !v);
                  setUserMenuOpen(false);
                }}
                aria-haspopup="menu"
                aria-expanded={dataMenuOpen}
                aria-label="Menu de dados e ações administrativas"
                className="inline-flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-xs font-medium text-slate-700 bg-white hover:bg-slate-50 border border-slate-200 transition-colors cursor-pointer whitespace-nowrap focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600/40"
              >
                {isSaving ? (
                  <Loader2 className="w-4 h-4 animate-spin text-emerald-600 shrink-0" />
                ) : savedNotification ? (
                  <Check className="w-4 h-4 text-emerald-600 shrink-0" />
                ) : (
                  <Settings2 className="w-4 h-4 text-slate-600 shrink-0" />
                )}
                <span className="hidden sm:inline">
                  {savedNotification ? 'Salvo' : 'Dados'}
                </span>
                <ChevronDown className="w-3.5 h-3.5 text-slate-400 shrink-0" />
              </button>

              {dataMenuOpen && (
                <div
                  role="menu"
                  className="absolute right-0 mt-2 w-72 bg-white border border-slate-200 rounded-xl shadow-lg py-1.5 z-40 animate-in fade-in duration-100"
                >
                  {/* Info secundária em telas menores (< 1024px) */}
                  <div className="lg:hidden px-3.5 py-2 border-b border-slate-100 space-y-1">
                    <p className="text-xs text-slate-500 tabular-nums">
                      Atualizado em {formattedUpdateDate}
                    </p>
                    {driveState?.isConnected && (
                      <StatusDot tone="emerald" label="Drive conectado" />
                    )}
                  </div>

                  {/* Salvar */}
                  {onSaveData && (
                    <button
                      type="button"
                      role="menuitem"
                      disabled={isSaving}
                      onClick={async () => {
                        await handleSaveClick();
                        setDataMenuOpen(false);
                      }}
                      className="w-full px-3.5 py-2.5 text-left text-sm text-slate-700 hover:bg-slate-50 hover:text-slate-900 flex items-center gap-2.5 transition-colors cursor-pointer disabled:opacity-50"
                    >
                      {isSaving ? (
                        <Loader2 className="w-4 h-4 animate-spin text-emerald-600 shrink-0" />
                      ) : (
                        <Save className="w-4 h-4 text-emerald-700 shrink-0" />
                      )}
                      <div className="min-w-0">
                        <span className="block font-medium">
                          {isSaving ? 'Salvando...' : 'Salvar e sincronizar'}
                        </span>
                        <span className="block text-xs text-slate-500">
                          Grava localmente e envia para a nuvem
                        </span>
                      </div>
                    </button>
                  )}

                  {/* Google Drive */}
                  {driveState && (
                    <>
                      <div className="my-1 border-t border-slate-100" />
                      {driveState.isConnected ? (
                        <>
                          <div className="px-3.5 py-1.5">
                            <StatusDot
                              tone="emerald"
                              label={driveState.userEmail || 'Drive conectado'}
                            />
                          </div>
                          {onSyncDriveNow && (
                            <button
                              type="button"
                              role="menuitem"
                              disabled={isDriveSyncing}
                              onClick={() => {
                                setDataMenuOpen(false);
                                onSyncDriveNow();
                              }}
                              className="w-full px-3.5 py-2 text-left text-sm text-slate-700 hover:bg-slate-50 flex items-center gap-2.5 transition-colors cursor-pointer disabled:opacity-50"
                            >
                              <RefreshCw
                                className={`w-4 h-4 text-slate-500 shrink-0 ${
                                  isDriveSyncing ? 'animate-spin text-emerald-600' : ''
                                }`}
                              />
                              <span className="font-medium">Sincronizar Drive agora</span>
                            </button>
                          )}
                          {onDisconnectDrive && (
                            <button
                              type="button"
                              role="menuitem"
                              onClick={() => {
                                setDataMenuOpen(false);
                                onDisconnectDrive();
                              }}
                              className="w-full px-3.5 py-2 text-left text-sm text-slate-700 hover:bg-slate-50 flex items-center gap-2.5 transition-colors cursor-pointer"
                            >
                              <CloudOff className="w-4 h-4 text-slate-500 shrink-0" />
                              <span className="font-medium">Desconectar Drive</span>
                            </button>
                          )}
                        </>
                      ) : (
                        onConnectDrive && (
                          <button
                            type="button"
                            role="menuitem"
                            disabled={driveState.status === 'connecting'}
                            onClick={() => {
                              setDataMenuOpen(false);
                              onConnectDrive();
                            }}
                            className="w-full px-3.5 py-2 text-left text-sm text-slate-700 hover:bg-slate-50 flex items-center gap-2.5 transition-colors cursor-pointer"
                          >
                            <Cloud className="w-4 h-4 text-emerald-700 shrink-0" />
                            <span className="font-medium">Conectar Conta Google</span>
                          </button>
                        )
                      )}
                    </>
                  )}

                  {/* Limpar tudo (confirmação em duas etapas preservada) */}
                  {isProcessed && (
                    <>
                      <div className="my-1 border-t border-slate-100" />
                      {confirmClear ? (
                        <div className="px-3.5 py-2.5 bg-rose-50/80 space-y-2">
                          <p className="text-xs font-semibold text-rose-900">
                            Limpar todos os dados do painel?
                          </p>
                          <p className="text-xs text-rose-800">
                            Esta ação remove todas as planilhas carregadas localmente e na nuvem.
                          </p>
                          <div className="flex items-center gap-2 pt-1">
                            <button
                              type="button"
                              onClick={() => {
                                setConfirmClear(false);
                                setDataMenuOpen(false);
                                onClearData();
                              }}
                              className="px-3 py-1.5 rounded-lg bg-rose-600 hover:bg-rose-700 text-white text-xs font-medium cursor-pointer transition-colors"
                            >
                              Sim, limpar tudo
                            </button>
                            <button
                              type="button"
                              onClick={() => setConfirmClear(false)}
                              className="px-3 py-1.5 rounded-lg bg-white hover:bg-slate-100 text-slate-700 border border-slate-200 text-xs font-medium cursor-pointer transition-colors"
                            >
                              Cancelar
                            </button>
                          </div>
                        </div>
                      ) : (
                        <button
                          type="button"
                          role="menuitem"
                          onClick={() => setConfirmClear(true)}
                          className="w-full px-3.5 py-2 text-left text-sm text-rose-700 hover:bg-rose-50 flex items-center gap-2.5 transition-colors cursor-pointer"
                        >
                          <Trash2 className="w-4 h-4 text-rose-600 shrink-0" />
                          <span className="font-medium">Limpar tudo</span>
                        </button>
                      )}
                    </>
                  )}
                </div>
              )}
            </div>
          )}

          {/* Menu do usuário */}
          {userRole && (
            <div ref={userMenuRef} className="relative">
              <button
                type="button"
                onClick={() => {
                  setUserMenuOpen((v) => !v);
                  setDataMenuOpen(false);
                }}
                aria-haspopup="menu"
                aria-expanded={userMenuOpen}
                aria-label="Menu do usuário"
                className="inline-flex items-center gap-2 px-2.5 py-1.5 rounded-lg text-xs font-medium text-slate-700 bg-slate-50 hover:bg-slate-100 border border-slate-200 transition-colors cursor-pointer whitespace-nowrap focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600/40"
              >
                <span
                  className={`w-6 h-6 rounded-md flex items-center justify-center shrink-0 ${
                    userRole === 'admin'
                      ? 'bg-emerald-100 text-emerald-700'
                      : 'bg-sky-100 text-sky-700'
                  }`}
                >
                  <User className="w-3.5 h-3.5" />
                </span>
                <span className="hidden md:inline max-w-[120px] truncate font-medium text-slate-800">
                  {roleLabel}
                </span>
                <ChevronDown className="w-3.5 h-3.5 text-slate-400 shrink-0" />
              </button>

              {userMenuOpen && (
                <div
                  role="menu"
                  className="absolute right-0 mt-2 w-60 bg-white border border-slate-200 rounded-xl shadow-lg py-1.5 z-40 animate-in fade-in duration-100"
                >
                  <div className="px-3.5 py-2.5 border-b border-slate-100 space-y-1">
                    <p className="text-sm font-semibold text-slate-900 truncate">{displayName}</p>
                    <StatusDot
                      tone={userRole === 'admin' ? 'emerald' : 'sky'}
                      label={userRole === 'admin' ? 'Perfil Administrador' : 'Perfil Consulta'}
                    />
                    {!isAdmin && (
                      <p className="text-xs text-slate-500 pt-1 tabular-nums lg:hidden">
                        Atualizado em {formattedUpdateDate}
                      </p>
                    )}
                  </div>

                  {onLogout && (
                    <button
                      type="button"
                      role="menuitem"
                      onClick={() => {
                        setUserMenuOpen(false);
                        onLogout();
                      }}
                      className="w-full px-3.5 py-2.5 text-left text-sm text-rose-700 hover:bg-rose-50 flex items-center gap-2.5 transition-colors cursor-pointer"
                    >
                      <LogOut className="w-4 h-4 text-rose-600 shrink-0" />
                      <span className="font-medium">Sair do sistema</span>
                    </button>
                  )}
                </div>
              )}
            </div>
          )}
        </div>
      </div>

      {/* Barra de progresso discreta durante processamento */}
      {isProcessing && (
        <div className="absolute bottom-0 left-0 right-0 h-0.5 bg-emerald-100 overflow-hidden">
          <div
            className="h-full bg-emerald-600 transition-all duration-300 ease-out"
            style={{ width: `${Math.min(100, Math.max(8, processingProgress || 100))}%` }}
          />
        </div>
      )}
    </header>
  );
};
