import React, { useEffect } from 'react';
import {
  CalendarCheck,
  FileText,
  Landmark,
  LayoutDashboard,
  Repeat,
  Search,
  Send,
  ShieldCheck,
  Tags,
  TrendingUp,
  Upload,
  User,
  X,
} from 'lucide-react';
import { UserRole } from '../utils/authService';

interface SidebarProps {
  isOpen: boolean;
  onClose: () => void;
  activeTab: string;
  setActiveTab: (tab: string) => void;
  userRole?: UserRole;
  userName?: string;
}

export const Sidebar: React.FC<SidebarProps> = ({
  isOpen,
  onClose,
  activeTab,
  setActiveTab,
  userRole,
  userName,
}) => {
  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && isOpen) {
        onClose();
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, [isOpen, onClose]);

  const menuItems = [
    { id: 'painel', label: 'Painel Geral', Icon: LayoutDashboard },
    { id: 'historico_metas', label: 'Histórico 6 Meses & Metas', Icon: TrendingUp },
    { id: 'pagamentos_fonte', label: 'Pagamentos por Fonte', Icon: Landmark },
    { id: 'consulta_obs', label: 'Consulta de OBs', Icon: Search },
    { id: 'publicacao', label: 'Publicação', Icon: FileText },
    { id: 'para_publicar', label: 'Para Publicar', Icon: Send },
    { id: 'fornecedores_mes', label: 'Fornecedores do Mês', Icon: CalendarCheck },
    { id: 'recorrencia', label: 'Recorrência', Icon: Repeat },
    { id: 'categorias', label: 'Categorias & Classificação', Icon: Tags },
    ...(userRole === 'viewer' ? [] : [{ id: 'importacoes', label: 'Importações', Icon: Upload }]),
  ];

  const displayUser = userName || (userRole === 'admin' ? 'Administrador' : 'Modo Consulta');
  const displayRole = userRole === 'admin' ? 'Administrador' : 'Consulta';

  return (
    <>
      {/* Backdrop overlay */}
      <div
        onClick={onClose}
        className={`fixed inset-0 bg-slate-900/35 backdrop-blur-[2px] z-40 transition-opacity duration-200 ${
          isOpen ? 'opacity-100 pointer-events-auto' : 'opacity-0 pointer-events-none'
        }`}
        aria-hidden="true"
      />

      {/* Off-Canvas Sidebar Drawer */}
      <aside
        aria-label="Navegação principal"
        className={`fixed top-0 left-0 bottom-0 w-72 max-w-[85vw] bg-white text-slate-800 flex flex-col justify-between h-screen overflow-y-auto border-r border-slate-200 shadow-xl z-50 transform transition-transform duration-200 ease-out ${
          isOpen ? 'translate-x-0' : '-translate-x-full'
        }`}
      >
        <div>
          {/* Brand Header */}
          <div className="px-5 h-16 border-b border-slate-200 flex items-center justify-between">
            <div className="flex items-center gap-3 min-w-0">
              <div className="w-9 h-9 rounded-lg bg-emerald-50 border border-emerald-200 text-emerald-700 flex items-center justify-center shrink-0">
                <ShieldCheck className="w-5 h-5" />
              </div>
              <div className="min-w-0">
                <p className="text-sm font-semibold text-slate-900 truncate">
                  Painel Financeiro
                </p>
                <p className="text-xs text-emerald-700 font-medium truncate">
                  FES / SESAP
                </p>
              </div>
            </div>

            <button
              type="button"
              onClick={onClose}
              className="p-1.5 text-slate-500 hover:text-slate-800 hover:bg-slate-100 rounded-lg transition-colors cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600/40"
              title="Fechar menu"
              aria-label="Fechar menu"
            >
              <X className="w-5 h-5" />
            </button>
          </div>

          {/* Navigation */}
          <nav className="p-3 space-y-1">
            {menuItems.map(({ id, label, Icon }) => {
              const isActive = activeTab === id;
              return (
                <button
                  key={id}
                  type="button"
                  onClick={() => {
                    setActiveTab(id);
                    onClose();
                  }}
                  aria-current={isActive ? 'page' : undefined}
                  className={`relative w-full text-left px-3.5 py-2.5 rounded-lg text-sm flex items-center gap-3 transition-colors cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600/40 ${
                    isActive
                      ? 'bg-emerald-50 text-emerald-800 font-semibold'
                      : 'text-slate-600 hover:text-slate-900 hover:bg-slate-50 font-medium'
                  }`}
                >
                  {isActive && (
                    <span
                      aria-hidden="true"
                      className="absolute left-0 top-1.5 bottom-1.5 w-[3px] rounded-r bg-emerald-600"
                    />
                  )}
                  <Icon
                    className={`w-4 h-4 shrink-0 ${
                      isActive ? 'text-emerald-700' : 'text-slate-400'
                    }`}
                  />
                  <span className="truncate">{label}</span>
                </button>
              );
            })}
          </nav>
        </div>

        {/* Footer: usuário e versão */}
        <div className="p-4 border-t border-slate-200 bg-slate-50/80 space-y-3">
          {userRole && (
            <div className="flex items-center gap-2.5 min-w-0">
              <div
                className={`w-8 h-8 rounded-lg flex items-center justify-center shrink-0 ${
                  userRole === 'admin'
                    ? 'bg-emerald-100 text-emerald-700'
                    : 'bg-sky-100 text-sky-700'
                }`}
              >
                <User className="w-4 h-4" />
              </div>
              <div className="min-w-0">
                <p className="text-xs font-semibold text-slate-800 truncate">{displayUser}</p>
                <p className="text-xs text-slate-500 truncate">{displayRole}</p>
              </div>
            </div>
          )}

          <div className="flex items-center justify-between text-xs text-slate-500 pt-2 border-t border-slate-200/80">
            <span>FES / SESAP · RN</span>
            <span className="tabular-nums">v2.4</span>
          </div>
        </div>
      </aside>
    </>
  );
};
