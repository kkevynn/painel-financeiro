import React from 'react';
import { Loader2, ShieldCheck } from 'lucide-react';

interface AppLoadingScreenProps {
  message?: string;
  subtitle?: string;
  progress?: number;
}

export const AppLoadingScreen: React.FC<AppLoadingScreenProps> = ({
  message = 'Carregando base de dados financeira...',
  subtitle = 'Preparando consolidação de fornecedores, fontes de recursos e relatórios SIGEF.',
  progress,
}) => {
  const hasDeterminateProgress = typeof progress === 'number' && progress > 0 && progress <= 100;

  return (
    <div
      className="min-h-screen w-full bg-slate-50 text-slate-900 flex flex-col items-center justify-center p-6 select-none"
      role="status"
      aria-live="polite"
      aria-label={message}
    >
      <div className="w-full max-w-md bg-white border border-slate-200 rounded-xl px-6 py-8 shadow-sm flex flex-col items-center text-center">
        <div className="w-12 h-12 rounded-xl bg-emerald-50 border border-emerald-200 text-emerald-700 flex items-center justify-center mb-4">
          <ShieldCheck className="w-6 h-6" />
        </div>

        <p className="text-xs font-medium text-emerald-700 mb-1">FES · SESAP / RN</p>
        <h1 className="text-xl font-semibold text-slate-900 tracking-tight">
          Painel Financeiro
        </h1>

        <div className="w-12 h-px bg-slate-200 my-4" />

        <div className="flex items-center justify-center gap-2 text-sm font-semibold text-slate-800">
          <Loader2 className="w-4 h-4 animate-spin text-emerald-600 shrink-0" />
          <span>{message}</span>
        </div>
        <p className="text-xs text-slate-600 mt-1.5 leading-relaxed max-w-xs">{subtitle}</p>

        <div className="w-full mt-6">
          <div className="w-full h-1.5 bg-slate-100 rounded-full overflow-hidden relative">
            {hasDeterminateProgress ? (
              <div
                className="h-full bg-emerald-600 rounded-full transition-all duration-300 ease-out"
                style={{ width: `${Math.min(100, Math.max(4, progress))}%` }}
              />
            ) : (
              <div className="h-full w-2/5 bg-emerald-600 rounded-full app-loading-bar" />
            )}
          </div>
          {hasDeterminateProgress && (
            <p className="mt-2 text-xs font-medium text-slate-600 tabular-nums">
              {Math.round(progress)}%
            </p>
          )}
        </div>
      </div>

      <p className="mt-5 text-xs text-slate-500">
        Fundo Estadual de Saúde do Rio Grande do Norte
      </p>
    </div>
  );
};
