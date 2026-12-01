import React from 'react';
import { ShieldCheck } from 'lucide-react';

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
      className="min-h-screen w-full bg-[#04140e] text-white flex flex-col items-center justify-center p-6 relative overflow-hidden select-none"
      role="status"
      aria-live="polite"
      aria-label={message}
    >
      {/* Subtle institutional ambient glow */}
      <div
        className="pointer-events-none absolute inset-0"
        style={{
          background:
            'radial-gradient(circle at 50% 38%, rgba(16, 185, 129, 0.14) 0%, rgba(6, 29, 21, 0.55) 45%, rgba(4, 20, 14, 1) 80%)',
        }}
      />

      {/* Main Institutional Loading Surface */}
      <div className="relative z-10 w-full max-w-md bg-[#061d15]/95 border border-emerald-800/50 rounded-3xl px-8 py-10 shadow-2xl shadow-black/50 flex flex-col items-center text-center">
        {/* Emblem with refined orbital spinner */}
        <div className="relative w-20 h-20 flex items-center justify-center mb-6">
          <div className="absolute inset-0 rounded-full border-2 border-emerald-500/15" />
          <div className="absolute inset-0 rounded-full border-2 border-transparent border-t-emerald-400 border-r-emerald-500/60 animate-spin" />
          <div className="w-14 h-14 rounded-2xl bg-emerald-500/10 border border-emerald-400/25 flex items-center justify-center shadow-inner">
            <ShieldCheck className="w-7 h-7 text-emerald-400" strokeWidth={1.8} />
          </div>
        </div>

        {/* Institutional identity */}
        <p className="text-[11px] font-bold uppercase tracking-[0.22em] text-emerald-400/85 mb-1.5">
          FES • SESAP / RN
        </p>
        <h1 className="text-2xl font-bold text-white tracking-tight">
          Painel Financeiro
        </h1>

        <div className="w-12 h-px bg-emerald-700/60 my-5" />

        {/* Dynamic loading message */}
        <p className="text-sm font-bold text-emerald-50 leading-snug">
          {message}
        </p>
        <p className="text-xs text-emerald-200/65 mt-2 leading-relaxed max-w-xs">
          {subtitle}
        </p>

        {/* Progress track */}
        <div className="w-full mt-7">
          <div className="w-full h-1.5 bg-emerald-950 rounded-full overflow-hidden border border-emerald-800/40 relative">
            {hasDeterminateProgress ? (
              <div
                className="h-full bg-gradient-to-r from-emerald-500 to-teal-300 rounded-full transition-all duration-300 ease-out"
                style={{ width: `${Math.min(100, Math.max(4, progress))}%` }}
              />
            ) : (
              <div className="h-full w-2/5 bg-gradient-to-r from-emerald-600 via-emerald-400 to-teal-300 rounded-full app-loading-bar" />
            )}
          </div>
          {hasDeterminateProgress && (
            <p className="mt-2 text-[11px] font-bold text-emerald-300/80 tabular-nums">
              {Math.round(progress)}%
            </p>
          )}
        </div>
      </div>

      {/* Institutional footer note */}
      <p className="relative z-10 mt-6 text-[11px] text-emerald-200/40 tracking-wide">
        Fundo Estadual de Saúde do Rio Grande do Norte
      </p>
    </div>
  );
};
