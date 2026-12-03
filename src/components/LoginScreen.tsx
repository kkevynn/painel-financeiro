import React, { useState } from 'react';
import { ShieldCheck, Eye, EyeOff, Lock, User, LogIn, AlertCircle, Loader2, CheckCircle2 } from 'lucide-react';
import { authService, AuthSession } from '../utils/authService';

interface LoginScreenProps {
  onLoginSuccess: (session: AuthSession) => void;
}

export const LoginScreen: React.FC<LoginScreenProps> = ({ onLoginSuccess }) => {
  const [username, setUsername] = useState('');
  const [password, setPassword] = useState('');
  const [showPassword, setShowPassword] = useState(false);
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [isLoading, setIsLoading] = useState(false);
  const [isSuccess, setIsSuccess] = useState(false);

  const handleSubmit = async (e: React.FormEvent) => {
    e.preventDefault();
    if (isLoading || isSuccess) return;
    setErrorMessage(null);

    if (!username.trim()) {
      setErrorMessage('Por favor, informe o nome de usuário.');
      return;
    }
    if (!password) {
      setErrorMessage('Por favor, informe a senha.');
      return;
    }

    setIsLoading(true);
    try {
      const result = await authService.login(username, password);

      if (result.success && result.session) {
        setIsLoading(false);
        setIsSuccess(true);
        const session = result.session;
        setTimeout(() => {
          onLoginSuccess(session);
        }, 650);
      } else {
        setIsLoading(false);
        setErrorMessage(result.error || 'Usuário ou senha inválidos. Verifique suas credenciais.');
      }
    } catch {
      setIsLoading(false);
      setErrorMessage('Erro ao conectar com o serviço de autenticação. Tente novamente.');
    }
  };

  return (
    <div className="min-h-screen w-full bg-[#04140e] flex items-center justify-center p-4 sm:p-6 relative overflow-hidden font-sans">
      {/* Background Decorative Gradients */}
      <div className="absolute -top-32 -left-32 w-96 h-96 bg-emerald-600/10 rounded-full blur-3xl pointer-events-none" />
      <div className="absolute -bottom-32 -right-32 w-96 h-96 bg-teal-500/10 rounded-full blur-3xl pointer-events-none" />

      {/* Main Login Card */}
      <div
        className={`w-full max-w-md bg-[#061d15] border border-emerald-800/60 rounded-3xl p-8 sm:p-10 shadow-2xl relative z-10 text-white transition-all duration-500 ${
          isSuccess
            ? 'scale-105 opacity-0 delay-150 pointer-events-none'
            : 'animate-in fade-in zoom-in-95 duration-500'
        }`}
      >
        {/* Brand Header */}
        <div className="flex flex-col items-center text-center mb-8">
          <div className="relative mb-4">
            <div className="absolute -inset-1.5 rounded-2xl bg-emerald-500/25 blur-lg animate-pulse pointer-events-none" />
            <div className="relative w-16 h-16 rounded-2xl bg-gradient-to-tr from-emerald-500 to-teal-400 p-0.5 shadow-xl shadow-emerald-500/20 flex items-center justify-center">
              <div className="w-full h-full bg-[#061d15] rounded-[14px] flex items-center justify-center">
                <ShieldCheck className="w-8 h-8 text-emerald-400 animate-pulse drop-shadow-[0_0_8px_rgba(52,211,153,0.45)]" />
              </div>
            </div>
          </div>
          <h1 className="text-xl sm:text-2xl font-black text-white tracking-tight">
            Painel Financeiro - FES
          </h1>
          <p className="text-xs text-emerald-300/80 font-medium mt-1">
            SESAP - Secretaria de Estado da Saúde Pública
          </p>
        </div>

        {/* Error Feedback */}
        {errorMessage && (
          <div className="mb-6 p-3.5 bg-rose-950/60 border border-rose-800/70 rounded-xl text-rose-200 text-xs flex items-center gap-2.5 animate-in fade-in duration-150">
            <AlertCircle className="w-4 h-4 shrink-0 text-rose-400" />
            <span>{errorMessage}</span>
          </div>
        )}

        {/* Login Form */}
        <form onSubmit={handleSubmit} className="space-y-5">
          {/* Usuário Input */}
          <div>
            <label className="block text-xs font-bold text-emerald-200 mb-1.5 uppercase tracking-wider">
              Usuário
            </label>
            <div className="relative">
              <div className="absolute inset-y-0 left-0 pl-3.5 flex items-center pointer-events-none text-emerald-400/60">
                <User className="w-4 h-4" />
              </div>
              <input
                type="text"
                value={username}
                onChange={(e) => setUsername(e.target.value)}
                placeholder=""
                autoComplete="username"
                className="w-full pl-10 pr-4 py-2.5 bg-[#03100b] border border-emerald-900/80 rounded-xl text-sm text-white placeholder-emerald-600/50 focus:outline-hidden focus:border-emerald-500 focus:ring-1 focus:ring-emerald-500 transition"
              />
            </div>
          </div>

          {/* Senha Input */}
          <div>
            <label className="block text-xs font-bold text-emerald-200 mb-1.5 uppercase tracking-wider">
              Senha
            </label>
            <div className="relative">
              <div className="absolute inset-y-0 left-0 pl-3.5 flex items-center pointer-events-none text-emerald-400/60">
                <Lock className="w-4 h-4" />
              </div>
              <input
                type={showPassword ? 'text' : 'password'}
                value={password}
                onChange={(e) => setPassword(e.target.value)}
                placeholder="Digite sua senha"
                autoComplete="current-password"
                className="w-full pl-10 pr-11 py-2.5 bg-[#03100b] border border-emerald-900/80 rounded-xl text-sm text-white placeholder-emerald-600/50 focus:outline-hidden focus:border-emerald-500 focus:ring-1 focus:ring-emerald-500 transition"
              />
              <button
                type="button"
                onClick={() => setShowPassword(!showPassword)}
                className="absolute inset-y-0 right-0 pr-3.5 flex items-center text-emerald-400/60 hover:text-emerald-300 transition cursor-pointer"
                title={showPassword ? 'Ocultar senha' : 'Exibir senha'}
              >
                {showPassword ? <EyeOff className="w-4 h-4" /> : <Eye className="w-4 h-4" />}
              </button>
            </div>
          </div>

          {/* Submit Button */}
          <button
            type="submit"
            disabled={isLoading || isSuccess}
            className={`w-full mt-2 py-3 px-4 text-white text-sm font-bold rounded-xl transition-all duration-300 flex items-center justify-center gap-2 cursor-pointer ${
              isSuccess
                ? 'bg-emerald-500 shadow-lg shadow-emerald-500/40 ring-2 ring-emerald-300/60'
                : 'bg-emerald-600 hover:bg-emerald-500 active:scale-98 shadow-lg shadow-emerald-950/40 disabled:opacity-60'
            }`}
          >
            {isSuccess ? (
              <>
                <CheckCircle2 className="w-4 h-4" />
                <span>Acesso Liberado!</span>
              </>
            ) : isLoading ? (
              <>
                <Loader2 className="w-4 h-4 animate-spin" />
                <span>Verificando credenciais...</span>
              </>
            ) : (
              <>
                <LogIn className="w-4 h-4" />
                <span>Entrar no Painel</span>
              </>
            )}
          </button>
        </form>
      </div>
    </div>
  );
};
