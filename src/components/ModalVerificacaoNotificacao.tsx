import React, { useState, useEffect, useRef } from 'react';
import {
  X,
  ArrowRight,
  Save,
  Check,
  ExternalLink,
  ShieldCheck,
} from 'lucide-react';
import { ToastAlert, FileData } from '../types';
import { formatBRL, parseCurrencyValue } from '../utils/excelParser';
import { toastAlertService } from '../utils/toastAlertService';
import { isAdmin } from '../utils/authService';
import { Badge, StatusDot, UiButton } from './common/ui';

interface ModalVerificacaoNotificacaoProps {
  toast: ToastAlert | null;
  isOpen: boolean;
  onClose: () => void;
  files: FileData[];
  onSaveAlteration: (
    toast: ToastAlert,
    changes: {
      situacao: string;
      valor?: number;
      observacao?: string;
    }
  ) => void;
  onOpenCompanyAudit?: (supplier: { name: string; cnpj: string }) => void;
}

const SITUACOES_SUGERIDAS = [
  { value: 'AO', label: 'AO - Associada 2 Ordenadores (PP Pronta)' },
  { value: 'AP', label: 'AP - Aguardando Pagamento' },
  { value: 'LD', label: 'LD - Liquidada' },
  { value: 'LI', label: 'LI - Liquidada com Inconsistência' },
  { value: 'II', label: 'II - Inconsistência de Informação' },
  { value: 'EI', label: 'EI - Em Instrução' },
  { value: 'EN', label: 'EN - Encaminhada' },
  { value: 'SD', label: 'SD - Saldo Disponível' },
  { value: 'SI', label: 'SI - Saldo Insuficiente' },
  { value: 'OB', label: 'OB - Ordem Bancária Gerada' },
  { value: 'CM', label: 'CM - Confirmada Manualmente' },
  { value: 'CB', label: 'CB - Confirmada Banco' },
  { value: 'PPCB', label: 'PPCB - Pagamento Confirmado Banco' },
  { value: 'PPNC', label: 'PPNC - Não Confirmada Banco' },
  { value: 'CBNC', label: 'CBNC - Confirmada Banco Não Compensada' },
  { value: 'PPRJ', label: 'PPRJ - Rejeitada pelo Banco' },
  { value: 'RJ', label: 'RJ - Rejeitada' },
  { value: 'C', label: 'C - Cancelada' },
  { value: 'REPP', label: 'REPP - Retorno de PP' },
  { value: 'RENE', label: 'RENE - Retorno de NE' },
];

export const ModalVerificacaoNotificacao: React.FC<ModalVerificacaoNotificacaoProps> = ({
  toast,
  isOpen,
  onClose,
  files,
  onSaveAlteration,
  onOpenCompanyAudit,
}) => {
  const [situacao, setSituacao] = useState<string>(toast?.situacaoNova || 'AO');
  const [valorStr, setValorStr] = useState<string>(
    toast?.valor !== undefined ? toast.valor.toString() : ''
  );
  const [observacao, setObservacao] = useState<string>(toast?.observacao || '');
  const [isSaved, setIsSaved] = useState(false);
  const closeTimerRef = useRef<number | null>(null);

  useEffect(() => {
    if (toast) {
      setSituacao(toast.situacaoNova || 'AO');
      setValorStr(toast.valor !== undefined ? toast.valor.toString() : '');
      setObservacao(toast.observacao || '');
      setIsSaved(false);
    }
  }, [toast]);

  // Lock background scroll and support Escape key when open
  useEffect(() => {
    if (!isOpen) return;
    const orig = document.body.style.overflow;
    document.body.style.overflow = 'hidden';
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => {
      document.body.style.overflow = orig;
      window.removeEventListener('keydown', onKeyDown);
      if (closeTimerRef.current !== null) {
        window.clearTimeout(closeTimerRef.current);
        closeTimerRef.current = null;
      }
    };
  }, [isOpen, onClose]);

  if (!isOpen || !toast) return null;

  const isCritico = toast.tipo === 'critico';
  const adminUser = isAdmin();

  const handleSave = () => {
    if (!adminUser) return;
    const trimmedVal = valorStr.trim();
    const parsedVal = trimmedVal ? parseCurrencyValue(trimmedVal) : toast.valor;
    onSaveAlteration(toast, {
      situacao: situacao.trim(),
      valor: typeof parsedVal === 'number' && Number.isFinite(parsedVal) && (parsedVal > 0 || trimmedVal === '0') ? parsedVal : toast.valor,
      observacao: observacao.trim(),
    });
    setIsSaved(true);
    if (closeTimerRef.current !== null) window.clearTimeout(closeTimerRef.current);
    closeTimerRef.current = window.setTimeout(() => {
      closeTimerRef.current = null;
      setIsSaved(false);
      onClose();
    }, 800);
  };

  const handleAuditCompany = () => {
    if (onOpenCompanyAudit && toast.fornecedor) {
      onOpenCompanyAudit({
        name: toast.fornecedor,
        cnpj: toast.cnpj || '',
      });
      onClose();
    }
  };

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center p-4 bg-slate-900/50 backdrop-blur-[1px] overscroll-contain animate-in fade-in duration-150"
      onClick={onClose}
    >
      <div
        className="bg-white rounded-xl shadow-2xl border border-slate-200 w-full max-w-lg overflow-hidden overscroll-contain animate-in zoom-in-95 duration-150"
        onClick={(e) => e.stopPropagation()}
        role="dialog"
        aria-modal="true"
        aria-label={`Verificação de PP ${toast.pp || toast.ob || 'S/N'}`}
      >
        {/* Header */}
        <div className="px-5 py-4 border-b border-slate-200 flex items-center justify-between gap-3 bg-white">
          <div className="flex flex-wrap items-center gap-2.5 min-w-0">
            <h3 className="text-base font-semibold font-mono text-slate-900 truncate">
              PP {toast.pp || toast.ob || 'S/N'}
            </h3>
            <StatusDot
              tone={isCritico ? 'rose' : 'teal'}
              label={toast.situacaoNova || (isCritico ? 'Rejeitada' : 'Confirmada')}
            />
          </div>

          <button
            type="button"
            onClick={onClose}
            className="p-1.5 rounded-lg border border-slate-200 text-slate-500 hover:text-slate-900 hover:bg-slate-50 transition-colors cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600/40"
            title="Fechar"
            aria-label="Fechar verificação"
          >
            <X className="w-4 h-4" />
          </button>
        </div>

        {/* Body */}
        <div className="p-5 space-y-4 text-slate-800 text-sm">
          {/* Caixa Especial: Conciliação NL/PP - Confirmação da Transição NL -> PP/OB */}
          {(toast.requerValidacao || toast.nl || toast.isFonte600) && (
            <div className="bg-sky-50/70 rounded-xl p-4 border border-sky-200 space-y-3">
              <div className="flex flex-wrap items-center justify-between gap-2">
                <span className="font-semibold text-sky-950 flex items-center gap-1.5 text-sm">
                  <ShieldCheck className="w-4 h-4 text-sky-700 shrink-0" />
                  <span>Auditoria de Transição (NL → PP/OB)</span>
                </span>
                {(toast.fonteRecurso || toast.isFonte600) && (
                  <Badge tone="emerald">Fonte {toast.fonteRecurso || '—'}</Badge>
                )}
              </div>

              <div className="text-xs text-slate-700 leading-relaxed">
                O sistema identificou a transição da{' '}
                <strong className="font-semibold text-slate-900 font-mono">
                  NL {toast.nl || 'S/N'}
                </strong>{' '}
                (Fase:{' '}
                {toast.etapaOrigem === 'obedece'
                  ? 'Obedece'
                  : toast.etapaOrigem === 'nao_obedece'
                  ? 'Não Obedece'
                  : 'Liquidação'}
                ) para{' '}
                <strong className="font-semibold text-slate-900 font-mono">
                  PP {toast.pp || 'S/N'}
                  {toast.ob ? ` / OB ${toast.ob}` : ''}
                </strong>
                .
              </div>

              <div className="bg-white rounded-lg p-3 border border-sky-200/80 text-xs space-y-1.5">
                <div className="flex justify-between items-center text-slate-600">
                  <span>Valor na Liquidação (NL):</span>
                  <span className="font-mono font-semibold text-slate-900 tabular-nums">
                    {toast.valorNL !== undefined
                      ? formatBRL(toast.valorNL)
                      : toast.valor !== undefined
                      ? formatBRL(toast.valor)
                      : '-'}
                  </span>
                </div>
                <div className="flex justify-between items-center text-slate-600">
                  <span>Valor a Pagar / Pago (PP/OB):</span>
                  <span className="font-mono font-semibold text-emerald-700 tabular-nums">
                    {toast.valor !== undefined ? formatBRL(toast.valor) : '-'}
                  </span>
                </div>
              </div>

              {adminUser && (
                <div className="pt-1 flex flex-col sm:flex-row sm:items-center justify-between gap-2">
                  <span className="text-xs font-semibold text-sky-950">
                    Esta conversão está correta?
                  </span>
                  <div className="flex items-center gap-2 w-full sm:w-auto">
                    <UiButton
                      variant="primary"
                      size="sm"
                      onClick={() => {
                        toastAlertService.confirmTransition(toast.id);
                        setIsSaved(true);
                        if (closeTimerRef.current !== null) window.clearTimeout(closeTimerRef.current);
                        closeTimerRef.current = window.setTimeout(() => {
                          closeTimerRef.current = null;
                          setIsSaved(false);
                          onClose();
                        }, 500);
                      }}
                      className="flex-1 sm:flex-none"
                    >
                      <Check className="w-3.5 h-3.5" />
                      <span>Sim, está correto</span>
                    </UiButton>
                    <UiButton
                      variant="danger"
                      size="sm"
                      onClick={() => {
                        toastAlertService.rejectTransition(toast.id);
                        onClose();
                      }}
                      className="flex-1 sm:flex-none"
                    >
                      <span>Não, rejeitar</span>
                    </UiButton>
                  </div>
                </div>
              )}
            </div>
          )}

          {/* Informações Principais */}
          <div className="bg-slate-50 rounded-xl p-4 border border-slate-200 space-y-3">
            <div className="flex items-start justify-between gap-2">
              <div className="min-w-0 flex-1">
                <span
                  className="text-sm font-semibold text-slate-900 block truncate"
                  title={toast.fornecedor}
                >
                  {toast.fornecedor || 'Credor não identificado'}
                </span>
                {toast.cnpj && (
                  <span className="text-xs font-mono text-slate-500">
                    CNPJ: {toast.cnpj}
                  </span>
                )}
              </div>

              {toast.fornecedor && onOpenCompanyAudit && (
                <button
                  type="button"
                  onClick={handleAuditCompany}
                  className="text-emerald-700 hover:text-emerald-800 font-medium flex items-center gap-1 shrink-0 cursor-pointer text-xs"
                  title="Abrir extrato do credor"
                >
                  <span>Auditar</span>
                  <ExternalLink className="w-3.5 h-3.5" />
                </button>
              )}
            </div>

            <div className="flex items-center justify-between pt-2.5 border-t border-slate-200 text-xs">
              <div className="flex items-center gap-2 font-mono">
                <Badge tone="slate">{toast.situacaoAnterior || 'AO'}</Badge>
                <ArrowRight className="w-3.5 h-3.5 text-slate-400" />
                <Badge tone={isCritico ? 'rose' : 'teal'}>
                  {toast.situacaoNova || 'N/I'}
                </Badge>
              </div>

              {toast.valor !== undefined && toast.valor > 0 && (
                <span className="font-mono font-semibold text-slate-900 text-sm tabular-nums">
                  {formatBRL(toast.valor)}
                </span>
              )}
            </div>
          </div>

          {/* Campos de Alteração (apenas Administrador) */}
          {adminUser && (
            <div className="space-y-3 pt-1">
              <div className="grid grid-cols-1 sm:grid-cols-2 gap-3">
                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Situação
                  </label>
                  <select
                    value={situacao}
                    onChange={(e) => setSituacao(e.target.value)}
                    className="w-full bg-white border border-slate-300 rounded-lg px-3 py-2 text-xs font-medium text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600 transition cursor-pointer"
                  >
                    {SITUACOES_SUGERIDAS.map((s) => (
                      <option key={s.value} value={s.value}>
                        {s.label}
                      </option>
                    ))}
                    {!SITUACOES_SUGERIDAS.some((s) => s.value === situacao) && (
                      <option value={situacao}>{situacao}</option>
                    )}
                  </select>
                </div>

                <div>
                  <label className="block text-xs font-medium text-slate-700 mb-1">
                    Valor (R$)
                  </label>
                  <input
                    type="text"
                    value={valorStr}
                    onChange={(e) => setValorStr(e.target.value)}
                    placeholder="0.00"
                    className="w-full bg-white border border-slate-300 rounded-lg px-3 py-2 text-xs font-mono font-semibold text-slate-800 tabular-nums focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600 transition"
                  />
                </div>
              </div>

              <div>
                <label className="block text-xs font-medium text-slate-700 mb-1">
                  Observação (opcional)
                </label>
                <textarea
                  value={observacao}
                  onChange={(e) => setObservacao(e.target.value)}
                  placeholder="Motivo ou nota da alteração..."
                  rows={2}
                  className="w-full bg-white border border-slate-300 rounded-lg p-2.5 text-xs text-slate-800 focus:outline-none focus:ring-2 focus:ring-emerald-600/30 focus:border-emerald-600 transition resize-none"
                />
              </div>
            </div>
          )}
        </div>

        {/* Footer */}
        <div className="px-5 py-3.5 bg-slate-50 border-t border-slate-200 flex items-center justify-end gap-2">
          <UiButton variant="secondary" size="sm" onClick={onClose}>
            {adminUser ? 'Cancelar' : 'Fechar'}
          </UiButton>

          {adminUser && (
            <UiButton variant="primary" size="sm" onClick={handleSave}>
              {isSaved ? (
                <>
                  <Check className="w-3.5 h-3.5" />
                  <span>Salvo!</span>
                </>
              ) : (
                <>
                  <Save className="w-3.5 h-3.5" />
                  <span>Salvar</span>
                </>
              )}
            </UiButton>
          )}
        </div>
      </div>
    </div>
  );
};
