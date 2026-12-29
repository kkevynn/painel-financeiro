import React, { useEffect, useRef, useState } from 'react';
import {
  AlertCircle,
  AlertTriangle,
  CheckCircle2,
  ChevronDown,
  ChevronUp,
  Info,
  MoreHorizontal,
} from 'lucide-react';
import { formatBRL } from '../../utils/excelParser';

export type SemanticTone =
  | 'emerald'
  | 'sky'
  | 'amber'
  | 'teal'
  | 'violet'
  | 'rose'
  | 'slate';

export interface ToneTokens {
  surface: string;
  cardBg: string;
  border: string;
  bar: string;
  iconBox: string;
  text: string;
  badge: string;
  dot: string;
  progress: string;
}

export const TONE_TOKENS: Record<SemanticTone, ToneTokens> = {
  emerald: {
    surface: 'bg-emerald-50/70',
    cardBg: 'bg-gradient-to-br from-white via-white to-emerald-50/60',
    border: 'border-emerald-200/90',
    bar: 'bg-emerald-600',
    iconBox: 'bg-emerald-100/80 text-emerald-700',
    text: 'text-emerald-800',
    badge: 'bg-emerald-50 text-emerald-800 border border-emerald-200/80',
    dot: 'bg-emerald-600',
    progress: 'bg-emerald-600',
  },
  sky: {
    surface: 'bg-sky-50/70',
    cardBg: 'bg-gradient-to-br from-white via-white to-sky-50/60',
    border: 'border-sky-200/90',
    bar: 'bg-sky-600',
    iconBox: 'bg-sky-100/80 text-sky-700',
    text: 'text-sky-800',
    badge: 'bg-sky-50 text-sky-800 border border-sky-200/80',
    dot: 'bg-sky-600',
    progress: 'bg-sky-600',
  },
  amber: {
    surface: 'bg-amber-50/70',
    cardBg: 'bg-gradient-to-br from-white via-white to-amber-50/60',
    border: 'border-amber-200/90',
    bar: 'bg-amber-500',
    iconBox: 'bg-amber-100/80 text-amber-800',
    text: 'text-amber-800',
    badge: 'bg-amber-50 text-amber-800 border border-amber-200/80',
    dot: 'bg-amber-500',
    progress: 'bg-amber-500',
  },
  teal: {
    surface: 'bg-teal-50/70',
    cardBg: 'bg-gradient-to-br from-white via-white to-teal-50/60',
    border: 'border-teal-200/90',
    bar: 'bg-teal-600',
    iconBox: 'bg-teal-100/80 text-teal-700',
    text: 'text-teal-800',
    badge: 'bg-teal-50 text-teal-800 border border-teal-200/80',
    dot: 'bg-teal-600',
    progress: 'bg-teal-600',
  },
  violet: {
    surface: 'bg-violet-50/70',
    cardBg: 'bg-gradient-to-br from-white via-white to-violet-50/60',
    border: 'border-violet-200/90',
    bar: 'bg-violet-600',
    iconBox: 'bg-violet-100/80 text-violet-700',
    text: 'text-violet-800',
    badge: 'bg-violet-50 text-violet-800 border border-violet-200/80',
    dot: 'bg-violet-600',
    progress: 'bg-violet-600',
  },
  rose: {
    surface: 'bg-rose-50/70',
    cardBg: 'bg-gradient-to-br from-white via-white to-rose-50/60',
    border: 'border-rose-200/90',
    bar: 'bg-rose-600',
    iconBox: 'bg-rose-100/80 text-rose-700',
    text: 'text-rose-800',
    badge: 'bg-rose-50 text-rose-800 border border-rose-200/80',
    dot: 'bg-rose-600',
    progress: 'bg-rose-600',
  },
  slate: {
    surface: 'bg-slate-50',
    cardBg: 'bg-gradient-to-br from-white via-white to-slate-50/80',
    border: 'border-slate-200',
    bar: 'bg-slate-500',
    iconBox: 'bg-slate-100 text-slate-700',
    text: 'text-slate-700',
    badge: 'bg-slate-100 text-slate-700 border border-slate-200',
    dot: 'bg-slate-500',
    progress: 'bg-slate-500',
  },
};

export const DATA_TABLE_CLASSES = {
  container: 'overflow-x-auto cls-table-wrap',
  table: 'w-full text-left border-collapse text-sm',
  thead: 'bg-slate-50 border-b border-slate-200 sticky top-0 z-10',
  th: 'px-4 py-3 text-xs font-semibold text-slate-600 whitespace-nowrap select-none',
  thRight: 'px-4 py-3 text-xs font-semibold text-slate-600 text-right whitespace-nowrap select-none',
  tbody: 'divide-y divide-slate-100',
  tr: 'odd:bg-white even:bg-slate-50/40 hover:bg-emerald-50/40 transition-colors',
  td: 'px-4 py-3 text-sm text-slate-700 align-middle',
  tdNum: 'px-4 py-3 text-sm text-slate-800 text-right tabular-nums whitespace-nowrap align-middle',
  tfoot: 'bg-slate-50 border-t border-slate-200 font-semibold text-slate-900',
};

/**
 * Formata valores monetários muito grandes de forma compacta ("R$ 711,3 mi", "R$ 2,1 bi")
 * mantendo o valor completo para tooltips (title).
 */
export function formatCompactBRL(value: number, threshold = 10_000_000): string {
  const num = Number(value) || 0;
  const abs = Math.abs(num);
  const sign = num < 0 ? '-' : '';
  if (abs >= 1_000_000_000) {
    return `${sign}R$ ${(abs / 1_000_000_000).toLocaleString('pt-BR', {
      minimumFractionDigits: 1,
      maximumFractionDigits: 2,
    })} bi`;
  }
  if (abs >= threshold) {
    return `${sign}R$ ${(abs / 1_000_000).toLocaleString('pt-BR', {
      minimumFractionDigits: 1,
      maximumFractionDigits: 1,
    })} mi`;
  }
  return formatBRL(num);
}

/* -------------------------------------------------------------------------- */
/* Button                                                                     */
/* -------------------------------------------------------------------------- */

export interface UiButtonProps extends React.ButtonHTMLAttributes<HTMLButtonElement> {
  variant?: 'primary' | 'secondary' | 'ghost' | 'danger';
  size?: 'sm' | 'md';
}

export const UiButton: React.FC<UiButtonProps> = ({
  variant = 'secondary',
  size = 'md',
  className = '',
  type = 'button',
  ...props
}) => {
  const variantClasses: Record<NonNullable<UiButtonProps['variant']>, string> = {
    primary:
      'bg-emerald-700 hover:bg-emerald-800 text-white border border-emerald-700 shadow-2xs disabled:opacity-50',
    secondary:
      'bg-white hover:bg-slate-50 text-slate-700 border border-slate-200 hover:border-slate-300 shadow-2xs disabled:opacity-50',
    ghost:
      'bg-transparent hover:bg-slate-100 text-slate-700 border border-transparent disabled:opacity-50',
    danger:
      'bg-white hover:bg-rose-50 text-rose-700 border border-rose-200 hover:border-rose-300 shadow-2xs disabled:opacity-50',
  };

  const sizeClasses: Record<NonNullable<UiButtonProps['size']>, string> = {
    sm: 'px-3 py-1.5 text-xs font-medium rounded-lg gap-1.5',
    md: 'px-4 py-2 text-sm font-medium rounded-lg gap-2',
  };

  return (
    <button
      type={type}
      className={`inline-flex items-center justify-center whitespace-nowrap shrink-0 transition-colors cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600/40 focus-visible:ring-offset-1 ${variantClasses[variant]} ${sizeClasses[size]} ${className}`}
      {...props}
    />
  );
};

/* -------------------------------------------------------------------------- */
/* ActionMenu (reusable dropdown for "Mais", "Dados", etc.)                   */
/* -------------------------------------------------------------------------- */

export interface ActionMenuItem {
  id: string;
  label: string;
  description?: string;
  icon?: React.ReactNode;
  onClick: () => void;
  danger?: boolean;
  disabled?: boolean;
  dividerBefore?: boolean;
  badge?: string | number;
  keepOpen?: boolean;
}

interface ActionMenuProps {
  label?: string;
  ariaLabel?: string;
  icon?: React.ReactNode;
  items: ActionMenuItem[];
  align?: 'left' | 'right';
  variant?: 'secondary' | 'ghost';
  size?: 'sm' | 'md';
  customContent?: (close: () => void) => React.ReactNode;
}

export const ActionMenu: React.FC<ActionMenuProps> = ({
  label = 'Mais',
  ariaLabel,
  icon,
  items,
  align = 'right',
  variant = 'secondary',
  size = 'md',
  customContent,
}) => {
  const [open, setOpen] = useState(false);
  const containerRef = useRef<HTMLDivElement>(null);

  useEffect(() => {
    if (!open) return;
    const handleOutside = (e: MouseEvent) => {
      if (containerRef.current && !containerRef.current.contains(e.target as Node)) {
        setOpen(false);
      }
    };
    const handleKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') setOpen(false);
    };
    document.addEventListener('mousedown', handleOutside);
    document.addEventListener('keydown', handleKey);
    return () => {
      document.removeEventListener('mousedown', handleOutside);
      document.removeEventListener('keydown', handleKey);
    };
  }, [open]);

  if (items.length === 0 && !customContent) return null;

  return (
    <div ref={containerRef} className="relative inline-block">
      <UiButton
        variant={variant}
        size={size}
        onClick={() => setOpen((v) => !v)}
        aria-haspopup="menu"
        aria-expanded={open}
        aria-label={ariaLabel || label || 'Mais ações'}
      >
        {icon || <MoreHorizontal className="w-4 h-4 text-slate-600" />}
        {label && <span>{label}</span>}
      </UiButton>

      {open && (
        <div
          role="menu"
          className={`absolute ${
            align === 'right' ? 'right-0' : 'left-0'
          } mt-2 w-64 bg-white border border-slate-200 rounded-xl shadow-lg py-1.5 z-40 animate-in fade-in duration-100`}
        >
          {items.map((item) => (
            <React.Fragment key={item.id}>
              {item.dividerBefore && <div className="my-1 border-t border-slate-100" />}
              <button
                type="button"
                role="menuitem"
                disabled={item.disabled}
                onClick={() => {
                  item.onClick();
                  if (!item.keepOpen) setOpen(false);
                }}
                className={`w-full px-3.5 py-2 text-left text-sm flex items-center justify-between gap-2.5 transition-colors cursor-pointer disabled:opacity-50 disabled:cursor-not-allowed focus-visible:outline-none focus-visible:bg-slate-50 ${
                  item.danger
                    ? 'text-rose-700 hover:bg-rose-50'
                    : 'text-slate-700 hover:bg-slate-50 hover:text-slate-900'
                }`}
              >
                <span className="flex items-center gap-2.5 min-w-0">
                  {item.icon && (
                    <span className={`shrink-0 ${item.danger ? 'text-rose-600' : 'text-slate-500'}`}>
                      {item.icon}
                    </span>
                  )}
                  <span className="min-w-0">
                    <span className="block font-medium truncate">{item.label}</span>
                    {item.description && (
                      <span className="block text-xs text-slate-500 truncate">{item.description}</span>
                    )}
                  </span>
                </span>
                {item.badge !== undefined && (
                  <Badge tone={item.danger ? 'rose' : 'slate'}>{item.badge}</Badge>
                )}
              </button>
            </React.Fragment>
          ))}
          {customContent && (
            <div className={items.length > 0 ? 'mt-1 pt-1 border-t border-slate-100' : ''}>
              {customContent(() => setOpen(false))}
            </div>
          )}
        </div>
      )}
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* PageHeader                                                                 */
/* -------------------------------------------------------------------------- */

interface PageHeaderProps {
  title: string;
  subtitle?: string;
  actions?: React.ReactNode;
  moreActions?: ActionMenuItem[];
  moreLabel?: string;
  meta?: React.ReactNode;
  className?: string;
}

export const PageHeader: React.FC<PageHeaderProps> = ({
  title,
  subtitle,
  actions,
  moreActions,
  moreLabel = 'Mais',
  meta,
  className = '',
}) => {
  return (
    <div
      className={`flex flex-col md:flex-row md:items-center justify-between gap-4 ${className}`}
    >
      <div className="min-w-0 space-y-1">
        <div className="flex flex-wrap items-center gap-2.5">
          <h2 className="text-xl sm:text-2xl font-semibold text-slate-900 tracking-tight">
            {title}
          </h2>
          {meta}
        </div>
        {subtitle && (
          <p className="text-sm text-slate-600 leading-relaxed max-w-3xl">{subtitle}</p>
        )}
      </div>

      {(actions || (moreActions && moreActions.length > 0)) && (
        <div className="flex flex-wrap items-center gap-2 shrink-0">
          {actions}
          {moreActions && moreActions.length > 0 && (
            <ActionMenu label={moreLabel} items={moreActions} />
          )}
        </div>
      )}
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* KpiCard                                                                    */
/* -------------------------------------------------------------------------- */

interface KpiCardProps {
  label: string;
  value: React.ReactNode;
  fullValue?: string;
  support?: React.ReactNode;
  tone?: SemanticTone;
  icon?: React.ReactNode;
  onClick?: () => void;
  active?: boolean;
  className?: string;
}

export const KpiCard: React.FC<KpiCardProps> = ({
  label,
  value,
  fullValue,
  support,
  tone = 'slate',
  icon,
  onClick,
  active = false,
  className = '',
}) => {
  const tokens = TONE_TOKENS[tone];
  const interactive = Boolean(onClick);
  const Wrapper: React.ElementType = interactive ? 'button' : 'div';

  return (
    <Wrapper
      type={interactive ? 'button' : undefined}
      onClick={onClick}
      className={`relative overflow-hidden rounded-xl border ${tokens.border} ${tokens.cardBg} p-4 sm:p-5 text-left transition-all cls-card min-w-0 w-full ${
        interactive
          ? 'cursor-pointer hover:shadow-sm focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600/40'
          : ''
      } ${active ? 'ring-2 ring-emerald-600/40 shadow-sm' : ''} ${className}`}
    >
      {/* Faixa lateral esquerda de 3px na cor semântica forte */}
      <span
        aria-hidden="true"
        className={`absolute left-0 top-0 bottom-0 w-[3px] ${tokens.bar}`}
      />

      <div className="flex items-start justify-between gap-3">
        <div className="min-w-0 flex-1 space-y-1.5">
          <p className="text-xs font-medium text-slate-600 truncate">{label}</p>
          <div
            className="text-2xl sm:text-[26px] font-semibold text-slate-900 tabular-nums tracking-tight leading-tight truncate"
            title={fullValue || (typeof value === 'string' || typeof value === 'number' ? String(value) : undefined)}
          >
            {value}
          </div>
        </div>
        {icon && (
          <div
            className={`w-9 h-9 rounded-lg flex items-center justify-center shrink-0 ${tokens.iconBox}`}
            aria-hidden="true"
          >
            {icon}
          </div>
        )}
      </div>

      {support && (
        <div className="mt-2 text-xs text-slate-600 leading-snug tabular-nums">
          {support}
        </div>
      )}
    </Wrapper>
  );
};

/* -------------------------------------------------------------------------- */
/* SectionCard                                                                */
/* -------------------------------------------------------------------------- */

interface SectionCardProps {
  title?: React.ReactNode;
  subtitle?: React.ReactNode;
  actions?: React.ReactNode;
  footer?: React.ReactNode;
  noPadding?: boolean;
  className?: string;
  children: React.ReactNode;
}

export const SectionCard: React.FC<SectionCardProps> = ({
  title,
  subtitle,
  actions,
  footer,
  noPadding = false,
  className = '',
  children,
}) => {
  const hasHeader = Boolean(title || subtitle || actions);
  return (
    <section
      className={`bg-white border border-slate-200 rounded-xl shadow-2xs ${className}`}
    >
      {hasHeader && (
        <div className="px-4 sm:px-5 py-3.5 border-b border-slate-100 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div className="min-w-0">
            {title && (
              <h3 className="text-base font-semibold text-slate-900 leading-snug">
                {title}
              </h3>
            )}
            {subtitle && (
              <p className="text-xs text-slate-600 mt-0.5 leading-relaxed">
                {subtitle}
              </p>
            )}
          </div>
          {actions && <div className="flex flex-wrap items-center gap-2 shrink-0">{actions}</div>}
        </div>
      )}
      <div className={noPadding ? '' : 'p-4 sm:p-5'}>{children}</div>
      {footer && (
        <div className="px-4 sm:px-5 py-3 border-t border-slate-100 bg-slate-50/60 rounded-b-xl text-xs text-slate-600">
          {footer}
        </div>
      )}
    </section>
  );
};

/* -------------------------------------------------------------------------- */
/* StatusDot & Badge                                                          */
/* -------------------------------------------------------------------------- */

interface StatusDotProps {
  tone?: SemanticTone;
  label: string;
  title?: string;
  className?: string;
}

export const StatusDot: React.FC<StatusDotProps> = ({
  tone = 'slate',
  label,
  title,
  className = '',
}) => {
  const tokens = TONE_TOKENS[tone];
  return (
    <span
      title={title || label}
      className={`inline-flex items-center gap-1.5 text-xs font-medium text-slate-700 whitespace-nowrap ${className}`}
    >
      <span aria-hidden="true" className={`w-2 h-2 rounded-full shrink-0 ${tokens.dot}`} />
      <span>{label}</span>
    </span>
  );
};

interface BadgeProps {
  tone?: SemanticTone;
  children: React.ReactNode;
  title?: string;
  className?: string;
}

export const Badge: React.FC<BadgeProps> = ({
  tone = 'slate',
  children,
  title,
  className = '',
}) => {
  const tokens = TONE_TOKENS[tone];
  return (
    <span
      title={title}
      className={`inline-flex items-center justify-center px-2 py-0.5 rounded-md text-xs font-medium tabular-nums leading-tight ${tokens.badge} ${className}`}
    >
      {children}
    </span>
  );
};

/* -------------------------------------------------------------------------- */
/* InlineAlert                                                                */
/* -------------------------------------------------------------------------- */

export type InlineAlertType = 'info' | 'aviso' | 'erro' | 'sucesso';

interface InlineAlertProps {
  tipo?: InlineAlertType;
  title?: string;
  children: React.ReactNode;
  action?: React.ReactNode;
  className?: string;
}

export const InlineAlert: React.FC<InlineAlertProps> = ({
  tipo = 'info',
  title,
  children,
  action,
  className = '',
}) => {
  const styles: Record<
    InlineAlertType,
    { wrapper: string; iconColor: string; Icon: React.ComponentType<{ className?: string }> }
  > = {
    info: {
      wrapper: 'bg-sky-50/80 border-sky-200 text-sky-950',
      iconColor: 'text-sky-700',
      Icon: Info,
    },
    aviso: {
      wrapper: 'bg-amber-50/80 border-amber-200 text-amber-950',
      iconColor: 'text-amber-700',
      Icon: AlertTriangle,
    },
    erro: {
      wrapper: 'bg-rose-50/80 border-rose-200 text-rose-950',
      iconColor: 'text-rose-700',
      Icon: AlertCircle,
    },
    sucesso: {
      wrapper: 'bg-emerald-50/80 border-emerald-200 text-emerald-950',
      iconColor: 'text-emerald-700',
      Icon: CheckCircle2,
    },
  };

  const { wrapper, iconColor, Icon } = styles[tipo];

  return (
    <div
      role={tipo === 'erro' ? 'alert' : 'status'}
      className={`rounded-xl border px-4 py-3 flex flex-col sm:flex-row sm:items-center justify-between gap-3 text-xs sm:text-[13px] ${wrapper} ${className}`}
    >
      <div className="flex items-start gap-2.5 min-w-0">
        <Icon className={`w-4 h-4 shrink-0 mt-0.5 ${iconColor}`} />
        <div className="min-w-0 space-y-0.5 leading-relaxed">
          {title && <p className="font-semibold">{title}</p>}
          <div>{children}</div>
        </div>
      </div>
      {action && <div className="shrink-0">{action}</div>}
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* EmptyState                                                                 */
/* -------------------------------------------------------------------------- */

interface EmptyStateProps {
  icon?: React.ReactNode;
  title: string;
  description?: string;
  action?: React.ReactNode;
  className?: string;
}

export const EmptyState: React.FC<EmptyStateProps> = ({
  icon,
  title,
  description,
  action,
  className = '',
}) => {
  return (
    <div
      className={`bg-white border border-slate-200 rounded-xl px-6 py-12 text-center flex flex-col items-center justify-center gap-3 ${className}`}
    >
      {icon && (
        <div className="w-12 h-12 rounded-xl bg-slate-100 text-slate-600 flex items-center justify-center">
          {icon}
        </div>
      )}
      <div className="space-y-1 max-w-md">
        <h3 className="text-base font-semibold text-slate-900">{title}</h3>
        {description && <p className="text-sm text-slate-600 leading-relaxed">{description}</p>}
      </div>
      {action && <div className="pt-2">{action}</div>}
    </div>
  );
};

/* -------------------------------------------------------------------------- */
/* Skeleton                                                                   */
/* -------------------------------------------------------------------------- */

export const Skeleton: React.FC<{ className?: string }> = ({ className = 'h-4 w-full' }) => (
  <div
    aria-hidden="true"
    className={`animate-pulse rounded-lg bg-slate-200/80 ${className}`}
  />
);

export const PageSkeleton: React.FC = () => (
  <div className="space-y-6" aria-label="Carregando seção">
    <div className="space-y-2">
      <Skeleton className="h-7 w-64" />
      <Skeleton className="h-4 w-96 max-w-full" />
    </div>
    <div className="grid grid-cols-1 sm:grid-cols-2 lg:grid-cols-4 gap-4">
      {[0, 1, 2, 3].map((i) => (
        <div key={i} className="bg-white border border-slate-200 rounded-xl p-5 space-y-3">
          <Skeleton className="h-3.5 w-28" />
          <Skeleton className="h-7 w-40" />
          <Skeleton className="h-3 w-24" />
        </div>
      ))}
    </div>
    <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-3">
      {[0, 1, 2, 3, 4].map((i) => (
        <Skeleton key={i} className="h-10 w-full" />
      ))}
    </div>
  </div>
);

/* -------------------------------------------------------------------------- */
/* CollapsibleInfo (recolhido por padrão, abre com um clique)                 */
/* -------------------------------------------------------------------------- */

interface CollapsibleInfoProps {
  title: React.ReactNode;
  summary?: React.ReactNode;
  badgeCount?: number;
  defaultOpen?: boolean;
  children: React.ReactNode;
  className?: string;
}

export const CollapsibleInfo: React.FC<CollapsibleInfoProps> = ({
  title,
  summary,
  badgeCount,
  defaultOpen = false,
  children,
  className = '',
}) => {
  const [open, setOpen] = useState(defaultOpen);
  return (
    <div className={`bg-white border border-slate-200 rounded-xl ${className}`}>
      <button
        type="button"
        onClick={() => setOpen((v) => !v)}
        aria-expanded={open}
        className="w-full px-4 py-3 flex items-center justify-between gap-3 text-left text-xs font-medium text-slate-700 hover:bg-slate-50/80 rounded-xl transition-colors cursor-pointer focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-emerald-600/40"
      >
        <div className="flex flex-wrap items-center gap-2 min-w-0">
          <span className="font-semibold text-slate-800">{title}</span>
          {badgeCount !== undefined && <Badge tone="slate">{badgeCount}</Badge>}
          {summary && !open && (
            <span className="text-slate-500 font-normal truncate">{summary}</span>
          )}
        </div>
        {open ? (
          <ChevronUp className="w-4 h-4 text-slate-500 shrink-0" />
        ) : (
          <ChevronDown className="w-4 h-4 text-slate-500 shrink-0" />
        )}
      </button>
      {open && <div className="border-t border-slate-100">{children}</div>}
    </div>
  );
};
