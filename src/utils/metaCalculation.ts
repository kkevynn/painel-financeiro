/**
 * Funções puras de cálculo de meta mensal sugerida e status proporcional no mês.
 */

export type ProportionalMetaStatus =
  | 'atingida'
  | 'no_ritmo'
  | 'atrasada'
  | 'atingiu'
  | 'nao_atingiu'
  | 'sem_meta';

export interface SuggestedMetaResult {
  suggestedMeta: number | null;
  baseMonthsCount: number;
  totalSum: number;
}

export interface ProportionalMetaStatusResult {
  status: ProportionalMetaStatus;
  statusLabel: string;
  faltaMeta: number | null;
  esperadoAteHoje: number | null;
  percentualAtingido: number | null;
  isCurrentMonth: boolean;
  dayOfMonth?: number;
  daysInMonth?: number;
}

/**
 * Calcula a meta sugerida a partir dos valores pagos nos últimos 6 meses fechados
 * (sem contar o mês atual), começando no primeiro mês com pagamento dentro da janela.
 *
 * - countZeroMonths = true (padrão): divide pela quantidade de meses do primeiro pagamento
 *   até o fim da janela fechada, incluindo meses com valor zero nesse intervalo.
 * - countZeroMonths = false: divide apenas pela quantidade de meses com pagamento > 0.
 */
export function computeSuggestedMeta(params: {
  closedMonthValues: number[];
  countZeroMonths?: boolean;
}): SuggestedMetaResult {
  const { closedMonthValues, countZeroMonths = true } = params;
  if (!Array.isArray(closedMonthValues) || closedMonthValues.length === 0) {
    return { suggestedMeta: null, baseMonthsCount: 0, totalSum: 0 };
  }

  const sanitized = closedMonthValues.map((v) =>
    typeof v === 'number' && Number.isFinite(v) && v > 0 ? v : 0
  );

  const firstPaidIdx = sanitized.findIndex((v) => v > 0);
  if (firstPaidIdx === -1) {
    return { suggestedMeta: null, baseMonthsCount: 0, totalSum: 0 };
  }

  const activeWindow = sanitized.slice(firstPaidIdx);
  const totalSum = Math.round(activeWindow.reduce((acc, v) => acc + v, 0) * 100) / 100;
  const baseMonthsCount = countZeroMonths
    ? activeWindow.length
    : activeWindow.filter((v) => v > 0).length;

  if (baseMonthsCount <= 0 || totalSum <= 0) {
    return { suggestedMeta: null, baseMonthsCount: 0, totalSum: 0 };
  }

  const suggestedMeta = Math.round((totalSum / baseMonthsCount) * 100) / 100;
  return { suggestedMeta, baseMonthsCount, totalSum };
}

/**
 * Calcula o status da meta no mês de referência com proporcionalidade ao dia do mês atual:
 * - Mês atual: esperadoAteHoje = meta * (diaAtual / diasNoMes)
 *   - pago >= meta -> 'atingida' ("Atingida")
 *   - pago >= esperadoAteHoje -> 'no_ritmo' ("No ritmo")
 *   - pago < esperadoAteHoje -> 'atrasada' ("Atrasada")
 * - Mês fechado:
 *   - pago >= meta -> 'atingiu' ("Atingiu")
 *   - pago < meta -> 'nao_atingiu' ("Não atingiu")
 * - Sem meta: 'sem_meta' ("Sem meta")
 */
export function computeProportionalMetaStatus(params: {
  metaMensal: number | null;
  valorPagoMes: number;
  monthKey: string; // YYYY-MM
  referenceDate?: Date;
}): ProportionalMetaStatusResult {
  const { metaMensal, valorPagoMes, monthKey } = params;
  const refDate = params.referenceDate ? new Date(params.referenceDate.getTime()) : new Date();
  const refYear = refDate.getFullYear();
  const refMonth = refDate.getMonth() + 1;
  const currentSystemMonthKey = `${refYear}-${String(refMonth).padStart(2, '0')}`;
  const isCurrentMonth = monthKey === currentSystemMonthKey;

  if (metaMensal === null || !Number.isFinite(metaMensal) || metaMensal <= 0) {
    return {
      status: 'sem_meta',
      statusLabel: 'Sem meta',
      faltaMeta: null,
      esperadoAteHoje: null,
      percentualAtingido: null,
      isCurrentMonth,
    };
  }

  const safePaid = Number.isFinite(valorPagoMes) && valorPagoMes > 0 ? valorPagoMes : 0;
  const faltaMeta = Math.max(0, Math.round((metaMensal - safePaid) * 100) / 100);
  const percentualAtingido = (safePaid / metaMensal) * 100;

  if (isCurrentMonth) {
    const daysInMonth = new Date(refYear, refMonth, 0).getDate();
    const dayOfMonth = Math.min(daysInMonth, Math.max(1, refDate.getDate()));
    const esperadoAteHoje = Math.round(metaMensal * (dayOfMonth / daysInMonth) * 100) / 100;

    if (safePaid + 0.005 >= metaMensal) {
      return {
        status: 'atingida',
        statusLabel: 'Atingida',
        faltaMeta: 0,
        esperadoAteHoje,
        percentualAtingido,
        isCurrentMonth: true,
        dayOfMonth,
        daysInMonth,
      };
    }
    if (safePaid + 0.005 >= esperadoAteHoje) {
      return {
        status: 'no_ritmo',
        statusLabel: 'No ritmo',
        faltaMeta,
        esperadoAteHoje,
        percentualAtingido,
        isCurrentMonth: true,
        dayOfMonth,
        daysInMonth,
      };
    }
    return {
      status: 'atrasada',
      statusLabel: 'Atrasada',
      faltaMeta,
      esperadoAteHoje,
      percentualAtingido,
      isCurrentMonth: true,
      dayOfMonth,
      daysInMonth,
    };
  }

  // Mês fechado
  if (safePaid + 0.005 >= metaMensal) {
    return {
      status: 'atingiu',
      statusLabel: 'Atingiu',
      faltaMeta: 0,
      esperadoAteHoje: metaMensal,
      percentualAtingido,
      isCurrentMonth: false,
    };
  }

  return {
    status: 'nao_atingiu',
    statusLabel: 'Não atingiu',
    faltaMeta,
    esperadoAteHoje: metaMensal,
    percentualAtingido,
    isCurrentMonth: false,
  };
}
