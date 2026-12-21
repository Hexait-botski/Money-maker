import { supabase } from './supabase';

export interface Goals {
  /** Cel: dywidendy netto miesięcznie (zł). */
  dividendsMonthly: number;
  /** Cel: wartość portfela (zł). */
  value: number;
  /** Dopłata miesięczna (zł); null = średnia z ostatnich 12 miesięcy. */
  monthlyContribution: number | null;
  /** Zakładany zwrot roczny (np. 0.07). */
  annualReturn: number;
}

export const DEFAULT_GOALS: Goals = { dividendsMonthly: 500, value: 50000, monthlyContribution: null, annualReturn: 0.07 };

/** Ustawienia trzymane w profilu użytkownika Supabase (te same na telefonie i komputerze). */
export async function loadGoals(): Promise<Goals> {
  if (!supabase) return DEFAULT_GOALS;
  const { data } = await supabase.auth.getUser();
  const g = (data.user?.user_metadata?.goals ?? {}) as Partial<Goals>;
  return { ...DEFAULT_GOALS, ...g };
}

export async function saveGoals(goals: Goals): Promise<void> {
  if (!supabase) return;
  const { error } = await supabase.auth.updateUser({ data: { goals } });
  if (error) throw error;
}

/**
 * Ile miesięcy do celu: wartość rośnie o zwrot miesięczny i dopłatę (jak NPER w Excelu).
 * null = nieosiągalne w 50 lat.
 */
export function monthsToTarget(current: number, target: number, monthly: number, annualReturn: number): number | null {
  if (current >= target) return 0;
  const r = Math.pow(1 + annualReturn, 1 / 12) - 1;
  let n: number;
  if (Math.abs(r) < 1e-9) {
    if (monthly <= 0) return null;
    n = (target - current) / monthly;
  } else {
    const num = target * r + monthly;
    const den = current * r + monthly;
    if (num <= 0 || den <= 0) return null;
    n = Math.log(num / den) / Math.log(1 + r);
  }
  if (!Number.isFinite(n) || n < 0 || n > 600) return null;
  return Math.ceil(n);
}

export function addMonthsLabel(months: number, from = new Date()): string {
  const d = new Date(Date.UTC(from.getUTCFullYear(), from.getUTCMonth() + months, 1));
  return `${String(d.getUTCMonth() + 1).padStart(2, '0')}.${d.getUTCFullYear()}`;
}
