import { addDays, normalizeCurrency, positionId, SeriesLookup, type Instrument, type MarketData, type Operation, type PortfolioResult } from './engine';

export interface DividendPayment {
  date: string;
  id: string;
  name: string;
  /** Kwota netto w PLN. */
  amount: number;
  estimated: boolean;
}

export interface DividendCompany {
  id: string;
  name: string;
  receivedTotal: number;
  received12m: number;
  count: number;
  lastDate: string | null;
  /** Dywidenda na akcję z ostatnich 12 mies. (waluta notowań). */
  dps12: number;
  forecast12m: number;
  yieldPct: number;
  frequency: string;
}

export interface DividendResult {
  received: DividendPayment[];
  receivedTotal: number;
  received12m: number;
  receivedYtd: number;
  /** Ostatnie 24 miesiące: [YYYY-MM, kwota netto]. */
  monthly: [string, number][];
  /** Najbliższe 12 miesięcy: [YYYY-MM, kwota netto] (szacunek). */
  forecastMonthly: [string, number][];
  upcoming: DividendPayment[];
  forecast12m: number;
  yieldOnValue: number;
  yieldOnCost: number;
  companies: DividendCompany[];
}

/** Podatek u źródła przyjmowany, gdy brak wcześniejszych wypłat danej spółki. */
const DEFAULT_TAX: Record<string, number> = { USD: 0.15, PLN: 0.19 };

const monthKey = (d: string) => d.slice(0, 7);
function lastMonths(today: string, n: number, forward = false): string[] {
  const [y, m] = today.split('-').map(Number);
  const out: string[] = [];
  for (let i = 0; i < n; i++) {
    const k = forward ? i : i - n + 1;
    const d = new Date(Date.UTC(y, m - 1 + k, 1));
    out.push(d.toISOString().slice(0, 7));
  }
  return out;
}

/**
 * Dywidendy: otrzymane (z operacji), prognoza i kalendarz na 12 miesięcy
 * (wypłaty z ostatnich 12 mies. przesunięte o rok × obecna liczba akcji × kurs waluty × część netto).
 */
export function computeDividends(
  ops: Operation[],
  instruments: Instrument[],
  market: MarketData,
  portfolio: PortfolioResult,
  today: string = new Date().toISOString().slice(0, 10),
): DividendResult {
  const inst = new Map(instruments.map((i) => [i.key, i]));
  const fxSeries = new Map<string, SeriesLookup>();
  for (const [c, s] of market.fx) fxSeries.set(c.toUpperCase(), new SeriesLookup(s.points));
  const fxAt = (cur: string, date: string) => {
    const { code, factor } = normalizeCurrency(cur);
    if (code === 'PLN') return factor;
    const lk = fxSeries.get(code);
    return (lk?.at(date) ?? lk?.firstValue() ?? market.quotes.get(`${code}PLN=X`)?.price ?? 1) * factor;
  };
  const fxNow = (cur: string) => {
    const { code, factor } = normalizeCurrency(cur);
    if (code === 'PLN') return factor;
    return (market.quotes.get(`${code}PLN=X`)?.price ?? fxSeries.get(code)?.at(today) ?? 1) * factor;
  };

  // Otrzymane: dywidenda + podatek u źródła (XTB) tego samego dnia i spółki = jedna wypłata.
  const byKey = new Map<string, DividendPayment>();
  const grossById = new Map<string, number>();
  const netById = new Map<string, number>();
  for (const op of ops) {
    if (op.type !== 'dividend' && op.type !== 'dividend_tax') continue;
    const i = op.instrumentKey ? inst.get(op.instrumentKey) : undefined;
    const id = op.instrumentKey ? positionId(i, op.instrumentKey) : 'INNE';
    const date = op.date.slice(0, 10);
    const net = op.amount * fxAt(op.currency, date);
    const k = `${date}|${id}`;
    const p = byKey.get(k) ?? { date, id, name: i?.name ?? id, amount: 0, estimated: false };
    p.amount += net;
    byKey.set(k, p);
    netById.set(id, (netById.get(id) ?? 0) + net);
    const wht = op.withholding ? op.withholding * fxAt(op.withholdingCurrency || op.currency, date) : 0;
    grossById.set(id, (grossById.get(id) ?? 0) + (op.type === 'dividend' ? net + wht : 0));
  }
  const received = [...byKey.values()].sort((a, b) => (a.date < b.date ? 1 : -1));
  const yearAgo = addDays(today, -365);
  const year = today.slice(0, 4);
  const receivedTotal = received.reduce((s, p) => s + p.amount, 0);
  const received12m = received.filter((p) => p.date > yearAgo).reduce((s, p) => s + p.amount, 0);
  const receivedYtd = received.filter((p) => p.date.startsWith(year)).reduce((s, p) => s + p.amount, 0);
  const months = lastMonths(today, 24);
  const mSum = new Map<string, number>(months.map((m) => [m, 0]));
  for (const p of received) if (mSum.has(monthKey(p.date))) mSum.set(monthKey(p.date), mSum.get(monthKey(p.date))! + p.amount);

  // Prognoza z historii dywidend Yahoo dla obecnych pozycji.
  const upcoming: DividendPayment[] = [];
  const companies = new Map<string, DividendCompany>();
  let forecast12m = 0;
  let costPaying = 0;
  for (const pos of portfolio.positions) {
    const series = market.history.get(pos.id);
    const divs = (series?.dividends ?? []).filter(([d]) => d > yearAgo && d <= today);
    const dps12 = divs.reduce((s, [, a]) => s + a, 0);
    const gross = grossById.get(pos.id) ?? 0;
    const net = netById.get(pos.id) ?? 0;
    const cur = normalizeCurrency(series?.currency ?? pos.currency).code;
    const netRatio = gross > 0 && net > 0 ? Math.min(1, net / gross) : 1 - (DEFAULT_TAX[cur] ?? 0);
    let f = 0;
    for (const [d, a] of divs) {
      const amount = a * pos.units * fxNow(series!.currency) * netRatio;
      f += amount;
      const next = `${Number(d.slice(0, 4)) + 1}${d.slice(4)}`;
      upcoming.push({ date: next, id: pos.id, name: pos.name, amount, estimated: true });
    }
    forecast12m += f;
    if (f > 0) costPaying += pos.costPln;
    const price = market.quotes.get(pos.id)?.price ?? series?.points[series.points.length - 1]?.[1] ?? 0;
    const n = divs.length;
    companies.set(pos.id, {
      id: pos.id,
      name: pos.name,
      receivedTotal: net,
      received12m: 0,
      count: 0,
      lastDate: null,
      dps12,
      forecast12m: f,
      yieldPct: price > 0 ? dps12 / price : 0,
      frequency: n === 0 ? '–' : n >= 10 ? 'co miesiąc' : n >= 3 ? 'co kwartał' : n === 2 ? 'co pół roku' : 'raz w roku',
    });
  }
  for (const p of received) {
    const c = companies.get(p.id) ?? {
      id: p.id, name: p.name, receivedTotal: netById.get(p.id) ?? 0, received12m: 0, count: 0, lastDate: null,
      dps12: 0, forecast12m: 0, yieldPct: 0, frequency: 'sprzedane',
    };
    c.count += 1;
    if (p.date > yearAgo) c.received12m += p.amount;
    if (!c.lastDate || p.date > c.lastDate) c.lastDate = p.date;
    companies.set(p.id, c);
  }
  upcoming.sort((a, b) => (a.date < b.date ? -1 : 1));
  const fMonths = lastMonths(today, 12, true);
  const fSum = new Map<string, number>(fMonths.map((m) => [m, 0]));
  for (const u of upcoming) if (fSum.has(monthKey(u.date))) fSum.set(monthKey(u.date), fSum.get(monthKey(u.date))! + u.amount);

  return {
    received,
    receivedTotal,
    received12m,
    receivedYtd,
    monthly: months.map((m) => [m, mSum.get(m)!]),
    forecastMonthly: fMonths.map((m) => [m, fSum.get(m)!]),
    upcoming: upcoming.filter((u) => u.date > today),
    forecast12m,
    yieldOnValue: portfolio.value > 0 ? forecast12m / portfolio.value : 0,
    yieldOnCost: costPaying > 0 ? forecast12m / costPaying : 0,
    companies: [...companies.values()]
      .filter((c) => c.forecast12m > 0 || c.receivedTotal > 0)
      .sort((a, b) => b.forecast12m - a.forecast12m || b.receivedTotal - a.receivedTotal),
  };
}
