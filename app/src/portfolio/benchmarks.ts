import { normalizeCurrency, SeriesLookup, type HistoryPoint, type MarketData } from './engine';

export interface Benchmark {
  id: string;
  name: string;
  symbol: string;
  note: string;
}

/** Indeksy porównawcze (z dywidendami), przeliczane na złote kursem z danego dnia. */
export const BENCHMARKS: Benchmark[] = [
  { id: 'sp500', name: 'S&P 500', symbol: '^SP500TR', note: 'S&P 500 z dywidendami (^SP500TR)' },
  { id: 'mwig40', name: 'mWIG40', symbol: 'ETFBM40TR.WA', note: 'ETF Beta mWIG40TR (z dywidendami)' },
];

export interface ComparePoint {
  date: string;
  /** Skumulowany zwrot od początku (TWR portfela, zwrot indeksu). */
  values: Record<string, number | null>;
}

export interface CompareSummary {
  id: string;
  name: string;
  /** Zwrot od początku historii. */
  ret: number | null;
  /** Ile byłoby dziś, gdyby wszystkie wpłaty szły w ten indeks. */
  valueIf: number | null;
}

export interface PeriodRow {
  label: string;
  key: string;
  returns: Record<string, number | null>;
  profit: number;
  deposits: number;
}

export interface CompareResult {
  start: string;
  series: ComparePoint[];
  summary: CompareSummary[];
  months: PeriodRow[];
  years: PeriodRow[];
}

export const PORTFOLIO_ID = 'portfel';

export function compareWithBenchmarks(history: HistoryPoint[], market: MarketData, benchmarks: Benchmark[] = BENCHMARKS): CompareResult {
  const fx = new Map<string, SeriesLookup>();
  for (const [c, s] of market.fx) fx.set(c.toUpperCase(), new SeriesLookup(s.points));
  const prices = benchmarks.map((b) => {
    const s = market.history.get(b.symbol.toUpperCase());
    if (!s?.points.length) return null;
    const lk = new SeriesLookup(s.points);
    const { code, factor } = normalizeCurrency(s.currency);
    const fxLk = code === 'PLN' ? null : fx.get(code);
    return (date: string): number | undefined => {
      const p = lk.at(date);
      if (p === undefined) return undefined;
      if (!fxLk) return p * factor;
      const r = fxLk.at(date) ?? fxLk.firstValue();
      return r === undefined ? undefined : p * factor * r;
    };
  });

  const start = history[0]?.date ?? '';
  // Cena startowa: pierwszy dzień historii (albo pierwsze dostępne notowanie).
  const p0 = prices.map((f) => {
    if (!f) return undefined;
    for (const h of history) {
      const v = f(h.date);
      if (v !== undefined) return v;
    }
    return undefined;
  });

  const units = benchmarks.map(() => 0);
  const series: ComparePoint[] = [];
  let prevDeposits = 0;
  history.forEach((h, i) => {
    const values: Record<string, number | null> = { [PORTFOLIO_ID]: h.twr };
    benchmarks.forEach((b, j) => {
      const f = prices[j];
      const p = f?.(h.date);
      values[b.id] = p !== undefined && p0[j] ? p / p0[j]! - 1 : null;
      if (p !== undefined && p > 0) {
        if (i === 0 || units[j] === 0) units[j] = h.value / p;
        else units[j] += (h.deposits - prevDeposits) / p;
      }
    });
    prevDeposits = h.deposits;
    series.push({ date: h.date, values });
  });

  const last = history[history.length - 1];
  const lastSeries = series[series.length - 1];
  const summary: CompareSummary[] = [
    { id: PORTFOLIO_ID, name: 'Twój portfel', ret: last?.twr ?? null, valueIf: last?.value ?? null },
    ...benchmarks.map((b, j) => {
      const p = last ? prices[j]?.(last.date) : undefined;
      return { id: b.id, name: b.name, ret: lastSeries?.values[b.id] ?? null, valueIf: p !== undefined ? units[j] * p : null };
    }),
  ];

  const periods = (keyOf: (d: string) => string, label: (k: string) => string): PeriodRow[] => {
    const ends = new Map<string, number>();
    history.forEach((h, i) => ends.set(keyOf(h.date), i));
    const keys = [...ends.keys()];
    return keys
      .map((k, n) => {
        const e = ends.get(k)!;
        const s = n === 0 ? 0 : ends.get(keys[n - 1])!;
        const returns: Record<string, number | null> = {
          [PORTFOLIO_ID]: (1 + history[e].twr) / (1 + history[s].twr) - 1,
        };
        benchmarks.forEach((b) => {
          const a = series[s].values[b.id];
          const z = series[e].values[b.id];
          returns[b.id] = a != null && z != null ? (1 + z) / (1 + a) - 1 : null;
        });
        const dep = history[e].deposits - history[s].deposits;
        return { key: k, label: label(k), returns, deposits: dep, profit: history[e].value - history[s].value - dep };
      })
      .reverse();
  };

  return {
    start,
    series,
    summary,
    months: periods((d) => d.slice(0, 7), (k) => `${k.slice(5, 7)}.${k.slice(0, 4)}`),
    years: periods((d) => d.slice(0, 4), (k) => k),
  };
}
