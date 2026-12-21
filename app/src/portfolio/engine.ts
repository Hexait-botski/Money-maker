import type { InstrumentKind, OpType } from '../import/types';

/** Instrument z bazy. */
export interface Instrument {
  key: string;
  name: string;
  yahooSymbol: string;
  currency: string;
  kind: InstrumentKind;
  /** Sektor i kraj wpisane ręcznie (puste = zgadywane po symbolu). */
  sector?: string | null;
  country?: string | null;
}

/** Operacja z bazy (te same pola co po imporcie). */
export interface Operation {
  opKey: string;
  broker: string;
  account: string;
  date: string;
  type: OpType;
  instrumentKey: string | null;
  units: number;
  amount: number;
  currency: string;
  deposit: number;
  pricePln: number | null;
  /** Podatek u źródła z eksportu (T212), w walucie withholdingCurrency. */
  withholding?: number;
  withholdingCurrency?: string | null;
  note?: string | null;
}

/** Notowania dzienne: [data YYYY-MM-DD, zamknięcie] rosnąco; waluta już bez pensów (GBp -> GBP). */
export interface PriceSeries {
  currency: string;
  points: [string, number][];
  /** Dywidendy na akcję wg daty ustalenia prawa (w walucie serii). */
  dividends?: [string, number][];
}

export interface Quote {
  price: number;
  currency: string;
  previousClose: number | null;
  time: string | null;
}

export interface MarketData {
  /** Notowania instrumentów wg symbolu Yahoo. */
  history: Map<string, PriceSeries>;
  /** Kursy walut do PLN wg kodu waluty (USD, EUR, GBP...). */
  fx: Map<string, PriceSeries>;
  /** Bieżące kursy wg symbolu Yahoo (instrumenty) i "USDPLN=X" itd. (waluty). */
  quotes: Map<string, Quote>;
}

export interface Position {
  id: string;
  name: string;
  yahooSymbol: string;
  kind: InstrumentKind;
  currency: string;
  units: number;
  costPln: number;
  valuePln: number;
  profitPln: number;
  returnPct: number;
  weight: number;
  dividendsPln: number;
  priceSource: 'kurs' | 'ostatnia transakcja' | 'brak';
}

export interface HistoryPoint {
  date: string;
  value: number;
  deposits: number;
  /** Skumulowana stopa zwrotu bez wpływu wpłat (TWR). */
  twr: number;
}

export interface Breakdown {
  label: string;
  value: number;
  share: number;
}

export interface PortfolioResult {
  asOf: string;
  value: number;
  deposits: number;
  profit: number;
  profitPct: number;
  twr: number;
  cashPln: number;
  cashByCurrency: Record<string, number>;
  dividends12m: number;
  dividendsTotal: number;
  changeSincePrev: number | null;
  positions: Position[];
  history: HistoryPoint[];
  byKind: Breakdown[];
  byCurrency: Breakdown[];
  missingPrices: string[];
}

const EPS = 1e-9;

/** Wyszukiwanie ostatniej wartości z dnia <= data (seria rosnąca). */
export class SeriesLookup {
  private dates: string[];
  private values: number[];
  constructor(points: [string, number][]) {
    this.dates = points.map((p) => p[0]);
    this.values = points.map((p) => p[1]);
  }
  get first(): string | undefined {
    return this.dates[0];
  }
  at(date: string): number | undefined {
    let lo = 0;
    let hi = this.dates.length - 1;
    let ans = -1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      if (this.dates[mid] <= date) {
        ans = mid;
        lo = mid + 1;
      } else hi = mid - 1;
    }
    return ans >= 0 ? this.values[ans] : undefined;
  }
  firstValue(): number | undefined {
    return this.values[0];
  }
}

export function normalizeCurrency(cur: string): { code: string; factor: number } {
  const c = (cur || 'PLN').trim();
  if (c === 'GBp' || c.toUpperCase() === 'GBX' || c.toUpperCase() === 'GBPX') return { code: 'GBP', factor: 0.01 };
  return { code: c.toUpperCase(), factor: 1 };
}

export function addDays(iso: string, n: number): string {
  const d = new Date(iso.slice(0, 10) + 'T00:00:00Z');
  d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}

/** Klucz pozycji: ten sam symbol Yahoo u dwóch brokerów = jedna pozycja. */
export function positionId(inst: Instrument | undefined, instrumentKey: string): string {
  return (inst?.yahooSymbol || instrumentKey).toUpperCase();
}

export function computePortfolio(
  opsIn: Operation[],
  instrumentsIn: Instrument[],
  market: MarketData,
  today: string = new Date().toISOString().slice(0, 10),
): PortfolioResult {
  const ops = [...opsIn].sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : a.opKey < b.opKey ? -1 : 1));
  const instruments = new Map(instrumentsIn.map((i) => [i.key, i]));
  const priceLookup = new Map<string, { lk: SeriesLookup; cur: string }>();
  for (const [sym, s] of market.history) priceLookup.set(sym.toUpperCase(), { lk: new SeriesLookup(s.points), cur: s.currency });
  const fxLookup = new Map<string, SeriesLookup>();
  for (const [cur, s] of market.fx) fxLookup.set(cur.toUpperCase(), new SeriesLookup(s.points));

  const fxNow = (cur: string): number => {
    const { code, factor } = normalizeCurrency(cur);
    if (code === 'PLN') return factor;
    const q = market.quotes.get(`${code}PLN=X`);
    if (q && q.price > 0) return q.price * factor;
    const lk = fxLookup.get(code);
    const v = lk?.at(today) ?? lk?.firstValue();
    return (v ?? 1) * factor;
  };
  const fxAt = (cur: string, date: string): number => {
    const { code, factor } = normalizeCurrency(cur);
    if (code === 'PLN') return factor;
    const lk = fxLookup.get(code);
    const v = lk?.at(date) ?? lk?.firstValue();
    return v !== undefined ? v * factor : fxNow(cur);
  };

  // Stan narastający.
  const units = new Map<string, number>();
  const cost = new Map<string, number>();
  const lastTrade = new Map<string, number>();
  const dividends = new Map<string, number>();
  const meta = new Map<string, { name: string; yahooSymbol: string; kind: InstrumentKind; currency: string }>();
  const cash = new Map<string, number>();
  let deposits = 0;
  let dividendsTotal = 0;
  let dividends12m = 0;
  const yearAgo = addDays(today, -365);

  const priceAt = (id: string, date: string): { pln: number; src: Position['priceSource'] } => {
    const p = priceLookup.get(id);
    if (p) {
      const v = date >= today ? market.quotes.get(id)?.price ?? p.lk.at(date) : p.lk.at(date);
      if (v !== undefined && v > 0) return { pln: v * fxAt(p.cur, date), src: 'kurs' };
    } else if (date >= today) {
      const q = market.quotes.get(id);
      if (q && q.price > 0) return { pln: q.price * fxNow(q.currency), src: 'kurs' };
    }
    const lt = lastTrade.get(id);
    if (lt !== undefined) return { pln: lt, src: 'ostatnia transakcja' };
    return { pln: 0, src: 'brak' };
  };

  const valueAt = (date: string): number => {
    let v = 0;
    for (const [id, u] of units) if (u > EPS) v += u * priceAt(id, date).pln;
    for (const [cur, c] of cash) v += c * fxAt(cur, date);
    return v;
  };

  const history: HistoryPoint[] = [];
  let twrIndex = 1;
  let prevValue = 0;
  let prevDeposits = 0;
  let i = 0;
  const start = ops.length ? ops[0].date.slice(0, 10) : today;
  for (let day = start; day <= today; day = addDays(day, 1)) {
    while (i < ops.length && ops[i].date.slice(0, 10) <= day) {
      const op = ops[i++];
      const amountPln = op.amount * fxAt(op.currency, day);
      cash.set(op.currency, (cash.get(op.currency) ?? 0) + op.amount);
      if (op.deposit) deposits += op.deposit * fxAt(op.currency, day);
      if (op.instrumentKey) {
        const inst = instruments.get(op.instrumentKey);
        const id = positionId(inst, op.instrumentKey);
        if (!meta.has(id)) {
          meta.set(id, {
            name: inst?.name ?? op.instrumentKey,
            yahooSymbol: inst?.yahooSymbol ?? '',
            kind: inst?.kind ?? 'akcja',
            currency: inst?.currency ?? '',
          });
        }
        if (op.type === 'buy' || op.type === 'sell') {
          const before = units.get(id) ?? 0;
          if (op.units > 0) {
            cost.set(id, (cost.get(id) ?? 0) + Math.abs(amountPln));
          } else if (before > EPS) {
            const share = Math.min(1, Math.abs(op.units) / before);
            cost.set(id, (cost.get(id) ?? 0) * (1 - share));
          }
          units.set(id, before + op.units);
          if (op.pricePln && op.pricePln > 0) lastTrade.set(id, op.pricePln);
          else if (Math.abs(op.units) > EPS) lastTrade.set(id, Math.abs(amountPln) / Math.abs(op.units));
        }
        if (op.type === 'dividend' || op.type === 'dividend_tax') {
          dividends.set(id, (dividends.get(id) ?? 0) + amountPln);
        }
      }
      if (op.type === 'dividend' || op.type === 'dividend_tax') {
        dividendsTotal += amountPln;
        if (day > yearAgo) dividends12m += amountPln;
      }
    }
    const value = valueAt(day);
    const flow = deposits - prevDeposits;
    if (history.length > 0) {
      const base = prevValue + flow;
      const r = base > 1 ? value / base - 1 : 0;
      twrIndex *= 1 + r;
    }
    history.push({ date: day, value, deposits, twr: twrIndex - 1 });
    prevValue = value;
    prevDeposits = deposits;
  }

  // Pozycje dziś.
  const positions: Position[] = [];
  const missing: string[] = [];
  for (const [id, u] of units) {
    if (u <= 1e-6) continue;
    const m = meta.get(id)!;
    const pr = priceAt(id, today);
    if (pr.src !== 'kurs') missing.push(m.yahooSymbol || id);
    const valuePln = u * pr.pln;
    const c = cost.get(id) ?? 0;
    positions.push({
      id,
      name: m.name,
      yahooSymbol: m.yahooSymbol,
      kind: m.kind,
      currency: normalizeCurrency(priceLookup.get(id)?.cur ?? market.quotes.get(id)?.currency ?? m.currency).code,
      units: u,
      costPln: c,
      valuePln,
      profitPln: valuePln - c,
      returnPct: c > 0 ? (valuePln - c) / c : 0,
      weight: 0,
      dividendsPln: dividends.get(id) ?? 0,
      priceSource: pr.src,
    });
  }
  const cashByCurrency: Record<string, number> = {};
  let cashPln = 0;
  for (const [cur, c] of cash) {
    if (Math.abs(c) < 0.005) continue;
    cashByCurrency[cur] = c;
    cashPln += c * fxNow(cur);
  }
  const positionsValue = positions.reduce((s, p) => s + p.valuePln, 0);
  const value = positionsValue + cashPln;
  for (const p of positions) p.weight = value > 0 ? p.valuePln / value : 0;
  positions.sort((a, b) => b.valuePln - a.valuePln);

  // Ostatni punkt historii = wycena z bieżących kursów.
  if (history.length) {
    history[history.length - 1].value = value;
    if (history.length > 1) {
      const prev = history[history.length - 2];
      const base = prev.value + (deposits - prev.deposits);
      const prevIndex = 1 + prev.twr;
      history[history.length - 1].twr = prevIndex * (base > 1 ? value / base : 1) - 1;
    }
  }

  const sumBy = (rows: { label: string; value: number }[]): Breakdown[] => {
    const m = new Map<string, number>();
    for (const r of rows) m.set(r.label, (m.get(r.label) ?? 0) + r.value);
    return [...m.entries()]
      .map(([label, v]) => ({ label, value: v, share: value > 0 ? v / value : 0 }))
      .filter((b) => Math.abs(b.value) > 0.005)
      .sort((a, b) => b.value - a.value);
  };
  const byKind = sumBy([
    ...positions.map((p) => ({ label: p.kind === 'etf' ? 'ETF-y' : 'Akcje', value: p.valuePln })),
    { label: 'Gotówka', value: cashPln },
  ]);
  const byCurrency = sumBy([
    ...positions.map((p) => ({ label: p.currency || '?', value: p.valuePln })),
    ...Object.entries(cashByCurrency).map(([cur, c]) => ({ label: normalizeCurrency(cur).code, value: c * fxNow(cur) })),
  ]);

  const last = history[history.length - 1];
  const prev = history.length > 1 ? history[history.length - 2] : undefined;
  return {
    asOf: today,
    value,
    deposits,
    profit: value - deposits,
    profitPct: deposits > 0 ? (value - deposits) / deposits : 0,
    twr: last?.twr ?? 0,
    cashPln,
    cashByCurrency,
    dividends12m,
    dividendsTotal,
    changeSincePrev: prev ? value - prev.value - (deposits - prev.deposits) : null,
    positions,
    history,
    byKind,
    byCurrency,
    missingPrices: missing,
  };
}

/** Symbole potrzebne do wyceny (wszystkie pozycje kiedykolwiek posiadane) i data pierwszej operacji. */
export function requiredSymbols(ops: Operation[], instruments: Instrument[]): { symbols: string[]; from: string | null } {
  const inst = new Map(instruments.map((i) => [i.key, i]));
  const syms = new Set<string>();
  let from: string | null = null;
  for (const op of ops) {
    if (!from || op.date < from) from = op.date.slice(0, 10);
    if ((op.type === 'buy' || op.type === 'sell') && op.instrumentKey) {
      const i = inst.get(op.instrumentKey);
      if (i?.yahooSymbol) syms.add(i.yahooSymbol.toUpperCase());
    }
  }
  return { symbols: [...syms].sort(), from };
}
