// "Sprawdź spółkę": liczby pod długi termin i dywidendy z miesięcznych notowań Yahoo
// (te same testy co w arkuszu Excela "Sprawdź spółkę").
import { fmtPct } from '../lib/format';

export interface MonthlyData {
  symbol: string;
  currency: string;
  name: string;
  type: 'akcja' | 'etf';
  exchange: string;
  price: number;
  hi52: number | null;
  lo52: number | null;
  /** [data, zamknięcie, zamknięcie z dywidendami] - miesięcznie, rosnąco. */
  points: [string, number, number][];
  dividends: [string, number][];
}

export interface Check {
  text: string;
  pass: boolean;
}

export interface PeriodReturn {
  years: number;
  /** Średnio rocznie, z dywidendami: w walucie notowań / w PLN / S&P 500 w PLN. */
  cur: number | null;
  pln: number | null;
  bench: number | null;
}

export interface StockMetrics {
  isEtf: boolean;
  returns: PeriodReturn[];
  mdd: number;
  peak: string | null;
  trough: string | null;
  /** Ile miesięcy trwało odrobienie największego spadku; -1 = jeszcze nie. */
  recMonths: number;
  /** Dziś poniżej szczytu (z całej historii, ~10 lat). */
  curDD: number;
  annual: { year: number; amount: number }[];
  ttm: number;
  nTtm: number;
  yld: number;
  payYears: number;
  upYears: number;
  cuts: number;
  g5: number | null;
  avgYld5: number;
  freq: string;
  months: string;
  /** ETF akumulujący - ocena dywidendy nie dotyczy. */
  divNA: boolean;
  divChecks: Check[];
  ltChecks: Check[];
  divScore: number;
  ltScore: number;
  signals: string[];
}

export const WITHHOLDING: Record<string, number> = { USD: 0.15, PLN: 0.19 };

const MONTHS = ['sty', 'lut', 'mar', 'kwi', 'maj', 'cze', 'lip', 'sie', 'wrz', 'paź', 'lis', 'gru'];

function addMonths(iso: string, n: number): string {
  const [y, m, d] = iso.split('-').map(Number);
  const t = new Date(Date.UTC(y, m - 1 + n, 1));
  const last = new Date(Date.UTC(t.getUTCFullYear(), t.getUTCMonth() + 1, 0)).getUTCDate();
  t.setUTCDate(Math.min(d, last));
  return t.toISOString().slice(0, 10);
}
const dayNum = (iso: string) => Date.parse(iso + 'T00:00:00Z') / 86400000;
const monthsBetween = (a: string, b: string) => (Number(b.slice(0, 4)) - Number(a.slice(0, 4))) * 12 + Number(b.slice(5, 7)) - Number(a.slice(5, 7));

/** Ostatni punkt nie później niż `iso` + 3 dni (indeks albo -1). */
function indexAtOrBefore(points: [string, ...number[]][], iso: string): number {
  const lim = dayNum(iso) + 3;
  let idx = -1;
  for (let i = 0; i < points.length; i++) {
    if (dayNum(points[i][0]) <= lim) idx = i;
    else break;
  }
  return idx;
}

function fxAt(fx: MonthlyData, iso: string): number {
  const i = indexAtOrBefore(fx.points, iso);
  return i >= 0 ? fx.points[i][1] : (fx.points[0]?.[1] ?? 0);
}

/** Średni roczny zwrot z dywidendami z ostatnich n lat; z `fx` - w złotych. */
function cagr(cd: MonthlyData, n: number, fx?: MonthlyData | null): number | null {
  const pts = cd.points;
  if (pts.length < 2) return null;
  const last = pts[pts.length - 1];
  const i0 = indexAtOrBefore(pts, addMonths(last[0], -12 * n));
  if (i0 < 0) return null;
  if (dayNum(last[0]) - dayNum(pts[i0][0]) < 365 * n - 45) return null;
  let a = pts[i0][2];
  let b = last[2];
  if (fx) {
    const f0 = fxAt(fx, pts[i0][0]);
    const f1 = fxAt(fx, last[0]);
    if (!(f0 > 0) || !(f1 > 0)) return null;
    a *= f0;
    b *= f1;
  }
  if (!(a > 0)) return null;
  return Math.pow(b / a, 1 / n) - 1;
}

function maxDrawdown(cd: MonthlyData) {
  const pts = cd.points;
  let mdd = 0;
  let peak = pts[0]?.[1] ?? 0;
  let peakI = 0;
  let bestPeak = -1;
  let bestTrough = -1;
  for (let i = 0; i < pts.length; i++) {
    if (pts[i][1] > peak) {
      peak = pts[i][1];
      peakI = i;
    }
    if (peak > 0) {
      const dd = pts[i][1] / peak - 1;
      if (dd < mdd) {
        mdd = dd;
        bestPeak = peakI;
        bestTrough = i;
      }
    }
  }
  const curDD = peak > 0 && pts.length ? pts[pts.length - 1][1] / peak - 1 : 0;
  let recMonths = -1;
  if (bestTrough >= 0) {
    for (let j = bestTrough; j < pts.length; j++) {
      if (pts[j][1] >= pts[bestPeak][1]) {
        recMonths = monthsBetween(pts[bestTrough][0], pts[j][0]);
        break;
      }
    }
  }
  return {
    mdd,
    curDD,
    recMonths,
    peak: bestPeak >= 0 ? pts[bestPeak][0] : null,
    trough: bestTrough >= 0 ? pts[bestTrough][0] : null,
  };
}

/**
 * @param fx kurs waluty notowań do PLN (null, gdy notowania są w PLN)
 * @param bench S&P 500 z dywidendami (SPY, USD), @param fxUsd USD/PLN
 */
export function computeStockMetrics(cd: MonthlyData, bench: MonthlyData | null, fxUsd: MonthlyData | null, fx: MonthlyData | null, today: string): StockMetrics {
  const isEtf = cd.type === 'etf';
  const plnListed = cd.currency === 'PLN';
  const returns: PeriodReturn[] = [1, 3, 5, 10].map((n) => {
    const cur = cagr(cd, n);
    const pln = plnListed ? cur : fx ? cagr(cd, n, fx) : null;
    const b = bench && fxUsd ? cagr(bench, n, fxUsd) : null;
    return { years: n, cur, pln, bench: b };
  });
  const dd = maxDrawdown(cd);

  // Dywidendy: 10 pełnych lat + bieżący, ostatnie 12 miesięcy, miesiące wypłat.
  const y = Number(today.slice(0, 4));
  const annualArr = new Array<number>(11).fill(0);
  const yearAgo = dayNum(today) - 365;
  let ttm = 0;
  let nTtm = 0;
  const paid = new Array<boolean>(12).fill(false);
  for (const [d, a] of cd.dividends) {
    const idx = Number(d.slice(0, 4)) - (y - 10);
    if (idx >= 0 && idx <= 10) annualArr[idx] += a;
    if (dayNum(d) > yearAgo) {
      ttm += a;
      nTtm++;
      paid[Number(d.slice(5, 7)) - 1] = true;
    }
  }
  const yld = cd.price > 0 ? ttm / cd.price : 0;
  const g5 = annualArr[9] > 0 && annualArr[4] > 0 ? Math.pow(annualArr[9] / annualArr[4], 1 / 5) - 1 : null;
  let payYears = 0;
  for (let k = 9; k >= 0 && annualArr[k] > 0; k--) payYears++;
  let upYears = 0;
  for (let k = 9; k >= 1 && annualArr[k - 1] > 0 && annualArr[k] > annualArr[k - 1] * 1.0001; k--) upYears++;
  let cuts = 0;
  for (let k = 1; k <= 9; k++) if (annualArr[k - 1] > 0 && annualArr[k] < annualArr[k - 1] * 0.98) cuts++;
  const freq =
    nTtm === 0 ? (isEtf ? 'brak wypłat (ETF akumulujący)' : 'brak wypłat') : nTtm === 1 ? 'raz w roku' : nTtm === 2 ? 'co pół roku' : nTtm <= 5 ? 'co kwartał' : 'co miesiąc';
  const months = MONTHS.filter((_, i) => paid[i]).join(', ');
  let sumY = 0;
  let nY = 0;
  for (let k = 5; k <= 9; k++) {
    const yr = String(y - 10 + k);
    const ye = cd.points.filter((p) => p[0].startsWith(yr)).pop();
    if (annualArr[k] > 0 && ye && ye[1] > 0) {
      sumY += annualArr[k] / ye[1];
      nY++;
    }
  }
  const avgYld5 = nY ? sumY / nY : 0;
  const divNA = isEtf && nTtm === 0 && payYears === 0;
  const annual = annualArr.map((amount, k) => ({ year: y - 10 + k, amount }));

  // Testy "x/6" - proste warunki spełnia / nie spełnia.
  const p = fmtPct;
  const divChecks: Check[] = [
    { text: `Stopa dywidendy powyżej 2% (${p(yld)})`, pass: yld > 0.02 },
    { text: `Wypłaty co roku od co najmniej 10 lat (${payYears})`, pass: payYears >= 10 },
    { text: `Podwyżki od co najmniej 5 lat z rzędu (${upYears})`, pass: upYears >= 5 },
    g5 !== null
      ? { text: `Wzrost dywidendy w 5 lat powyżej 3% rocznie (${p(g5)})`, pass: g5 > 0.03 }
      : { text: 'Wzrost dywidendy w 5 lat powyżej 3% rocznie (brak danych)', pass: false },
    { text: `Bez obniżki dywidendy w 10 lat (obniżki: ${cuts})`, pass: cuts === 0 && payYears > 0 },
    avgYld5 > 0
      ? { text: `Stopa wyższa niż jej średnia z 5 lat (${p(avgYld5)})`, pass: yld > avgYld5 }
      : { text: 'Stopa wyższa niż jej średnia z 5 lat (brak danych)', pass: false },
  ];
  const r5 = returns[2];
  const r10 = returns[3];
  const ltChecks: Check[] = [
    r5.pln !== null && r5.bench !== null
      ? { text: `5 lat: lepiej niż S&P 500 w złotych (${p(r5.pln)} vs ${p(r5.bench)} rocznie)`, pass: r5.pln > r5.bench }
      : { text: '5 lat: lepiej niż S&P 500 w złotych (za krótka historia)', pass: false },
    r10.pln !== null && r10.bench !== null
      ? { text: `10 lat: lepiej niż S&P 500 w złotych (${p(r10.pln)} vs ${p(r10.bench)} rocznie)`, pass: r10.pln > r10.bench }
      : { text: '10 lat: lepiej niż S&P 500 w złotych (za krótka historia)', pass: false },
    r10.pln !== null
      ? { text: `10 lat: zarobek w złotych (${p(r10.pln)} rocznie)`, pass: r10.pln > 0 }
      : { text: '10 lat: zarobek w złotych (za krótka historia)', pass: false },
    { text: `Największy spadek płytszy niż 40% (${p(dd.mdd)})`, pass: dd.mdd > -0.4 },
    {
      text: `Spadek odrobiony w mniej niż 2 lata (${dd.recMonths >= 0 ? `${dd.recMonths} mies.` : 'jeszcze nie'})`,
      pass: (dd.recMonths >= 0 && dd.recMonths < 24) || dd.mdd > -0.1,
    },
    { text: `Kurs blisko szczytu z 10 lat (${p(dd.curDD)})`, pass: dd.curDD > -0.15 },
  ];

  const signals: string[] = [];
  if (yld > 0 && avgYld5 > 0) {
    if (yld > avgYld5 * 1.1) signals.push(`Stopa dywidendy ${p(yld)} - wyżej niż jej średnia z 5 lat (${p(avgYld5)}): kurs względnie niski albo dywidenda wzrosła.`);
    else if (yld < avgYld5 * 0.9) signals.push(`Stopa dywidendy ${p(yld)} - niżej niż jej średnia z 5 lat (${p(avgYld5)}): kurs względnie wysoki albo dywidenda spadła.`);
  }
  if (upYears >= 5) signals.push(`Dywidenda rośnie ${upYears} lat z rzędu.`);
  if (annualArr[9] > 0 && annualArr[8] > 0 && annualArr[9] < annualArr[8] * 0.98)
    signals.push(`W ${y - 1} dywidenda spadła o ${p(1 - annualArr[9] / annualArr[8])} względem ${y - 2}.`);
  if (cd.hi52 && cd.price < cd.hi52 * 0.8) signals.push(`Kurs ${p(1 - cd.price / cd.hi52)} poniżej maksimum z 52 tygodni.`);
  if (r5.pln !== null && r5.bench !== null)
    signals.push(
      `Przez 5 lat (w złotych, z dywidendami): ${r5.pln > r5.bench ? 'lepiej' : 'gorzej'} niż S&P 500 o ${(Math.abs(r5.pln - r5.bench) * 100).toLocaleString('pl-PL', { maximumFractionDigits: 1, minimumFractionDigits: 1 })} pkt proc. rocznie.`,
    );
  if (dd.mdd < -0.3) signals.push(`Duże wahania: największy spadek w 10 latach ${p(dd.mdd)}.`);
  if (divNA) signals.push('ETF akumulujący - dywidendy zostają w funduszu (widać je w zwrocie, nie jako wypłaty).');

  return {
    isEtf,
    returns,
    ...dd,
    annual,
    ttm,
    nTtm,
    yld,
    payYears,
    upYears,
    cuts,
    g5,
    avgYld5,
    freq,
    months,
    divNA,
    divChecks,
    ltChecks,
    divScore: divChecks.filter((c) => c.pass).length,
    ltScore: ltChecks.filter((c) => c.pass).length,
    signals,
  };
}

const memo = new Map<string, Promise<MonthlyData | null>>();

/** Miesięczne notowania (zapamiętane na czas sesji - S&P 500 i kursy walut pobierane raz). */
export function fetchMonthly(symbol: string): Promise<MonthlyData | null> {
  const key = symbol.toUpperCase();
  let p = memo.get(key);
  if (!p) {
    p = loadMonthly(key).then((d) => {
      if (!d) memo.delete(key);
      return d;
    });
    memo.set(key, p);
  }
  return p;
}

async function loadMonthly(symbol: string): Promise<MonthlyData | null> {
  try {
    const res = await fetch(`/api/monthly?symbol=${encodeURIComponent(symbol)}`);
    if (!res.ok) return null;
    const d = (await res.json()) as MonthlyData & { error?: string };
    if (d.error || !d.points?.length) return null;
    return d;
  } catch {
    return null;
  }
}

/** Instrument z danymi do porównań (S&P 500 i kursy walut pobierane raz). */
export async function checkSymbol(symbol: string, today: string): Promise<{ data: MonthlyData; metrics: StockMetrics; fx: MonthlyData | null } | null> {
  const [data, bench, fxUsd] = await Promise.all([fetchMonthly(symbol), fetchMonthly('SPY'), fetchMonthly('USDPLN=X')]);
  if (!data) return null;
  let fx: MonthlyData | null = null;
  if (data.currency === 'USD') fx = fxUsd;
  else if (data.currency !== 'PLN') fx = await fetchMonthly(`${data.currency}PLN=X`);
  return { data, metrics: computeStockMetrics(data, bench, fxUsd, fx, today), fx };
}
