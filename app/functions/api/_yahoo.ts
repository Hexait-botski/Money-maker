// Wspólne funkcje dla /api/history, /api/quote i /api/monthly.
// Pobiera dane z nieoficjalnego API Yahoo (v8/chart) i zapamiętuje odpowiedź w cache Cloudflare.

export const SYMBOL_RE = /^[A-Za-z0-9.^=\-]{1,24}$/;
const ROOT = 'https://query1.finance.yahoo.com/v8/finance/chart/';

export interface ChartMeta {
  currency?: string;
  regularMarketPrice?: number;
  regularMarketTime?: number;
  previousClose?: number;
  chartPreviousClose?: number;
  gmtoffset?: number;
  longName?: string;
  shortName?: string;
  instrumentType?: string;
  fiftyTwoWeekHigh?: number;
  fiftyTwoWeekLow?: number;
  fullExchangeName?: string;
  exchangeName?: string;
}

export interface ChartResult {
  meta: ChartMeta;
  timestamp?: number[];
  indicators?: { quote?: { close?: (number | null)[] }[]; adjclose?: { adjclose?: (number | null)[] }[] };
  events?: { dividends?: Record<string, { amount: number; date: number }> };
}

/** Pensy (GBp) -> funty. */
export function normalize(cur: string | undefined): { currency: string; factor: number } {
  if (cur === 'GBp' || cur === 'GBX' || cur === 'GBPX') return { currency: 'GBP', factor: 0.01 };
  return { currency: (cur ?? '').toUpperCase() || 'PLN', factor: 1 };
}

export async function fetchChart(symbol: string, query: string): Promise<ChartResult | null> {
  try {
    const res = await fetch(`${ROOT}${encodeURIComponent(symbol)}?${query}`, {
      headers: { 'User-Agent': 'Mozilla/5.0', Accept: 'application/json' },
    });
    if (!res.ok) return null;
    const body = (await res.json()) as { chart?: { result?: ChartResult[] } };
    return body.chart?.result?.[0] ?? null;
  } catch {
    return null; // Yahoo niedostępne - symbol pomijany, aplikacja wycenia po ostatniej transakcji
  }
}

export function json(data: unknown, maxAge: number): Response {
  return new Response(JSON.stringify(data), {
    headers: {
      'Content-Type': 'application/json; charset=utf-8',
      'Cache-Control': `public, max-age=${maxAge}`,
    },
  });
}

/** Odpowiedź z cache Cloudflare albo wyliczona i zapisana na `maxAge` sekund. */
export async function cached(request: Request, ctx: { waitUntil(p: Promise<unknown>): void }, maxAge: number, make: () => Promise<Response>): Promise<Response> {
  const cache = (caches as unknown as { default: Cache }).default;
  const key = new Request(request.url, { method: 'GET' });
  const hit = await cache.match(key);
  if (hit) return hit;
  const res = await make();
  if (res.ok) ctx.waitUntil(cache.put(key, res.clone()));
  return res;
}
