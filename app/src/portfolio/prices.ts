import type { MarketData, PriceSeries, Quote } from './engine';
import { normalizeCurrency } from './engine';

/** Wersja odpowiedzi API: zmiana omija stare odpowiedzi z cache przeglądarki i Cloudflare
 *  (v2: notowania z dywidendami). */
const API_VERSION = 2;

async function getJson<T>(url: string): Promise<T | null> {
  try {
    const res = await fetch(url);
    if (!res.ok) return null;
    return (await res.json()) as T;
  } catch {
    return null;
  }
}

export async function fetchHistory(symbol: string, from: string): Promise<PriceSeries | null> {
  const r = await getJson<{ currency?: string; points?: [string, number][]; dividends?: [string, number][] }>(
    `/api/history?symbol=${encodeURIComponent(symbol)}&from=${from}&v=${API_VERSION}`,
  );
  if (!r?.points?.length) return null;
  return { currency: r.currency ?? 'PLN', points: r.points, dividends: r.dividends ?? [] };
}

export async function fetchQuotes(symbols: string[]): Promise<Map<string, Quote>> {
  const out = new Map<string, Quote>();
  for (let i = 0; i < symbols.length; i += 40) {
    const chunk = symbols.slice(i, i + 40);
    const r = await getJson<{ quotes?: Record<string, Quote> }>(`/api/quote?symbols=${chunk.map(encodeURIComponent).join(',')}`);
    for (const [k, v] of Object.entries(r?.quotes ?? {})) out.set(k.toUpperCase(), v);
  }
  return out;
}

/** Notowania instrumentów od `from`, kursy walut do PLN i kursy bieżące. */
export async function loadMarket(symbols: string[], from: string, extraCurrencies: string[]): Promise<MarketData> {
  const history = new Map<string, PriceSeries>();
  const results = await Promise.all(symbols.map(async (s) => [s, await fetchHistory(s, from)] as const));
  for (const [s, h] of results) if (h) history.set(s.toUpperCase(), h);

  const currencies = new Set<string>();
  for (const h of history.values()) currencies.add(normalizeCurrency(h.currency).code);
  for (const c of extraCurrencies) currencies.add(normalizeCurrency(c).code);
  currencies.delete('PLN');
  const fxSymbols = [...currencies].map((c) => `${c}PLN=X`);

  const fx = new Map<string, PriceSeries>();
  const fxResults = await Promise.all([...currencies].map(async (c) => [c, await fetchHistory(`${c}PLN=X`, from)] as const));
  for (const [c, h] of fxResults) if (h) fx.set(c, h);

  const quotes = await fetchQuotes([...symbols, ...fxSymbols]);
  return { history, fx, quotes };
}
