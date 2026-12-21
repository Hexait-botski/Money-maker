// GET /api/quote?symbols=KO,PZU.WA,USDPLN=X
// -> { quotes: { KO: { price, currency, previousClose, time, name, type } } }
import { cached, fetchChart, json, normalize, SYMBOL_RE } from './_yahoo';

export async function handleQuote(request: Request, ctx: { waitUntil(p: Promise<unknown>): void }): Promise<Response> {
  const url = new URL(request.url);
  const symbols = (url.searchParams.get('symbols') ?? '')
    .split(',')
    .map((s) => s.trim())
    .filter((s) => SYMBOL_RE.test(s))
    .slice(0, 60);
  if (!symbols.length) return json({ error: 'brak symboli' }, 60);

  return cached(request, ctx, 300, async () => {
    const quotes: Record<string, unknown> = {};
    await Promise.all(
      symbols.map(async (s) => {
        // range=1d: previousClose / chartPreviousClose = zamknięcie poprzedniej sesji.
        const r = await fetchChart(s, 'range=1d&interval=1d');
        if (!r || !(r.meta.regularMarketPrice! > 0)) return;
        const { currency, factor } = normalize(r.meta.currency);
        const prev = r.meta.previousClose ?? r.meta.chartPreviousClose;
        quotes[s.toUpperCase()] = {
          price: r.meta.regularMarketPrice! * factor,
          currency,
          previousClose: prev ? prev * factor : null,
          time: r.meta.regularMarketTime ? new Date(r.meta.regularMarketTime * 1000).toISOString() : null,
          name: r.meta.longName ?? r.meta.shortName ?? null,
          type: r.meta.instrumentType ?? null,
        };
      }),
    );
    return json({ quotes }, 300);
  });
}

export const onRequestGet: PagesFunction = (context) => handleQuote(context.request, context);
