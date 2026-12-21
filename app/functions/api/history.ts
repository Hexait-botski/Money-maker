// GET /api/history?symbol=KO&from=2024-02-01
// -> { symbol, currency, points: [["2024-02-01", 58.2], ...], dividends: [["2024-03-14", 0.485], ...] }
//    (dzienne zamknięcia i dywidendy na akcję wg daty ustalenia prawa, waluta bez pensów)
import { cached, fetchChart, json, normalize, SYMBOL_RE } from './_yahoo';

export async function handleHistory(request: Request, ctx: { waitUntil(p: Promise<unknown>): void }): Promise<Response> {
  const url = new URL(request.url);
  const symbol = url.searchParams.get('symbol') ?? '';
  const from = url.searchParams.get('from') ?? '';
  if (!SYMBOL_RE.test(symbol) || !/^\d{4}-\d{2}-\d{2}$/.test(from)) return json({ error: 'zły symbol albo data' }, 60);

  return cached(request, ctx, 6 * 3600, async () => {
    const p1 = Math.floor(Date.parse(from + 'T00:00:00Z') / 1000) - 10 * 86400;
    const p2 = Math.floor(Date.now() / 1000) + 86400;
    const r = await fetchChart(symbol, `period1=${p1}&period2=${p2}&interval=1d&events=div`);
    if (!r) return json({ symbol, error: 'brak danych z Yahoo' }, 300);
    const { currency, factor } = normalize(r.meta.currency);
    const off = r.meta.gmtoffset ?? 0;
    const ts = r.timestamp ?? [];
    const close = r.indicators?.quote?.[0]?.close ?? [];
    const points: [string, number][] = [];
    for (let i = 0; i < ts.length; i++) {
      const c = close[i];
      if (c == null || !(c > 0)) continue;
      const day = new Date((ts[i] + off) * 1000).toISOString().slice(0, 10);
      if (points.length && points[points.length - 1][0] === day) points[points.length - 1][1] = c * factor;
      else points.push([day, c * factor]);
    }
    const dividends: [string, number][] = Object.values(r.events?.dividends ?? {})
      .filter((d) => d.amount > 0)
      .map((d) => [new Date((d.date + off) * 1000).toISOString().slice(0, 10), d.amount * factor] as [string, number])
      .sort((a, b) => (a[0] < b[0] ? -1 : 1));
    return json({ symbol, currency, points, dividends }, 6 * 3600);
  });
}

export const onRequestGet: PagesFunction = (context) => handleHistory(context.request, context);
