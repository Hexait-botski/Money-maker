// GET /api/monthly?symbol=KO
// -> { symbol, currency, name, type, exchange, price, hi52, lo52,
//      points: [["2016-01-01", close, adjclose], ...], dividends: [["2016-03-11", 0.35], ...] }
//    Miesięczne zamknięcia z ~11 lat (adjclose = zwrot z dywidendami) - do "Sprawdź spółkę".
import { cached, fetchChart, json, normalize, SYMBOL_RE } from './_yahoo';

export async function handleMonthly(request: Request, ctx: { waitUntil(p: Promise<unknown>): void }): Promise<Response> {
  const url = new URL(request.url);
  const symbol = url.searchParams.get('symbol') ?? '';
  if (!SYMBOL_RE.test(symbol)) return json({ error: 'zły symbol' }, 60);

  return cached(request, ctx, 6 * 3600, async () => {
    const now = Math.floor(Date.now() / 1000);
    const r = await fetchChart(symbol, `period1=${now - Math.round(11 * 365.25 * 86400)}&period2=${now + 2 * 86400}&interval=1mo&events=div`);
    if (!r) return json({ symbol, error: 'brak danych z Yahoo' }, 300);
    const { currency, factor } = normalize(r.meta.currency);
    const off = r.meta.gmtoffset ?? 0;
    const ts = r.timestamp ?? [];
    const close = r.indicators?.quote?.[0]?.close ?? [];
    const adj = r.indicators?.adjclose?.[0]?.adjclose ?? [];
    const points: [string, number, number][] = [];
    for (let i = 0; i < ts.length; i++) {
      const c = close[i];
      if (c == null || !(c > 0)) continue;
      const a = adj[i] != null && adj[i]! > 0 ? adj[i]! : c;
      // Słupki miesięczne zaczynają się o północy czasu giełdy; +12 h chroni przed przesunięciem
      // na poprzedni dzień przy zmianie czasu (np. Londyn latem). Ostatni punkt to bieżąca cena.
      const shift = i < ts.length - 1 ? 12 * 3600 : 0;
      const day = new Date((ts[i] + off + shift) * 1000).toISOString().slice(0, 10);
      const row: [string, number, number] = [day, c * factor, a * factor];
      // Yahoo dokleja bieżącą cenę jako osobny punkt w tym samym miesiącu - zostaje ostatni.
      if (points.length && points[points.length - 1][0].slice(0, 7) === day.slice(0, 7)) points[points.length - 1] = row;
      else points.push(row);
    }
    if (!points.length) return json({ symbol, error: 'brak notowań' }, 300);
    const dividends: [string, number][] = Object.values(r.events?.dividends ?? {})
      .filter((d) => d.amount > 0)
      .map((d) => [new Date((d.date + off) * 1000).toISOString().slice(0, 10), d.amount * factor] as [string, number])
      .sort((a, b) => (a[0] < b[0] ? -1 : 1));
    const m = r.meta;
    const type = (m.instrumentType ?? '').toUpperCase();
    return json(
      {
        symbol: symbol.toUpperCase(),
        currency,
        name: m.longName ?? m.shortName ?? symbol.toUpperCase(),
        type: type === 'ETF' || type === 'MUTUALFUND' ? 'etf' : 'akcja',
        exchange: m.fullExchangeName ?? m.exchangeName ?? '',
        price: m.regularMarketPrice ? m.regularMarketPrice * factor : points[points.length - 1][1],
        hi52: m.fiftyTwoWeekHigh ? m.fiftyTwoWeekHigh * factor : null,
        lo52: m.fiftyTwoWeekLow ? m.fiftyTwoWeekLow * factor : null,
        points,
        dividends,
      },
      6 * 3600,
    );
  });
}
