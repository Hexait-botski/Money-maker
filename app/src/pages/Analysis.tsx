import { useMemo, useState } from 'react';
import { CartesianGrid, Line, LineChart, ResponsiveContainer, Tooltip, XAxis, YAxis } from 'recharts';
import type { PortfolioState } from '../usePortfolio';
import { BENCHMARKS, compareWithBenchmarks, PORTFOLIO_ID } from '../portfolio/benchmarks';
import { fmtDate, fmtMonth, fmtPln, fmtSignedPct, fmtSignedPln, signClass } from '../lib/format';

const LINES = [
  { id: PORTFOLIO_ID, name: 'Twój portfel', color: '#60a5fa' },
  { id: 'sp500', name: 'S&P 500', color: '#fbbf24' },
  { id: 'mwig40', name: 'mWIG40', color: '#a78bfa' },
];
type Range = '1R' | '3L' | 'ALL';
const RANGES: { id: Range; label: string; days: number }[] = [
  { id: '1R', label: '1 rok', days: 366 },
  { id: '3L', label: '3 lata', days: 1096 },
  { id: 'ALL', label: 'Całość', days: 100000 },
];
const pct = (v: number | null | undefined) => (v == null ? '–' : fmtSignedPct(v));

export default function Analysis({ p }: { p: PortfolioState }) {
  const [range, setRange] = useState<Range>('ALL');
  const [by, setBy] = useState<'months' | 'years'>('months');
  const cmp = useMemo(() => (p.result && p.market ? compareWithBenchmarks(p.result.history, p.market) : null), [p.result, p.market]);
  const chart = useMemo(() => {
    if (!cmp) return [];
    const days = RANGES.find((r) => r.id === range)!.days;
    const pts = cmp.series.length > days ? cmp.series.slice(cmp.series.length - days) : cmp.series;
    const base = pts[0]?.values ?? {};
    const step = Math.max(1, Math.ceil(pts.length / 400));
    return pts
      .filter((_, i) => i % step === 0 || i === pts.length - 1)
      .map((pt) => {
        const row: Record<string, number | string | null> = { date: pt.date };
        for (const l of LINES) {
          const v = pt.values[l.id];
          const b = base[l.id];
          row[l.id] = v != null && b != null ? Math.round(((1 + v) / (1 + b) - 1) * 10000) / 100 : null;
        }
        return row;
      });
  }, [cmp, range]);

  if (!p.result) return <div className="empty muted">{p.loading ? 'Wczytywanie…' : 'Najpierw wgraj eksporty w zakładce Import.'}</div>;
  if (!cmp) return <div className="empty muted">Pobieram notowania indeksów…</div>;
  const [mine, ...bench] = cmp.summary;
  const known = bench.filter((b) => b.ret != null);
  const better = known.filter((b) => (mine.ret ?? 0) > (b.ret ?? 0));
  const verdict = !known.length
    ? 'Brak notowań indeksów.'
    : better.length === known.length
      ? 'Radzisz sobie lepiej niż oba indeksy.'
      : better.length === 0
        ? 'Na razie oba indeksy radzą sobie lepiej niż Twój portfel.'
        : `Wypadasz lepiej niż ${better.map((b) => b.name).join(', ')}, ale gorzej niż ${known.filter((b) => !better.includes(b)).map((b) => b.name).join(', ')}.`;
  const rows = by === 'months' ? cmp.months : cmp.years;
  const long = chart.length > 1 && Date.parse(String(chart[chart.length - 1].date)) - Date.parse(String(chart[0].date)) > 200 * 86400000;

  return (
    <>
      <h1>Portfel na tle rynku</h1>
      <p className="lede">
        Od {fmtDate(cmp.start)}: Twój portfel <b className={signClass(mine.ret ?? 0)}>{pct(mine.ret)}</b>
        {bench.map((b) => (
          <span key={b.id}>
            , {b.name} <b>{pct(b.ret)}</b>
          </span>
        ))}
        . {verdict}
      </p>
      <div className="panel" style={{ marginBottom: 12 }}>
        <div className="table-wrap">
          <table className="data">
            <thead>
              <tr>
                <th />
                <th className="num">Zwrot od początku</th>
                <th className="num">Ile masz / miałbyś dziś *</th>
                <th className="num">Twój portfel lepszy o</th>
              </tr>
            </thead>
            <tbody>
              {cmp.summary.map((s) => (
                <tr key={s.id}>
                  <td style={{ fontWeight: 600 }}>{s.name}</td>
                  <td className={`num ${signClass(s.ret ?? 0)}`}>{pct(s.ret)}</td>
                  <td className="num">{s.valueIf != null ? fmtPln(s.valueIf) : '–'}</td>
                  <td className={`num ${s.id === PORTFOLIO_ID || s.valueIf == null ? '' : signClass((mine.valueIf ?? 0) - s.valueIf)}`}>
                    {s.id === PORTFOLIO_ID || s.valueIf == null ? '–' : fmtSignedPln((mine.valueIf ?? 0) - s.valueIf)}
                  </td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <div className="small muted" style={{ marginTop: 8 }}>
          * Dla indeksu: ile miałbyś dziś, gdyby każdą wpłatę (i wypłatę) w tym samym dniu wkładać w ten indeks. Zwrot portfela liczony jest bez wpływu
          wpłat i wypłat, więc można go porównać ze zwrotem indeksu. Indeksy: {BENCHMARKS.map((b) => b.note).join('; ')}, w złotych.
        </div>
      </div>
      <div className="panel" style={{ marginBottom: 12 }}>
        <div className="chart-head">
          <h2>Zwrot od początku okresu (%)</h2>
          {RANGES.map((r) => (
            <button key={r.id} className={`btn${range === r.id ? ' primary' : ''}`} style={{ padding: '5px 10px' }} onClick={() => setRange(r.id)}>
              {r.label}
            </button>
          ))}
        </div>
        <div style={{ height: 300 }}>
          <ResponsiveContainer width="100%" height="100%">
            <LineChart data={chart} margin={{ top: 8, right: 8, bottom: 0, left: 0 }}>
              <CartesianGrid stroke="#1e2632" vertical={false} />
              <XAxis dataKey="date" tickFormatter={(d: string) => (long ? fmtMonth(d) : fmtDate(d).slice(0, 5))} stroke="#8c96a7" fontSize={11} minTickGap={40} />
              <YAxis stroke="#8c96a7" fontSize={11} width={44} tickFormatter={(v: number) => `${v}%`} />
              <Tooltip
                contentStyle={{ background: '#11161e', border: '1px solid #1e2632', borderRadius: 8 }}
                labelFormatter={(d) => fmtDate(String(d))}
                formatter={(v, n) => [`${Number(v).toFixed(1)}%`, LINES.find((l) => l.id === n)?.name ?? String(n)]}
              />
              {LINES.map((l) => (
                <Line key={l.id} type="monotone" dataKey={l.id} stroke={l.color} strokeWidth={l.id === PORTFOLIO_ID ? 2.5 : 1.8} dot={false} connectNulls isAnimationActive={false} />
              ))}
            </LineChart>
          </ResponsiveContainer>
        </div>
        <div style={{ display: 'flex', gap: 16, flexWrap: 'wrap' }} className="small">
          {LINES.map((l) => (
            <span key={l.id}>
              <span style={{ display: 'inline-block', width: 12, height: 3, background: l.color, verticalAlign: 'middle', marginRight: 6 }} />
              {l.name}
            </span>
          ))}
        </div>
      </div>
      <div className="panel">
        <div className="chart-head">
          <h2>Okres po okresie</h2>
          <button className={`btn${by === 'months' ? ' primary' : ''}`} style={{ padding: '5px 10px' }} onClick={() => setBy('months')}>
            Miesiące
          </button>
          <button className={`btn${by === 'years' ? ' primary' : ''}`} style={{ padding: '5px 10px' }} onClick={() => setBy('years')}>
            Lata
          </button>
        </div>
        <div className="table-wrap">
          <table className="data">
            <thead>
              <tr>
                <th>Okres</th>
                {LINES.map((l) => (
                  <th key={l.id} className="num">{l.name}</th>
                ))}
                <th className="num">Zysk portfela</th>
                <th className="num">Wpłaty netto</th>
              </tr>
            </thead>
            <tbody>
              {rows.map((r) => (
                <tr key={r.key}>
                  <td>{r.label}</td>
                  {LINES.map((l) => (
                    <td key={l.id} className={`num ${signClass(r.returns[l.id] ?? 0)}`}>{pct(r.returns[l.id])}</td>
                  ))}
                  <td className={`num ${signClass(r.profit)}`}>{fmtSignedPln(r.profit)}</td>
                  <td className="num muted">{fmtPln(r.deposits)}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </div>
    </>
  );
}
