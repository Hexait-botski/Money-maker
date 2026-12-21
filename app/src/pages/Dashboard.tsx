import { useMemo, useState } from 'react';
import { Area, CartesianGrid, ComposedChart, Line, ResponsiveContainer, Tooltip, XAxis, YAxis } from 'recharts';
import type { PortfolioState } from '../usePortfolio';
import type { Breakdown, HistoryPoint, Position } from '../portfolio/engine';
import { fmtDate, fmtMonth, fmtPct, fmtPln, fmtPln0, fmtSignedPct, fmtSignedPln, fmtUnits, signClass } from '../lib/format';

const COLORS = ['#60a5fa', '#a78bfa', '#34d399', '#fbbf24', '#f472b6', '#22d3ee', '#fb923c', '#94a3b8'];
type Range = '3M' | '1R' | '3L' | 'ALL';
const RANGES: { id: Range; label: string; days: number }[] = [
  { id: '3M', label: '3 mies.', days: 92 },
  { id: '1R', label: '1 rok', days: 366 },
  { id: '3L', label: '3 lata', days: 1096 },
  { id: 'ALL', label: 'Całość', days: 100000 },
];

function Kpi({ label, value, sub, cls, hero }: { label: string; value: string; sub?: string; cls?: string; hero?: boolean }) {
  return (
    <div className={`kpi${hero ? ' hero' : ''}`}>
      <div className="label">{label}</div>
      <div className={`value ${cls ?? ''}`}>{value}</div>
      {sub && <div className="sub">{sub}</div>}
    </div>
  );
}

/** Rzadsze punkty przy długim okresie (wykres pozostaje lekki). */
function thin(points: HistoryPoint[], max = 400): HistoryPoint[] {
  if (points.length <= max) return points;
  const step = Math.ceil(points.length / max);
  const out = points.filter((_, i) => i % step === 0);
  if (out[out.length - 1] !== points[points.length - 1]) out.push(points[points.length - 1]);
  return out;
}

function ValueChart({ history }: { history: HistoryPoint[] }) {
  const [range, setRange] = useState<Range>('ALL');
  const data = useMemo(() => {
    const days = RANGES.find((r) => r.id === range)!.days;
    const cut = history.length > days ? history.slice(history.length - days) : history;
    return thin(cut).map((p) => ({ date: p.date, value: Math.round(p.value * 100) / 100, deposits: Math.round(p.deposits * 100) / 100 }));
  }, [history, range]);
  const long = data.length > 1 && Date.parse(data[data.length - 1].date) - Date.parse(data[0].date) > 200 * 86400000;
  return (
    <div className="panel">
      <div className="chart-head">
        <h2>Wartość portfela i wpłaty</h2>
        {RANGES.map((r) => (
          <button key={r.id} className={`btn small${range === r.id ? ' primary' : ''}`} style={{ padding: '5px 10px' }} onClick={() => setRange(r.id)}>
            {r.label}
          </button>
        ))}
      </div>
      <div style={{ height: 280 }}>
        <ResponsiveContainer width="100%" height="100%">
          <ComposedChart data={data} margin={{ top: 8, right: 8, bottom: 0, left: 0 }}>
            <defs>
              <linearGradient id="gv" x1="0" y1="0" x2="0" y2="1">
                <stop offset="0%" stopColor="#60a5fa" stopOpacity={0.35} />
                <stop offset="100%" stopColor="#60a5fa" stopOpacity={0} />
              </linearGradient>
            </defs>
            <CartesianGrid stroke="#1e2632" vertical={false} />
            <XAxis dataKey="date" tickFormatter={(d: string) => (long ? fmtMonth(d) : fmtDate(d).slice(0, 5))} stroke="#8c96a7" fontSize={11} minTickGap={40} />
            <YAxis stroke="#8c96a7" fontSize={11} width={56} tickFormatter={(v: number) => (v >= 1000 ? `${Math.round(v / 1000)} tys.` : String(v))} />
            <Tooltip
              contentStyle={{ background: '#11161e', border: '1px solid #1e2632', borderRadius: 8 }}
              labelFormatter={(d) => fmtDate(String(d))}
              formatter={(v, n) => [fmtPln(Number(v)), n === 'value' ? 'Wartość' : 'Wpłaty netto']}
            />
            <Area type="monotone" dataKey="value" stroke="#60a5fa" strokeWidth={2} fill="url(#gv)" isAnimationActive={false} />
            <Line type="stepAfter" dataKey="deposits" stroke="#8c96a7" strokeDasharray="5 4" dot={false} strokeWidth={1.5} isAnimationActive={false} />
          </ComposedChart>
        </ResponsiveContainer>
      </div>
      <div className="small muted">Niebieski: wartość portfela, przerywana: wpłaty netto (wpłaty − wypłaty).</div>
    </div>
  );
}

function Composition({ title, rows }: { title: string; rows: Breakdown[] }) {
  return (
    <div>
      <div className="small muted" style={{ textTransform: 'uppercase', letterSpacing: 0.5 }}>{title}</div>
      <div className="bar-stack">
        {rows.filter((r) => r.share > 0).map((r, i) => (
          <div key={r.label} style={{ width: `${r.share * 100}%`, background: COLORS[i % COLORS.length] }} title={`${r.label}: ${fmtPct(r.share)}`} />
        ))}
      </div>
      {rows.map((r, i) => (
        <div className="legend-row" key={r.label}>
          <span className="dot" style={{ background: COLORS[i % COLORS.length] }} />
          <span className="name">{r.label}</span>
          <span className="v">{fmtPln0(r.value)}</span>
          <span className="pct">{fmtPct(r.share)}</span>
        </div>
      ))}
    </div>
  );
}

function ProfitBars({ positions }: { positions: Position[] }) {
  const sorted = [...positions].sort((a, b) => b.profitPln - a.profitPln);
  const max = Math.max(1, ...sorted.map((p) => Math.abs(p.profitPln)));
  return (
    <div className="panel">
      <h2>Zysk i strata na każdej pozycji</h2>
      <div className="stack" style={{ gap: 6 }}>
        {sorted.map((p) => (
          <div key={p.id} className="pl-row">
            <span style={{ overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' }} title={p.name}>{p.name}</span>
            <div style={{ position: 'relative', height: 14 }}>
              <div style={{ position: 'absolute', left: '50%', top: 0, bottom: 0, width: 1, background: '#1e2632' }} />
              <div
                style={{
                  position: 'absolute', top: 2, height: 10, borderRadius: 3,
                  background: p.profitPln >= 0 ? 'var(--ok)' : 'var(--bad)',
                  left: p.profitPln >= 0 ? '50%' : `${50 - (Math.abs(p.profitPln) / max) * 50}%`,
                  width: `${(Math.abs(p.profitPln) / max) * 50}%`,
                }}
              />
            </div>
            <span className={`num ${signClass(p.profitPln)}`} style={{ textAlign: 'right', fontVariantNumeric: 'tabular-nums' }}>
              {fmtSignedPln(p.profitPln)}
            </span>
          </div>
        ))}
      </div>
    </div>
  );
}

function PositionsTable({ positions }: { positions: Position[] }) {
  return (
    <div className="panel">
      <h2>Pozycje</h2>
      <div className="table-wrap desktop-only">
        <table className="data">
          <thead>
            <tr>
              <th>Spółka / ETF</th>
              <th>Symbol</th>
              <th className="num">Jednostki</th>
              <th className="num">Koszt</th>
              <th className="num">Wartość</th>
              <th className="num">Zysk / strata</th>
              <th className="num">Zwrot</th>
              <th className="num">Udział</th>
              <th className="num">Dywidendy</th>
            </tr>
          </thead>
          <tbody>
            {positions.map((p) => (
              <tr key={p.id}>
                <td title={p.name} style={{ maxWidth: 260, overflow: 'hidden', textOverflow: 'ellipsis' }}>
                  {p.name} {p.kind === 'etf' && <span className="small muted">ETF</span>}
                </td>
                <td className="muted">{p.yahooSymbol}</td>
                <td className="num">{fmtUnits(p.units)}</td>
                <td className="num">{fmtPln(p.costPln)}</td>
                <td className="num">
                  {fmtPln(p.valuePln)}
                  {p.priceSource !== 'kurs' && <span className="small muted" title="Brak kursu z Yahoo - wycena po cenie ostatniej transakcji"> *</span>}
                </td>
                <td className={`num ${signClass(p.profitPln)}`}>{fmtSignedPln(p.profitPln)}</td>
                <td className={`num ${signClass(p.returnPct)}`}>{fmtSignedPct(p.returnPct)}</td>
                <td className="num">{fmtPct(p.weight)}</td>
                <td className="num">{p.dividendsPln ? fmtPln(p.dividendsPln) : '–'}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div className="cards">
        {positions.map((p) => (
          <div className="pos-card" key={p.id}>
            <span className="n">{p.name}</span>
            <span>{fmtPln(p.valuePln)}</span>
            <span className="small muted">
              {p.yahooSymbol} · {fmtUnits(p.units)} szt. · {fmtPct(p.weight)}
            </span>
            <span className={`small ${signClass(p.profitPln)}`}>
              {fmtSignedPln(p.profitPln)} ({fmtSignedPct(p.returnPct)})
            </span>
          </div>
        ))}
      </div>
    </div>
  );
}

export default function Dashboard({ p, onImport }: { p: PortfolioState; onImport: () => void }) {
  const r = p.result;
  if (p.loading && !r) return <div className="empty muted">Wczytywanie…</div>;
  if (!r) {
    return (
      <div className="empty">
        <h1>Witaj w Money Money</h1>
        <p className="muted">Nie ma jeszcze żadnych operacji. Wgraj eksporty z Trading 212 i XTB.</p>
        <button className="btn primary" onClick={onImport}>
          Przejdź do importu
        </button>
      </div>
    );
  }
  const best = [...r.positions].sort((a, b) => b.profitPln - a.profitPln)[0];
  const worst = [...r.positions].sort((a, b) => a.profitPln - b.profitPln)[0];
  return (
    <>
      <h1>Portfel inwestycyjny</h1>
      <p className="lede">
        Portfel jest wart <b>{fmtPln(r.value)}</b>, czyli {fmtSignedPln(r.profit)} względem wpłat.
        {best && best.profitPln > 0 && <> Najwięcej zarobiła pozycja {best.name}</>}
        {worst && worst.profitPln < 0 && <>, najwięcej traci {worst.name}</>}.
        {p.pricing && <span className="muted"> Pobieram kursy…</span>}
      </p>
      {r.missingPrices.length > 0 && !p.pricing && (
        <div className="notice" style={{ marginBottom: 12 }}>
          Bez kursu z Yahoo (wycena po cenie ostatniej transakcji): {r.missingPrices.join(', ')}. Symbol możesz poprawić w zakładce Instrumenty.
        </div>
      )}
      <div className="grid-kpi">
        <Kpi
          hero
          label="Wartość portfela"
          value={fmtPln(r.value)}
          sub={r.changeSincePrev != null ? `${fmtSignedPln(r.changeSincePrev)} od wczoraj` : undefined}
        />
        <Kpi label="Zysk / strata" value={fmtSignedPln(r.profit)} cls={signClass(r.profit)} sub={`${fmtSignedPct(r.profitPct)} od wpłat`} />
        <Kpi label="Stopa zwrotu" value={fmtSignedPct(r.twr)} cls={signClass(r.twr)} sub="bez wpływu wpłat i wypłat" />
        <Kpi label="Wpłaty netto" value={fmtPln(r.deposits)} sub="wpłaty minus wypłaty" />
        <Kpi label="Wolne środki" value={fmtPln(r.cashPln)} sub={`${fmtPct(r.value ? r.cashPln / r.value : 0)} portfela`} />
        <Kpi label="Dywidendy 12 mies." value={fmtPln(r.dividends12m)} cls="ok" sub={`łącznie ${fmtPln(r.dividendsTotal)}`} />
      </div>
      <div className="row-2">
        <ValueChart history={r.history} />
        <div className="panel stack">
          <h2 style={{ marginBottom: 0 }}>Skład portfela</h2>
          <Composition title="Według klasy" rows={r.byKind} />
          <Composition title="Według waluty notowania" rows={r.byCurrency} />
        </div>
      </div>
      <div className="stack">
        <ProfitBars positions={r.positions} />
        <PositionsTable positions={r.positions} />
      </div>
      <p className="small muted" style={{ marginTop: 16 }}>
        Kursy: Yahoo Finance{p.pricesLoadedAt ? `, pobrane ${p.pricesLoadedAt.toLocaleTimeString('pl-PL', { hour: '2-digit', minute: '2-digit' })}` : ''}. Operacje do {fmtDate(p.ops[p.ops.length - 1]?.date ?? r.asOf)}.
      </p>
    </>
  );
}
