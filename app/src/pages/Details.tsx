import { useMemo, useState } from 'react';
import { ResponsiveContainer, Tooltip, Treemap } from 'recharts';
import type { PortfolioState } from '../usePortfolio';
import type { Breakdown, Position } from '../portfolio/engine';
import { sectorCountry } from '../portfolio/sectors';
import Kpi from '../components/Kpi';
import Composition from '../components/Composition';
import { fmtPct, fmtPln, fmtSignedPct, fmtSignedPln, signClass } from '../lib/format';

interface Row extends Position {
  /** Zmiana na ostatniej sesji (od poprzedniego zamknięcia); null = brak kursu. */
  dayPct: number | null;
  dayPln: number | null;
  sector: string;
  country: string;
  ticker: string;
}

type MapMode = 'total' | 'day';

function mix(a: string, b: string, t: number): string {
  const pa = [1, 3, 5].map((i) => parseInt(a.slice(i, i + 2), 16));
  const pb = [1, 3, 5].map((i) => parseInt(b.slice(i, i + 2), 16));
  return `rgb(${pa.map((v, i) => Math.round(v + (pb[i] - v) * t)).join(',')})`;
}
/** Kolor kafelka: szary przy zera, im większy zysk tym bardziej zielony, strata - czerwony. */
function tileColor(v: number | null, scale: number): string {
  if (v === null) return '#1f2633';
  const t = Math.max(-1, Math.min(1, v / scale));
  return t >= 0 ? mix('#1f2633', '#0f9f6e', Math.sqrt(t)) : mix('#1f2633', '#d63b3b', Math.sqrt(-t));
}

function breakdown(rows: Row[], key: 'sector' | 'country'): Breakdown[] {
  const m = new Map<string, number>();
  for (const r of rows) m.set(r[key], (m.get(r[key]) ?? 0) + r.valuePln);
  const total = rows.reduce((s, r) => s + r.valuePln, 0);
  return [...m.entries()]
    .map(([label, value]) => ({ label, value, share: total > 0 ? value / total : 0 }))
    .sort((a, b) => (a.label === 'Nieprzypisane' ? 1 : b.label === 'Nieprzypisane' ? -1 : b.value - a.value));
}

interface TileProps {
  x?: number;
  y?: number;
  width?: number;
  height?: number;
  depth?: number;
  name?: string;
  ticker?: string;
  v?: number | null;
  scale?: number;
}
function Tile({ x = 0, y = 0, width = 0, height = 0, depth, name = '', ticker = '', v = null, scale = 1 }: TileProps) {
  if (depth !== 1) return null;
  const label = name.length * 7 > width - 10 ? ticker : name;
  const big = width > 110 && height > 60;
  return (
    <g>
      <rect x={x} y={y} width={width} height={height} rx={4} fill={tileColor(v, scale)} stroke="#0a0d12" strokeWidth={2} />
      {width > 44 && height > 30 && (
        <>
          <text x={x + 8} y={y + (big ? 22 : 16)} fill="#fff" fontSize={big ? 14 : 11} fontWeight={600}>
            {label.length * (big ? 8 : 6.5) > width - 10 ? label.slice(0, Math.max(2, Math.floor((width - 10) / (big ? 8 : 6.5)))) : label}
          </text>
          {height > 44 && (
            <text x={x + 8} y={y + (big ? 42 : 32)} fill="rgba(255,255,255,0.85)" fontSize={big ? 13 : 11}>
              {v === null ? '–' : fmtSignedPct(v)}
            </text>
          )}
        </>
      )}
    </g>
  );
}

function SessionList({ title, rows }: { title: string; rows: Row[] }) {
  return (
    <div>
      <div className="small muted" style={{ textTransform: 'uppercase', letterSpacing: 0.5, marginBottom: 4 }}>{title}</div>
      {rows.length === 0 && <div className="muted small">Brak.</div>}
      {rows.map((r) => (
        <div className="legend-row" key={r.id}>
          <span className="name" title={r.name}>{r.name}</span>
          <span className={`v ${signClass(r.dayPct!)}`}>{fmtSignedPct(r.dayPct!)}</span>
          <span className={`v small ${signClass(r.dayPln!)}`} style={{ width: 92, textAlign: 'right' }}>{fmtSignedPln(r.dayPln!)}</span>
        </div>
      ))}
    </div>
  );
}

export default function Details({ p }: { p: PortfolioState }) {
  const [mode, setMode] = useState<MapMode>('total');
  const r = p.result;
  const rows = useMemo<Row[]>(() => {
    if (!r) return [];
    return r.positions
      .filter((x) => x.units > 1e-6)
      .map((x) => {
        const sym = x.yahooSymbol.toUpperCase();
        const insts = p.instruments.filter((i) => i.yahooSymbol.toUpperCase() === sym);
        const inst = insts.find((i) => i.sector || i.country) ?? insts[0];
        const sc = sectorCountry(inst ?? { yahooSymbol: sym, kind: x.kind });
        const q = p.market?.quotes.get(sym);
        let dayPct: number | null = null;
        let dayPln: number | null = null;
        if (q && q.previousClose && q.previousClose > 0 && x.priceSource === 'kurs') {
          dayPct = q.price / q.previousClose - 1;
          dayPln = x.valuePln * (dayPct / (1 + dayPct));
        }
        return { ...x, dayPct, dayPln, ...sc, ticker: sym.split('.')[0] };
      });
  }, [r, p.instruments, p.market]);

  if (!r) return <div className="empty muted">{p.loading ? 'Wczytywanie…' : 'Najpierw wgraj eksporty w zakładce Import.'}</div>;

  const withDay = rows.filter((x) => x.dayPct !== null);
  const dayPln = withDay.reduce((s, x) => s + x.dayPln!, 0);
  const dayBase = withDay.reduce((s, x) => s + x.valuePln - x.dayPln!, 0);
  const up = [...withDay].filter((x) => x.dayPct! > 0).sort((a, b) => b.dayPct! - a.dayPct!).slice(0, 5);
  const down = [...withDay].filter((x) => x.dayPct! < 0).sort((a, b) => a.dayPct! - b.dayPct!).slice(0, 5);
  const best = [...withDay].sort((a, b) => b.dayPln! - a.dayPln!)[0];
  const worst = [...withDay].sort((a, b) => a.dayPln! - b.dayPln!)[0];

  const scale = mode === 'total' ? 0.5 : 0.03;
  const mapData = rows
    .filter((x) => x.valuePln > 0)
    .map((x) => ({ name: x.name, ticker: x.ticker, size: x.valuePln, v: mode === 'total' ? x.returnPct : x.dayPct, scale, value: x.valuePln }));

  const gain = [...rows].map((x) => ({ ...x, total: x.profitPln + x.dividendsPln })).sort((a, b) => b.total - a.total);
  const sum = gain.reduce(
    (s, x) => ({ cost: s.cost + x.costPln, price: s.price + x.profitPln, div: s.div + x.dividendsPln, total: s.total + x.total }),
    { cost: 0, price: 0, div: 0, total: 0 },
  );
  const unassigned = rows.filter((x) => x.sector === 'Nieprzypisane' || x.country === 'Nieprzypisane').length;

  return (
    <>
      <h1>Szczegóły</h1>
      <p className="lede">Ostatnia sesja, mapa portfela, skąd się wziął zysk oraz podział na sektory i kraje. Bez gotówki.</p>

      <div className="panel" style={{ marginBottom: 'var(--gap)' }}>
        <h2>Ostatnia sesja</h2>
        <div className="grid-kpi">
          <Kpi hero label="Zmiana portfela" value={fmtSignedPln(dayPln)} cls={signClass(dayPln)} sub={dayBase > 0 ? fmtSignedPct(dayPln / dayBase) : undefined} />
          <Kpi label="Wzrosty / spadki" value={`${withDay.filter((x) => x.dayPct! > 0).length} / ${withDay.filter((x) => x.dayPct! < 0).length}`} sub={`z ${withDay.length} pozycji z kursem`} />
          {best && best.dayPln! > 0 && <Kpi label="Najwięcej zarobiła" value={fmtSignedPln(best.dayPln!)} cls="ok" sub={best.name} />}
          {worst && worst.dayPln! < 0 && <Kpi label="Najwięcej straciła" value={fmtSignedPln(worst.dayPln!)} cls="bad" sub={worst.name} />}
        </div>
        <div className="row-even">
          <SessionList title="Najbardziej w górę" rows={up} />
          <SessionList title="Najbardziej w dół" rows={down} />
        </div>
        <div className="small muted" style={{ marginTop: 10 }}>
          Zmiana od poprzedniego zamknięcia - dla każdej giełdy jej ostatnia sesja (Warszawa, Londyn i Nowy Jork kończą o różnych porach). Kurs walut z dziś.
        </div>
      </div>

      <div className="panel" style={{ marginBottom: 'var(--gap)' }}>
        <div className="chart-head">
          <h2>Mapa portfela</h2>
          <button className={`btn small${mode === 'total' ? ' primary' : ''}`} style={{ padding: '5px 10px' }} onClick={() => setMode('total')}>
            Zwrot całkowity
          </button>
          <button className={`btn small${mode === 'day' ? ' primary' : ''}`} style={{ padding: '5px 10px' }} onClick={() => setMode('day')}>
            Ostatnia sesja
          </button>
        </div>
        <div className="map-box">
          <ResponsiveContainer width="100%" height="100%">
            <Treemap data={mapData} dataKey="size" nameKey="name" aspectRatio={4 / 3} isAnimationActive={false} content={<Tile />}>
              <Tooltip
                contentStyle={{ background: '#11161e', border: '1px solid #1e2632', borderRadius: 8 }}
                itemStyle={{ color: '#e7eaf0' }}
                formatter={(v, _n, item) => {
                  const d = (item as { payload?: { v?: number | null } }).payload;
                  return [`${fmtPln(Number(v))}${d?.v != null ? ` (${fmtSignedPct(d.v)})` : ''}`, 'Wartość'];
                }}
              />
            </Treemap>
          </ResponsiveContainer>
        </div>
        <div className="small muted">
          Wielkość = wartość pozycji. Kolor = {mode === 'total' ? 'zwrot od kosztu zakupu (bez dywidend), pełny kolor przy ±50%' : 'zmiana na ostatniej sesji, pełny kolor przy ±3%'}.
        </div>
      </div>

      <div className="row-even" style={{ marginBottom: 'var(--gap)' }}>
        <div className="panel">
          <h2>Sektory</h2>
          <Composition title="Udział w wartości pozycji" rows={breakdown(rows, 'sector')} />
        </div>
        <div className="panel">
          <h2>Kraje</h2>
          <Composition title="Udział w wartości pozycji" rows={breakdown(rows, 'country')} />
        </div>
      </div>
      <div className="small muted" style={{ margin: '-4px 0 var(--gap)' }}>
        Sektor i kraj są wpisane wstępnie po symbolu{unassigned ? ` (${unassigned} bez przypisania)` : ''}. Zmienisz je w zakładce <a href="#instruments">Instrumenty</a>.
      </div>

      <div className="panel">
        <h2>Skąd zysk</h2>
        <div className="table-wrap desktop-only">
          <table className="data">
            <thead>
              <tr>
                <th>Pozycja</th>
                <th className="num">Koszt</th>
                <th className="num">Z kursu</th>
                <th className="num">Dywidendy</th>
                <th className="num">Razem</th>
                <th className="num">Razem %</th>
              </tr>
            </thead>
            <tbody>
              {gain.map((x) => (
                <tr key={x.id}>
                  <td style={{ maxWidth: 220, overflow: 'hidden', textOverflow: 'ellipsis' }} title={x.name}>{x.name}</td>
                  <td className="num">{fmtPln(x.costPln)}</td>
                  <td className={`num ${signClass(x.profitPln)}`}>{fmtSignedPln(x.profitPln)}</td>
                  <td className="num">{x.dividendsPln ? fmtPln(x.dividendsPln) : '–'}</td>
                  <td className={`num ${signClass(x.total)}`}><b>{fmtSignedPln(x.total)}</b></td>
                  <td className={`num ${signClass(x.total)}`}>{x.costPln > 0 ? fmtSignedPct(x.total / x.costPln) : '–'}</td>
                </tr>
              ))}
              <tr className="total-row">
                <td><b>Razem</b></td>
                <td className="num">{fmtPln(sum.cost)}</td>
                <td className={`num ${signClass(sum.price)}`}>{fmtSignedPln(sum.price)}</td>
                <td className="num">{fmtPln(sum.div)}</td>
                <td className={`num ${signClass(sum.total)}`}><b>{fmtSignedPln(sum.total)}</b></td>
                <td className={`num ${signClass(sum.total)}`}>{sum.cost > 0 ? fmtSignedPct(sum.total / sum.cost) : '–'}</td>
              </tr>
            </tbody>
          </table>
        </div>
        <div className="cards">
          {[...gain, { ...gain[0], id: '__sum', name: 'Razem', costPln: sum.cost, profitPln: sum.price, dividendsPln: sum.div, total: sum.total }]
            .filter((x) => x.name)
            .map((x) => (
              <div className="pos-card" key={x.id}>
                <span className="n">{x.name}</span>
                <span className={signClass(x.total)}>
                  <b>{fmtSignedPln(x.total)}</b>
                </span>
                <span className="small muted">
                  z kursu <span className={signClass(x.profitPln)}>{fmtSignedPln(x.profitPln)}</span> · dywidendy {fmtPln(x.dividendsPln)}
                </span>
                <span className={`small ${signClass(x.total)}`}>{x.costPln > 0 ? fmtSignedPct(x.total / x.costPln) : ''}</span>
              </div>
            ))}
        </div>
        <div className="small muted" style={{ marginTop: 8 }}>
          Obecne pozycje: zysk z kursu od średniego kosztu zakupu + otrzymane dywidendy netto (sprzedane pozycje nie są liczone).
          {sum.total > 0 && sum.div > 0 && ` Dywidendy to ${fmtPct(sum.div / sum.total)} zysku.`}
        </div>
      </div>
    </>
  );
}
