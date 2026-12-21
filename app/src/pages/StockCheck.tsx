import { useEffect, useMemo, useState } from 'react';
import { Bar, BarChart, CartesianGrid, Cell, ResponsiveContainer, Tooltip, XAxis, YAxis } from 'recharts';
import type { PortfolioState } from '../usePortfolio';
import Kpi from '../components/Kpi';
import { checkSymbol, WITHHOLDING, type MonthlyData, type StockMetrics } from '../portfolio/stockcheck';
import { loadWatchlist, saveWatchlist } from '../lib/watchlist';
import { fmtMonth, fmtPct, fmtPln, fmtSignedPct, fmtSignedPln, fmtUnits, signClass } from '../lib/format';

type Checked = { data: MonthlyData; metrics: StockMetrics; fx: MonthlyData | null };

const today = () => new Date().toISOString().slice(0, 10);
const LAST_KEY = 'mm.stockcheck.last';
const price = (v: number, cur: string) => `${v.toLocaleString('pl-PL', { minimumFractionDigits: 2, maximumFractionDigits: 2 })} ${cur}`;
const pp = (v: number) => `${v > 0 ? '+' : ''}${(v * 100).toLocaleString('pl-PL', { minimumFractionDigits: 1, maximumFractionDigits: 1 })}`;

function scoreClass(n: number, na = false) {
  if (na) return 'muted';
  return n >= 4 ? 'ok' : n >= 2 ? 'warn' : 'bad';
}

/** Symbol Yahoo: z portfela po tickerze albo nazwie (np. "PZU" -> "PZU.WA"), inaczej wpisany tekst. */
function resolveSymbol(raw: string, p: PortfolioState): string {
  const t = raw.trim().toUpperCase();
  if (!t) return '';
  const pos = p.result?.positions ?? [];
  const inst = p.instruments;
  const all = [...pos.map((x) => ({ sym: x.yahooSymbol, name: x.name })), ...inst.map((x) => ({ sym: x.yahooSymbol, name: x.name }))].filter((x) => x.sym);
  const hit =
    all.find((x) => x.sym.toUpperCase() === t) ??
    all.find((x) => x.sym.toUpperCase().split('.')[0] === t) ??
    all.find((x) => x.name.toUpperCase() === t) ??
    all.find((x) => t.length >= 3 && x.name.toUpperCase().includes(t));
  return hit ? hit.sym.toUpperCase() : t;
}

function ScorePanel({ title, score, checks, na }: { title: string; score: number; checks: StockMetrics['divChecks']; na?: boolean }) {
  return (
    <div className="panel">
      <div className="score-head">
        <h2>{title}</h2>
        <div className={`score ${scoreClass(score, na)}`}>{na ? 'nie dotyczy' : `${score} / 6`}</div>
      </div>
      {na && <div className="small muted" style={{ marginBottom: 6 }}>ETF akumulujący - nie wypłaca dywidend.</div>}
      <ul className="checks">
        {checks.map((c, i) => (
          <li key={i} className={na ? 'muted' : ''}>
            <span className={c.pass ? 'ok' : 'bad'}>{c.pass ? '✓' : '✗'}</span> {c.text}
          </li>
        ))}
      </ul>
    </div>
  );
}

function DividendChart({ m, cur }: { m: StockMetrics; cur: string }) {
  const y = Number(today().slice(0, 4));
  const data = m.annual.map((a) => ({ y: a.year === y ? `${a.year}*` : String(a.year), v: Math.round(a.amount * 1000) / 1000, cut: false }));
  for (let k = 1; k < data.length - 1; k++) if (data[k - 1].v > 0 && data[k].v < data[k - 1].v * 0.98) data[k].cut = true;
  return (
    <div style={{ height: 200 }}>
      <ResponsiveContainer width="100%" height="100%">
        <BarChart data={data} margin={{ top: 8, right: 4, bottom: 0, left: 0 }}>
          <CartesianGrid stroke="#1e2632" vertical={false} />
          <XAxis dataKey="y" stroke="#8c96a7" fontSize={11} interval="preserveStartEnd" minTickGap={4} />
          <YAxis stroke="#8c96a7" fontSize={11} width={44} />
          <Tooltip
            cursor={{ fill: '#161c26' }}
            contentStyle={{ background: '#11161e', border: '1px solid #1e2632', borderRadius: 8 }}
            formatter={(v) => [price(Number(v), cur), 'Na akcję']}
          />
          <Bar dataKey="v" radius={[3, 3, 0, 0]} isAnimationActive={false}>
            {data.map((d, i) => (
              <Cell key={i} fill={d.cut ? '#f87171' : i === data.length - 1 ? '#2c4a6e' : '#60a5fa'} />
            ))}
          </Bar>
        </BarChart>
      </ResponsiveContainer>
    </div>
  );
}

function Position({ p, c }: { p: PortfolioState; c: Checked }) {
  const pos = p.result?.positions.find((x) => x.yahooSymbol.toUpperCase() === c.data.symbol.toUpperCase() && x.units > 0);
  if (!pos) return <div className="muted">Nie masz tej pozycji w portfelu.</div>;
  const m = c.metrics;
  const fxNow = c.data.currency === 'PLN' ? 1 : (c.fx?.points[c.fx.points.length - 1]?.[1] ?? 0);
  const company = p.dividends?.companies.find((x) => x.id === pos.id);
  const tax = WITHHOLDING[c.data.currency] ?? 0;
  const income = company?.forecast12m || m.ttm * pos.units * fxNow * (1 - tax);
  const yoc = pos.costPln > 0 ? (m.ttm * pos.units * fxNow) / pos.costPln : 0;
  return (
    <>
      <div className="grid-kpi">
        <Kpi label="Liczba jednostek" value={fmtUnits(pos.units)} />
        <Kpi label="Wartość" value={fmtPln(pos.valuePln)} sub={`${fmtPct(pos.weight)} portfela`} />
        <Kpi label="Zysk / strata" value={fmtSignedPln(pos.profitPln)} cls={signClass(pos.profitPln)} sub={fmtSignedPct(pos.returnPct)} />
        <Kpi label="Otrzymane dywidendy" value={fmtPln(pos.dividendsPln)} sub="netto" />
        <Kpi label="Dywidendy na rok" value={fmtPln(income)} cls="ok" sub="netto, szacunek" />
        <Kpi label="Stopa od Twojego kosztu" value={yoc ? fmtPct(yoc) : '–'} sub={m.g5 !== null && yoc ? `za 5 lat ${fmtPct(yoc * Math.pow(1 + m.g5, 5))}, za 10 ${fmtPct(yoc * Math.pow(1 + m.g5, 10))}*` : undefined} />
      </div>
      {m.g5 !== null && yoc > 0 && (
        <div className="small muted">
          * gdyby dywidenda dalej rosła jak średnio przez 5 lat ({fmtPct(m.g5)} rocznie), bez dokupowania. Podatek u źródła: {fmtPct(tax)}.
        </div>
      )}
    </>
  );
}

function Watchlist({ list, onOpen, onRemove }: { list: string[]; onOpen: (s: string) => void; onRemove: (s: string) => void }) {
  const [rows, setRows] = useState<Record<string, Checked | null>>({});
  useEffect(() => {
    let alive = true;
    for (const s of list) {
      if (s in rows) continue;
      void checkSymbol(s, today()).then((c) => alive && setRows((r) => ({ ...r, [s]: c })));
    }
    return () => {
      alive = false;
    };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [list]);
  if (!list.length)
    return <div className="muted">Pusta. Sprawdź spółkę i kliknij „Obserwuj”, żeby mieć ją tutaj z najważniejszymi liczbami.</div>;
  return (
    <div className="table-wrap">
      <table className="data compact">
        <thead>
          <tr>
            <th>Symbol</th>
            <th className="desktop-only">Nazwa</th>
            <th className="num desktop-only">Cena</th>
            <th className="num">Stopa dyw.</th>
            <th className="num">Dywidenda</th>
            <th className="num">Długi termin</th>
            <th className="num">5 lat rocznie (zł)</th>
            <th className="num desktop-only">Od szczytu</th>
            <th className="desktop-only" />
          </tr>
        </thead>
        <tbody>
          {list.map((s) => {
            const c = rows[s];
            const m = c?.metrics;
            return (
              <tr key={s} className="click" onClick={() => onOpen(s)}>
                <td><b>{s}</b></td>
                <td className="muted desktop-only" style={{ maxWidth: 220, overflow: 'hidden', textOverflow: 'ellipsis' }}>{c === undefined ? 'Wczytywanie…' : c ? c.data.name : 'brak danych'}</td>
                <td className="num desktop-only">{c ? price(c.data.price, c.data.currency) : ''}</td>
                <td className="num">{m ? (m.yld ? fmtPct(m.yld) : '–') : ''}</td>
                <td className={`num ${m ? scoreClass(m.divScore, m.divNA) : ''}`}>{m ? (m.divNA ? 'n/d' : `${m.divScore}/6`) : ''}</td>
                <td className={`num ${m ? scoreClass(m.ltScore) : ''}`}>{m ? `${m.ltScore}/6` : ''}</td>
                <td className={`num ${m?.returns[2].pln != null ? signClass(m.returns[2].pln) : ''}`}>{m?.returns[2].pln != null ? fmtSignedPct(m.returns[2].pln) : m ? '–' : ''}</td>
                <td className="num desktop-only">{m ? fmtPct(m.curDD) : ''}</td>
                <td className="num desktop-only">
                  <button
                    className="btn small-btn"
                    title="Usuń z obserwowanych"
                    onClick={(e) => {
                      e.stopPropagation();
                      onRemove(s);
                    }}
                  >
                    Usuń
                  </button>
                </td>
              </tr>
            );
          })}
        </tbody>
      </table>
    </div>
  );
}

export default function StockCheck({ p }: { p: PortfolioState }) {
  const [input, setInput] = useState(() => {
    try {
      return localStorage.getItem(LAST_KEY) ?? '';
    } catch {
      return '';
    }
  });
  const [state, setState] = useState<'' | 'loading' | 'error'>('');
  const [checked, setChecked] = useState<Checked | null>(null);
  const [watch, setWatch] = useState<string[]>([]);
  const [watchError, setWatchError] = useState(false);

  useEffect(() => {
    void loadWatchlist().then(setWatch);
  }, []);

  const options = useMemo(() => {
    const seen = new Set<string>();
    return (p.result?.positions ?? [])
      .filter((x) => x.yahooSymbol && x.units > 0)
      .filter((x) => !seen.has(x.yahooSymbol) && !!seen.add(x.yahooSymbol))
      .map((x) => ({ sym: x.yahooSymbol.toUpperCase(), name: x.name }));
  }, [p.result]);

  const run = async (raw: string) => {
    const sym = resolveSymbol(raw, p);
    if (!sym) return;
    setInput(sym);
    try {
      localStorage.setItem(LAST_KEY, sym);
    } catch {
      /* bez zapamiętania */
    }
    setState('loading');
    const c = await checkSymbol(sym, today());
    if (!c) {
      setChecked(null);
      setState('error');
      return;
    }
    setChecked(c);
    setState('');
  };

  useEffect(() => {
    if (input) void run(input);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const updateWatch = async (list: string[]) => {
    const prev = watch;
    setWatch(list);
    setWatchError(false);
    try {
      await saveWatchlist(list);
    } catch {
      setWatch(prev);
      setWatchError(true);
    }
  };

  const c = checked;
  const m = c?.metrics;
  const d = c?.data;
  const watching = !!d && watch.includes(d.symbol);
  const lo = d?.lo52 ?? null;
  const hi = d?.hi52 ?? null;

  return (
    <>
      <h1>Sprawdź spółkę</h1>
      <p className="lede">Akcja albo ETF na jednej stronie, pod długi termin i dywidendy. Dane z Yahoo z ostatnich ~10 lat. Proste testy, nie rekomendacja.</p>
      <form
        className="search-row"
        onSubmit={(e) => {
          e.preventDefault();
          void run(input);
        }}
      >
        <input
          className="input"
          list="stock-options"
          placeholder="Symbol lub nazwa, np. KO, PZU, VWCE.DE"
          value={input}
          onChange={(e) => setInput(e.target.value)}
          autoCapitalize="characters"
          autoCorrect="off"
          spellCheck={false}
        />
        <datalist id="stock-options">
          {options.map((o) => (
            <option key={o.sym} value={o.sym}>
              {o.name}
            </option>
          ))}
        </datalist>
        <button className="btn primary" type="submit" disabled={state === 'loading'}>
          {state === 'loading' ? 'Sprawdzam…' : 'Sprawdź'}
        </button>
      </form>
      <div className="small muted" style={{ margin: '6px 0 16px' }}>
        Giełdy: Warszawa <code>.WA</code>, Londyn <code>.L</code>, Xetra <code>.DE</code>, Paryż <code>.PA</code>; USA bez końcówki. Spółki z portfela możesz wpisać samym tickerem.
      </div>

      {state === 'error' && <div className="notice bad" style={{ marginBottom: 12 }}>Nie udało się pobrać danych dla {input}. Sprawdź symbol (np. Warszawa: .WA, Londyn: .L, Xetra: .DE).</div>}

      {c && m && d && (
        <div className="stack" style={{ marginBottom: 'var(--gap)' }}>
          <div className="panel stock-head">
            <div style={{ minWidth: 0 }}>
              <h2 style={{ margin: 0, fontSize: 20 }}>{d.name}</h2>
              <div className="muted small">
                {d.symbol} · {m.isEtf ? 'ETF' : 'Akcja'} · {d.exchange} · waluta {d.currency}
              </div>
            </div>
            <button className={`btn${watching ? '' : ' primary'}`} onClick={() => void updateWatch(watching ? watch.filter((s) => s !== d.symbol) : [...watch, d.symbol])}>
              {watching ? 'Obserwujesz ✓' : 'Obserwuj'}
            </button>
          </div>

          <div className="row-even">
            <ScorePanel title="Dywidenda" score={m.divScore} checks={m.divChecks} na={m.divNA} />
            <ScorePanel title="Długi termin" score={m.ltScore} checks={m.ltChecks} />
          </div>

          <div className="grid-kpi" style={{ marginBottom: 0 }}>
            <Kpi hero label="Cena" value={price(d.price, d.currency)} />
            <Kpi label="Min. 52 tyg." value={lo ? price(lo, d.currency) : '–'} />
            <Kpi label="Maks. 52 tyg." value={hi ? price(hi, d.currency) : '–'} />
            <Kpi label="Miejsce w zakresie 52 tyg." value={lo && hi && hi > lo ? fmtPct((d.price - lo) / (hi - lo)) : '–'} sub="0% = dołek, 100% = szczyt" />
            <Kpi label="Poniżej maks. 52 tyg." value={hi ? fmtPct(d.price / hi - 1) : '–'} />
            <Kpi label="Poniżej szczytu z 10 lat" value={fmtPct(m.curDD)} />
          </div>

          <div className="panel">
            <h2>Długi termin (średnio rocznie, z dywidendami)</h2>
            <div className="table-wrap">
              <table className="data compact">
                <thead>
                  <tr>
                    <th>Okres</th>
                    <th className="num desktop-only">W walucie {d.currency}</th>
                    <th className="num">W złotych</th>
                    <th className="num">S&amp;P 500 w zł</th>
                    <th className="num">Różnica (pkt proc.)</th>
                  </tr>
                </thead>
                <tbody>
                  {m.returns.map((r) => (
                    <tr key={r.years}>
                      <td>{r.years === 1 ? '1 rok' : r.years < 5 ? `${r.years} lata` : `${r.years} lat`}</td>
                      <td className={`num desktop-only ${r.cur != null ? signClass(r.cur) : ''}`}>{r.cur != null ? fmtSignedPct(r.cur) : '–'}</td>
                      <td className={`num ${r.pln != null ? signClass(r.pln) : ''}`}>{r.pln != null ? fmtSignedPct(r.pln) : '–'}</td>
                      <td className="num muted">{r.bench != null ? fmtSignedPct(r.bench) : '–'}</td>
                      <td className={`num ${r.pln != null && r.bench != null ? signClass(r.pln - r.bench) : ''}`}>
                        {r.pln != null && r.bench != null ? pp(r.pln - r.bench) : '–'}
                      </td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
            <div className="small" style={{ marginTop: 10 }}>
              Największy spadek (10 lat): <b className="bad">{fmtPct(m.mdd)}</b>
              {m.peak && m.trough && m.mdd < 0 && (
                <span className="muted">
                  {' '}
                  ({fmtMonth(m.peak)} – {fmtMonth(m.trough)}, {m.recMonths >= 0 ? `odrobione po ${m.recMonths} mies.` : 'jeszcze nie odrobione'})
                </span>
              )}
            </div>
          </div>

          <div className="panel">
            <h2>Dywidendy (na akcję, w {d.currency})</h2>
            <div className="grid-kpi">
              <Kpi label="Stopa dywidendy (12 mies.)" value={fmtPct(m.yld)} cls={m.yld > 0 ? 'ok' : ''} sub={m.avgYld5 > 0 ? `średnia z 5 lat ${fmtPct(m.avgYld5)}` : undefined} />
              <Kpi label="Dywidenda 12 mies." value={price(m.ttm, d.currency)} sub={m.freq} />
              <Kpi label="Średni wzrost 5 lat" value={m.g5 !== null ? fmtSignedPct(m.g5) : '–'} cls={m.g5 !== null ? signClass(m.g5) : ''} />
              <Kpi label="Lat wypłat z rzędu" value={String(m.payYears)} />
              <Kpi label="Lat podwyżek z rzędu" value={String(m.upYears)} />
              <Kpi label="Obniżki w 10 lat" value={String(m.cuts)} cls={m.cuts > 0 ? 'bad' : ''} sub={m.months ? `wypłaty: ${m.months}` : undefined} />
            </div>
            <DividendChart m={m} cur={d.currency} />
            <div className="small muted">Suma wypłat w roku kalendarzowym (wg dnia ustalenia prawa). Czerwony słupek = obniżka; ostatni (*) = rok bieżący, do dziś.</div>
          </div>

          <div className="panel">
            <h2>Twoja pozycja</h2>
            <Position p={p} c={c} />
          </div>

          <div className="panel">
            <h2>Na co zwrócić uwagę (fakty, nie rekomendacja)</h2>
            {m.signals.length === 0 ? (
              <div className="muted">Nic szczególnego.</div>
            ) : (
              <ul className="signals">
                {m.signals.map((s, i) => (
                  <li key={i}>{s}</li>
                ))}
              </ul>
            )}
          </div>
        </div>
      )}

      <div className="panel">
        <h2>Obserwowane</h2>
        {watchError && <div className="notice bad" style={{ marginBottom: 8 }}>Nie udało się zapisać listy obserwowanych.</div>}
        <Watchlist
          list={watch}
          onOpen={(s) => {
            window.scrollTo({ top: 0, behavior: 'smooth' });
            void run(s);
          }}
          onRemove={(s) => void updateWatch(watch.filter((x) => x !== s))}
        />
      </div>
    </>
  );
}
