import { useEffect, useMemo, useState } from 'react';
import { Bar, BarChart, CartesianGrid, ResponsiveContainer, Tooltip, XAxis, YAxis } from 'recharts';
import type { PortfolioState } from '../usePortfolio';
import { addDays } from '../portfolio/engine';
import { addMonthsLabel, DEFAULT_GOALS, loadGoals, monthsToTarget, saveGoals, type Goals } from '../lib/goals';
import { fmtDate, fmtPct, fmtPln, fmtPln0 } from '../lib/format';

const mLabel = (ym: string) => `${ym.slice(5, 7)}.${ym.slice(2, 4)}`;

function Kpi({ label, value, sub, cls, hero }: { label: string; value: string; sub?: string; cls?: string; hero?: boolean }) {
  return (
    <div className={`kpi${hero ? ' hero' : ''}`}>
      <div className="label">{label}</div>
      <div className={`value ${cls ?? ''}`}>{value}</div>
      {sub && <div className="sub">{sub}</div>}
    </div>
  );
}

function Bars({ data, color }: { data: [string, number][]; color: string }) {
  return (
    <div style={{ height: 220 }}>
      <ResponsiveContainer width="100%" height="100%">
        <BarChart data={data.map(([m, v]) => ({ m, v: Math.round(v * 100) / 100 }))} margin={{ top: 8, right: 4, bottom: 0, left: 0 }}>
          <CartesianGrid stroke="#1e2632" vertical={false} />
          <XAxis dataKey="m" tickFormatter={mLabel} stroke="#8c96a7" fontSize={11} interval="preserveStartEnd" minTickGap={8} />
          <YAxis stroke="#8c96a7" fontSize={11} width={44} />
          <Tooltip
            cursor={{ fill: '#161c26' }}
            contentStyle={{ background: '#11161e', border: '1px solid #1e2632', borderRadius: 8 }}
            labelFormatter={(m) => mLabel(String(m))}
            formatter={(v) => [fmtPln(Number(v)), 'Netto']}
          />
          <Bar dataKey="v" fill={color} radius={[3, 3, 0, 0]} isAnimationActive={false} />
        </BarChart>
      </ResponsiveContainer>
    </div>
  );
}

function Progress({ share }: { share: number }) {
  return (
    <div className="bar-stack" style={{ height: 12 }}>
      <div style={{ width: `${Math.min(100, Math.max(0, share * 100))}%`, background: 'var(--ok)' }} />
    </div>
  );
}

function GoalPanel({ p }: { p: PortfolioState }) {
  const [goals, setGoals] = useState<Goals>(DEFAULT_GOALS);
  const [draft, setDraft] = useState<Goals>(DEFAULT_GOALS);
  const [state, setState] = useState<'' | 'saving' | 'saved' | 'error'>('');
  useEffect(() => {
    void loadGoals().then((g) => {
      setGoals(g);
      setDraft(g);
    });
  }, []);
  const r = p.result!;
  const d = p.dividends;
  const autoMonthly = useMemo(() => {
    const h = r.history;
    if (!h.length) return 0;
    const last = h[h.length - 1];
    const then = h.find((x) => x.date >= addDays(last.date, -365)) ?? h[0];
    return Math.max(0, Math.round((last.deposits - then.deposits) / 12));
  }, [r]);
  const monthly = goals.monthlyContribution ?? autoMonthly;
  const divNow = (d?.forecast12m ?? 0) / 12;
  const yieldNow = d?.yieldOnValue ?? 0;
  const needValue = yieldNow > 0 ? (goals.dividendsMonthly * 12) / yieldNow : null;
  const mDiv = needValue ? monthsToTarget(r.value, needValue, monthly, goals.annualReturn) : null;
  const mVal = monthsToTarget(r.value, goals.value, monthly, goals.annualReturn);
  const when = (m: number | null) => (m === null ? 'ponad 50 lat' : m === 0 ? 'już osiągnięty' : `ok. ${addMonthsLabel(m)}`);
  const dirty = JSON.stringify(draft) !== JSON.stringify(goals);
  const num = (v: string) => (v.trim() === '' ? null : Number(v.replace(',', '.')));

  const save = async () => {
    setState('saving');
    try {
      await saveGoals(draft);
      setGoals(draft);
      setState('saved');
    } catch {
      setState('error');
    }
  };

  return (
    <div className="panel">
      <h2>Cel</h2>
      <div className="goal-grid">
        <div>
          <div className="small muted">Dywidendy miesięcznie (netto)</div>
          <div className="goal-row">
            <b>{fmtPln(divNow)}</b>
            <span className="muted"> z {fmtPln0(goals.dividendsMonthly)}</span>
          </div>
          <Progress share={goals.dividendsMonthly ? divNow / goals.dividendsMonthly : 0} />
          <div className="small">
            Osiągniesz: <b className="ok">{when(mDiv)}</b>
            {needValue && <span className="muted"> (portfel ok. {fmtPln0(needValue)} przy dzisiejszej stopie {fmtPct(yieldNow)})</span>}
          </div>
        </div>
        <div>
          <div className="small muted">Wartość portfela</div>
          <div className="goal-row">
            <b>{fmtPln0(r.value)}</b>
            <span className="muted"> z {fmtPln0(goals.value)}</span>
          </div>
          <Progress share={goals.value ? r.value / goals.value : 0} />
          <div className="small">
            Osiągniesz: <b className="ok">{when(mVal)}</b>
          </div>
        </div>
      </div>
      <div className="goal-inputs">
        <label>
          <span className="small muted">Cel dywidend / mies. (zł)</span>
          <input className="input" inputMode="decimal" value={draft.dividendsMonthly} onChange={(e) => setDraft({ ...draft, dividendsMonthly: num(e.target.value) ?? 0 })} />
        </label>
        <label>
          <span className="small muted">Cel wartości (zł)</span>
          <input className="input" inputMode="decimal" value={draft.value} onChange={(e) => setDraft({ ...draft, value: num(e.target.value) ?? 0 })} />
        </label>
        <label>
          <span className="small muted">Dopłata / mies. (puste = {fmtPln0(autoMonthly)})</span>
          <input
            className="input"
            inputMode="decimal"
            placeholder={String(autoMonthly)}
            value={draft.monthlyContribution ?? ''}
            onChange={(e) => setDraft({ ...draft, monthlyContribution: num(e.target.value) })}
          />
        </label>
        <label>
          <span className="small muted">Zakładany zwrot roczny (%)</span>
          <input
            className="input"
            inputMode="decimal"
            value={Math.round(draft.annualReturn * 1000) / 10}
            onChange={(e) => setDraft({ ...draft, annualReturn: (num(e.target.value) ?? 0) / 100 })}
          />
        </label>
        <button className="btn primary" disabled={!dirty || state === 'saving'} onClick={() => void save()}>
          {state === 'saving' ? 'Zapisuję…' : state === 'saved' && !dirty ? 'Zapisano' : 'Zapisz'}
        </button>
      </div>
      {state === 'error' && <div className="notice bad">Nie udało się zapisać celu.</div>}
      <div className="small muted">
        Szacunek „co jeśli”: portfel rośnie o zakładany zwrot (z reinwestycją dywidend) i dopłatę co miesiąc; cel dywidend zakłada dzisiejszą stopę dywidendy portfela.
      </div>
    </div>
  );
}

export default function Dividends({ p }: { p: PortfolioState }) {
  const [showAll, setShowAll] = useState(false);
  const r = p.result;
  const d = p.dividends;
  if (!r) return <div className="empty muted">{p.loading ? 'Wczytywanie…' : 'Najpierw wgraj eksporty w zakładce Import.'}</div>;
  if (!d) return <div className="empty muted">Pobieram dane o dywidendach…</div>;
  const history = showAll ? d.received : d.received.slice(0, 15);
  return (
    <>
      <h1>Dywidendy</h1>
      <p className="lede">
        Kwoty netto w złotych. Prognoza i kalendarz: wypłaty z ostatnich 12 miesięcy (Yahoo) przy obecnej liczbie akcji, po podatku u źródła
        (jak w Twoich dotychczasowych wypłatach).
      </p>
      <div className="grid-kpi">
        <Kpi hero label="Prognoza 12 mies." value={fmtPln(d.forecast12m)} cls="ok" sub={`${fmtPln(d.forecast12m / 12)} miesięcznie`} />
        <Kpi label="Stopa dywidendy portfela" value={fmtPct(d.yieldOnValue)} sub="prognoza ÷ wartość portfela" />
        <Kpi label="Stopa od kosztu" value={fmtPct(d.yieldOnCost)} sub="spółek wypłacających" />
        <Kpi label="Otrzymane 12 mies." value={fmtPln(d.received12m)} />
        <Kpi label="W tym roku" value={fmtPln(d.receivedYtd)} />
        <Kpi label="Otrzymane łącznie" value={fmtPln(d.receivedTotal)} />
      </div>
      <div className="row-2">
        <div className="panel">
          <h2>Kalendarz: następne 12 miesięcy</h2>
          <Bars data={d.forecastMonthly} color="#34d399" />
        </div>
        <div className="panel">
          <h2>Najbliższe wypłaty</h2>
          {d.upcoming.length === 0 && <div className="muted">Brak prognozowanych wypłat.</div>}
          {d.upcoming.slice(0, 8).map((u, i) => (
            <div className="legend-row" key={i}>
              <span className="muted small" style={{ width: 78 }}>{fmtDate(u.date)}</span>
              <span className="name">{u.name}</span>
              <span className="v ok">{fmtPln(u.amount)}</span>
            </div>
          ))}
          <div className="small muted" style={{ marginTop: 8 }}>Daty: dzień ustalenia prawa sprzed roku (szacunek).</div>
        </div>
      </div>
      <div className="stack">
        <GoalPanel p={p} />
        <div className="panel">
          <h2>Otrzymane: ostatnie 24 miesiące</h2>
          <Bars data={d.monthly} color="#60a5fa" />
        </div>
        <div className="panel">
          <h2>Spółki</h2>
          <div className="table-wrap">
            <table className="data">
              <thead>
                <tr>
                  <th>Spółka / ETF</th>
                  <th className="num">Prognoza 12 mies.</th>
                  <th className="num">Stopa</th>
                  <th>Wypłaty</th>
                  <th className="num">Otrzymane 12 mies.</th>
                  <th className="num">Otrzymane łącznie</th>
                  <th className="num">Ostatnia</th>
                </tr>
              </thead>
              <tbody>
                {d.companies.map((c) => (
                  <tr key={c.id}>
                    <td style={{ maxWidth: 240, overflow: 'hidden', textOverflow: 'ellipsis' }} title={c.name}>{c.name}</td>
                    <td className="num ok">{c.forecast12m ? fmtPln(c.forecast12m) : '–'}</td>
                    <td className="num">{c.yieldPct ? fmtPct(c.yieldPct) : '–'}</td>
                    <td className="muted">{c.frequency}</td>
                    <td className="num">{c.received12m ? fmtPln(c.received12m) : '–'}</td>
                    <td className="num">{c.receivedTotal ? fmtPln(c.receivedTotal) : '–'}</td>
                    <td className="num muted">{c.lastDate ? fmtDate(c.lastDate) : '–'}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </div>
        <div className="panel">
          <h2>Historia wypłat</h2>
          <div className="table-wrap">
            <table className="data">
              <thead>
                <tr>
                  <th>Data</th>
                  <th>Spółka / ETF</th>
                  <th className="num">Netto</th>
                </tr>
              </thead>
              <tbody>
                {history.map((h, i) => (
                  <tr key={i}>
                    <td>{fmtDate(h.date)}</td>
                    <td>{h.name}</td>
                    <td className="num">{fmtPln(h.amount)}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          {d.received.length > 15 && (
            <button className="btn" style={{ marginTop: 10 }} onClick={() => setShowAll(!showAll)}>
              {showAll ? 'Pokaż mniej' : `Pokaż wszystkie (${d.received.length})`}
            </button>
          )}
        </div>
      </div>
    </>
  );
}
