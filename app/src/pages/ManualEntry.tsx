import { useMemo, useState } from 'react';
import type { PortfolioState } from '../usePortfolio';
import type { Instrument } from '../portfolio/engine';
import { addManualOperation, deleteManualOperation } from '../data/repo';
import { buildManualOp, MANUAL_PREFIX, MANUAL_TYPES, needsInstrument, needsUnits, validateManual, type ManualForm, type ManualType } from '../portfolio/manual';
import { fmtDate, fmtNum, fmtUnits } from '../lib/format';

const NEW = '__new__';
const ACCOUNTS = ['T212|zwykły', 'XTB|zwykły', 'XTB|IKE', 'XTB|IKZE'];
const CURRENCIES = ['PLN', 'USD', 'EUR', 'GBP'];
const accLabel = (a: string) => a.replace('|', ' · ');
const typeLabel = (t: string) => MANUAL_TYPES.find((x) => x.id === t)?.label ?? t;
const num = (v: string) => Number(v.replace(/\s/g, '').replace(',', '.'));
const todayIso = () => new Date().toISOString().slice(0, 10);
const newId = () => (typeof crypto !== 'undefined' && 'randomUUID' in crypto ? crypto.randomUUID() : `${Date.now()}-${Math.random().toString(36).slice(2)}`);

const AMOUNT_LABEL: Record<ManualType, string> = {
  buy: 'Zapłacona kwota (z prowizją)',
  sell: 'Otrzymana kwota (po prowizji)',
  dividend: 'Dywidenda netto (po podatku)',
  deposit: 'Kwota wpłaty',
  withdrawal: 'Kwota wypłaty',
};

export default function ManualEntry({ p }: { p: PortfolioState }) {
  const accounts = useMemo(() => {
    const set = new Set(ACCOUNTS);
    for (const o of p.ops) set.add(`${o.broker}|${o.account}`);
    return [...set];
  }, [p.ops]);
  const [type, setType] = useState<ManualType>('buy');
  const [acc, setAcc] = useState(accounts[0]);
  const [date, setDate] = useState(todayIso());
  const [inst, setInst] = useState('');
  const [units, setUnits] = useState('');
  const [amount, setAmount] = useState('');
  const [currency, setCurrency] = useState('PLN');
  const [note, setNote] = useState('');
  const [nSym, setNSym] = useState('');
  const [nName, setNName] = useState('');
  const [nKind, setNKind] = useState<Instrument['kind']>('akcja');
  const [state, setState] = useState<'' | 'saving' | 'saved'>('');
  const [error, setError] = useState<string | null>(null);

  const [broker, account] = acc.split('|');
  /** Jeden wpis na symbol Yahoo (ten sam symbol u dwóch brokerów to jedna pozycja); najpierw instrument tego brokera. */
  const instOptions = useMemo(() => {
    const bySym = new Map<string, Instrument>();
    for (const i of [...p.instruments].sort((a, b) => (a.key.startsWith(broker) ? -1 : 0) - (b.key.startsWith(broker) ? -1 : 0))) {
      const k = i.yahooSymbol ? i.yahooSymbol.toUpperCase() : i.key;
      if (!bySym.has(k)) bySym.set(k, i);
    }
    return [...bySym.values()].sort((a, b) => a.name.localeCompare(b.name, 'pl'));
  }, [p.instruments, broker]);
  const held = useMemo(() => {
    const m = new Map<string, number>();
    const sym = new Map(p.instruments.map((i) => [i.key, i.yahooSymbol.toUpperCase() || i.key]));
    for (const o of p.ops) if (o.instrumentKey && (o.type === 'buy' || o.type === 'sell')) m.set(sym.get(o.instrumentKey) ?? o.instrumentKey, (m.get(sym.get(o.instrumentKey) ?? o.instrumentKey) ?? 0) + o.units);
    return m;
  }, [p.ops, p.instruments]);

  const isNew = inst === NEW;
  const chosen = p.instruments.find((i) => i.key === inst);
  const u = num(units);
  const k = num(amount);
  const unitPrice = needsUnits(type) && u > 0 && k > 0 ? k / u : null;
  const heldNow = chosen ? (held.get(chosen.yahooSymbol.toUpperCase() || chosen.key) ?? 0) : 0;

  const manual = useMemo(
    () => p.ops.filter((o) => o.opKey.startsWith(MANUAL_PREFIX)).sort((a, b) => (a.date < b.date ? 1 : -1)),
    [p.ops],
  );
  const instName = (key: string | null) => (key ? (p.instruments.find((i) => i.key === key)?.name ?? key) : '');

  const save = async () => {
    setError(null);
    let instrumentKey: string | null = needsInstrument(type) ? inst || null : null;
    let newInstrument: Instrument | undefined;
    if (needsInstrument(type) && isNew) {
      const sym = nSym.trim().toUpperCase();
      if (!/^[A-Z0-9.^=-]{1,24}$/.test(sym)) return setError('Podaj symbol Yahoo nowego instrumentu, np. KO, PZU.WA, VWCE.DE.');
      instrumentKey = `MANUAL:${sym}`;
      newInstrument = { key: instrumentKey, name: nName.trim() || sym, yahooSymbol: sym, currency: '', kind: nKind };
    }
    const form: ManualForm = { type, date, broker, account, instrumentKey, units: u, amount: k, currency, note };
    const err = validateManual(form);
    if (err) return setError(err);
    if (type === 'sell' && chosen && u > heldNow + 1e-6) return setError(`Masz tylko ${fmtUnits(heldNow)} jednostek tego instrumentu.`);
    setState('saving');
    try {
      await addManualOperation(buildManualOp(form, newId()), newInstrument);
      setState('saved');
      setUnits('');
      setAmount('');
      setNote('');
      if (isNew) {
        setInst(instrumentKey ?? '');
        setNSym('');
        setNName('');
      }
      await p.reload();
    } catch (e) {
      setState('');
      setError(e instanceof Error ? e.message : String(e));
    }
  };

  const remove = async (opKey: string) => {
    if (!window.confirm('Usunąć tę operację?')) return;
    try {
      await deleteManualOperation(opKey);
      await p.reload();
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    }
  };

  return (
    <>
      <h1>Dodaj ręcznie</h1>
      <p className="lede">
        Transakcja bez wgrywania eksportu, np. zakup z dziś. Liczy się tak samo jak operacje z importu. Jeśli później wgrasz eksport, w którym jest ta sama transakcja,
        usuń ręczny wpis z listy poniżej - inaczej policzy się dwa razy.
      </p>
      <div className="panel" style={{ marginBottom: 'var(--gap)' }}>
        <div className="seg" role="tablist">
          {MANUAL_TYPES.map((t) => (
            <button
              key={t.id}
              className={`btn${type === t.id ? ' primary' : ''}`}
              onClick={() => {
                setType(t.id);
                setState('');
                setError(null);
              }}
            >
              {t.label}
            </button>
          ))}
        </div>
        <div className="form-grid">
          <label>
            <span className="small muted">Konto</span>
            <select className="input" value={acc} onChange={(e) => setAcc(e.target.value)}>
              {accounts.map((a) => (
                <option key={a} value={a}>
                  {accLabel(a)}
                </option>
              ))}
            </select>
          </label>
          <label>
            <span className="small muted">Data</span>
            <input className="input" type="date" value={date} max={todayIso()} onChange={(e) => setDate(e.target.value)} />
          </label>
          {needsInstrument(type) && (
            <label className="span-2">
              <span className="small muted">Instrument</span>
              <select className="input" value={inst} onChange={(e) => setInst(e.target.value)}>
                <option value="">Wybierz…</option>
                {instOptions.map((i) => (
                  <option key={i.key} value={i.key}>
                    {i.name}
                    {i.yahooSymbol ? ` (${i.yahooSymbol})` : ''}
                  </option>
                ))}
                <option value={NEW}>+ Nowy instrument…</option>
              </select>
            </label>
          )}
          {needsInstrument(type) && isNew && (
            <>
              <label>
                <span className="small muted">Symbol Yahoo</span>
                <input className="input" value={nSym} placeholder="np. KO, PZU.WA, VWCE.DE" onChange={(e) => setNSym(e.target.value.toUpperCase())} autoCapitalize="characters" />
              </label>
              <label>
                <span className="small muted">Nazwa</span>
                <input className="input" value={nName} placeholder="np. Coca-Cola" onChange={(e) => setNName(e.target.value)} />
              </label>
              <label>
                <span className="small muted">Rodzaj</span>
                <select className="input" value={nKind} onChange={(e) => setNKind(e.target.value as Instrument['kind'])}>
                  <option value="akcja">akcja</option>
                  <option value="etf">ETF</option>
                </select>
              </label>
            </>
          )}
          {needsUnits(type) && (
            <label>
              <span className="small muted">Liczba jednostek{type === 'sell' && chosen ? ` (masz ${fmtUnits(heldNow)})` : ''}</span>
              <input className="input" inputMode="decimal" value={units} placeholder="np. 1,5" onChange={(e) => setUnits(e.target.value)} />
            </label>
          )}
          <label>
            <span className="small muted">{AMOUNT_LABEL[type]}</span>
            <input className="input" inputMode="decimal" value={amount} placeholder="np. 250,00" onChange={(e) => setAmount(e.target.value)} />
          </label>
          <label>
            <span className="small muted">Waluta</span>
            <select className="input" value={currency} onChange={(e) => setCurrency(e.target.value)}>
              {CURRENCIES.map((c) => (
                <option key={c}>{c}</option>
              ))}
            </select>
          </label>
          <label className="span-2">
            <span className="small muted">Notatka (opcjonalnie)</span>
            <input className="input" value={note} onChange={(e) => setNote(e.target.value)} />
          </label>
        </div>
        <div className="form-foot">
          <button className="btn primary" disabled={state === 'saving'} onClick={() => void save()}>
            {state === 'saving' ? 'Zapisuję…' : 'Zapisz'}
          </button>
          {unitPrice !== null && (
            <span className="small muted">
              Cena jednostki: {fmtNum(unitPrice)} {currency}
            </span>
          )}
          {state === 'saved' && !error && <span className="small ok">Zapisano - portfel przeliczony.</span>}
        </div>
        {error && <div className="notice bad" style={{ marginTop: 10 }}>{error}</div>}
        <div className="small muted" style={{ marginTop: 10 }}>
          Kwota w walucie konta (zwykle PLN). Kupno zmniejsza gotówkę na koncie, sprzedaż i dywidenda ją zwiększają - jeśli na zakup dopłaciłeś pieniądze, dodaj też wpłatę.
        </div>
      </div>

      <div className="panel">
        <h2>Dodane ręcznie</h2>
        {manual.length === 0 ? (
          <div className="muted">Na razie brak.</div>
        ) : (
          <div className="table-wrap">
            <table className="data compact">
              <thead>
                <tr>
                  <th>Data</th>
                  <th>Rodzaj</th>
                  <th>Instrument</th>
                  <th className="num">Jednostki</th>
                  <th className="num">Kwota</th>
                  <th className="desktop-only">Konto</th>
                  <th className="desktop-only">Notatka</th>
                  <th />
                </tr>
              </thead>
              <tbody>
                {manual.map((o) => (
                  <tr key={o.opKey}>
                    <td>{fmtDate(o.date)}</td>
                    <td>{typeLabel(o.type)}</td>
                    <td style={{ maxWidth: 200, overflow: 'hidden', textOverflow: 'ellipsis' }}>{instName(o.instrumentKey)}</td>
                    <td className="num">{o.units ? fmtUnits(o.units) : ''}</td>
                    <td className="num">
                      {fmtNum(o.amount)} {o.currency}
                    </td>
                    <td className="muted desktop-only">{accLabel(`${o.broker}|${o.account}`)}</td>
                    <td className="muted desktop-only">{o.note}</td>
                    <td className="num">
                      <button className="btn small-btn" onClick={() => void remove(o.opKey)}>
                        Usuń
                      </button>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </>
  );
}
