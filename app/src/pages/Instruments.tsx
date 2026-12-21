import { useState } from 'react';
import type { PortfolioState } from '../usePortfolio';
import { updateInstrument } from '../data/repo';
import type { Instrument } from '../portfolio/engine';
import { fmtUnits } from '../lib/format';
import { COUNTRIES, guessSectorCountry, SECTORS } from '../portfolio/sectors';

function Row({ inst, units, onSaved }: { inst: Instrument; units: number; onSaved: () => void }) {
  const [sym, setSym] = useState(inst.yahooSymbol);
  const [name, setName] = useState(inst.name);
  const [kind, setKind] = useState(inst.kind);
  const [sector, setSector] = useState(inst.sector ?? '');
  const [country, setCountry] = useState(inst.country ?? '');
  const [state, setState] = useState<'' | 'saving' | 'ok' | 'err'>('');
  const guess = guessSectorCountry(sym, kind);
  const dirty = sym !== inst.yahooSymbol || name !== inst.name || kind !== inst.kind || sector !== (inst.sector ?? '') || country !== (inst.country ?? '');

  const save = async () => {
    setState('saving');
    try {
      await updateInstrument(inst.key, { yahooSymbol: sym, name, kind, sector, country });
      setState('ok');
      onSaved();
    } catch {
      setState('err');
    }
  };

  return (
    <tr>
      <td>
        <input className="input" value={name} onChange={(e) => setName(e.target.value)} style={{ minWidth: 180 }} />
      </td>
      <td className="muted small">{inst.key}</td>
      <td>
        <input className="input" value={sym} onChange={(e) => setSym(e.target.value.toUpperCase())} style={{ width: 120 }} />
      </td>
      <td>
        <select className="input" value={kind} onChange={(e) => setKind(e.target.value as Instrument['kind'])} style={{ width: 100 }}>
          <option value="akcja">akcja</option>
          <option value="etf">ETF</option>
        </select>
      </td>
      <td>
        <select className="input" value={sector} onChange={(e) => setSector(e.target.value)} style={{ width: 170 }}>
          <option value="">auto: {guess.sector || 'brak'}</option>
          {SECTORS.map((x) => (
            <option key={x} value={x}>
              {x}
            </option>
          ))}
        </select>
      </td>
      <td>
        <input className="input" list="countries" value={country} placeholder={`auto: ${guess.country || 'brak'}`} onChange={(e) => setCountry(e.target.value)} style={{ width: 150 }} />
      </td>
      <td className="num">{units > 1e-6 ? fmtUnits(units) : <span className="muted">sprzedane</span>}</td>
      <td>
        <button className="btn" disabled={!dirty || state === 'saving'} onClick={() => void save()}>
          {state === 'saving' ? '…' : state === 'ok' && !dirty ? 'Zapisano' : 'Zapisz'}
        </button>
        {state === 'err' && <span className="bad small"> błąd</span>}
      </td>
    </tr>
  );
}

export default function Instruments({ p }: { p: PortfolioState }) {
  const units = new Map<string, number>();
  for (const op of p.ops) if (op.instrumentKey && (op.type === 'buy' || op.type === 'sell')) units.set(op.instrumentKey, (units.get(op.instrumentKey) ?? 0) + op.units);
  const list = [...p.instruments].sort((a, b) => ((units.get(b.key) ?? 0) > 1e-6 ? 1 : 0) - ((units.get(a.key) ?? 0) > 1e-6 ? 1 : 0) || a.name.localeCompare(b.name, 'pl'));
  return (
    <>
      <h1>Instrumenty</h1>
      <p className="lede">
        Symbol Yahoo służy do pobierania kursów. Jeśli kurs się nie pobiera (gwiazdka przy wartości na Dashboardzie), popraw symbol, np. giełda w Warszawie:
        <code> .WA</code>, Londyn: <code>.L</code>, Xetra: <code>.DE</code>. Ten sam symbol u dwóch brokerów = jedna pozycja. Sektor i kraj (do zakładki
        Szczegóły) są zgadywane po symbolu - wybierz inny, jeśli się nie zgadza.
      </p>
      <div className="panel table-wrap">
        <table className="data">
          <thead>
            <tr>
              <th>Nazwa</th>
              <th>U brokera</th>
              <th>Symbol Yahoo</th>
              <th>Rodzaj</th>
              <th>Sektor</th>
              <th>Kraj</th>
              <th className="num">Jednostki</th>
              <th />
            </tr>
          </thead>
          <tbody>
            {list.map((i) => (
              <Row key={i.key} inst={i} units={units.get(i.key) ?? 0} onSaved={() => void p.reload()} />
            ))}
          </tbody>
        </table>
        <datalist id="countries">
          {COUNTRIES.map((c) => (
            <option key={c} value={c} />
          ))}
        </datalist>
        {!list.length && <div className="muted">Instrumenty pojawią się po pierwszym imporcie.</div>}
      </div>
    </>
  );
}
