import { useRef, useState, type DragEvent } from 'react';
import type { PortfolioState } from '../usePortfolio';
import { parseT212 } from '../import/t212';
import { parseXtb } from '../import/xtb';
import type { ParseResult } from '../import/types';
import { saveImports, type SaveSummary } from '../data/repo';
import { fmtDate } from '../lib/format';

async function parseFile(f: File): Promise<ParseResult> {
  const name = f.name.toLowerCase();
  if (name.endsWith('.csv')) return parseT212(await f.text(), f.name);
  if (name.endsWith('.xlsx')) return parseXtb(await f.arrayBuffer(), f.name);
  return { broker: 'T212', fileName: f.name, ops: [], instruments: [], warnings: ['Nieobsługiwany plik - wybierz CSV z Trading 212 albo XLSX z XTB.'] };
}

const range = (r: ParseResult) => {
  const d = r.ops.map((o) => o.date.slice(0, 10)).sort();
  return d.length ? `${fmtDate(d[0])} – ${fmtDate(d[d.length - 1])}` : '–';
};

export default function ImportPage({ p }: { p: PortfolioState }) {
  const [parsed, setParsed] = useState<ParseResult[]>([]);
  const [busy, setBusy] = useState(false);
  const [saved, setSaved] = useState<SaveSummary[] | null>(null);
  const [error, setError] = useState<string | null>(null);
  const [over, setOver] = useState(false);
  const input = useRef<HTMLInputElement>(null);

  const addFiles = async (files: FileList | File[]) => {
    setSaved(null);
    setError(null);
    setBusy(true);
    try {
      const res = await Promise.all([...files].map(parseFile));
      setParsed((prev) => [...prev, ...res]);
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setBusy(false);
    }
  };

  const onDrop = (e: DragEvent) => {
    e.preventDefault();
    setOver(false);
    if (e.dataTransfer.files.length) void addFiles(e.dataTransfer.files);
  };

  const save = async () => {
    setBusy(true);
    setError(null);
    try {
      const res = await saveImports(parsed.filter((r) => r.ops.length));
      setSaved(res);
      setParsed([]);
      await p.reload();
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setBusy(false);
    }
  };

  const total = parsed.reduce((s, r) => s + r.ops.length, 0);

  return (
    <>
      <h1>Import eksportów</h1>
      <p className="lede">
        CSV z Trading 212 (historia konta) i XLSX z XTB (rachunek, IKE, IKZE). Pliki są czytane w przeglądarce, do bazy trafiają tylko operacje.
        Możesz wgrywać pliki po kolei i powtarzać import - te same operacje nie zdublują się.
      </p>
      <div
        className={`dropzone${over ? ' over' : ''}`}
        onClick={() => input.current?.click()}
        onDragOver={(e) => {
          e.preventDefault();
          setOver(true);
        }}
        onDragLeave={() => setOver(false)}
        onDrop={onDrop}
      >
        <div style={{ fontWeight: 600 }}>Przeciągnij pliki tutaj albo kliknij, żeby wybrać</div>
        <div className="small muted">Można zaznaczyć kilka naraz (.csv, .xlsx). Pliki z XTB wypakuj najpierw z ZIP.</div>
        <input
          ref={input}
          type="file"
          accept=".csv,.xlsx"
          multiple
          hidden
          onChange={(e) => {
            if (e.target.files?.length) void addFiles(e.target.files);
            e.target.value = '';
          }}
        />
      </div>

      {error && <div className="notice bad" style={{ marginTop: 12 }}>{error}</div>}

      {parsed.length > 0 && (
        <div className="panel" style={{ marginTop: 16 }}>
          <h2>Do zapisania</h2>
          <div className="table-wrap">
            <table className="data">
              <thead>
                <tr>
                  <th>Plik</th>
                  <th>Broker</th>
                  <th className="num">Operacje</th>
                  <th>Okres</th>
                  <th>Uwagi</th>
                </tr>
              </thead>
              <tbody>
                {parsed.map((r, i) => (
                  <tr key={i}>
                    <td>{r.fileName}</td>
                    <td>{r.broker}</td>
                    <td className="num">{r.ops.length}</td>
                    <td>{range(r)}</td>
                    <td className={r.warnings.length ? 'bad small' : 'muted small'}>{r.warnings.slice(0, 2).join(' ') || 'OK'}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
          <div style={{ display: 'flex', gap: 8, marginTop: 12, flexWrap: 'wrap' }}>
            <button className="btn primary" onClick={() => void save()} disabled={busy || !total}>
              {busy ? 'Zapisuję…' : `Zapisz ${total} operacji`}
            </button>
            <button className="btn" onClick={() => setParsed([])} disabled={busy}>
              Wyczyść
            </button>
          </div>
        </div>
      )}

      {saved && (
        <div className="notice ok" style={{ marginTop: 16 }}>
          Zapisano. {saved.map((s) => `${s.fileName}: nowe ${s.added} z ${s.total}`).join(' · ')}
        </div>
      )}

      <div className="panel" style={{ marginTop: 16 }}>
        <h2>Ostatnie importy</h2>
        {p.imports.length === 0 ? (
          <div className="muted">Jeszcze nic nie wgrano.</div>
        ) : (
          <div className="table-wrap">
            <table className="data">
              <thead>
                <tr>
                  <th>Data</th>
                  <th>Plik</th>
                  <th>Broker</th>
                  <th className="num">Nowe / w pliku</th>
                  <th>Okres</th>
                </tr>
              </thead>
              <tbody>
                {p.imports.map((r) => (
                  <tr key={r.id}>
                    <td>{fmtDate(r.imported_at)}</td>
                    <td>{r.file_name}</td>
                    <td>{r.broker}</td>
                    <td className="num">
                      {r.rows_new} / {r.rows_total}
                    </td>
                    <td>{r.date_from && r.date_to ? `${fmtDate(r.date_from)} – ${fmtDate(r.date_to)}` : '–'}</td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
        <div className="small muted" style={{ marginTop: 8 }}>W bazie: {p.ops.length} operacji, {p.instruments.length} instrumentów.</div>
      </div>
    </>
  );
}
