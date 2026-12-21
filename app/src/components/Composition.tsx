import type { Breakdown } from '../portfolio/engine';
import { fmtPct, fmtPln0 } from '../lib/format';

export const COLORS = ['#60a5fa', '#a78bfa', '#34d399', '#fbbf24', '#f472b6', '#22d3ee', '#fb923c', '#94a3b8', '#c084fc', '#2dd4bf', '#facc15', '#f87171', '#a3e635', '#38bdf8', '#e2e8f0'];

/** Pasek udziałów i lista: etykieta, wartość, udział. */
export default function Composition({ title, rows }: { title: string; rows: Breakdown[] }) {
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
