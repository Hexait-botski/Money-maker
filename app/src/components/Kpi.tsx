export default function Kpi({ label, value, sub, cls, hero }: { label: string; value: string; sub?: string; cls?: string; hero?: boolean }) {
  return (
    <div className={`kpi${hero ? ' hero' : ''}`}>
      <div className="label">{label}</div>
      <div className={`value ${cls ?? ''}`}>{value}</div>
      {sub && <div className="sub">{sub}</div>}
    </div>
  );
}
