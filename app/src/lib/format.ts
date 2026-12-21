const pln = new Intl.NumberFormat('pl-PL', { style: 'currency', currency: 'PLN', maximumFractionDigits: 2 });
const pln0 = new Intl.NumberFormat('pl-PL', { style: 'currency', currency: 'PLN', maximumFractionDigits: 0 });
const num2 = new Intl.NumberFormat('pl-PL', { maximumFractionDigits: 2, minimumFractionDigits: 2 });
const units = new Intl.NumberFormat('pl-PL', { maximumFractionDigits: 4 });
const pct1 = new Intl.NumberFormat('pl-PL', { style: 'percent', maximumFractionDigits: 1, minimumFractionDigits: 1 });

export const fmtPln = (v: number) => pln.format(v);
export const fmtPln0 = (v: number) => pln0.format(v);
export const fmtNum = (v: number) => num2.format(v);
export const fmtUnits = (v: number) => units.format(v);
export const fmtPct = (v: number) => pct1.format(v);
export const fmtSignedPln = (v: number) => (v > 0 ? '+' : '') + pln.format(v);
export const fmtSignedPct = (v: number) => (v > 0 ? '+' : '') + pct1.format(v);
export const signClass = (v: number) => (v > 0 ? 'ok' : v < 0 ? 'bad' : '');

export function fmtDate(iso: string): string {
  const [y, m, d] = iso.slice(0, 10).split('-');
  return `${d}.${m}.${y}`;
}
export function fmtMonth(iso: string): string {
  const [y, m] = iso.slice(0, 7).split('-');
  return `${m}.${y}`;
}
