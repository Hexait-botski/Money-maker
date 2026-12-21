// Ręcznie dodawane operacje - te same pola i znaki co po imporcie (kupno: jednostki +, gotówka -).
import type { Operation } from './engine';

export type ManualType = 'buy' | 'sell' | 'dividend' | 'deposit' | 'withdrawal';

export const MANUAL_PREFIX = 'MANUAL|';

export const MANUAL_TYPES: { id: ManualType; label: string }[] = [
  { id: 'buy', label: 'Kupno' },
  { id: 'sell', label: 'Sprzedaż' },
  { id: 'dividend', label: 'Dywidenda' },
  { id: 'deposit', label: 'Wpłata' },
  { id: 'withdrawal', label: 'Wypłata' },
];

export const needsInstrument = (t: ManualType) => t === 'buy' || t === 'sell' || t === 'dividend';
export const needsUnits = (t: ManualType) => t === 'buy' || t === 'sell';

export interface ManualForm {
  type: ManualType;
  /** YYYY-MM-DD */
  date: string;
  broker: string;
  account: string;
  instrumentKey: string | null;
  /** Liczba jednostek (dodatnia). */
  units: number;
  /** Kwota (dodatnia) w walucie `currency`: zapłacona przy kupnie, otrzymana przy sprzedaży, dywidenda netto, wpłata, wypłata. */
  amount: number;
  currency: string;
  note: string;
}

export type ManualOperation = Operation & { note: string };

/** Błąd do pokazania w formularzu albo null. */
export function validateManual(f: ManualForm): string | null {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(f.date)) return 'Podaj datę.';
  if (needsInstrument(f.type) && !f.instrumentKey) return 'Wybierz instrument.';
  if (needsUnits(f.type) && !(f.units > 0)) return 'Podaj liczbę jednostek większą od zera.';
  if (!(f.amount > 0)) return 'Podaj kwotę większą od zera.';
  if (!f.currency) return 'Wybierz walutę.';
  return null;
}

export function buildManualOp(f: ManualForm, id: string): ManualOperation {
  const k = Math.abs(f.amount);
  const u = Math.abs(f.units);
  const cur = f.currency.toUpperCase();
  const base = {
    opKey: MANUAL_PREFIX + id,
    broker: f.broker,
    account: f.account,
    // Południe UTC - ten sam dzień w każdej strefie czasowej w Europie.
    date: `${f.date}T12:00:00Z`,
    type: f.type,
    instrumentKey: needsInstrument(f.type) ? f.instrumentKey : null,
    currency: cur,
    pricePln: null as number | null,
    withholding: 0,
    withholdingCurrency: null,
    note: f.note.trim(),
  };
  switch (f.type) {
    case 'buy':
      return { ...base, units: u, amount: -k, deposit: 0, pricePln: cur === 'PLN' ? k / u : null };
    case 'sell':
      return { ...base, units: -u, amount: k, deposit: 0, pricePln: cur === 'PLN' ? k / u : null };
    case 'dividend':
      return { ...base, units: 0, amount: k, deposit: 0 };
    case 'deposit':
      return { ...base, units: 0, amount: k, deposit: k };
    case 'withdrawal':
      return { ...base, units: 0, amount: -k, deposit: -k };
  }
}
