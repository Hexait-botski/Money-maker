import * as XLSX from 'xlsx';
import { xtbCurrency, xtbUnits, xtbYahooSymbol } from './symbols';
import type { Account, OpType, ParsedInstrument, ParsedOp, ParseResult } from './types';

type Cell = string | number | boolean | Date | null | undefined;

function toIso(v: Cell): string {
  if (v instanceof Date) return v.toISOString().replace(/\.\d{3}Z$/, 'Z');
  if (typeof v === 'number') {
    // Data Excela (dni od 1899-12-30).
    const ms = Math.round((v - 25569) * 86400 * 1000);
    return new Date(ms).toISOString().replace(/\.\d{3}Z$/, 'Z');
  }
  if (typeof v === 'string' && v.trim()) {
    const d = new Date(v.trim().replace(' ', 'T') + (/[zZ]|[+-]\d\d:?\d\d$/.test(v) ? '' : 'Z'));
    if (!Number.isNaN(d.getTime())) return d.toISOString().replace(/\.\d{3}Z$/, 'Z');
  }
  return '';
}

const num = (v: Cell): number => {
  if (typeof v === 'number') return v;
  if (typeof v === 'string') {
    const x = Number(v.replace(/\s/g, '').replace(',', '.'));
    return Number.isFinite(x) ? x : 0;
  }
  return 0;
};

function accountOf(product: string, fileName: string): Account {
  const p = product.toUpperCase();
  if (p) return p === 'IKZE' ? 'IKZE' : p === 'IKE' ? 'IKE' : 'zwykły';
  // Bez kolumny Product: po nazwie pliku (IKE_..., IKZE_...).
  if (/^IKZE[_ ]/i.test(fileName)) return 'IKZE';
  if (/^IKE[_ ]/i.test(fileName)) return 'IKE';
  return 'zwykły';
}

function classify(typeRaw: string): OpType {
  const t = typeRaw.toLowerCase();
  if (t.includes('purchase')) return 'buy';
  if (t.includes('sell') || t.includes('sale')) return 'sell';
  if (t === 'deposit') return 'deposit';
  if (t === 'withdrawal') return 'withdrawal';
  if (t.includes('withholding')) return 'dividend_tax';
  if (t.includes('dividend')) return 'dividend';
  if (t.startsWith('ike') || t.startsWith('ikze') || t.includes('transfer')) return t.includes('tax') ? 'tax' : 'transfer';
  if (t.includes('tax')) return 'tax';
  if (t.includes('interest')) return 'interest';
  if (t.includes('commission') || t.includes('fee')) return 'fee';
  return 'other';
}

/**
 * Plik XLSX z XTB (rachunek, IKE, IKZE) -> operacje z arkusza "Cash Operations".
 * Kwoty są w walucie rachunku (PLN). Przelewy między rachunkami XTB nie są wpłatami.
 */
export function parseXtb(data: ArrayBuffer, fileName: string): ParseResult {
  const wb = XLSX.read(data, { type: 'array', cellDates: true });
  const ws = wb.Sheets['Cash Operations'];
  const warnings: string[] = [];
  const ops: ParsedOp[] = [];
  const instruments = new Map<string, ParsedInstrument>();
  if (!ws) {
    return { broker: 'XTB', fileName, ops, instruments: [], warnings: ['Brak arkusza "Cash Operations" - to nie wygląda na eksport z XTB.'] };
  }
  const rows = XLSX.utils.sheet_to_json<Cell[]>(ws, { header: 1, raw: true, defval: null });
  const hdr = rows.findIndex((r) => String(r?.[0] ?? '').trim() === 'Type');
  if (hdr < 0) return { broker: 'XTB', fileName, ops, instruments: [], warnings: ['Nie znaleziono nagłówka tabeli (Type).'] };
  const col = new Map<string, number>();
  rows[hdr].forEach((h, i) => {
    if (h != null && String(h).trim()) col.set(String(h).trim(), i);
  });
  const get = (r: Cell[], name: string): Cell => {
    const i = col.get(name);
    return i == null ? null : r[i];
  };
  const str = (r: Cell[], name: string) => String(get(r, name) ?? '').trim();

  for (const r of rows.slice(hdr + 1)) {
    const typeRaw = str(r, 'Type');
    if (!typeRaw || typeRaw === 'Total') continue;
    const date = toIso(get(r, 'Time'));
    if (!date) continue;
    const amount = num(get(r, 'Amount'));
    const ticker = str(r, 'Ticker');
    const product = str(r, 'Product');
    const comment = str(r, 'Comment');
    const account = accountOf(product, fileName);
    const type = classify(typeRaw);

    let instrumentKey: string | null = null;
    if (ticker) {
      instrumentKey = `XTB:${ticker.toUpperCase()}`;
      if (!instruments.has(instrumentKey)) {
        instruments.set(instrumentKey, {
          key: instrumentKey,
          name: str(r, 'Instrument') || ticker,
          yahooSymbol: xtbYahooSymbol(ticker),
          currency: xtbCurrency(ticker),
          kind: str(r, 'Category').toUpperCase() === 'ETF' ? 'etf' : 'akcja',
        });
      }
    }
    let units = 0;
    if (type === 'buy') units = xtbUnits(comment);
    if (type === 'sell') units = -xtbUnits(comment);
    const deposit = type === 'deposit' || type === 'withdrawal' ? amount : 0;

    ops.push({
      opKey: ['XTB', account, str(r, 'ID'), date, typeRaw, ticker, String(amount)].join('|'),
      broker: 'XTB',
      account,
      date,
      type,
      instrumentKey: type === 'buy' || type === 'sell' || type === 'dividend' || type === 'dividend_tax' ? instrumentKey : null,
      units,
      amount,
      currency: 'PLN',
      deposit,
      withholding: 0,
      withholdingCurrency: null,
      pricePln: units !== 0 ? Math.abs(amount) / Math.abs(units) : null,
      note: comment || typeRaw,
    });
    if ((type === 'buy' || type === 'sell') && units === 0) warnings.push(`Nie odczytano liczby jednostek: "${comment}"`);
  }
  return { broker: 'XTB', fileName, ops, instruments: [...instruments.values()], warnings };
}
