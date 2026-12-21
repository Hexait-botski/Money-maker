import Papa from 'papaparse';
import { guessKind, t212YahooSymbol } from './symbols';
import type { OpType, ParsedInstrument, ParsedOp, ParseResult } from './types';

const num = (s: string | undefined): number => {
  if (!s) return 0;
  const v = Number(String(s).replace(/\s/g, '').replace(',', '.'));
  return Number.isFinite(v) ? v : 0;
};

/** "2024-02-16 14:28:52+00:00" albo "2024-02-16 14:28:52" -> ISO (UTC). */
export function t212Date(s: string): string {
  const m = /^(\d{4}-\d{2}-\d{2})[ T](\d{2}:\d{2}:\d{2})(\.\d+)?/.exec(s.trim());
  if (!m) return '';
  return `${m[1]}T${m[2]}Z`;
}

/**
 * Plik CSV z historii konta Trading 212 -> operacje i instrumenty.
 * Zasady jak w Excelu: wydatki kartą jak wypłata, cashback jak wpłata,
 * wymiana walut jako dwie nogi + opłata.
 */
export function parseT212(text: string, fileName: string): ParseResult {
  const parsed = Papa.parse<Record<string, string>>(text.replace(/^\uFEFF/, ''), { header: true, skipEmptyLines: true });
  const warnings: string[] = [];
  const ops: ParsedOp[] = [];
  const instruments = new Map<string, ParsedInstrument>();
  const fields = parsed.meta.fields ?? [];
  if (!fields.includes('Action') || !fields.includes('Total')) {
    return { broker: 'T212', fileName, ops, instruments: [], warnings: ['To nie wygląda na eksport z Trading 212 (brak kolumn Action / Total).'] };
  }
  const timeCol = fields.includes('Time (UTC)') ? 'Time (UTC)' : 'Time';

  for (const row of parsed.data) {
    const actionRaw = (row['Action'] ?? '').trim();
    if (!actionRaw) continue;
    const action = actionRaw.toLowerCase();
    const date = t212Date(row[timeCol] ?? '');
    if (!date) {
      warnings.push(`Pominięto wiersz bez daty: ${actionRaw}`);
      continue;
    }
    const ticker = (row['Ticker'] ?? '').trim();
    const total = num(row['Total']);
    const totalCur = (row['Currency (Total)'] ?? '').trim() || 'PLN';
    const shares = num(row['No. of shares']);
    const priceCur = (row['Currency (Price / share)'] ?? '').trim();
    const baseKey = ['T212', actionRaw, row[timeCol], row['ID'] ?? '', ticker, row['Total'] ?? '', row['No. of shares'] ?? ''].join('|');
    let leg = 0;
    const push = (o: Partial<ParsedOp> & { type: OpType; amount: number; currency: string }) => {
      leg += 1;
      ops.push({
        opKey: `${baseKey}#${leg}`,
        broker: 'T212',
        account: 'zwykły',
        date,
        instrumentKey: null,
        units: 0,
        deposit: 0,
        withholding: 0,
        withholdingCurrency: null,
        pricePln: null,
        note: actionRaw,
        ...o,
      });
    };

    let instrumentKey: string | null = null;
    if (ticker) {
      instrumentKey = `T212:${ticker}`;
      if (!instruments.has(instrumentKey)) {
        const name = (row['Name'] ?? '').trim() || ticker;
        instruments.set(instrumentKey, {
          key: instrumentKey,
          name,
          yahooSymbol: t212YahooSymbol(ticker, priceCur),
          currency: priceCur,
          kind: guessKind(row['ISIN'] ?? '', name),
        });
      }
    }

    if (ticker && action.includes('buy')) {
      push({
        type: 'buy', instrumentKey, units: shares, amount: -Math.abs(total), currency: totalCur,
        pricePln: totalCur === 'PLN' && shares > 0 ? Math.abs(total) / shares : null,
      });
    } else if (ticker && action.includes('sell')) {
      push({
        type: 'sell', instrumentKey, units: -shares, amount: Math.abs(total), currency: totalCur,
        pricePln: totalCur === 'PLN' && shares > 0 ? Math.abs(total) / shares : null,
      });
    } else if (action === 'deposit') {
      push({ type: 'deposit', amount: Math.abs(total), deposit: Math.abs(total), currency: totalCur });
    } else if (action === 'withdrawal') {
      push({ type: 'withdrawal', amount: -Math.abs(total), deposit: -Math.abs(total), currency: totalCur });
    } else if (action === 'card debit') {
      push({ type: 'card', amount: total, deposit: total, currency: totalCur, note: row['Merchant name'] ?? actionRaw });
    } else if (action === 'spending cashback') {
      push({ type: 'cashback', amount: total, deposit: total, currency: totalCur });
    } else if (action === 'currency conversion') {
      const fromCur = (row['Currency (Currency conversion from amount)'] ?? '').trim();
      const toCur = (row['Currency (Currency conversion to amount)'] ?? '').trim();
      if (fromCur) push({ type: 'fx', amount: -num(row['Currency conversion from amount']), currency: fromCur });
      if (toCur) push({ type: 'fx', amount: num(row['Currency conversion to amount']), currency: toCur });
      if (total !== 0) push({ type: 'fee', amount: total, currency: totalCur, note: 'Opłata za wymianę walut' });
    } else if (action.startsWith('dividend')) {
      push({
        type: 'dividend', instrumentKey, amount: total, currency: totalCur,
        withholding: num(row['Withholding tax']), withholdingCurrency: (row['Currency (Withholding tax)'] ?? '').trim() || null,
      });
    } else if (action.includes('interest')) {
      push({ type: 'interest', amount: total, currency: totalCur });
    } else {
      push({ type: 'other', instrumentKey, amount: total, currency: totalCur });
    }
  }
  return { broker: 'T212', fileName, ops, instruments: [...instruments.values()], warnings };
}
