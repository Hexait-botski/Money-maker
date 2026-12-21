import * as XLSX from 'xlsx';
import { describe, expect, it } from 'vitest';
import { xtbUnits, xtbYahooSymbol } from './symbols';
import { parseXtb } from './xtb';

function workbook(rows: unknown[][]): ArrayBuffer {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([['Account number', '1']]), 'Closed Positions');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(rows, { cellDates: true }), 'Cash Operations');
  return XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
}

const HDR = ['Type', 'Instrument', 'Ticker', 'Category', 'Time', 'Amount', 'ID', 'Comment', 'Product'];

describe('XTB', () => {
  it('liczba jednostek z komentarza', () => {
    expect(xtbUnits('OPEN BUY NVDA.US 0.1354 @ 159.63')).toBe(0.1354);
    expect(xtbUnits('OPEN BUY 3/3.2266 @ 61.98')).toBe(3);
    expect(xtbUnits('CLOSE BUY DNP.PL 5/5.0632 @ 38.560')).toBe(5);
  });

  it('symbole Yahoo', () => {
    expect(xtbYahooSymbol('PZU.PL')).toBe('PZU.WA');
    expect(xtbYahooSymbol('NVDA.US')).toBe('NVDA');
  });

  it('operacje z arkusza Cash Operations', () => {
    const d = (s: string) => new Date(s);
    const buf = workbook([
      ['Account number', '53992189'],
      ['Cash Operations', ''],
      HDR,
      ['Deposit', '', '', '', d('2026-01-26T10:12:07Z'), 200, '10', 'BLIK', 'My Trades'],
      ['IKE deposit', '', '', '', d('2026-01-26T10:13:20Z'), -200, '11', 'Transfer out', 'My Trades'],
      ['IKE deposit', '', '', '', d('2026-01-26T10:13:20Z'), 200, '12', 'Transfer in', 'IKE'],
      ['Stock purchase', 'PZU', 'PZU.PL', 'STOCK', d('2026-03-13T09:43:04Z'), -185.94, '13', 'OPEN BUY 3/3.2266 @ 61.98', 'IKE'],
      ['Dividend', 'PZU', 'PZU.PL', 'STOCK', d('2026-10-08T10:16:05Z'), 15.49, '14', 'PZU.PL PLN 4.8/ SHR', 'IKE'],
      ['Stock sell', 'PZU', 'PZU.PL', 'STOCK', d('2026-11-16T13:53:56Z'), 192.8, '15', 'CLOSE BUY PZU.PL 3/3.2266 @ 64.27', 'IKE'],
      ['Total', 6.25],
    ]);
    const r = parseXtb(buf, 'IKE_1.xlsx');
    expect(r.warnings).toEqual([]);
    expect(r.ops.map((o) => o.type)).toEqual(['deposit', 'transfer', 'transfer', 'buy', 'dividend', 'sell']);
    expect(r.ops.map((o) => o.account)).toEqual(['zwykły', 'zwykły', 'IKE', 'IKE', 'IKE', 'IKE']);
    expect(r.ops.reduce((s, o) => s + o.deposit, 0)).toBe(200);
    expect(r.ops[3].units).toBe(3);
    expect(r.ops[3].instrumentKey).toBe('XTB:PZU.PL');
    expect(r.ops[5].units).toBe(-3);
    expect(r.instruments[0]).toMatchObject({ key: 'XTB:PZU.PL', yahooSymbol: 'PZU.WA', currency: 'PLN', kind: 'akcja' });
    expect(new Set(r.ops.map((o) => o.opKey)).size).toBe(r.ops.length);
  });
});
