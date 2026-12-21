import { describe, expect, it } from 'vitest';
import { parseT212, t212Date } from './t212';

const HDR =
  'Action,Time (UTC),ISIN,Ticker,Name,Notes,ID,No. of shares,Price / share,Currency (Price / share),Exchange rate,Total,Currency (Total),Withholding tax,Currency (Withholding tax),Currency conversion from amount,Currency (Currency conversion from amount),Currency conversion to amount,Currency (Currency conversion to amount),Merchant name';
const csv = [
  HDR,
  'Deposit,2024-02-16 14:28:52+00:00,,,,,D1,,,,,500.00,"PLN",,,,,,,',
  'Market buy,2024-02-17 14:30:02+00:00,US1912161007,KO,"Coca-Cola",,B1,2.0000000000,60.00,USD,0.25,480.00,"PLN",,,,,,,',
  'Dividend (Dividend),2024-04-01 17:42:47+00:00,US1912161007,KO,"Coca-Cola",,,2.0,0.485,USD,3.9,3.30,"PLN",0.15,USD,,,,,',
  'Market buy,2024-05-01 07:00:00+00:00,IE00B3XXRP09,VUSA,"Vanguard S&P 500 (Dist)",,B2,1.0,80.0,GBP,0.2,20.00,"PLN",,,,,,,',
  'Card debit,2024-06-01 10:00:00+00:00,,,,,C1,,,,,-15.00,"PLN",,,,,,,Sklep',
  'Spending cashback,2024-06-02 10:00:00+00:00,,,,,C2,,,,,0.50,"PLN",,,,,,,',
  'Currency conversion,2024-07-01 10:00:00+00:00,,,,"300.00 PLN -> 69.94 EUR",X1,,,,,-0.10,"EUR",,,300.00,PLN,69.94,EUR,',
  'Market sell,2024-08-01 14:30:00+00:00,US1912161007,KO,"Coca-Cola",,S1,1.0,70.00,USD,0.25,270.00,"PLN",,,,,,,',
].join('\n');

describe('Trading 212', () => {
  const r = parseT212(csv, 'a.csv');

  it('czyta daty', () => {
    expect(t212Date('2024-02-16 14:28:52+00:00')).toBe('2024-02-16T14:28:52Z');
  });

  it('rozpoznaje operacje i znaki kwot', () => {
    expect(r.warnings).toEqual([]);
    const types = r.ops.map((o) => o.type);
    expect(types).toEqual(['deposit', 'buy', 'dividend', 'buy', 'card', 'cashback', 'fx', 'fx', 'fee', 'sell']);
    const buy = r.ops[1];
    expect(buy.units).toBe(2);
    expect(buy.amount).toBe(-480);
    expect(buy.pricePln).toBe(240);
    const sell = r.ops[9];
    expect(sell.units).toBe(-1);
    expect(sell.amount).toBe(270);
  });

  it('wydatki kartą jak wypłata, cashback jak wpłata', () => {
    const dep = r.ops.reduce((s, o) => s + o.deposit, 0);
    expect(dep).toBeCloseTo(500 - 15 + 0.5, 6);
  });

  it('wymiana walut: dwie nogi i opłata', () => {
    const fx = r.ops.filter((o) => o.type === 'fx' || o.type === 'fee');
    expect(fx.map((o) => [o.amount, o.currency])).toEqual([
      [-300, 'PLN'],
      [69.94, 'EUR'],
      [-0.1, 'EUR'],
    ]);
  });

  it('instrumenty: symbol Yahoo i rodzaj', () => {
    const ko = r.instruments.find((i) => i.key === 'T212:KO')!;
    expect(ko.yahooSymbol).toBe('KO');
    expect(ko.kind).toBe('akcja');
    const vusa = r.instruments.find((i) => i.key === 'T212:VUSA')!;
    expect(vusa.yahooSymbol).toBe('VUSA.L');
    expect(vusa.kind).toBe('etf');
  });

  it('klucze są unikalne i powtarzalne', () => {
    const keys = r.ops.map((o) => o.opKey);
    expect(new Set(keys).size).toBe(keys.length);
    expect(parseT212(csv, 'b.csv').ops.map((o) => o.opKey)).toEqual(keys);
  });

  it('odrzuca inny plik', () => {
    expect(parseT212('a,b\n1,2', 'x.csv').warnings.length).toBe(1);
  });
});
