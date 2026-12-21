import { describe, expect, it } from 'vitest';
import { buildManualOp, validateManual, type ManualForm } from './manual';
import { computePortfolio, type MarketData } from './engine';

const form = (f: Partial<ManualForm>): ManualForm => ({
  type: 'buy', date: '2026-12-01', broker: 'XTB', account: 'IKE', instrumentKey: 'MANUAL:KO', units: 0, amount: 0, currency: 'PLN', note: '', ...f,
});

describe('ręczne operacje', () => {
  it('znaki jak przy imporcie i przeliczenie portfela', () => {
    const ops = [
      buildManualOp(form({ type: 'deposit', amount: 1000, instrumentKey: null }), 'a'),
      buildManualOp(form({ type: 'buy', units: 2, amount: 500, date: '2026-12-02' }), 'b'),
      buildManualOp(form({ type: 'sell', units: 0.5, amount: 150, date: '2026-12-03' }), 'c'),
      buildManualOp(form({ type: 'dividend', amount: 3, date: '2026-12-04' }), 'd'),
      buildManualOp(form({ type: 'withdrawal', amount: 100, instrumentKey: null, date: '2026-12-05' }), 'e'),
    ];
    expect(ops[0]).toMatchObject({ opKey: 'MANUAL|a', amount: 1000, deposit: 1000, instrumentKey: null, date: '2026-12-01T12:00:00Z' });
    expect(ops[1]).toMatchObject({ units: 2, amount: -500, pricePln: 250 });
    expect(ops[2]).toMatchObject({ units: -0.5, amount: 150 });
    expect(ops[4]).toMatchObject({ amount: -100, deposit: -100 });
    const market: MarketData = { history: new Map(), fx: new Map(), quotes: new Map() };
    const r = computePortfolio(ops, [{ key: 'MANUAL:KO', name: 'Coca-Cola', yahooSymbol: 'KO', currency: '', kind: 'akcja' }], market, '2026-12-06');
    expect(r.deposits).toBeCloseTo(900);
    expect(r.cashPln).toBeCloseTo(1000 - 500 + 150 + 3 - 100);
    expect(r.positions[0].units).toBeCloseTo(1.5);
    expect(r.positions[0].costPln).toBeCloseTo(375);
    expect(r.dividendsTotal).toBeCloseTo(3);
  });

  it('walidacja', () => {
    expect(validateManual(form({ units: 1, amount: 10 }))).toBeNull();
    expect(validateManual(form({ units: 0, amount: 10 }))).toMatch(/jednostek/);
    expect(validateManual(form({ instrumentKey: null, units: 1, amount: 10 }))).toMatch(/instrument/);
    expect(validateManual(form({ type: 'deposit', instrumentKey: null, amount: 0 }))).toMatch(/kwotę/);
  });
});
