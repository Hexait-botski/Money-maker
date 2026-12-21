import { describe, expect, it } from 'vitest';
import { computePortfolio, type Instrument, type MarketData, type Operation } from './engine';

const op = (o: Partial<Operation> & Pick<Operation, 'date' | 'type' | 'amount'>): Operation => ({
  opKey: Math.random().toString(36),
  broker: 'T212',
  account: 'zwykły',
  instrumentKey: null,
  units: 0,
  currency: 'PLN',
  deposit: 0,
  pricePln: null,
  ...o,
});

const instruments: Instrument[] = [{ key: 'T212:KO', name: 'Coca-Cola', yahooSymbol: 'KO', currency: 'USD', kind: 'akcja' }];

describe('silnik portfela', () => {
  const ops: Operation[] = [
    op({ date: '2024-01-01T10:00:00Z', type: 'deposit', amount: 1000, deposit: 1000 }),
    op({ date: '2024-01-02T10:00:00Z', type: 'buy', instrumentKey: 'T212:KO', units: 10, amount: -800 }),
    op({ date: '2024-01-04T10:00:00Z', type: 'deposit', amount: 500, deposit: 500 }),
    op({ date: '2024-01-04T11:00:00Z', type: 'sell', instrumentKey: 'T212:KO', units: -5, amount: 450 }),
    op({ date: '2024-01-04T12:00:00Z', type: 'dividend', instrumentKey: 'T212:KO', amount: 4 }),
  ];
  const market: MarketData = {
    history: new Map([
      ['KO', { currency: 'USD', points: [['2024-01-02', 20], ['2024-01-03', 22], ['2024-01-04', 22.5], ['2024-01-05', 25]] }],
    ]),
    fx: new Map([['USD', { currency: 'PLN', points: [['2024-01-01', 4]] }]]),
    quotes: new Map(),
  };
  const r = computePortfolio(ops, instruments, market, '2024-01-05');

  it('jednostki, gotówka, wpłaty', () => {
    expect(r.positions).toHaveLength(1);
    expect(r.positions[0].units).toBe(5);
    expect(r.cashPln).toBeCloseTo(1000 - 800 + 500 + 450 + 4, 6);
    expect(r.deposits).toBe(1500);
  });

  it('wycena i średni koszt', () => {
    const p = r.positions[0];
    expect(p.valuePln).toBeCloseTo(5 * 25 * 4, 6);
    expect(p.costPln).toBeCloseTo(400, 6); // połowa z 800 po sprzedaży połowy
    expect(p.dividendsPln).toBe(4);
    expect(r.value).toBeCloseTo(500 + 1154, 6);
  });

  it('stopa zwrotu bez wpływu wpłat (TWR)', () => {
    const h = r.history;
    expect(h.map((x) => x.date)).toEqual(['2024-01-01', '2024-01-02', '2024-01-03', '2024-01-04', '2024-01-05']);
    // dzień 2: 200 gotówki + 10*20*4 = 1000 (bez zmiany), dzień 3: 200 + 880 = 1080
    expect(h[1].value).toBeCloseTo(1000, 6);
    expect(h[2].value).toBeCloseTo(1080, 6);
    expect(h[2].twr).toBeCloseTo(0.08, 6);
    // dzień 4: wpłata 500 nie zmienia zwrotu; wartość 1154 + 5*22.5*4 = 1604
    expect(h[3].value).toBeCloseTo(1604, 6);
    expect(h[3].twr).toBeCloseTo(1.08 * (1604 / (1080 + 500)) - 1, 6);
  });

  it('brak notowań -> cena z ostatniej transakcji', () => {
    const r2 = computePortfolio(ops, instruments, { history: new Map(), fx: new Map(), quotes: new Map() }, '2024-01-05');
    expect(r2.positions[0].priceSource).toBe('ostatnia transakcja');
    expect(r2.positions[0].valuePln).toBeCloseTo(5 * 90, 6);
    expect(r2.missingPrices).toEqual(['KO']);
  });
});
