import { describe, expect, it } from 'vitest';
import { computeStockMetrics, type MonthlyData } from './stockcheck';

/** 11 lat miesięcznych notowań: cena rośnie 1% miesięcznie, dywidenda kwartalna rośnie co roku o 5%. */
function sample(): MonthlyData {
  const points: [string, number, number][] = [];
  const dividends: [string, number][] = [];
  let px = 100;
  for (let y = 2016; y <= 2026; y++) {
    for (let m = 1; m <= 12; m++) {
      const d = `${y}-${String(m).padStart(2, '0')}-01`;
      points.push([d, px, px]);
      px *= 1.01;
      if (m % 3 === 0 && d <= '2026-12-01') dividends.push([`${y}-${String(m).padStart(2, '0')}-15`, 0.5 * Math.pow(1.05, y - 2016)]);
    }
  }
  return { symbol: 'TEST', currency: 'PLN', name: 'Test', type: 'akcja', exchange: 'X', price: points.at(-1)![1], hi52: null, lo52: null, points, dividends };
}

describe('computeStockMetrics', () => {
  it('liczy historię dywidend i testy', () => {
    const m = computeStockMetrics(sample(), null, null, null, '2026-12-21');
    expect(m.payYears).toBe(10);
    expect(m.upYears).toBe(9);
    expect(m.cuts).toBe(0);
    expect(m.g5).toBeCloseTo(0.05, 3);
    expect(m.nTtm).toBe(4);
    expect(m.freq).toBe('co kwartał');
    expect(m.mdd).toBe(0);
    // 1% miesięcznie = ok. 12,7% rocznie; w PLN to samo co w walucie.
    expect(m.returns[2].cur).toBeCloseTo(Math.pow(1.01, 12) - 1, 2);
    expect(m.returns[2].pln).toBe(m.returns[2].cur);
    expect(m.divChecks.map((c) => c.pass)).toEqual([false, true, true, true, true, false]);
  });

  it('obniżka dywidendy i duży spadek kursu', () => {
    const s = sample();
    s.dividends = s.dividends.map(([d, a]) => [d, d.startsWith('2023') ? a / 2 : a]);
    s.points = s.points.map(([d, p, a], i) => (i >= 50 && i < 70 ? [d, p * 0.5, a * 0.5] : [d, p, a]));
    const m = computeStockMetrics(s, null, null, null, '2026-12-21');
    expect(m.cuts).toBe(1);
    expect(m.upYears).toBe(2);
    expect(m.mdd).toBeLessThan(-0.4);
    expect(m.recMonths).toBe(20);
  });
});
