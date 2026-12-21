import { describe, expect, it } from 'vitest';
import { monthsToTarget } from './goals';

describe('cel', () => {
  it('już osiągnięty', () => expect(monthsToTarget(100, 50, 0, 0.07)).toBe(0));
  it('bez zwrotu: same dopłaty', () => expect(monthsToTarget(1000, 2000, 100, 0)).toBe(10));
  it('ze zwrotem szybciej niż bez', () => {
    const a = monthsToTarget(10000, 50000, 500, 0.07)!;
    expect(a).toBeGreaterThan(50);
    expect(a).toBeLessThan(80);
  });
  it('nieosiągalny', () => expect(monthsToTarget(100, 1e9, 0, 0)).toBeNull());
});
