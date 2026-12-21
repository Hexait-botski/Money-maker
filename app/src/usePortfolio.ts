import { useCallback, useEffect, useState } from 'react';
import { loadAll, type ImportRecord } from './data/repo';
import { computePortfolio, requiredSymbols, type Instrument, type Operation, type PortfolioResult } from './portfolio/engine';
import { loadMarket } from './portfolio/prices';
import { computeDividends, type DividendResult } from './portfolio/dividends';
import { BENCHMARKS } from './portfolio/benchmarks';
import type { MarketData } from './portfolio/engine';

export interface PortfolioState {
  loading: boolean;
  pricing: boolean;
  error: string | null;
  ops: Operation[];
  instruments: Instrument[];
  imports: ImportRecord[];
  result: PortfolioResult | null;
  dividends: DividendResult | null;
  market: MarketData | null;
  pricesLoadedAt: Date | null;
  reload: () => Promise<void>;
}

/** Ładuje operacje z bazy, kursy z Yahoo (przez /api) i liczy portfel. */
export function usePortfolio(enabled: boolean): PortfolioState {
  const [loading, setLoading] = useState(false);
  const [pricing, setPricing] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [ops, setOps] = useState<Operation[]>([]);
  const [instruments, setInstruments] = useState<Instrument[]>([]);
  const [imports, setImports] = useState<ImportRecord[]>([]);
  const [result, setResult] = useState<PortfolioResult | null>(null);
  const [dividends, setDividends] = useState<DividendResult | null>(null);
  const [market, setMarket] = useState<MarketData | null>(null);
  const [pricesLoadedAt, setPricesLoadedAt] = useState<Date | null>(null);

  const reload = useCallback(async () => {
    setLoading(true);
    setError(null);
    try {
      const data = await loadAll();
      setOps(data.ops);
      setInstruments(data.instruments);
      setImports(data.imports);
      if (!data.ops.length) {
        setResult(null);
        return;
      }
      // Najpierw wynik bez kursów (szybko), potem z kursami.
      const empty = { history: new Map(), fx: new Map(), quotes: new Map() };
      setResult(computePortfolio(data.ops, data.instruments, empty));
      setLoading(false);
      setPricing(true);
      const { symbols, from } = requiredSymbols(data.ops, data.instruments);
      const currencies = [...new Set(data.ops.map((o) => o.currency))];
      const market = await loadMarket([...symbols, ...BENCHMARKS.map((b) => b.symbol.toUpperCase())], from ?? new Date().toISOString().slice(0, 10), currencies);
      const res = computePortfolio(data.ops, data.instruments, market);
      setResult(res);
      setMarket(market);
      setDividends(computeDividends(data.ops, data.instruments, market, res));
      setPricesLoadedAt(new Date());
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e));
    } finally {
      setLoading(false);
      setPricing(false);
    }
  }, []);

  useEffect(() => {
    if (enabled) void reload();
  }, [enabled, reload]);

  return { loading, pricing, error, ops, instruments, imports, result, dividends, market, pricesLoadedAt, reload };
}
