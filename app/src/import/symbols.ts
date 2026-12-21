import type { InstrumentKind } from './types';

/** Symbol Yahoo dla tickera Trading 212 (po walucie notowań) - tak jak w Excelu. */
export function t212YahooSymbol(ticker: string, priceCurrency: string): string {
  const cur = priceCurrency.toUpperCase();
  if (cur === 'GBX' || cur === 'GBP') return `${ticker}.L`;
  if (cur === 'EUR') return `${ticker}.DE`;
  if (cur === 'PLN') return `${ticker}.WA`;
  return ticker.replace(/\./g, '-');
}

/** Symbol Yahoo dla tickera XTB, np. PZU.PL -> PZU.WA, NVDA.US -> NVDA. */
export function xtbYahooSymbol(xtbTicker: string): string {
  const parts = xtbTicker.toUpperCase().split('.');
  if (parts.length < 2) return xtbTicker.toUpperCase();
  const [base, market] = parts;
  switch (market) {
    case 'PL':
      return `${base}.WA`;
    case 'US':
      return base.replace(/_/g, '-');
    case 'UK':
      return `${base}.L`;
    case 'DE':
      return `${base}.DE`;
    default:
      return `${base}.${market}`;
  }
}

export function xtbCurrency(xtbTicker: string): string {
  const market = xtbTicker.toUpperCase().split('.')[1] ?? '';
  return { PL: 'PLN', US: 'USD', UK: 'GBP', DE: 'EUR', FR: 'EUR', NL: 'EUR' }[market] ?? '';
}

/** ETF czy akcja: fundusze z Irlandii / Luksemburga albo nazwa wskazująca na ETF. */
export function guessKind(isin: string, name: string): InstrumentKind {
  const n = name.toUpperCase();
  if (/^(IE|LU)/.test(isin.toUpperCase())) return 'etf';
  if (/\bETF\b|UCITS|\(ACC\)|\(DIST\)/.test(n)) return 'etf';
  return 'akcja';
}

/** "OPEN BUY NVDA.US 0.1354 @ 159.63", "OPEN BUY 3/3.2266 @ 61.98" -> liczba jednostek. */
export function xtbUnits(comment: string): number {
  const m = /(OPEN|CLOSE)\s+(BUY|SELL)\s+(?:[A-Z0-9._-]+\s+)?([0-9]+(?:\.[0-9]+)?)(?:\/[0-9.]+)?\s*@/i.exec(comment);
  return m ? Number(m[3]) : 0;
}
