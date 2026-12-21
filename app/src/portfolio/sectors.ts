// Sektor i kraj instrumentu: wpisane ręcznie w zakładce Instrumenty albo zgadywane po symbolu Yahoo
// (ta sama lista co w arkuszu Excela "Szczegóły").
import type { Instrument } from './engine';

export const SECTORS = [
  'Technologia',
  'Usługi komunikacyjne',
  'Dobra cykliczne',
  'Dobra podstawowe',
  'Finanse',
  'Zdrowie',
  'Przemysł',
  'Energia',
  'Surowce',
  'Użyteczność publiczna',
  'Nieruchomości',
  'ETF szeroki rynek',
  'ETF sektorowy',
  'ETF obligacji',
  'Inne',
];

export const COUNTRIES = ['USA', 'Polska', 'Wielka Brytania', 'Niemcy', 'Francja', 'Holandia', 'Szwajcaria', 'Chiny', 'Japonia', 'Świat', 'Europa', 'Rynki wschodzące'];

const KNOWN: Record<string, [string, string]> = {
  AAPL: ['Technologia', 'USA'], MSFT: ['Technologia', 'USA'], NVDA: ['Technologia', 'USA'], CSCO: ['Technologia', 'USA'],
  MU: ['Technologia', 'USA'], AVGO: ['Technologia', 'USA'], AMD: ['Technologia', 'USA'], INTC: ['Technologia', 'USA'],
  ORCL: ['Technologia', 'USA'], IBM: ['Technologia', 'USA'], TXN: ['Technologia', 'USA'], ASML: ['Technologia', 'Holandia'],
  GOOGL: ['Usługi komunikacyjne', 'USA'], GOOG: ['Usługi komunikacyjne', 'USA'], META: ['Usługi komunikacyjne', 'USA'],
  NFLX: ['Usługi komunikacyjne', 'USA'], VZ: ['Usługi komunikacyjne', 'USA'], T: ['Usługi komunikacyjne', 'USA'],
  AMZN: ['Dobra cykliczne', 'USA'], TSLA: ['Dobra cykliczne', 'USA'], MCD: ['Dobra cykliczne', 'USA'], SBUX: ['Dobra cykliczne', 'USA'],
  HD: ['Dobra cykliczne', 'USA'], NKE: ['Dobra cykliczne', 'USA'], LOW: ['Dobra cykliczne', 'USA'],
  V: ['Finanse', 'USA'], MA: ['Finanse', 'USA'], BAC: ['Finanse', 'USA'], JPM: ['Finanse', 'USA'], 'BRK-B': ['Finanse', 'USA'],
  KO: ['Dobra podstawowe', 'USA'], PEP: ['Dobra podstawowe', 'USA'], MO: ['Dobra podstawowe', 'USA'], PM: ['Dobra podstawowe', 'USA'],
  WMT: ['Dobra podstawowe', 'USA'], PG: ['Dobra podstawowe', 'USA'], COST: ['Dobra podstawowe', 'USA'],
  JNJ: ['Zdrowie', 'USA'], ABBV: ['Zdrowie', 'USA'], PFE: ['Zdrowie', 'USA'], MRK: ['Zdrowie', 'USA'], LLY: ['Zdrowie', 'USA'], UNH: ['Zdrowie', 'USA'],
  XOM: ['Energia', 'USA'], CVX: ['Energia', 'USA'],
  VICI: ['Nieruchomości', 'USA'], O: ['Nieruchomości', 'USA'],
  RIO: ['Surowce', 'Wielka Brytania'], 'RIO.L': ['Surowce', 'Wielka Brytania'], 'NG.L': ['Użyteczność publiczna', 'Wielka Brytania'],
  'AIR.PA': ['Przemysł', 'Francja'], 'AIR.DE': ['Przemysł', 'Francja'],
  OTGLY: ['Usługi komunikacyjne', 'Polska'],
  'PZU.WA': ['Finanse', 'Polska'], 'PEO.WA': ['Finanse', 'Polska'], 'PKO.WA': ['Finanse', 'Polska'], 'XTB.WA': ['Finanse', 'Polska'],
  'SPL.WA': ['Finanse', 'Polska'], 'MBK.WA': ['Finanse', 'Polska'], 'PKN.WA': ['Energia', 'Polska'], 'PGE.WA': ['Użyteczność publiczna', 'Polska'],
  'KGH.WA': ['Surowce', 'Polska'], 'DNP.WA': ['Dobra podstawowe', 'Polska'], 'CDR.WA': ['Usługi komunikacyjne', 'Polska'],
  'LPP.WA': ['Dobra cykliczne', 'Polska'], 'ALE.WA': ['Dobra cykliczne', 'Polska'], 'KTY.WA': ['Surowce', 'Polska'],
  'VWCE.DE': ['ETF szeroki rynek', 'Świat'], 'VWRL.L': ['ETF szeroki rynek', 'Świat'], 'IWDA.AS': ['ETF szeroki rynek', 'Świat'],
  'VUSA.L': ['ETF szeroki rynek', 'USA'], 'SXR8.DE': ['ETF szeroki rynek', 'USA'], 'CSPX.L': ['ETF szeroki rynek', 'USA'],
  'IUKP.L': ['ETF sektorowy', 'Wielka Brytania'], 'CBUK.DE': ['ETF sektorowy', 'Chiny'], 'STHS.L': ['ETF obligacji', 'USA'],
};

const SUFFIX_COUNTRY: Record<string, string> = { WA: 'Polska', L: 'Wielka Brytania', DE: 'Niemcy', F: 'Niemcy', PA: 'Francja', AS: 'Holandia', SW: 'Szwajcaria', MI: 'Włochy', MC: 'Hiszpania' };

/** Zgadywany sektor i kraj (puste = nie wiadomo). */
export function guessSectorCountry(symbol: string, kind: Instrument['kind']): { sector: string; country: string } {
  const sym = symbol.toUpperCase();
  const k = KNOWN[sym];
  if (k) return { sector: k[0], country: k[1] };
  const dot = sym.lastIndexOf('.');
  const suffix = dot > 0 ? sym.slice(dot + 1) : '';
  const etf = kind === 'etf';
  return {
    sector: etf ? 'ETF szeroki rynek' : '',
    // ETF notowany w Londynie czy na Xetrze może mieć dowolny rynek - kraj tylko dla akcji.
    country: suffix ? (etf && suffix !== 'WA' ? '' : (SUFFIX_COUNTRY[suffix] ?? '')) : 'USA',
  };
}

/** Sektor i kraj do podziału portfela: wpisane ręcznie mają pierwszeństwo. */
export function sectorCountry(inst: Pick<Instrument, 'yahooSymbol' | 'kind' | 'sector' | 'country'>): { sector: string; country: string } {
  const g = guessSectorCountry(inst.yahooSymbol, inst.kind);
  return { sector: inst.sector || g.sector || 'Nieprzypisane', country: inst.country || g.country || 'Nieprzypisane' };
}
