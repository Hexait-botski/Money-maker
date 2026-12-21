export type Broker = 'T212' | 'XTB';
export type Account = 'zwykły' | 'IKE' | 'IKZE';
export type OpType =
  | 'buy'
  | 'sell'
  | 'deposit'
  | 'withdrawal'
  | 'dividend'
  | 'dividend_tax'
  | 'interest'
  | 'tax'
  | 'fee'
  | 'fx'
  | 'card'
  | 'cashback'
  | 'transfer'
  | 'other';

export type InstrumentKind = 'akcja' | 'etf';

export interface ParsedInstrument {
  /** Klucz instrumentu u brokera, np. "T212:AAPL", "XTB:PZU.PL". */
  key: string;
  name: string;
  yahooSymbol: string;
  /** Waluta notowań u brokera (np. USD, GBX, PLN). */
  currency: string;
  kind: InstrumentKind;
}

export interface ParsedOp {
  /** Unikalny klucz operacji - chroni przed duplikatami przy ponownym imporcie. */
  opKey: string;
  broker: Broker;
  account: Account;
  /** Data i godzina (ISO, UTC). */
  date: string;
  type: OpType;
  instrumentKey: string | null;
  /** Zmiana liczby jednostek: kupno +, sprzedaż -. */
  units: number;
  /** Przepływ gotówki ze znakiem, w walucie `currency`. */
  amount: number;
  currency: string;
  /** Wpływ na wpłaty netto (wpłata +, wypłata -), w walucie `currency`. */
  deposit: number;
  /** Podatek u źródła (dywidendy), jeśli broker go podaje. */
  withholding: number;
  withholdingCurrency: string | null;
  /** Cena jednostki w PLN z transakcji (zapas do wyceny, gdy brak notowań). */
  pricePln: number | null;
  note: string;
}

export interface ParseResult {
  broker: Broker;
  fileName: string;
  ops: ParsedOp[];
  instruments: ParsedInstrument[];
  warnings: string[];
}
