import { supabase } from '../lib/supabase';
import type { InstrumentKind, ParseResult } from '../import/types';
import type { Instrument, Operation } from '../portfolio/engine';
import { MANUAL_PREFIX, type ManualOperation } from '../portfolio/manual';

interface OpRow {
  op_key: string;
  broker: string;
  account: string;
  date: string;
  type: string;
  instrument_key: string | null;
  units: number;
  amount: number;
  currency: string;
  deposit: number;
  withholding: number;
  withholding_currency: string | null;
  price_pln: number | null;
  note: string | null;
  import_id?: number | null;
}

interface InstRow {
  key: string;
  name: string;
  yahoo_symbol: string;
  currency: string;
  kind: InstrumentKind;
  sector?: string | null;
  country?: string | null;
}

export interface ImportRecord {
  id: number;
  file_name: string;
  broker: string;
  imported_at: string;
  rows_total: number;
  rows_new: number;
  date_from: string | null;
  date_to: string | null;
}

function db() {
  if (!supabase) throw new Error('Brak połączenia z bazą (ustaw klucze Supabase).');
  return supabase;
}

const toOp = (r: OpRow): Operation => ({
  opKey: r.op_key,
  broker: r.broker,
  account: r.account,
  date: new Date(r.date).toISOString().replace(/\.\d{3}Z$/, 'Z'),
  type: r.type as Operation['type'],
  instrumentKey: r.instrument_key,
  units: Number(r.units),
  amount: Number(r.amount),
  currency: r.currency,
  deposit: Number(r.deposit),
  pricePln: r.price_pln == null ? null : Number(r.price_pln),
  withholding: Number(r.withholding ?? 0),
  withholdingCurrency: r.withholding_currency,
  note: r.note,
});

const toInst = (r: InstRow): Instrument => ({
  key: r.key,
  name: r.name,
  yahooSymbol: r.yahoo_symbol,
  currency: r.currency,
  kind: r.kind,
  sector: r.sector ?? null,
  country: r.country ?? null,
});

export async function loadAll(): Promise<{ ops: Operation[]; instruments: Instrument[]; imports: ImportRecord[] }> {
  const s = db();
  const ops: Operation[] = [];
  const page = 1000;
  for (let from = 0; ; from += page) {
    const { data, error } = await s
      .from('operations')
      .select('op_key,broker,account,date,type,instrument_key,units,amount,currency,deposit,withholding,withholding_currency,price_pln,note')
      .order('date', { ascending: true })
      .order('op_key', { ascending: true })
      .range(from, from + page - 1);
    if (error) throw error;
    ops.push(...(data as OpRow[]).map(toOp));
    if (!data || data.length < page) break;
  }
  const inst = await s.from('instruments').select('key,name,yahoo_symbol,currency,kind,sector,country').order('name');
  if (inst.error) throw inst.error;
  const imp = await s.from('imports').select('*').order('imported_at', { ascending: false }).limit(50);
  if (imp.error) throw imp.error;
  return { ops, instruments: (inst.data as InstRow[]).map(toInst), imports: imp.data as ImportRecord[] };
}

export interface SaveSummary {
  fileName: string;
  broker: string;
  total: number;
  added: number;
}

/** Zapisuje wyniki importu: nowe instrumenty (wpisane wcześniej zostają) i nowe operacje (powtórzone są pomijane). */
export async function saveImports(results: ParseResult[]): Promise<SaveSummary[]> {
  const s = db();
  const out: SaveSummary[] = [];
  const instRows: InstRow[] = [];
  const seen = new Set<string>();
  for (const r of results)
    for (const i of r.instruments)
      if (!seen.has(i.key)) {
        seen.add(i.key);
        instRows.push({ key: i.key, name: i.name, yahoo_symbol: i.yahooSymbol, currency: i.currency, kind: i.kind });
      }
  if (instRows.length) {
    const { error } = await s.from('instruments').upsert(instRows, { onConflict: 'user_id,key', ignoreDuplicates: true });
    if (error) throw error;
  }

  for (const r of results) {
    const dates = r.ops.map((o) => o.date.slice(0, 10)).sort();
    const imp = await s
      .from('imports')
      .insert({ file_name: r.fileName, broker: r.broker, rows_total: r.ops.length, rows_new: 0, date_from: dates[0] ?? null, date_to: dates[dates.length - 1] ?? null })
      .select('id')
      .single();
    if (imp.error) throw imp.error;
    const importId = (imp.data as { id: number }).id;
    let added = 0;
    for (let i = 0; i < r.ops.length; i += 500) {
      const rows: OpRow[] = r.ops.slice(i, i + 500).map((o) => ({
        op_key: o.opKey,
        broker: o.broker,
        account: o.account,
        date: o.date,
        type: o.type,
        instrument_key: o.instrumentKey,
        units: o.units,
        amount: o.amount,
        currency: o.currency,
        deposit: o.deposit,
        withholding: o.withholding,
        withholding_currency: o.withholdingCurrency,
        price_pln: o.pricePln,
        note: o.note,
        import_id: importId,
      }));
      const { data, error } = await s.from('operations').upsert(rows, { onConflict: 'user_id,op_key', ignoreDuplicates: true }).select('op_key');
      if (error) throw error;
      added += data?.length ?? 0;
    }
    await s.from('imports').update({ rows_new: added }).eq('id', importId);
    out.push({ fileName: r.fileName, broker: r.broker, total: r.ops.length, added });
  }
  return out;
}

export async function updateInstrument(key: string, patch: Partial<Pick<Instrument, 'name' | 'yahooSymbol' | 'kind' | 'sector' | 'country'>>): Promise<void> {
  const row: Record<string, unknown> = { updated_at: new Date().toISOString() };
  if (patch.name !== undefined) row.name = patch.name;
  if (patch.yahooSymbol !== undefined) row.yahoo_symbol = patch.yahooSymbol.trim().toUpperCase();
  if (patch.kind !== undefined) row.kind = patch.kind;
  if (patch.sector !== undefined) row.sector = patch.sector?.trim() || null;
  if (patch.country !== undefined) row.country = patch.country?.trim() || null;
  const { error } = await db().from('instruments').update(row).eq('key', key);
  if (error) throw error;
}

/** Ręcznie dodana operacja; z nowym instrumentem, jeśli go jeszcze nie było. */
export async function addManualOperation(op: ManualOperation, newInstrument?: Instrument): Promise<void> {
  const s = db();
  if (newInstrument) {
    const row: InstRow = {
      key: newInstrument.key,
      name: newInstrument.name,
      yahoo_symbol: newInstrument.yahooSymbol.trim().toUpperCase(),
      currency: newInstrument.currency,
      kind: newInstrument.kind,
    };
    const { error } = await s.from('instruments').upsert(row, { onConflict: 'user_id,key', ignoreDuplicates: true });
    if (error) throw error;
  }
  const row: OpRow = {
    op_key: op.opKey,
    broker: op.broker,
    account: op.account,
    date: op.date,
    type: op.type,
    instrument_key: op.instrumentKey,
    units: op.units,
    amount: op.amount,
    currency: op.currency,
    deposit: op.deposit,
    withholding: 0,
    withholding_currency: null,
    price_pln: op.pricePln,
    note: op.note || null,
    import_id: null,
  };
  const { error } = await s.from('operations').insert(row);
  if (error) throw error;
}

/** Usuwa operację dodaną ręcznie (importowanych nie rusza). */
export async function deleteManualOperation(opKey: string): Promise<void> {
  if (!opKey.startsWith(MANUAL_PREFIX)) throw new Error('Można usuwać tylko operacje dodane ręcznie.');
  const { error } = await db().from('operations').delete().eq('op_key', opKey);
  if (error) throw error;
}
