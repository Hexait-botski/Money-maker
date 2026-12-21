-- Money Money - struktura bazy (Supabase / Postgres).
-- Wklej całość w Supabase: SQL Editor -> New query -> Run.
-- Każdy wiersz należy do zalogowanego użytkownika; reguły RLS pozwalają widzieć i zmieniać tylko własne dane.

create table if not exists public.instruments (
  user_id      uuid not null default auth.uid() references auth.users (id) on delete cascade,
  key          text not null,                -- np. T212:AAPL, XTB:PZU.PL
  name         text not null,
  yahoo_symbol text not null default '',
  currency     text not null default '',
  kind         text not null default 'akcja' check (kind in ('akcja', 'etf')),
  sector       text,
  country      text,
  updated_at   timestamptz not null default now(),
  primary key (user_id, key)
);

create table if not exists public.imports (
  id          bigint generated always as identity primary key,
  user_id     uuid not null default auth.uid() references auth.users (id) on delete cascade,
  file_name   text not null,
  broker      text not null,
  imported_at timestamptz not null default now(),
  rows_total  integer not null default 0,
  rows_new    integer not null default 0,
  date_from   date,
  date_to     date
);

create table if not exists public.operations (
  user_id              uuid not null default auth.uid() references auth.users (id) on delete cascade,
  op_key               text not null,         -- unikalny klucz z eksportu (chroni przed duplikatami)
  broker               text not null,         -- T212 / XTB
  account              text not null,         -- zwykły / IKE / IKZE
  date                 timestamptz not null,
  type                 text not null,         -- buy, sell, deposit, withdrawal, dividend, ...
  instrument_key       text,
  units                double precision not null default 0,
  amount               double precision not null,  -- przepływ gotówki ze znakiem, w walucie `currency`
  currency             text not null,
  deposit              double precision not null default 0,  -- wpływ na wpłaty netto, w walucie `currency`
  withholding          double precision not null default 0,
  withholding_currency text,
  price_pln            double precision,
  note                 text,
  import_id            bigint references public.imports (id) on delete set null,
  created_at           timestamptz not null default now(),
  primary key (user_id, op_key)
);
create index if not exists operations_user_date on public.operations (user_id, date);

alter table public.instruments enable row level security;
alter table public.imports enable row level security;
alter table public.operations enable row level security;

drop policy if exists "own instruments" on public.instruments;
create policy "own instruments" on public.instruments
  for all using (user_id = auth.uid()) with check (user_id = auth.uid());
drop policy if exists "own imports" on public.imports;
create policy "own imports" on public.imports
  for all using (user_id = auth.uid()) with check (user_id = auth.uid());
drop policy if exists "own operations" on public.operations;
create policy "own operations" on public.operations
  for all using (user_id = auth.uid()) with check (user_id = auth.uid());

-- Dostęp do tabel przez API dla zalogowanych (reguły RLS powyżej i tak ograniczają do własnych wierszy).
-- Potrzebne, gdy w projekcie nie zaznaczono "Grant API access to new tables automatically".
grant usage on schema public to authenticated;
grant select, insert, update, delete on public.instruments, public.imports, public.operations to authenticated;
grant usage, select on all sequences in schema public to authenticated;
