-- Shopwright cloud schema (Phase 4).
-- Run once in the Supabase dashboard: SQL Editor → New query → paste this file → Run.
--
-- Mirrors shop.py's SQLite schema (campaigns → towns → shops, transactions, preferences)
-- with what local-first sync needs:
--   id          UUID made by the browser, so records can be created offline.
--   updated_at  set by the browser on every change; the newer one wins when two devices
--               edit the same record ("last write wins").
--   deleted_at  soft delete: non-null = in the Trash (restorable).
--   synced_at   set by the server on every write; the app asks "what changed since X?"
--               with it, so it doesn't depend on device clocks being right.
-- Row Level Security makes every row visible only to the user who owns it.

-- ── Shared trigger ──────────────────────────────────────────────────────────
create or replace function public.sw_before_write()
returns trigger
language plpgsql
set search_path = ''
as $$
begin
  if tg_op = 'UPDATE' then
    -- An older edit arriving late (e.g. from a device that was offline) must not
    -- overwrite a newer one: skip the update and keep the row as it is.
    if new.updated_at < old.updated_at then
      return null;
    end if;
    new.user_id := old.user_id;
    new.created_at := old.created_at;
  end if;
  new.synced_at := clock_timestamp();
  return new;
end;
$$;

-- ── Tables ──────────────────────────────────────────────────────────────────
create table public.campaigns (
  id             uuid primary key,
  user_id        uuid not null default auth.uid() references auth.users (id) on delete cascade,
  name           text not null check (char_length(name) between 1 and 200),
  session_number integer not null default 1 check (session_number >= 0),
  created_at     timestamptz not null default now(),
  updated_at     timestamptz not null default now(),
  deleted_at     timestamptz,
  synced_at      timestamptz not null default clock_timestamp()
);

create table public.towns (
  id          uuid primary key,
  user_id     uuid not null default auth.uid() references auth.users (id) on delete cascade,
  campaign_id uuid references public.campaigns (id) on delete set null,
  name        text not null check (char_length(name) between 1 and 200),
  city_size   text not null default '',
  created_at  timestamptz not null default now(),
  updated_at  timestamptz not null default now(),
  deleted_at  timestamptz,
  synced_at   timestamptz not null default clock_timestamp()
);

create table public.shops (
  id          uuid primary key,
  user_id     uuid not null default auth.uid() references auth.users (id) on delete cascade,
  -- Optional folders: both null = "Unsorted".
  campaign_id uuid references public.campaigns (id) on delete set null,
  town_id     uuid references public.towns (id) on delete set null,
  name        text not null default '',
  -- settings, priceMod, items, notes, shopkeeper (the app's ShopState content)
  data        jsonb not null default '{}'::jsonb,
  created_at  timestamptz not null default now(),
  updated_at  timestamptz not null default now(),
  deleted_at  timestamptz,
  synced_at   timestamptz not null default clock_timestamp()
);

create table public.transactions (
  id             uuid primary key,
  user_id        uuid not null default auth.uid() references auth.users (id) on delete cascade,
  campaign_id    uuid references public.campaigns (id) on delete set null,
  shop_id        uuid references public.shops (id) on delete set null,
  shop_name      text not null default '',
  item_name      text not null,
  rarity         text not null default '',
  quantity       integer not null default 1,
  price          text not null default '',
  session_number integer,
  action         text not null check (action in ('sold', 'bought')),
  created_at     timestamptz not null default now(),
  updated_at     timestamptz not null default now(),
  deleted_at     timestamptz,
  synced_at      timestamptz not null default clock_timestamp()
);

-- One row per user: account-wide app settings (theme, defaults, visibility toggles, …).
create table public.settings (
  id         uuid primary key,
  user_id    uuid not null default auth.uid() references auth.users (id) on delete cascade,
  data       jsonb not null default '{}'::jsonb,
  created_at timestamptz not null default now(),
  updated_at timestamptz not null default now(),
  deleted_at timestamptz,
  synced_at  timestamptz not null default clock_timestamp(),
  constraint settings_one_per_user check (id = user_id)
);

-- ── Triggers, indexes, Row Level Security ───────────────────────────────────
do $$
declare
  t text;
begin
  foreach t in array array['campaigns', 'towns', 'shops', 'transactions', 'settings'] loop
    execute format('create trigger sw_before_write before insert or update on public.%I
                    for each row execute function public.sw_before_write()', t);
    execute format('create index %I on public.%I (user_id, synced_at)', t || '_user_synced', t);
    execute format('alter table public.%I enable row level security', t);
    execute format('create policy "owner can read" on public.%I for select to authenticated
                    using (user_id = (select auth.uid()))', t);
    execute format('create policy "owner can insert" on public.%I for insert to authenticated
                    with check (user_id = (select auth.uid()))', t);
    execute format('create policy "owner can update" on public.%I for update to authenticated
                    using (user_id = (select auth.uid())) with check (user_id = (select auth.uid()))', t);
    execute format('create policy "owner can delete" on public.%I for delete to authenticated
                    using (user_id = (select auth.uid()))', t);
    execute format('revoke all on public.%I from anon', t);
    execute format('grant select, insert, update, delete on public.%I to authenticated', t);
  end loop;
end;
$$;

create index shops_campaign on public.shops (campaign_id);
create index transactions_campaign on public.transactions (campaign_id);
