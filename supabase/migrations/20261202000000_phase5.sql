-- Shopwright Phase 5: run after 20261201000000_init.sql (SQL Editor → New query → Run).

-- Transaction actions as in desktop Shopwright (its log editor offered all five).
--   sold         the shop sold an item to the players
--   player_sold  a player sold an item to the shop (Sell Item tab)
--   bought / refunded / other   manual log entries
alter table public.transactions drop constraint if exists transactions_action_check;
alter table public.transactions
  add constraint transactions_action_check
  check (action in ('sold', 'bought', 'player_sold', 'refunded', 'other'));

-- "Delete forever" from the Trash. Rows are kept as tombstones (contents wiped) so the
-- deletion reaches the user's other devices through normal sync.
alter table public.campaigns    add column if not exists purged_at timestamptz;
alter table public.towns        add column if not exists purged_at timestamptz;
alter table public.shops        add column if not exists purged_at timestamptz;
alter table public.transactions add column if not exists purged_at timestamptz;
alter table public.settings     add column if not exists purged_at timestamptz;
