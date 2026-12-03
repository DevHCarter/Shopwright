-- Schema version: lets the app check that the cloud database has every migration it needs
-- before syncing (web/src/storage/versions.ts REQUIRED_SCHEMA_VERSION). Without this, a build
-- deployed before its migration was run would fail with confusing errors mid-sync.
--
-- Rule for future migrations: if the app depends on it, end it with this same
-- `create or replace function` returning the next number, and raise REQUIRED_SCHEMA_VERSION
-- to match. Run the migration BEFORE deploying the code, and keep it additive (new columns
-- nullable or defaulted, nothing renamed or dropped) so tabs still on the old build keep working.
--
--   1 = 20261201000000_init.sql
--   2 = 20261202000000_phase5.sql
--   3 = 20261203000000_keepalive.sql
--   4 = this file
--
-- Safe to run more than once.

create or replace function public.schema_version()
returns integer
language sql
immutable
security invoker
set search_path = ''
as $$ select 4 $$;

revoke all on function public.schema_version() from public;
grant execute on function public.schema_version() to anon, authenticated;
