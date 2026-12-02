-- Keep-alive: Supabase Free pauses a project after 7 days without activity. The Cloudflare
-- Worker (web/worker/index.ts) calls this once a day on a cron schedule; the API request and
-- the query it runs count as activity. It reads no tables and returns nothing, and runs with
-- the caller's own rights (security invoker), so it exposes nothing. Safe to run more than once.

create or replace function public.keepalive()
returns void
language sql
security invoker
set search_path = ''
as $$ select $$;

revoke all on function public.keepalive() from public;
grant execute on function public.keepalive() to anon, authenticated;
