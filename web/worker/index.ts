// Cloudflare Worker for Shopwright.
//  - fetch: serves the built app (dist/) — the same as a plain static-assets Worker.
//  - scheduled: a daily cron (wrangler.jsonc → triggers) pings Supabase so the Free-tier
//    project never counts as inactive and pauses (see supabase/migrations/*_keepalive.sql).

interface Env {
  ASSETS: { fetch(request: Request): Promise<Response> }
  SUPABASE_URL: string
  SUPABASE_PUBLISHABLE_KEY: string
}

interface ExecutionContext {
  waitUntil(promise: Promise<unknown>): void
}

async function keepAlive(env: Env): Promise<void> {
  const res = await fetch(`${env.SUPABASE_URL}/rest/v1/rpc/keepalive`, {
    method: 'POST',
    headers: { apikey: env.SUPABASE_PUBLISHABLE_KEY, 'Content-Type': 'application/json' },
    body: '{}',
  })
  // Throwing marks the cron run as failed in the Cloudflare dashboard (Worker → Logs).
  if (!res.ok) throw new Error(`Supabase keep-alive failed: ${res.status} ${await res.text()}`)
}

export default {
  fetch(request: Request, env: Env): Promise<Response> {
    return env.ASSETS.fetch(request)
  },
  scheduled(_controller: unknown, env: Env, ctx: ExecutionContext): void {
    ctx.waitUntil(keepAlive(env))
  },
}
