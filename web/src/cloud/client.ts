// Connection to Supabase (accounts + cloud database), or a stand-in.
//
// The URL and publishable key come from web/.env.local (VITE_SUPABASE_URL,
// VITE_SUPABASE_PUBLISHABLE_KEY). The publishable key is meant to be public: what a user
// can see or change is enforced by Row Level Security in the database, not by the key.
//
// Dev-only fake cloud: in `npm run dev`, setting localStorage "shopwright:fakeCloud" = "1"
// swaps Supabase for an in-browser fake with an instant pretend sign-in. Used by the
// browser tests; never active in production builds.

import { createClient, type SupabaseClient } from '@supabase/supabase-js'
import { FakeRemote, SupabaseRemote, type Remote } from './remote.ts'

export interface CloudUser {
  id: string
  email: string
}

export interface AuthApi {
  /** Current user (from the session stored in this browser), or null. */
  getUser(): Promise<CloudUser | null>
  onChange(fn: (user: CloudUser | null) => void): () => void
  /** Email a one-click sign-in link. */
  sendMagicLink(email: string): Promise<void>
  /** Sign in with an OAuth provider (redirects away and back). */
  signInWithProvider(provider: 'discord'): Promise<void>
  signOut(): Promise<void>
  /** OAuth providers switched on in the Supabase dashboard. */
  enabledProviders(): Promise<string[]>
}

export interface Cloud {
  auth: AuthApi
  remote: Remote
  isFake: boolean
}

const url = import.meta.env.VITE_SUPABASE_URL as string | undefined
const key = import.meta.env.VITE_SUPABASE_PUBLISHABLE_KEY as string | undefined

function fakeCloudOn(): boolean {
  try {
    return import.meta.env.DEV && localStorage.getItem('shopwright:fakeCloud') === '1'
  } catch {
    return false
  }
}

let cloud: Cloud | null | undefined

/** null when Supabase isn't configured (the app then works signed-out only). */
export function getCloud(): Cloud | null {
  if (cloud !== undefined) return cloud
  if (fakeCloudOn()) return (cloud = makeFakeCloud())
  if (!url || !key) return (cloud = null)
  const client = createClient(url, key, {
    auth: { flowType: 'pkce', persistSession: true, autoRefreshToken: true, detectSessionInUrl: true },
  })
  return (cloud = { auth: supabaseAuth(client), remote: new SupabaseRemote(client), isFake: false })
}

function toUser(u: { id: string; email?: string } | null | undefined): CloudUser | null {
  return u ? { id: u.id, email: u.email ?? '' } : null
}

function supabaseAuth(client: SupabaseClient): AuthApi {
  return {
    async getUser() {
      const { data } = await client.auth.getSession()
      return toUser(data.session?.user)
    },
    onChange(fn) {
      const { data } = client.auth.onAuthStateChange((_event, session) => fn(toUser(session?.user)))
      return () => data.subscription.unsubscribe()
    },
    async sendMagicLink(email) {
      const { error } = await client.auth.signInWithOtp({
        email,
        options: { emailRedirectTo: window.location.origin + window.location.pathname },
      })
      if (error) throw new Error(error.message)
    },
    async signInWithProvider(provider) {
      const { error } = await client.auth.signInWithOAuth({
        provider,
        options: { redirectTo: window.location.origin + window.location.pathname },
      })
      if (error) throw new Error(error.message)
    },
    async signOut() {
      // 'local' = sign out this browser only, and works even when offline
      await client.auth.signOut({ scope: 'local' })
    },
    async enabledProviders() {
      try {
        const res = await fetch(`${url}/auth/v1/settings`, { headers: { apikey: key! } })
        const json = (await res.json()) as { external?: Record<string, boolean> }
        return Object.entries(json.external ?? {})
          .filter(([name, on]) => on && name !== 'email' && name !== 'phone')
          .map(([name]) => name)
      } catch {
        return []
      }
    },
  }
}

function makeFakeCloud(): Cloud {
  const USER_KEY = 'shopwright:fakeCloud:user'
  const listeners = new Set<(u: CloudUser | null) => void>()
  const read = (): CloudUser | null => {
    const raw = localStorage.getItem(USER_KEY)
    return raw ? (JSON.parse(raw) as CloudUser) : null
  }
  const write = (u: CloudUser | null) => {
    if (u) localStorage.setItem(USER_KEY, JSON.stringify(u))
    else localStorage.removeItem(USER_KEY)
    for (const fn of listeners) fn(u)
  }
  const remote = new FakeRemote('shopwright:fakeCloud:db')
  // Tests can flip this to simulate losing the connection.
  ;(window as unknown as { __fakeRemote: FakeRemote }).__fakeRemote = remote
  return {
    isFake: true,
    remote,
    auth: {
      getUser: async () => read(),
      onChange(fn) {
        listeners.add(fn)
        return () => listeners.delete(fn)
      },
      async sendMagicLink(email) {
        // Pretend the link was clicked straight away.
        setTimeout(() => write({ id: '00000000-0000-4000-8000-00000000fa4e', email }), 50)
      },
      async signInWithProvider() {
        write({ id: '00000000-0000-4000-8000-00000000fa4e', email: 'discord-user@example.com' })
      },
      signOut: async () => write(null),
      enabledProviders: async () => ['discord'],
    },
  }
}
