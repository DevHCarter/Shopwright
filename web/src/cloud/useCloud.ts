// React side of accounts + sync: who is signed in, how syncing is going, and the
// signed-in user's campaigns / saved shops from the local cache (kept fresh by sync).

import { useCallback, useEffect, useRef, useState } from 'react'
import {
  clearAccountData,
  kvDelete,
  kvGet,
  kvSet,
  listRecords,
  onDataChange,
  type CampaignRecord,
  type ShopRecord,
  type TownRecord,
} from '../storage/db.ts'
import { getCloud, type CloudUser } from './client.ts'
import { SyncEngine, type SyncState } from './sync.ts'

const CACHE_OWNER_KEY = 'cacheOwner'
const POLL_MS = 60_000
const LOCAL_EDIT_DELAY_MS = 1000

export interface CloudApi {
  /** False when Supabase isn't configured for this build. */
  available: boolean
  /** True once we know whether someone is signed in. */
  ready: boolean
  user: CloudUser | null
  sync: SyncState | null
  campaigns: CampaignRecord[]
  towns: TownRecord[]
  shops: ShopRecord[]
  /** Increases whenever the cache changes (local edit or download). */
  version: number
  syncNow(): void
  sendMagicLink(email: string): Promise<void>
  signInWithDiscord(): Promise<void>
  enabledProviders(): Promise<string[]>
  signOut(): Promise<void>
}

export function useCloud(): CloudApi {
  const cloud = getCloud()
  const [user, setUser] = useState<CloudUser | null>(null)
  const [ready, setReady] = useState(!cloud)
  const [sync, setSync] = useState<SyncState | null>(null)
  const [campaigns, setCampaigns] = useState<CampaignRecord[]>([])
  const [towns, setTowns] = useState<TownRecord[]>([])
  const [shops, setShops] = useState<ShopRecord[]>([])
  const [version, setVersion] = useState(0)
  const engineRef = useRef<SyncEngine | null>(null)

  // ── Who is signed in ───────────────────────────────────────────────────────
  useEffect(() => {
    if (!cloud) return
    let alive = true
    cloud.auth.getUser().then((u) => {
      if (!alive) return
      setUser((cur) => (cur?.id === u?.id ? cur : u))
      setReady(true)
    })
    const off = cloud.auth.onChange((u) => setUser((cur) => (cur?.id === u?.id ? cur : u)))
    return () => {
      alive = false
      off()
    }
  }, [cloud])

  // ── Per-user cache + sync engine ───────────────────────────────────────────
  useEffect(() => {
    if (!cloud || !user) return
    let engine: SyncEngine | null = null
    let alive = true
    const cleanups: (() => void)[] = []

    ;(async () => {
      // The cache belongs to one account: a different account starts from an empty cache.
      const owner = await kvGet<string>(CACHE_OWNER_KEY)
      if (owner && owner !== user.id) await clearAccountData()
      await kvSet(CACHE_OWNER_KEY, user.id)
      if (!alive) return

      engine = new SyncEngine(cloud.remote)
      engineRef.current = engine
      cleanups.push(engine.subscribe(setSync))
      cleanups.push(onDataChange((_t, source) => source === 'local' && engine?.schedule(LOCAL_EDIT_DELAY_MS)))
      const onOnline = () => void engine?.syncNow()
      const onVisible = () => document.visibilityState === 'visible' && void engine?.syncNow()
      window.addEventListener('online', onOnline)
      document.addEventListener('visibilitychange', onVisible)
      const poll = setInterval(() => document.visibilityState === 'visible' && void engine?.syncNow(), POLL_MS)
      cleanups.push(() => {
        window.removeEventListener('online', onOnline)
        document.removeEventListener('visibilitychange', onVisible)
        clearInterval(poll)
      })
      setVersion((v) => v + 1)
      void engine.syncNow()
    })()

    return () => {
      alive = false
      for (const c of cleanups) c()
      engine?.stop()
      if (engineRef.current === engine) engineRef.current = null
      setSync(null)
    }
  }, [cloud, user])

  // ── Lists from the cache ───────────────────────────────────────────────────
  useEffect(() => onDataChange(() => setVersion((v) => v + 1)), [])
  useEffect(() => {
    if (!user) {
      setCampaigns([])
      setTowns([])
      setShops([])
      return
    }
    let alive = true
    Promise.all([listRecords('campaigns'), listRecords('shops'), listRecords('towns')])
      .then(([cs, ss, ts]) => {
        if (!alive) return
        setCampaigns(cs.sort((a, b) => a.name.localeCompare(b.name)))
        setTowns(ts.sort((a, b) => a.name.localeCompare(b.name)))
        setShops(ss.sort((a, b) => b.updatedAt.localeCompare(a.updatedAt)))
      })
      .catch(() => {})
    return () => {
      alive = false
    }
  }, [user, version])

  // ── Actions ────────────────────────────────────────────────────────────────
  const syncNow = useCallback(() => void engineRef.current?.syncNow(), [])

  const signOut = useCallback(async () => {
    if (!cloud) return
    // Upload anything still waiting, then forget this account's data on this device.
    try {
      await engineRef.current?.syncNow()
    } catch {
      /* offline: unsent changes are lost on sign-out — the dialog warns about this */
    }
    engineRef.current?.stop()
    await clearAccountData()
    await kvDelete(CACHE_OWNER_KEY)
    await cloud.auth.signOut()
    setUser(null)
  }, [cloud])

  return {
    available: !!cloud,
    ready,
    user,
    sync,
    campaigns,
    towns,
    shops,
    version,
    syncNow,
    sendMagicLink: async (email) => {
      if (!cloud) throw new Error('Accounts aren’t set up for this build.')
      await cloud.auth.sendMagicLink(email)
    },
    signInWithDiscord: async () => {
      if (!cloud) throw new Error('Accounts aren’t set up for this build.')
      await cloud.auth.signInWithProvider('discord')
    },
    enabledProviders: async () => (cloud ? cloud.auth.enabledProviders() : []),
    signOut,
  }
}
