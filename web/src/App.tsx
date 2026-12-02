import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { AccountDialog, NewCampaignDialog, SaveFirstDialog } from './components/Dialogs.tsx'
import { TabBar, type TabName } from './components/TabBar.tsx'
import { TopBar } from './components/TopBar.tsx'
import { useCloud } from './cloud/useCloud.ts'
import { loadItems } from './data/items.ts'
import { createItemDb, type ItemDb } from './engine/index.ts'
import {
  createCampaign,
  getRecord,
  kvGet,
  kvSet,
  laterThan,
  patchLocal,
  putLocal,
  type ShopRecord,
} from './storage/db.ts'
import { fingerprint, sanitizeState, shopContent, stateFromRecord } from './state/shop.ts'
import { usePrefs } from './state/usePrefs.ts'
import { useShopController } from './state/useShopController.ts'
import { SavesTab } from './tabs/SavesTab.tsx'
import { ShopTab } from './tabs/ShopTab.tsx'

/** Working-shop copy (survives a refresh) — written this long after the last change. */
const WORKING_COPY_DELAY_MS = 300
/** Saved shops autosave to the account this long after the last change. */
const AUTOSAVE_DELAY_MS = 800
const WORKING_COPY_KEY = 'draft'

export default function App() {
  const [tab, setTab] = useState<TabName>('Shop')
  const [db, setDb] = useState<ItemDb | null>(null)
  const [loadError, setLoadError] = useState<string | null>(null)
  /** False until the working-shop copy has been restored (so it isn't overwritten first). */
  const [booted, setBooted] = useState(false)
  const [accountOpen, setAccountOpen] = useState<{ reason?: string } | null>(null)
  const [newCampaignOpen, setNewCampaignOpen] = useState(false)
  const [saveFirst, setSaveFirst] = useState<{ action: string; then: () => void } | null>(null)

  const cloud = useCloud()
  const signedIn = !!cloud.user

  const [prefs] = usePrefs(cloud.user, cloud.version)
  const ctl = useShopController(db, prefs, { signedIn, campaigns: cloud.campaigns })
  const { state, dispatch, campaign, folderName } = ctl
  const latest = useRef(state)
  latest.current = state

  // ── Startup: item database, preferences, working shop ────────────────────
  useEffect(() => {
    loadItems()
      .then((items) => setDb(createItemDb(items)))
      .catch((err: unknown) => setLoadError(err instanceof Error ? err.message : String(err)))

    kvGet<unknown>(WORKING_COPY_KEY)
      .then((raw) => {
        if (raw) {
          const s = sanitizeState(raw)
          dispatch({ type: 'restore', state: s })
          if (s.items.length) ctl.setStatus(`Reopened '${s.name.trim() || 'Unnamed Shop'}' (${s.items.length} items).`)
        }
      })
      .catch(() => {
        // IndexedDB unavailable (e.g. some private-browsing modes): the app still works,
        // it just can't remember anything between visits.
        ctl.setStatus('⚠ Browser storage is unavailable — nothing will be kept between visits.')
      })
      .finally(() => setBooted(true))
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  // ── Silent working-shop copy (survives a page refresh) ────────────────────
  useEffect(() => {
    if (!booted) return
    const t = setTimeout(() => void kvSet(WORKING_COPY_KEY, state).catch(() => {}), WORKING_COPY_DELAY_MS)
    return () => clearTimeout(t)
  }, [state, booted])
  useEffect(() => {
    if (!booted) return
    const flush = () => void kvSet(WORKING_COPY_KEY, latest.current).catch(() => {})
    window.addEventListener('pagehide', flush)
    return () => window.removeEventListener('pagehide', flush)
  }, [booted])

  // ── Signed out: the open shop can't stay linked to an account ─────────────
  useEffect(() => {
    if (!booted || !cloud.ready || signedIn) return
    if (state.savedShopId) dispatch({ type: 'markUnsaved' })
    if (state.campaignId || state.townId) dispatch({ type: 'setFolder', campaignId: null, townId: null })
  }, [booted, cloud.ready, signedIn, state.savedShopId, state.campaignId, state.townId, dispatch])

  // ── Saved shop: autosave every change, pick up newer cloud versions ──────
  /** Fingerprint of the saved shop as last written / loaded (null = not known yet). */
  const lastWritten = useRef<{ id: string; fp: string } | null>(null)

  // Reconcile the open shop with its record whenever either may have changed.
  useEffect(() => {
    const id = state.savedShopId
    if (!booted || !signedIn || !id) return
    let alive = true
    void getRecord('shops', id).then((rec) => {
      if (!alive || latest.current.savedShopId !== id) return
      const cur = latest.current
      if (!rec) {
        // Not in the account (yet). After a full sync it really is gone: keep it as an unsaved copy.
        if (cloud.sync?.kind === 'idle' && cloud.sync.lastSynced) {
          dispatch({ type: 'markUnsaved' })
          ctl.setStatus('This shop isn’t in your account any more — it’s now an unsaved copy.')
        }
        return
      }
      const recState = stateFromRecord(rec)
      const recFp = fingerprint(recState)
      const lw = lastWritten.current
      const newerInCloud = !cur.savedAt || rec.updatedAt > cur.savedAt
      const firstLook = !lw || lw.id !== id
      // Load the cloud version if it's newer — unless there are local edits not yet written.
      if (newerInCloud && (firstLook || fingerprint(cur) === lw.fp)) {
        dispatch({ type: 'restore', state: recState })
      }
      if (firstLook || newerInCloud) lastWritten.current = { id, fp: recFp }
    })
    return () => {
      alive = false
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [booted, signedIn, state.savedShopId, cloud.version])

  // Write changes to the saved shop (local cache now, cloud via sync).
  useEffect(() => {
    const id = state.savedShopId
    const lw = lastWritten.current
    if (!signedIn || !id || !lw || lw.id !== id) return
    const fp = fingerprint(state)
    if (fp === lw.fp) return
    const t = setTimeout(async () => {
      const rec = await getRecord('shops', id)
      if (!rec || latest.current.savedShopId !== id) return
      const updatedAt = laterThan(rec.updatedAt)
      await putLocal('shops', { ...rec, ...shopContent(state), updatedAt })
      lastWritten.current = { id, fp }
      dispatch({ type: 'markSaved', shopId: id, savedAt: updatedAt })
    }, AUTOSAVE_DELAY_MS)
    return () => clearTimeout(t)
  }, [state, signedIn, dispatch])

  // ── Saving ────────────────────────────────────────────────────────────────
  const askSignIn = useCallback((reason: string) => setAccountOpen({ reason }), [])

  const save = useCallback(async () => {
    if (!signedIn) return askSignIn('Sign in to save this shop.')
    if (!latest.current.items.length) return ctl.setStatus('Generate a shop first.')
    try {
      const rec = await ctl.save()
      lastWritten.current = { id: rec.id, fp: fingerprint(stateFromRecord(rec)) }
      return rec
    } catch (e) {
      ctl.setStatus(`⚠ Save failed: ${e instanceof Error ? e.message : String(e)}`)
      throw e
    }
  }, [signedIn, askSignIn, ctl])

  /** Before replacing an unsaved shop that has items, offer to save it. */
  const guardUnsaved = useCallback((action: string, then: () => void) => {
    const s = latest.current
    if (s.items.length && !s.savedShopId) setSaveFirst({ action, then })
    else then()
  }, [])

  const generate = useCallback(() => guardUnsaved('generating a new one', ctl.generate), [guardUnsaved, ctl.generate])

  const openShop = useCallback(
    (rec: ShopRecord) =>
      guardUnsaved(`opening '${rec.name || 'Unnamed Shop'}'`, () => {
        ctl.openShop(rec)
        lastWritten.current = { id: rec.id, fp: fingerprint(stateFromRecord(rec)) }
        setTab('Shop')
      }),
    [guardUnsaved, ctl],
  )

  // ── Campaign (folder) and its session number ─────────────────────────────
  const changeCampaign = useCallback(
    (id: string | null) => {
      dispatch({ type: 'setFolder', campaignId: id, townId: null })
      const name = cloud.campaigns.find((c) => c.id === id)?.name ?? 'Unsorted'
      ctl.setStatus(latest.current.savedShopId ? `Moved to ${name}.` : `Campaign: ${name}.`)
    },
    [dispatch, cloud.campaigns, ctl],
  )

  const changeSession = useCallback(
    (n: number) => {
      if (campaign) void patchLocal('campaigns', campaign.id, { sessionNumber: n })
    },
    [campaign],
  )

  const soldLogNote = useMemo(() => {
    if (!signedIn) return 'Not recorded: sign in to keep a transaction log.'
    return campaign ? `${campaign.name} · Session ${campaign.sessionNumber} · recorded in the Transaction Log` : 'Recorded in the Transaction Log (no campaign)'
  }, [signedIn, campaign])

  return (
    <div className="app">
      <TopBar
        shopName={state.name}
        onShopNameChange={(name) => dispatch({ type: 'setName', name })}
        onRerollName={ctl.rerollName}
        signedIn={signedIn}
        email={cloud.user?.email ?? ''}
        sync={cloud.sync}
        shopSaved={!!state.savedShopId}
        folderName={folderName}
        campaigns={cloud.campaigns}
        campaignId={state.campaignId}
        onCampaignChange={changeCampaign}
        onNewCampaign={() => setNewCampaignOpen(true)}
        session={campaign?.sessionNumber ?? null}
        onSessionChange={changeSession}
        onAccount={() => setAccountOpen({})}
      />
      <TabBar active={tab} onSelect={setTab} />
      {tab === 'Shop' ? (
        <ShopTab
          ctl={ctl}
          db={db}
          loadError={loadError}
          prefs={prefs}
          onGenerate={generate}
          onSave={() => void save().catch(() => {})}
          soldLogNote={soldLogNote}
        />
      ) : tab === 'Campaigns & Saves' ? (
        <SavesTab cloud={cloud} openShopId={state.savedShopId} onOpen={openShop} onSignIn={() => askSignIn('Sign in to save shops.')} />
      ) : (
        <div className="placeholder">
          <div className="panel px placeholder__box">
            <h2 className="panel__title">{tab}</h2>
            <p className="muted italic">This tab arrives in Phase 5.</p>
          </div>
        </div>
      )}

      <SaveFirstDialog
        action={saveFirst?.action ?? null}
        shopName={state.name.trim() || `${state.settings.shopType} Shop`}
        signedIn={signedIn}
        onClose={() => setSaveFirst(null)}
        onDontSave={() => {
          saveFirst?.then()
          setSaveFirst(null)
        }}
        onSave={() => {
          const next = saveFirst?.then
          setSaveFirst(null)
          if (!signedIn) return askSignIn('Sign in to save this shop.')
          void save()
            .then(() => next?.())
            .catch(() => {})
        }}
      />
      <AccountDialog open={!!accountOpen} reason={accountOpen?.reason} cloud={cloud} onClose={() => setAccountOpen(null)} />
      <NewCampaignDialog
        open={newCampaignOpen}
        onClose={() => setNewCampaignOpen(false)}
        onCreate={async (name) => {
          const c = await createCampaign(name)
          dispatch({ type: 'setFolder', campaignId: c.id, townId: null })
          ctl.setStatus(`Created campaign '${c.name}'.`)
        }}
      />
    </div>
  )
}
