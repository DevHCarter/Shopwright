import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import { AccountDialog, NewCampaignDialog, SaveFirstDialog } from './components/Dialogs.tsx'
import { SettingsDialog } from './components/SettingsDialog.tsx'
import { TabBar, type TabName } from './components/TabBar.tsx'
import { TopBar } from './components/TopBar.tsx'
import { useCloud } from './cloud/useCloud.ts'
import { ItemListWelcome } from './components/ItemListImport.tsx'
import { loadCatalog, onCatalogChange, type CatalogInfo } from './data/items.ts'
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
import { changedFields, freshShopState, mergeContent, sanitizeState, shopContent, stateFromRecord, type ShopContent } from './state/shop.ts'
import { readLocalPrefs, usePrefs } from './state/usePrefs.ts'
import { useShopController } from './state/useShopController.ts'
import { GalleryTab } from './tabs/GalleryTab.tsx'
import { LogTab } from './tabs/LogTab.tsx'
import { SavesTab } from './tabs/SavesTab.tsx'
import { SellTab } from './tabs/SellTab.tsx'
import { ShopInfoTab } from './tabs/ShopInfoTab.tsx'
import { ShopTab } from './tabs/ShopTab.tsx'
import { ShopkeeperTab } from './tabs/ShopkeeperTab.tsx'
import { WORKING_COPY_VERSION, onUpdateNotice, upgrade } from './storage/versions.ts'

/** Working-shop copy (survives a refresh) — written this long after the last change. */
const WORKING_COPY_DELAY_MS = 300
/** Saved shops autosave to the account this long after the last change. */
const AUTOSAVE_DELAY_MS = 800
const WORKING_COPY_KEY = 'draft'
/** The working copy as stored: the shop state plus its version (storage/versions.ts). */
const workingCopy = (s: unknown) => ({ ...(s as object), v: WORKING_COPY_VERSION })

export default function App() {
  const [tab, setTab] = useState<TabName>('Shop')
  const [db, setDb] = useState<ItemDb | null>(null)
  /** The item list: Shopwright has none of its own; users import one (data/items.ts). */
  const [catalog, setCatalog] = useState<
    { status: 'loading' } | { status: 'missing' } | { status: 'ready'; info: CatalogInfo | null; count: number }
  >({ status: 'loading' })
  const noItemList = catalog.status === 'missing'
  /** False until the working-shop copy has been restored (so it isn't overwritten first). */
  const [booted, setBooted] = useState(false)
  const [accountOpen, setAccountOpen] = useState<{ reason?: string } | null>(null)
  const [newCampaignOpen, setNewCampaignOpen] = useState(false)
  const [saveFirst, setSaveFirst] = useState<{ action: string; then: () => void } | null>(null)
  const [settingsOpen, setSettingsOpen] = useState(false)
  /** A newer build exists: 'available' = optional reload; 'outdated' = reload to keep saving. */
  const [update, setUpdate] = useState<'available' | 'outdated' | null>(null)
  useEffect(() => onUpdateNotice((r) => setUpdate((u) => (u === 'outdated' ? u : r))), [])

  const cloud = useCloud()
  const signedIn = !!cloud.user

  const [prefs, updatePrefs] = usePrefs(cloud.user, cloud.version)
  const ctl = useShopController(db, prefs, { signedIn, campaigns: cloud.campaigns })
  const { state, dispatch, campaign, folderName } = ctl
  const latest = useRef(state)
  latest.current = state

  // ── Startup: item database, preferences, working shop ────────────────────
  useEffect(() => {
    const load = () =>
      void loadCatalog().then((c) => {
        setCatalog(c ? { status: 'ready', info: c.info, count: c.items.length } : { status: 'missing' })
        setDb(c ? createItemDb(c.items) : null)
      })
    load()
    const off = onCatalogChange(load)

    Promise.all([kvGet<unknown>(WORKING_COPY_KEY), readLocalPrefs()])
      .then(([raw, localPrefs]) => {
        if (raw) {
          const s = sanitizeState(upgrade('working', raw).doc)
          dispatch({ type: 'restore', state: s })
          if (s.items.length) ctl.setStatus(`Reopened '${s.name.trim() || 'Unnamed Shop'}' (${s.items.length} items).`)
        } else {
          // Nothing in progress: a fresh shop with the App Settings startup defaults
          dispatch({ type: 'restore', state: freshShopState(localPrefs) })
        }
      })
      .catch(() => {
        // IndexedDB unavailable (e.g. some private-browsing modes): the app still works,
        // it just can't remember anything between visits.
        ctl.setStatus('⚠ Browser storage is unavailable — nothing will be kept between visits.')
      })
      .finally(() => setBooted(true))
    return off
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  // ── Silent working-shop copy (survives a page refresh) ────────────────────
  useEffect(() => {
    if (!booted) return
    const t = setTimeout(() => void kvSet(WORKING_COPY_KEY, workingCopy(state)).catch(() => {}), WORKING_COPY_DELAY_MS)
    return () => clearTimeout(t)
  }, [state, booted])
  useEffect(() => {
    if (!booted) return
    const flush = () => void kvSet(WORKING_COPY_KEY, workingCopy(latest.current)).catch(() => {})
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
  /**
   * The saved shop's contents as last written or loaded: the common base for merging. Only
   * fields that differ from it are written, so a change made elsewhere (another device, or a
   * move/rename in Campaigns & Saves) isn't overwritten by an autosave of other fields.
   */
  const lastWritten = useRef<{ id: string; base: ShopContent } | null>(null)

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
      if (rec.deletedAt) {
        // Moved to the Trash (here or on another device): keep working on it as an unsaved copy.
        dispatch({ type: 'markUnsaved' })
        ctl.setStatus(`'${rec.name || 'This shop'}' was moved to the Trash — it’s still open as an unsaved copy.`)
        return
      }
      const recState = stateFromRecord(rec)
      const theirs = shopContent(recState)
      const lw = lastWritten.current
      const newerInCloud = !cur.savedAt || rec.updatedAt > cur.savedAt
      if (!lw || lw.id !== id) {
        // First look at this shop (startup / just opened). A newer saved version wins;
        // otherwise local edits made before a refresh get written by the autosave below.
        if (newerInCloud) dispatch({ type: 'restore', state: recState })
        lastWritten.current = { id, base: theirs }
      } else if (newerInCloud) {
        // Changed elsewhere: take those fields, keep fields edited here (still to be written).
        const merged = mergeContent(lw.base, shopContent(cur), theirs)
        dispatch({ type: 'restore', state: { ...cur, ...merged, savedAt: rec.updatedAt } })
        lastWritten.current = { id, base: theirs }
      }
    })
    return () => {
      alive = false
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [booted, signedIn, state.savedShopId, cloud.version])

  // Write changes to the saved shop (local cache now, cloud via sync): only the fields
  // edited here, on top of the current record.
  useEffect(() => {
    const id = state.savedShopId
    const lw = lastWritten.current
    if (!signedIn || !id || !lw || lw.id !== id) return
    const mine = shopContent(state)
    if (!changedFields(lw.base, mine).length) return
    const t = setTimeout(async () => {
      const rec = await getRecord('shops', id)
      if (!rec || rec.deletedAt || latest.current.savedShopId !== id || lastWritten.current?.id !== id) return
      // Merge in case the record changed elsewhere and that hasn't reached the open shop yet.
      const merged = mergeContent(lastWritten.current.base, mine, shopContent(stateFromRecord(rec)))
      const updatedAt = laterThan(rec.updatedAt)
      try {
        await putLocal('shops', { ...rec, ...merged, updatedAt })
      } catch (e) {
        // Saved by a newer build (the update banner is showing): keep the edit on screen only.
        ctl.setStatus(`⚠ ${e instanceof Error ? e.message : String(e)}`)
        return
      }
      lastWritten.current = { id, base: merged }
      if (changedFields(mine, merged).length) dispatch({ type: 'restore', state: { ...state, ...merged, savedAt: updatedAt } })
      else dispatch({ type: 'markSaved', shopId: id, savedAt: updatedAt })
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
      lastWritten.current = { id: rec.id, base: shopContent(stateFromRecord(rec)) }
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
        lastWritten.current = { id: rec.id, base: shopContent(stateFromRecord(rec)) }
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
        onSettings={() => setSettingsOpen(true)}
      />
      {update && (
        <div className={`update-banner${update === 'outdated' ? ' update-banner--urgent' : ''}`} role="status">
          <span>
            {update === 'outdated'
              ? 'This tab is running an older version of Shopwright than your saved data. Changes here can’t be saved until you reload.'
              : 'A new version of Shopwright is ready.'}
          </span>
          <button type="button" className="btn btn--sm" onClick={() => window.location.reload()}>
            Reload
          </button>
          {update === 'available' && (
            <button type="button" className="btn btn--secondary btn--sm" onClick={() => setUpdate(null)}>
              Later
            </button>
          )}
        </div>
      )}
      <TabBar active={tab} onSelect={setTab} hidden={prefs.hiddenTabs} />
      {tab === 'Shop' || (prefs.hiddenTabs as string[]).includes(tab) ? (
        <ShopTab
          ctl={ctl}
          db={db}
          noItemList={noItemList}
          prefs={prefs}
          onGenerate={generate}
          onSave={() => void save().catch(() => {})}
          soldLogNote={soldLogNote}
        />
      ) : tab === 'Campaigns & Saves' ? (
        <SavesTab
          cloud={cloud}
          openShopId={state.savedShopId}
          currentCampaignId={campaign?.id ?? null}
          onOpen={openShop}
          onSignIn={() => askSignIn('Sign in to save shops.')}
        />
      ) : noItemList && (tab === 'Sell Item' || tab === 'Item Gallery') ? (
        <div className="welcome-page">
          <ItemListWelcome />
        </div>
      ) : tab === 'Sell Item' ? (
        <SellTab db={db} ctl={ctl} prefs={prefs} signedIn={signedIn} onSignIn={() => askSignIn('Sign in to keep a transaction log.')} />
      ) : tab === 'Item Gallery' ? (
        <GalleryTab db={db} ctl={ctl} />
      ) : tab === 'Shopkeeper' ? (
        <ShopkeeperTab ctl={ctl} prefs={prefs} />
      ) : tab === 'Shop Info' ? (
        <ShopInfoTab state={state} />
      ) : (
        <LogTab cloud={cloud} currentCampaignId={campaign?.id ?? null} onSignIn={() => askSignIn('Sign in to keep a transaction log.')} />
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
      <SettingsDialog
        open={settingsOpen}
        onClose={() => setSettingsOpen(false)}
        prefs={prefs}
        onChange={updatePrefs}
        signedIn={signedIn}
        onSignIn={() => {
          setSettingsOpen(false)
          askSignIn('Sign in to keep your data in your account.')
        }}
        items={db?.all ?? null}
        catalogInfo={catalog.status === 'ready' ? catalog.info : null}
        catalogCount={catalog.status === 'ready' ? catalog.count : null}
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
