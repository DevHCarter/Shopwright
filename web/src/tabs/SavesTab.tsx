// Campaigns & Saves: the signed-in user's saved shops in optional folders (campaign → town,
// or Unsorted). Open, move, rename, and the Trash (restore / delete forever).

import { useEffect, useMemo, useRef, useState } from 'react'
import { ConfirmDialog, PromptDialog } from '../components/Dialogs.tsx'
import type { CloudApi } from '../cloud/useCloud.ts'
import {
  ACTION_LABELS,
  createCampaign,
  createTown,
  listTrash,
  moveToTrash,
  patchLocal,
  purge,
  restoreFromTrash,
  type CampaignRecord,
  type ShopRecord,
  type TownRecord,
  type TransactionRecord,
  type TrashEntry,
} from '../storage/db.ts'

type Folder = { kind: 'unsorted' } | { kind: 'campaign'; id: string } | { kind: 'town'; id: string } | { kind: 'trash' }
type Prompt = Parameters<typeof PromptDialog>[0]['prompt']

interface SavesTabProps {
  cloud: CloudApi
  openShopId: string | null
  /** The open shop's campaign: the tab starts on that folder. */
  currentCampaignId: string | null
  onOpen: (shop: ShopRecord) => void
  onSignIn: () => void
}

export function SavesTab({ cloud, openShopId, currentCampaignId, onOpen, onSignIn }: SavesTabProps) {
  const [folder, setFolder] = useState<Folder>(currentCampaignId ? { kind: 'campaign', id: currentCampaignId } : { kind: 'unsorted' })
  const [prompt, setPrompt] = useState<Prompt>(null)
  const [confirm, setConfirm] = useState<{ title: string; message: string; label: string; run: () => Promise<void> } | null>(null)
  const [trash, setTrash] = useState<TrashEntry[]>([])
  const { campaigns, towns, shops } = cloud

  useEffect(() => {
    if (!cloud.user) return
    let alive = true
    void listTrash().then((t) => alive && setTrash(t))
    return () => {
      alive = false
    }
  }, [cloud.user, cloud.version])

  // A folder that disappeared (trashed here or on another device) → back to Unsorted.
  // Only once it has been seen in the list: a just-created folder may not be listed yet.
  const seen = useRef(new Set<string>())
  for (const r of [...campaigns, ...towns]) seen.current.add(r.id)
  useEffect(() => {
    if (folder.kind !== 'campaign' && folder.kind !== 'town') return
    const list: { id: string }[] = folder.kind === 'campaign' ? campaigns : towns
    if (seen.current.has(folder.id) && !list.some((r) => r.id === folder.id)) setFolder({ kind: 'unsorted' })
  }, [folder, campaigns, towns])

  const campaignIds = useMemo(() => new Set(campaigns.map((c) => c.id)), [campaigns])
  const isUnsorted = (s: ShopRecord) => !s.campaignId || !campaignIds.has(s.campaignId)
  const townsOf = (cid: string) => towns.filter((t) => t.campaignId === cid)
  const townName = useMemo(() => new Map(towns.map((t) => [t.id, t.name])), [towns])

  if (!cloud.user) {
    return (
      <div className="page">
        <div className="panel px page__panel">
          <h2 className="panel__title">Campaigns &amp; Saves</h2>
          <p className="muted italic">Sign in to save shops. Saved shops, campaigns and towns are listed here.</p>
          {cloud.available && (
            <button className="btn btn--sm" onClick={onSignIn}>
              Sign in
            </button>
          )}
        </div>
      </div>
    )
  }

  const listed: ShopRecord[] =
    folder.kind === 'unsorted'
      ? shops.filter(isUnsorted)
      : folder.kind === 'campaign'
        ? shops.filter((s) => s.campaignId === folder.id)
        : folder.kind === 'town'
          ? shops.filter((s) => s.townId === folder.id)
          : []

  const campaign = folder.kind === 'campaign' ? campaigns.find((c) => c.id === folder.id) : undefined
  const town = folder.kind === 'town' ? towns.find((t) => t.id === folder.id) : undefined
  const townCampaign = town ? campaigns.find((c) => c.id === town.campaignId) : undefined

  const newCampaign = () =>
    setPrompt({
      title: 'New Campaign',
      label: 'Campaign name',
      confirm: '✔ Create',
      onSubmit: async (name) => setFolder({ kind: 'campaign', id: (await createCampaign(name)).id }),
    })
  const newTown = (c: CampaignRecord) =>
    setPrompt({
      title: `New Town in ${c.name}`,
      label: 'Town name',
      confirm: '✔ Create',
      onSubmit: async (name) => setFolder({ kind: 'town', id: (await createTown(c.id, name)).id }),
    })
  const rename = (table: 'campaigns' | 'towns' | 'shops', rec: { id: string; name: string }, what: string) =>
    setPrompt({
      title: `Rename ${what}`,
      label: `${what} name`,
      initial: rec.name,
      confirm: '✔ Rename',
      onSubmit: async (name) => void (await patchLocal(table, rec.id, { name })),
    })
  const trashFolder = (table: 'campaigns' | 'towns', rec: { id: string; name: string }, n: number) =>
    setConfirm({
      title: 'Move to Trash',
      message: `Move “${rec.name}”${n ? ` and its ${n} shop${n === 1 ? '' : 's'}` : ''} to the Trash? You can restore ${n ? 'them' : 'it'} from the Trash.`,
      label: '✖ Move to Trash',
      run: () => moveToTrash(table, rec.id),
    })

  /** Move a shop into a folder value from the Move select ("" = Unsorted, "c:<id>", "t:<id>"). */
  const moveShop = (s: ShopRecord, v: string) => {
    if (v.startsWith('t:')) {
      const t = towns.find((x) => x.id === v.slice(2))
      if (t) void patchLocal('shops', s.id, { campaignId: t.campaignId, townId: t.id })
    } else if (v.startsWith('c:')) void patchLocal('shops', s.id, { campaignId: v.slice(2), townId: null })
    else void patchLocal('shops', s.id, { campaignId: null, townId: null })
  }
  const folderValue = (s: ShopRecord) => (s.townId && townName.has(s.townId) ? 't:' + s.townId : s.campaignId && campaignIds.has(s.campaignId) ? 'c:' + s.campaignId : '')

  const navBtn = (f: Folder, label: string, count: number, extraClass = '') => {
    const active = f.kind === folder.kind && ('id' in f ? 'id' in folder && folder.id === f.id : true)
    return (
      <button className={'folder-nav__item ' + extraClass + (active ? ' folder-nav__item--active' : '')} aria-current={active} onClick={() => setFolder(f)}>
        <span>{label}</span>
        <span className="muted small">{count}</span>
      </button>
    )
  }

  return (
    <div className="saves">
      <nav className="panel px folder-nav" aria-label="Folders">
        <h2 className="panel__title">Campaigns &amp; Saves</h2>
        {campaigns.map((c) => (
          <div key={c.id}>
            {navBtn({ kind: 'campaign', id: c.id }, c.name, shops.filter((s) => s.campaignId === c.id).length)}
            {townsOf(c.id).map((t) => (
              <div key={t.id}>{navBtn({ kind: 'town', id: t.id }, '› ' + t.name, shops.filter((s) => s.townId === t.id).length, 'folder-nav__item--town')}</div>
            ))}
          </div>
        ))}
        {navBtn({ kind: 'unsorted' }, 'Unsorted', shops.filter(isUnsorted).length)}
        <button className="btn btn--secondary btn--sm folder-nav__new" onClick={newCampaign}>
          ＋ New campaign
        </button>
        <div className="folder-nav__trash">{navBtn({ kind: 'trash' }, '🗑 Trash', trash.length)}</div>
      </nav>

      <main className="panel px saves__main">
        {folder.kind === 'trash' ? (
          <TrashView
            entries={trash}
            onRestore={(e) => void restoreFromTrash(e.table, e.record.id)}
            onPurge={(e) =>
              setConfirm({
                title: 'Delete Forever',
                message: `Delete “${entryName(e)}” forever? This can’t be undone.`,
                label: '✖ Delete forever',
                run: () => purge(e.table, e.record.id),
              })
            }
            onEmpty={() =>
              setConfirm({
                title: 'Empty Trash',
                message: `Delete all ${trash.length} items in the Trash forever? This can’t be undone.`,
                label: '✖ Empty Trash',
                run: async () => {
                  for (const e of trash) await purge(e.table, e.record.id)
                },
              })
            }
          />
        ) : (
          <>
            <div className="saves__header">
              <h2 className="saves__title">
                {campaign?.name ?? (town ? `${townCampaign?.name ?? ''} › ${town.name}` : 'Unsorted')}
              </h2>
              {campaign && (
                <>
                  <label className="saves__session">
                    Session #
                    <input
                      className="field topbar__session"
                      inputMode="numeric"
                      value={campaign.sessionNumber}
                      onChange={(e) => void patchLocal('campaigns', campaign.id, { sessionNumber: Math.min(99999, parseInt(e.target.value.replace(/\D/g, '') || '0', 10)) })}
                    />
                  </label>
                  <button className="btn btn--secondary btn--sm" onClick={() => newTown(campaign)}>
                    ＋ New town
                  </button>
                  <button className="btn btn--secondary btn--sm" onClick={() => rename('campaigns', campaign, 'Campaign')}>
                    Rename
                  </button>
                  <button className="btn btn--danger btn--sm" onClick={() => trashFolder('campaigns', campaign, listed.length)}>
                    ✖ Trash
                  </button>
                </>
              )}
              {town && (
                <>
                  <button className="btn btn--secondary btn--sm" onClick={() => rename('towns', town, 'Town')}>
                    Rename
                  </button>
                  <button className="btn btn--danger btn--sm" onClick={() => trashFolder('towns', town, listed.length)}>
                    ✖ Trash
                  </button>
                </>
              )}
            </div>
            {folder.kind === 'unsorted' && <p className="muted italic small">New saves land here. Move them into a campaign any time.</p>}
            {listed.length === 0 ? (
              <p className="muted italic">No shops here yet. Generate a shop and press Save to keep it.</p>
            ) : (
              <ul className="saves__list" aria-label="Shops">
                {listed.map((s) => (
                  <li key={s.id} className={'saves__row' + (s.id === openShopId ? ' saves__row--open' : '')}>
                    <div className="saves__info">
                      <span className="saves__name bold">{s.name || 'Unnamed Shop'}</span>
                      <span className="muted small">
                        {[s.settings?.shopType, `${s.items.length} items`, s.townId && townName.get(s.townId), `updated ${new Date(s.updatedAt).toLocaleString()}`]
                          .filter(Boolean)
                          .join(' · ')}
                      </span>
                    </div>
                    <select className="field saves__move" aria-label={`Move ${s.name}`} value={folderValue(s)} onChange={(e) => moveShop(s, e.target.value)}>
                      <option value="">Unsorted</option>
                      {campaigns.map((c) => [
                        <option key={c.id} value={'c:' + c.id}>
                          {c.name}
                        </option>,
                        ...townsOf(c.id).map((t) => (
                          <option key={t.id} value={'t:' + t.id}>
                            {c.name} › {t.name}
                          </option>
                        )),
                      ])}
                    </select>
                    <button className="btn btn--secondary btn--sm" onClick={() => rename('shops', s, 'Shop')}>
                      Rename
                    </button>
                    <button
                      className="btn btn--danger btn--sm"
                      aria-label={`Move ${s.name} to Trash`}
                      onClick={() => void moveToTrash('shops', s.id)}
                    >
                      ✖
                    </button>
                    {s.id === openShopId ? (
                      <span className="accent small italic saves__open-label">Open now</span>
                    ) : (
                      <button className="btn btn--sm" onClick={() => onOpen(s)}>
                        Open
                      </button>
                    )}
                  </li>
                ))}
              </ul>
            )}
          </>
        )}
      </main>

      <PromptDialog prompt={prompt} onClose={() => setPrompt(null)} />
      <ConfirmDialog
        open={!!confirm}
        title={confirm?.title ?? ''}
        message={confirm?.message ?? ''}
        confirmLabel={confirm?.label ?? 'OK'}
        danger
        onConfirm={() => void confirm?.run()}
        onClose={() => setConfirm(null)}
      />
    </div>
  )
}

const KIND: Record<TrashEntry['table'], string> = { campaigns: 'Campaign', towns: 'Town', shops: 'Shop', transactions: 'Log entry' }

function entryName(e: TrashEntry): string {
  if (e.table === 'transactions') {
    const t = e.record as TransactionRecord
    return `${ACTION_LABELS[t.action]} ${t.quantity}× ${t.itemName}${t.shopName ? ` (${t.shopName})` : ''}`
  }
  return (e.record as CampaignRecord | TownRecord | ShopRecord).name || 'Unnamed'
}

function TrashView(props: { entries: TrashEntry[]; onRestore: (e: TrashEntry) => void; onPurge: (e: TrashEntry) => void; onEmpty: () => void }) {
  return (
    <>
      <div className="saves__header">
        <h2 className="saves__title">Trash</h2>
        <button className="btn btn--danger btn--sm" disabled={!props.entries.length} onClick={props.onEmpty}>
          ✖ Empty Trash
        </button>
      </div>
      <p className="muted italic small">Deleted shops, campaigns, towns and log entries stay here until you restore them or delete them forever.</p>
      {props.entries.length === 0 ? (
        <p className="muted italic">The Trash is empty.</p>
      ) : (
        <ul className="saves__list" aria-label="Trash">
          {props.entries.map((e) => (
            <li key={e.table + e.record.id} className="saves__row saves__row--trash">
              <div className="saves__info">
                <span className="saves__name bold">{entryName(e)}</span>
                <span className="muted small">
                  {KIND[e.table]} · deleted {new Date(e.record.deletedAt ?? '').toLocaleString()}
                </span>
              </div>
              <button className="btn btn--sm" onClick={() => props.onRestore(e)}>
                ↺ Restore
              </button>
              <button className="btn btn--danger btn--sm" onClick={() => props.onPurge(e)}>
                Delete forever
              </button>
            </li>
          ))}
        </ul>
      )}
    </>
  )
}
