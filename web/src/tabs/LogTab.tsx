// Transaction Log (shop.py `_build_log_tab`), now per campaign: filter by campaign, session
// and shop; sort by any column; edit or trash entries (right-click or the row buttons);
// export what's shown as CSV.

import { useEffect, useMemo, useState } from 'react'
import { ContextMenu } from '../components/ContextMenu.tsx'
import { ConfirmDialog } from '../components/Dialogs.tsx'
import { Modal } from '../components/Modal.tsx'
import type { CloudApi } from '../cloud/useCloud.ts'
import { downloadFile, toCsv, todayStamp } from '../data/download.ts'
import { parseGivenCost, rarityClass } from '../engine/index.ts'
import {
  ACTION_LABELS,
  TRANSACTION_ACTIONS,
  listTransactions,
  moveToTrash,
  patchLocal,
  type TransactionAction,
  type TransactionRecord,
} from '../storage/db.ts'

const ALL = '__all__'
const NONE = '__none__'
type Col = 'date' | 'shop' | 'item' | 'rarity' | 'qty' | 'price' | 'session' | 'action'
const COLS: [Col, string][] = [
  ['date', 'Date'],
  ['shop', 'Shop'],
  ['item', 'Item'],
  ['rarity', 'Rarity'],
  ['qty', 'Qty'],
  ['price', 'Price'],
  ['session', 'Session'],
  ['action', 'Action'],
]

interface LogTabProps {
  cloud: CloudApi
  /** The open shop's campaign: the log starts filtered to it. */
  currentCampaignId: string | null
  onSignIn: () => void
}

export function LogTab({ cloud, currentCampaignId, onSignIn }: LogTabProps) {
  const [all, setAll] = useState<TransactionRecord[]>([])
  const [campaign, setCampaign] = useState<string>(currentCampaignId ?? ALL)
  const [session, setSession] = useState(ALL)
  const [shop, setShop] = useState(ALL)
  const [sort, setSort] = useState<{ col: Col; asc: boolean }>({ col: 'date', asc: false })
  const [menu, setMenu] = useState<{ id: string; x: number; y: number } | null>(null)
  const [editing, setEditing] = useState<TransactionRecord | null>(null)
  const [confirmTrashAll, setConfirmTrashAll] = useState(false)

  useEffect(() => {
    if (!cloud.user) return
    let alive = true
    void listTransactions().then((t) => alive && setAll(t))
    return () => {
      alive = false
    }
  }, [cloud.user, cloud.version])

  const campName = useMemo(() => new Map(cloud.campaigns.map((c) => [c.id, c.name])), [cloud.campaigns])
  const inCampaign = useMemo(
    () => all.filter((t) => campaign === ALL || (campaign === NONE ? !t.campaignId || !campName.has(t.campaignId) : t.campaignId === campaign)),
    [all, campaign, campName],
  )
  const sessions = useMemo(() => [...new Set(inCampaign.map((t) => t.sessionNumber).filter((n): n is number => n != null))].sort((a, b) => a - b), [inCampaign])
  const shops = useMemo(() => [...new Set(inCampaign.map((t) => t.shopName).filter(Boolean))].sort(), [inCampaign])

  const shown = useMemo(() => {
    const rows = inCampaign.filter((t) => (session === ALL || String(t.sessionNumber ?? '') === session) && (shop === ALL || t.shopName === shop))
    const key = (t: TransactionRecord): string | number => {
      switch (sort.col) {
        case 'date':
          return t.createdAt
        case 'shop':
          return t.shopName.toLowerCase()
        case 'item':
          return t.itemName.toLowerCase()
        case 'rarity':
          return t.rarity.toLowerCase()
        case 'qty':
          return t.quantity
        case 'price':
          return parseGivenCost(t.price) ?? 0
        case 'session':
          return t.sessionNumber ?? -1
        case 'action':
          return t.action
      }
    }
    return [...rows].sort((a, b) => {
      const x = key(a)
      const y = key(b)
      return (x < y ? -1 : x > y ? 1 : 0) * (sort.asc ? 1 : -1)
    })
  }, [inCampaign, session, shop, sort])

  if (!cloud.user) {
    return (
      <div className="page">
        <div className="panel px page__panel">
          <h2 className="panel__title">Transaction Log</h2>
          <p className="muted italic">The transaction log belongs to your account. Sign in to record sales and see them here.</p>
          {cloud.available && (
            <button className="btn btn--sm" onClick={onSignIn}>
              Sign in
            </button>
          )}
        </div>
      </div>
    )
  }

  const exportCsv = () => {
    const rows = shown.map((t) => [
      new Date(t.createdAt).toLocaleString(),
      t.campaignId ? (campName.get(t.campaignId) ?? '') : '',
      t.sessionNumber ?? '',
      t.shopName,
      t.itemName,
      t.rarity,
      t.quantity,
      t.price,
      ACTION_LABELS[t.action],
    ])
    const name = campaign !== ALL && campaign !== NONE ? campName.get(campaign) : campaign === NONE ? 'no-campaign' : 'all'
    downloadFile(
      `shopwright-log-${(name ?? 'log').replace(/[^\w-]+/g, '_')}-${todayStamp()}.csv`,
      toCsv([['Date', 'Campaign', 'Session', 'Shop', 'Item', 'Rarity', 'Qty', 'Price', 'Action'], ...rows]),
      'text/csv;charset=utf-8',
    )
  }

  const menuRow = menu ? all.find((t) => t.id === menu.id) : undefined

  return (
    <div className="log">
      <div className="log__bar">
        <h2 className="panel__title log__title">Transaction Log</h2>
        <label className="log__filter">
          Campaign
          <select
            className="field"
            value={campaign}
            onChange={(e) => {
              setCampaign(e.target.value)
              setSession(ALL)
              setShop(ALL)
            }}
          >
            <option value={ALL}>(All)</option>
            {cloud.campaigns.map((c) => (
              <option key={c.id} value={c.id}>
                {c.name}
              </option>
            ))}
            <option value={NONE}>(No campaign)</option>
          </select>
        </label>
        <label className="log__filter">
          Session
          <select className="field" value={session} onChange={(e) => setSession(e.target.value)}>
            <option value={ALL}>(All)</option>
            {sessions.map((n) => (
              <option key={n} value={String(n)}>
                Session {n}
              </option>
            ))}
          </select>
        </label>
        <label className="log__filter">
          Shop
          <select className="field" value={shop} onChange={(e) => setShop(e.target.value)}>
            <option value={ALL}>(All)</option>
            {shops.map((s) => (
              <option key={s} value={s}>
                {s}
              </option>
            ))}
          </select>
        </label>
        <div className="topbar__spacer" />
        <span className="muted small">
          {shown.length} entr{shown.length === 1 ? 'y' : 'ies'}
        </span>
        <button className="btn btn--sm" onClick={exportCsv} disabled={!shown.length}>
          Export CSV
        </button>
        <button className="btn btn--danger btn--sm" onClick={() => setConfirmTrashAll(true)} disabled={!shown.length}>
          ✖ Clear shown
        </button>
      </div>

      <div className="table-wrap px log__table">
        <table className="item-table">
          <thead>
            <tr>
              {COLS.map(([col, label]) => (
                <th
                  key={col}
                  className={col === 'shop' || col === 'item' ? '' : 'c'}
                  aria-sort={sort.col === col ? (sort.asc ? 'ascending' : 'descending') : 'none'}
                  onClick={() => setSort((s) => (s.col === col ? { col, asc: !s.asc } : { col, asc: col !== 'date' }))}
                >
                  {label}
                  {sort.col === col ? (sort.asc ? ' ▴' : ' ▾') : ''}
                </th>
              ))}
              <th className="c" aria-label="Actions" />
            </tr>
          </thead>
          <tbody>
            {shown.map((t) => (
              <tr
                key={t.id}
                className="row"
                onContextMenu={(e) => {
                  e.preventDefault()
                  setMenu({ id: t.id, x: e.clientX, y: e.clientY })
                }}
              >
                <td className="c">{new Date(t.createdAt).toLocaleString()}</td>
                <td>{t.shopName}</td>
                <td className={rarityClass(t.rarity)}>{t.itemName}</td>
                <td className={'c ' + rarityClass(t.rarity)}>{t.rarity}</td>
                <td className="c">{t.quantity}</td>
                <td className="c">{t.price}</td>
                <td className="c">{t.sessionNumber ?? '—'}</td>
                <td className="c">{ACTION_LABELS[t.action]}</td>
                <td className="c log__row-actions">
                  <button className="link-btn" aria-label={`Edit ${t.itemName}`} title="Edit" onClick={() => setEditing(t)}>
                    Edit
                  </button>
                  <button className="link-btn" aria-label={`Move ${t.itemName} to Trash`} title="Move to Trash" onClick={() => void moveToTrash('transactions', t.id)}>
                    ✖
                  </button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
        {!shown.length && <p className="muted italic table-empty">No transactions here yet. Sales from Mark as Sold and Sell Item show up in this log.</p>}
      </div>

      {menu && menuRow && (
        <ContextMenu
          x={menu.x}
          y={menu.y}
          onClose={() => setMenu(null)}
          entries={[
            { label: 'Edit entry…', onSelect: () => setEditing(menuRow) },
            { label: '✖ Move to Trash', danger: true, onSelect: () => void moveToTrash('transactions', menuRow.id) },
          ]}
        />
      )}
      <EditTransactionDialog tx={editing} onClose={() => setEditing(null)} />
      <ConfirmDialog
        open={confirmTrashAll}
        title="Clear Log"
        message={`Move the ${shown.length} entries shown to the Trash? You can restore them from Campaigns & Saves → Trash.`}
        confirmLabel="✖ Move to Trash"
        danger
        onConfirm={() => void Promise.all(shown.map((t) => moveToTrash('transactions', t.id)))}
        onClose={() => setConfirmTrashAll(false)}
      />
    </div>
  )
}

function EditTransactionDialog({ tx, onClose }: { tx: TransactionRecord | null; onClose: () => void }) {
  const [form, setForm] = useState({ itemName: '', shopName: '', quantity: 1, price: '', session: '', action: 'sold' as TransactionAction })
  useEffect(() => {
    if (tx)
      setForm({
        itemName: tx.itemName,
        shopName: tx.shopName,
        quantity: tx.quantity,
        price: tx.price,
        session: tx.sessionNumber == null ? '' : String(tx.sessionNumber),
        action: tx.action,
      })
  }, [tx])
  const save = async () => {
    if (!tx) return
    const n = parseInt(form.session, 10)
    await patchLocal('transactions', tx.id, {
      itemName: form.itemName.trim() || tx.itemName,
      shopName: form.shopName.trim(),
      quantity: Math.max(1, Math.floor(form.quantity) || 1),
      price: form.price.trim(),
      sessionNumber: Number.isFinite(n) ? n : null,
      action: form.action,
    })
    onClose()
  }
  return (
    <Modal
      open={!!tx}
      title="Edit Transaction"
      onClose={onClose}
      width={380}
      footer={
        <>
          <button className="btn btn--secondary btn--sm" onClick={onClose}>
            Cancel
          </button>
          <button className="btn btn--sm" onClick={() => void save()}>
            ✔ Save
          </button>
        </>
      }
    >
      <form
        className="form"
        onSubmit={(e) => {
          e.preventDefault()
          void save()
        }}
      >
        <label className="form__row">
          Item
          <input className="field" value={form.itemName} onChange={(e) => setForm({ ...form, itemName: e.target.value })} />
        </label>
        <label className="form__row">
          Shop
          <input className="field" value={form.shopName} onChange={(e) => setForm({ ...form, shopName: e.target.value })} />
        </label>
        <div className="form__cols">
          <label className="form__row">
            Quantity
            <input className="field" type="number" min={1} value={form.quantity} onChange={(e) => setForm({ ...form, quantity: Number(e.target.value) })} />
          </label>
          <label className="form__row">
            Session
            <input className="field" inputMode="numeric" value={form.session} onChange={(e) => setForm({ ...form, session: e.target.value.replace(/\D/g, '') })} />
          </label>
        </div>
        <div className="form__cols">
          <label className="form__row">
            Price
            <input className="field" value={form.price} onChange={(e) => setForm({ ...form, price: e.target.value })} />
          </label>
          <label className="form__row">
            Action
            <select className="field" value={form.action} onChange={(e) => setForm({ ...form, action: e.target.value as TransactionAction })}>
              {TRANSACTION_ACTIONS.map((a) => (
                <option key={a} value={a}>
                  {ACTION_LABELS[a]}
                </option>
              ))}
            </select>
          </label>
        </div>
        <button type="submit" hidden />
      </form>
    </Modal>
  )
}
