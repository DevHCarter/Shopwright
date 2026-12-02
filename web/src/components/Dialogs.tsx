import { useEffect, useState, type ReactNode } from 'react'
import type { CloudApi } from '../cloud/useCloud.ts'
import { applyPriceMod, type ShopItem } from '../engine/index.ts'
import { Modal } from './Modal.tsx'

// ── Confirm ─────────────────────────────────────────────────────────────────

export function ConfirmDialog(props: {
  open: boolean
  title: string
  message: ReactNode
  confirmLabel: string
  danger?: boolean
  onConfirm: () => void
  onClose: () => void
}) {
  return (
    <Modal
      open={props.open}
      title={props.title}
      onClose={props.onClose}
      footer={
        <>
          <button className="btn btn--secondary btn--sm" onClick={props.onClose}>
            Cancel
          </button>
          <button
            className={'btn btn--sm' + (props.danger ? ' btn--danger' : '')}
            autoFocus
            onClick={() => {
              props.onClose()
              props.onConfirm()
            }}
          >
            {props.confirmLabel}
          </button>
        </>
      }
    >
      <p>{props.message}</p>
    </Modal>
  )
}

// ── Mark as Sold ────────────────────────────────────────────────────────────

export function MarkSoldDialog(props: {
  item: ShopItem | null
  priceMod: number
  /** e.g. "Session 3 · recorded in the Transaction Log" */
  logNote: string
  onConfirm: (qty: number, price: string) => void
  onClose: () => void
}) {
  const { item } = props
  const defaultPrice = item ? applyPriceMod(item.costGiven, props.priceMod) : ''
  const [qty, setQty] = useState(1)
  const [price, setPrice] = useState('')

  // Reset the form whenever a different item is opened
  useEffect(() => {
    setQty(1)
    setPrice(defaultPrice === '—' ? '' : defaultPrice)
  }, [item?.name, defaultPrice])

  const max = Math.max(1, item?.quantity ?? 1)
  const submit = () => {
    props.onConfirm(Math.max(1, Math.min(max, qty || 1)), price)
    props.onClose()
  }

  return (
    <Modal
      open={!!item}
      title="Mark as Sold"
      onClose={props.onClose}
      width={360}
      footer={
        <>
          <button className="btn btn--secondary btn--sm" onClick={props.onClose}>
            Cancel
          </button>
          <button className="btn btn--sm" onClick={submit}>
            ✔ Confirm
          </button>
        </>
      }
    >
      {item && (
        <form
          className="form"
          onSubmit={(e) => {
            e.preventDefault()
            submit()
          }}
        >
          <div className="accent bold">Selling: {item.name}</div>
          <div className="muted italic">{props.logNote}</div>
          <label className="form__row">
            Quantity sold (of {item.quantity})
            <input className="field" type="number" min={1} max={max} value={qty} autoFocus onChange={(e) => setQty(Number(e.target.value))} />
          </label>
          <label className="form__row">
            Price sold for (default: {defaultPrice || '—'})
            <input className="field" value={price} onChange={(e) => setPrice(e.target.value)} />
          </label>
          <button type="submit" hidden />
        </form>
      )}
    </Modal>
  )
}

// ── Save before replacing the working shop ─────────────────────────────────

export function SaveFirstDialog(props: {
  /** What happens next, e.g. "generating a new one". null = closed. */
  action: string | null
  shopName: string
  signedIn: boolean
  onSave: () => void
  onDontSave: () => void
  onClose: () => void
}) {
  return (
    <Modal
      open={!!props.action}
      title="Save this shop?"
      onClose={props.onClose}
      width={400}
      footer={
        <>
          <button className="btn btn--secondary btn--sm" onClick={props.onClose}>
            Cancel
          </button>
          <button className="btn btn--secondary btn--sm" onClick={props.onDontSave}>
            Don’t save
          </button>
          <button className="btn btn--sm" autoFocus onClick={props.onSave}>
            💾 Save
          </button>
        </>
      }
    >
      <p>
        Save <span className="accent bold">{props.shopName}</span> before {props.action}?
      </p>
      {!props.signedIn && <p className="muted italic small">Saving needs an account — you’ll be asked to sign in.</p>}
    </Modal>
  )
}

// ── Account (sign in / out) ─────────────────────────────────────────────────

export function AccountDialog(props: {
  open: boolean
  cloud: CloudApi
  /** Why sign-in was asked for, e.g. "Sign in to save this shop." */
  reason?: string
  onClose: () => void
}) {
  const { cloud } = props
  const [email, setEmail] = useState('')
  const [sent, setSent] = useState('')
  const [error, setError] = useState('')
  const [busy, setBusy] = useState(false)
  const [providers, setProviders] = useState<string[]>([])

  useEffect(() => {
    if (!props.open) return
    setSent('')
    setError('')
    if (!cloud.user) void cloud.enabledProviders().then(setProviders)
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [props.open])

  // Close by itself once sign-in completes (e.g. the link was opened in this browser).
  const signedIn = !!cloud.user
  useEffect(() => {
    if (signedIn && props.open && sent) props.onClose()
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [signedIn])

  const sendLink = async () => {
    const e = email.trim()
    if (!/^\S+@\S+\.\S+$/.test(e)) return setError('Enter your email address.')
    setBusy(true)
    setError('')
    try {
      await cloud.sendMagicLink(e)
      setSent(e)
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err))
    } finally {
      setBusy(false)
    }
  }

  const s = cloud.sync
  const pending = s?.pending ?? 0
  return (
    <Modal open={props.open} title="Account" onClose={props.onClose} width={420}>
      {!cloud.available ? (
        <p className="muted italic">Accounts aren’t set up for this version of Shopwright, so shops can’t be saved.</p>
      ) : cloud.user ? (
        <div className="form">
          <div>
            Signed in as <span className="accent bold">{cloud.user.email || 'your account'}</span>
          </div>
          <div className="muted small">{syncSummary(cloud)}</div>
          <div className="row-gap">
            <button className="btn btn--secondary btn--sm" onClick={cloud.syncNow} disabled={s?.kind === 'syncing'}>
              ↻ Sync now
            </button>
            <button
              className="btn btn--danger btn--sm"
              onClick={async () => {
                await cloud.signOut()
                props.onClose()
              }}
            >
              Sign out
            </button>
          </div>
          {pending > 0 && s?.kind !== 'syncing' && (
            <div className="error small">
              {pending} change{pending === 1 ? '' : 's'} not uploaded yet — signing out now would lose {pending === 1 ? 'it' : 'them'}.
            </div>
          )}
        </div>
      ) : sent ? (
        <div className="form">
          <div>
            We sent a sign-in link to <span className="accent bold">{sent}</span>.
          </div>
          <div className="muted small">Open it in this browser. Your current shop stays here while you sign in.</div>
          <button className="btn btn--secondary btn--sm" onClick={() => setSent('')}>
            Use a different email
          </button>
        </div>
      ) : (
        <form
          className="form"
          onSubmit={(e) => {
            e.preventDefault()
            void sendLink()
          }}
        >
          <div className="accent bold">{props.reason ?? 'Sign in to save shops'}</div>
          <div className="muted small">
            Saved shops, campaigns, the transaction log and your settings live in your account and sync between devices.
            No password: we email you a sign-in link.
          </div>
          <label className="form__row">
            Email
            <input className="field" type="email" autoComplete="email" value={email} autoFocus onChange={(e) => setEmail(e.target.value)} />
          </label>
          <button className="btn btn--sm" type="submit" disabled={busy}>
            ✉ Email me a sign-in link
          </button>
          {providers.includes('discord') && (
            <button
              className="btn btn--secondary btn--sm"
              type="button"
              onClick={() => void cloud.signInWithDiscord().catch((e: unknown) => setError(String(e)))}
            >
              Sign in with Discord
            </button>
          )}
          {error && <div className="error small">{error}</div>}
        </form>
      )}
    </Modal>
  )
}

export function syncSummary(cloud: CloudApi): string {
  const s = cloud.sync
  if (!s) return 'Connecting…'
  const when = s.lastSynced ? `Last synced ${new Date(s.lastSynced).toLocaleTimeString()}` : 'Not synced yet'
  switch (s.kind) {
    case 'syncing':
      return 'Syncing…'
    case 'offline':
      return `Offline: changes are kept on this device and upload when you’re back online. ${when}.`
    case 'error':
      return `Sync problem: ${s.message}`
    case 'idle':
      return s.pending ? `${s.pending} change(s) waiting to upload. ${when}.` : `All changes saved to the cloud. ${when}.`
  }
}

// ── New campaign ────────────────────────────────────────────────────────────

export function NewCampaignDialog(props: { open: boolean; onCreate: (name: string) => Promise<void>; onClose: () => void }) {
  const [name, setName] = useState('')
  const [error, setError] = useState('')
  useEffect(() => {
    if (props.open) {
      setName('')
      setError('')
    }
  }, [props.open])
  const submit = async () => {
    if (!name.trim()) return setError('Enter a campaign name.')
    try {
      await props.onCreate(name.trim())
      props.onClose()
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e))
    }
  }
  return (
    <Modal
      open={props.open}
      title="New Campaign"
      onClose={props.onClose}
      width={360}
      footer={
        <>
          <button className="btn btn--secondary btn--sm" onClick={props.onClose}>
            Cancel
          </button>
          <button className="btn btn--sm" onClick={() => void submit()}>
            ✔ Create
          </button>
        </>
      }
    >
      <form
        className="form"
        onSubmit={(e) => {
          e.preventDefault()
          void submit()
        }}
      >
        <label className="form__row">
          Campaign name
          <input className="field" value={name} autoFocus onChange={(e) => setName(e.target.value)} />
        </label>
        {error && <div className="error small">{error}</div>}
        <button type="submit" hidden />
      </form>
    </Modal>
  )
}

// ── One-line text prompt (rename, new town, …) ─────────────────────────────

export function PromptDialog(props: {
  /** null = closed */
  prompt: { title: string; label: string; initial?: string; confirm: string; onSubmit: (value: string) => Promise<void> | void } | null
  onClose: () => void
}) {
  const p = props.prompt
  const [value, setValue] = useState('')
  const [error, setError] = useState('')
  useEffect(() => {
    setValue(p?.initial ?? '')
    setError('')
  }, [p])
  const submit = async () => {
    if (!p) return
    if (!value.trim()) return setError(`Enter a ${p.label.toLowerCase()}.`)
    try {
      await p.onSubmit(value.trim())
      props.onClose()
    } catch (e) {
      setError(e instanceof Error ? e.message : String(e))
    }
  }
  return (
    <Modal
      open={!!p}
      title={p?.title ?? ''}
      onClose={props.onClose}
      width={360}
      footer={
        <>
          <button className="btn btn--secondary btn--sm" onClick={props.onClose}>
            Cancel
          </button>
          <button className="btn btn--sm" onClick={() => void submit()}>
            {p?.confirm ?? 'OK'}
          </button>
        </>
      }
    >
      <form
        className="form"
        onSubmit={(e) => {
          e.preventDefault()
          void submit()
        }}
      >
        <label className="form__row">
          {p?.label}
          <input className="field" value={value} autoFocus onChange={(e) => setValue(e.target.value)} />
        </label>
        {error && <div className="error small">{error}</div>}
        <button type="submit" hidden />
      </form>
    </Modal>
  )
}
