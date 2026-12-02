import type { SyncState } from '../cloud/sync.ts'
import type { CampaignRecord } from '../storage/db.ts'
import { Icon } from './Icon'

interface TopBarProps {
  shopName: string
  onShopNameChange: (name: string) => void
  onRerollName: () => void

  signedIn: boolean
  /** Email of the signed-in user (for the account button). */
  email: string
  sync: SyncState | null
  /** Is the open shop saved to the account? */
  shopSaved: boolean
  /** Folder name of the open shop, e.g. "Unsorted". */
  folderName: string

  campaigns: CampaignRecord[]
  campaignId: string | null
  onCampaignChange: (id: string | null) => void
  onNewCampaign: () => void
  /** Current session of the shop's campaign (null = not in a campaign). */
  session: number | null
  onSessionChange: (n: number) => void

  onAccount: () => void
  onSettings: () => void
}

const NEW_CAMPAIGN = '__new__'

/** The chip at the right of the top bar: is this shop safe, and is the cloud in sync? */
function statusChip(p: TopBarProps): { kind: string; text: string; title: string } {
  if (!p.signedIn) return { kind: 'draft', text: 'Not signed in', title: 'Sign in to save shops to your account.' }
  const s = p.sync
  if (s?.kind === 'error') return { kind: 'dirty', text: 'Sync problem', title: s.message }
  if (!p.shopSaved) {
    return { kind: 'draft', text: 'Not saved', title: 'This shop isn’t saved yet. Press Save to keep it in your account.' }
  }
  if (s?.kind === 'offline') {
    return { kind: 'dirty', text: 'Offline · saved on this device', title: 'Changes upload when you’re back online.' }
  }
  if (s?.kind === 'syncing' || (s?.pending ?? 0) > 0) return { kind: 'saved', text: 'Saving…', title: 'Uploading changes.' }
  return { kind: 'saved', text: 'Saved', title: 'Saved to your account. Changes save automatically.' }
}

export function TopBar(p: TopBarProps) {
  const chip = statusChip(p)
  return (
    <header className="topbar">
      <div className="wordmark">Shopwright</div>

      <div className="topbar__group">
        <label htmlFor="shop-name">Name:</label>
        <input
          id="shop-name"
          className="field topbar__name"
          value={p.shopName}
          placeholder="Unnamed shop"
          onChange={(e) => p.onShopNameChange(e.target.value)}
        />
        <button className="btn btn--sm" onClick={p.onRerollName} title="Random name for this shop type">
          ↻ Name
        </button>
      </div>

      {p.signedIn && (
        <>
          <div className="topbar__group">
            <label htmlFor="campaign">Campaign</label>
            <select
              id="campaign"
              className="field topbar__campaign"
              value={p.campaignId ?? ''}
              title="Which campaign this shop belongs to"
              onChange={(e) => {
                const v = e.target.value
                if (v === NEW_CAMPAIGN) p.onNewCampaign()
                else p.onCampaignChange(v || null)
              }}
            >
              <option value="">Unsorted</option>
              {p.campaigns.map((c) => (
                <option key={c.id} value={c.id}>
                  {c.name}
                </option>
              ))}
              <option value={NEW_CAMPAIGN}>＋ New campaign…</option>
            </select>
          </div>
          <div className="topbar__group">
            <label htmlFor="session">Session #</label>
            <input
              id="session"
              className="field topbar__session"
              inputMode="numeric"
              disabled={p.session === null}
              value={p.session ?? ''}
              placeholder="—"
              title={p.session === null ? 'Pick a campaign to track its session number' : 'This campaign’s current session (tags sales in the Transaction Log)'}
              onChange={(e) => {
                const n = parseInt(e.target.value.replace(/\D/g, '') || '0', 10)
                p.onSessionChange(Math.min(n, 99999))
              }}
            />
          </div>
        </>
      )}

      <div className="topbar__spacer" />

      <div className={'sync-status sync-status--' + chip.kind} title={chip.title} role="status">
        <Icon name="cloud" />
        {chip.text}
        {p.signedIn && p.shopSaved && <span className="sync-status__where">· {p.folderName}</span>}
      </div>

      <button
        className={'btn topbar__square' + (p.signedIn ? ' topbar__square--user' : ' btn--secondary')}
        aria-label={p.signedIn ? `Account (${p.email})` : 'Sign in'}
        title={p.signedIn ? `Signed in as ${p.email}` : 'Sign in to save shops'}
        onClick={p.onAccount}
      >
        {p.signedIn ? (p.email[0] ?? '?').toUpperCase() : '?'}
      </button>
      <button className="topbar__icon-btn" aria-label="App settings" title="App Settings" onClick={p.onSettings}>
        <Icon name="gear" size={22} />
      </button>
    </header>
  )
}
