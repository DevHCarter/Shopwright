import { Icon } from './Icon'

interface TopBarProps {
  shopName: string
  onShopNameChange: (name: string) => void
  session: string
  onSessionChange: (session: string) => void
}

export function TopBar({ shopName, onShopNameChange, session, onSessionChange }: TopBarProps) {
  return (
    <header className="topbar">
      <div className="wordmark">Shopwright</div>

      <div className="topbar__group">
        <label htmlFor="shop-name">Name:</label>
        <input
          id="shop-name"
          className="field topbar__name"
          value={shopName}
          placeholder="Unnamed shop"
          onChange={(e) => onShopNameChange(e.target.value)}
        />
        {/* Wired to the name generator in Phase 2 */}
        <button className="btn btn--sm" disabled title="Reroll name (coming in Phase 2)">
          ↻ Name
        </button>
      </div>

      <div className="topbar__group">
        <label htmlFor="session">Session #</label>
        <input
          id="session"
          className="field topbar__session"
          inputMode="numeric"
          value={session}
          onChange={(e) => onSessionChange(e.target.value.replace(/\D/g, ''))}
        />
      </div>

      <div className="topbar__spacer" />

      {/* Cloud sync arrives in Phase 6; until then everything is local. */}
      <div className="sync-status" title="Cloud sync arrives in Phase 6">
        <Icon name="cloud" />
        Local only
      </div>

      <button className="btn btn--secondary topbar__square" aria-label="Account" disabled>
        ?
      </button>
      <button className="topbar__icon-btn" aria-label="App settings">
        <Icon name="gear" size={22} />
      </button>
    </header>
  )
}
