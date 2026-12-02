// Campaigns & Saves (basic version): the signed-in user's saved shops, grouped by campaign,
// with Open. Phase 5 adds towns, moving between folders, and the Trash.

import type { CloudApi } from '../cloud/useCloud.ts'
import type { ShopRecord } from '../storage/db.ts'

interface SavesTabProps {
  cloud: CloudApi
  openShopId: string | null
  onOpen: (shop: ShopRecord) => void
  onSignIn: () => void
}

export function SavesTab({ cloud, openShopId, onOpen, onSignIn }: SavesTabProps) {
  if (!cloud.user) {
    return (
      <div className="placeholder">
        <div className="panel px placeholder__box">
          <h2 className="panel__title">Campaigns &amp; Saves</h2>
          <p className="muted italic">Sign in to save shops. Saved shops and campaigns are listed here.</p>
          {cloud.available && (
            <button className="btn btn--sm" onClick={onSignIn}>
              Sign in
            </button>
          )}
        </div>
      </div>
    )
  }

  const groups = [
    ...cloud.campaigns.map((c) => ({ key: c.id, name: c.name, session: c.sessionNumber, shops: cloud.shops.filter((s) => s.campaignId === c.id) })),
    {
      key: 'unsorted',
      name: 'Unsorted',
      session: null,
      shops: cloud.shops.filter((s) => !s.campaignId || !cloud.campaigns.some((c) => c.id === s.campaignId)),
    },
  ]

  return (
    <div className="saves">
      <div className="panel px saves__panel">
        <h2 className="panel__title">Campaigns &amp; Saves</h2>
        {cloud.shops.length === 0 && (
          <p className="muted italic">No saved shops yet. Generate a shop and press Save to keep it here.</p>
        )}
        {groups.map(
          (g) =>
            (g.shops.length > 0 || g.key !== 'unsorted') && (
              <section key={g.key} className="saves__group" aria-label={g.name}>
                <h3 className="saves__heading">
                  {g.name}
                  {g.session !== null && <span className="muted small"> · Session {g.session}</span>}
                  <span className="muted small"> · {g.shops.length} shop{g.shops.length === 1 ? '' : 's'}</span>
                </h3>
                {g.shops.length === 0 ? (
                  <p className="muted italic small saves__empty">No shops in this campaign yet.</p>
                ) : (
                  <ul className="saves__list">
                    {g.shops.map((s) => (
                      <li key={s.id} className={'saves__row' + (s.id === openShopId ? ' saves__row--open' : '')}>
                        <span className="saves__name bold">{s.name || 'Unnamed Shop'}</span>
                        <span className="muted small">
                          {s.settings?.shopType ?? ''} · {s.items.length} items · updated {new Date(s.updatedAt).toLocaleString()}
                        </span>
                        {s.id === openShopId ? (
                          <span className="accent small italic">Open now</span>
                        ) : (
                          <button className="btn btn--sm" onClick={() => onOpen(s)}>
                            Open
                          </button>
                        )}
                      </li>
                    ))}
                  </ul>
                )}
              </section>
            ),
        )}
      </div>
    </div>
  )
}
