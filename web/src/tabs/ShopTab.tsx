import { useState } from 'react'
import { Icon } from '../components/Icon'
import {
  CITY_SIZES,
  SHOP_TYPES,
  WEALTH_DEFAULTS,
  WEALTHS,
  rarityClass,
  type CitySize,
  type ShopType,
  type Wealth,
  type WeightedRarity,
} from '../engine/constants'

interface ShopTabProps {
  /** Number of items in the database, or null while loading. */
  itemCount: number | null
  loadError: string | null
}

/**
 * Phase 1 shell: layout from the approved mockup. Settings hold local state so the
 * controls respond, but Generate/Reroll/etc. are wired up in Phases 2–3.
 */
export function ShopTab({ itemCount, loadError }: ShopTabProps) {
  const [shopType, setShopType] = useState<ShopType>('Magic')
  const [citySize, setCitySize] = useState<CitySize>('Town')
  const [wealth, setWealth] = useState<Wealth>('Average')
  const [excludeHomebrew, setExcludeHomebrew] = useState(false)
  const [priceMod, setPriceMod] = useState(100)

  const weights = WEALTH_DEFAULTS[wealth]
  const weightEntries = Object.entries(weights) as [WeightedRarity, number][]

  return (
    <div className="shop-layout">
      {/* ── Left: Stock Settings ─────────────────────────────────────────── */}
      <aside className="panel px sidebar">
        <h2 className="panel__title">Stock Settings</h2>

        <div className="setting">
          <label htmlFor="shop-type" className="setting__label">
            Shop Type
          </label>
          <select
            id="shop-type"
            className="field"
            value={shopType}
            onChange={(e) => setShopType(e.target.value as ShopType)}
          >
            {SHOP_TYPES.map((t) => (
              <option key={t}>{t}</option>
            ))}
          </select>
        </div>

        <div className="setting">
          <div className="setting__label">City Size</div>
          <div className="seg seg--2">
            {CITY_SIZES.map((s) => (
              <button key={s} aria-pressed={s === citySize} onClick={() => setCitySize(s)}>
                {s}
              </button>
            ))}
          </div>
        </div>

        <div className="setting">
          <div className="setting__label">Wealth</div>
          <div className="seg seg--3">
            {WEALTHS.map((w) => (
              <button key={w} aria-pressed={w === wealth} onClick={() => setWealth(w)}>
                {w}
              </button>
            ))}
          </div>
        </div>

        <div className="setting">
          <div className="setting__label">Rarity Mix</div>
          <div className="rarity-bar" role="img" aria-label="Rarity mix">
            {weightEntries
              .filter(([, pct]) => pct > 0)
              .map(([rarity, pct]) => (
                <div
                  key={rarity}
                  className={rarityClass(rarity)}
                  style={{ width: `${pct}%` }}
                  title={`${rarity}: ${pct}%`}
                />
              ))}
          </div>
          <div className="muted small">
            {weightEntries.map(([, pct]) => pct).join(' · ')} — sliders in Phase 3
          </div>
        </div>

        <div className="setting">
          <div className="setting__label">Tags</div>
          <div className="chips">
            <span className="chip muted">No tag filters</span>
          </div>
        </div>

        <label className="checkbox">
          <input
            type="checkbox"
            checked={excludeHomebrew}
            onChange={(e) => setExcludeHomebrew(e.target.checked)}
          />
          Exclude homebrew
        </label>
      </aside>

      {/* ── Center: inventory ────────────────────────────────────────────── */}
      <main className="inventory">
        <div className="actionbar">
          <button className="btn" disabled title="Ctrl+G — coming in Phase 3">
            ⚡ Generate Shop
          </button>
          <button className="btn" disabled title="Ctrl+R — coming in Phase 3">
            ↻ Reroll (10–30%)
          </button>
          <button className="btn" disabled>
            ＋ Add Item
          </button>
          <button className="btn btn--danger" disabled>
            ✖ Clear
          </button>
          <div className="actionbar__divider" />
          <div className="actionbar__group">
            <label htmlFor="price-mod">Price Adjust</label>
            <input
              id="price-mod"
              type="range"
              min={50}
              max={125}
              step={5}
              value={priceMod}
              onChange={(e) => setPriceMod(Number(e.target.value))}
            />
            <span className="accent bold">{priceMod}%</span>
          </div>
          <div className="actionbar__spacer" />
          <button className="btn btn--secondary" disabled title="Phase 7">
            <Icon name="share" size={14} /> Share with players
          </button>
        </div>

        <div className="table-wrap px">
          <table className="item-table">
            <thead>
              <tr>
                <th>Name</th>
                <th className="c">Rarity</th>
                <th className="c">Cost</th>
                <th className="c">DMG Price Range</th>
                <th className="c">Qty</th>
                <th className="c">Lock</th>
              </tr>
            </thead>
            <tbody>
              <tr>
                <td colSpan={6} className="item-table__empty">
                  No items yet. Choose settings and press Generate.
                </td>
              </tr>
            </tbody>
          </table>
        </div>

        <div className="statusbar">
          <span>
            0 items · {shopType} · {citySize} · {wealth}
          </span>
          <span className="muted italic">
            {loadError
              ? `⚠ ${loadError}`
              : itemCount === null
                ? 'Loading item database…'
                : `${itemCount.toLocaleString()} items in database`}
          </span>
        </div>
      </main>

      {/* ── Right: inspector ─────────────────────────────────────────────── */}
      <aside className="panel px inspector">
        <h2 className="panel__title">Item Details</h2>
        <p className="muted italic">Select an item in the table to see its details here.</p>
      </aside>
    </div>
  )
}
