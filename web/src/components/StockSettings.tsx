import { useState } from 'react'
import {
  CITY_SIZE_RANGES,
  CITY_SIZES,
  SHOP_TYPES,
  WEALTHS,
  rarityClass,
  type ShopType,
} from '../engine/index.ts'
import { WEIGHTED_RARITIES, weightTotal } from '../state/shop.ts'
import type { ShopController } from '../state/useShopController.ts'
import { TagEditor } from './TagEditor.tsx'

const titleCase = (s: string) => s.replace(/\b\w/g, (c) => c.toUpperCase())

export function StockSettings({ ctl }: { ctl: ShopController }) {
  const { settings } = ctl.state
  const { dispatch } = ctl
  const [tagsOpen, setTagsOpen] = useState(false)
  const total = weightTotal(settings.rarityWeights)

  return (
    <aside className="panel px sidebar" aria-label="Stock settings">
      <h2 className="panel__title">Stock Settings</h2>

      <div className="setting">
        <label htmlFor="shop-type" className="setting__label">
          Shop Type
        </label>
        <select
          id="shop-type"
          className="field"
          value={settings.shopType}
          onChange={(e) => ctl.setShopType(e.target.value as ShopType)}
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
            <button
              key={s}
              aria-pressed={s === settings.citySize}
              title={`${CITY_SIZE_RANGES[s][0]}–${CITY_SIZE_RANGES[s][1]} items`}
              onClick={() => dispatch({ type: 'setSettings', patch: { citySize: s } })}
            >
              {s}
            </button>
          ))}
        </div>
        <div className="muted small">
          {CITY_SIZE_RANGES[settings.citySize][0]}–{CITY_SIZE_RANGES[settings.citySize][1]} items + staples
        </div>
      </div>

      <div className="setting">
        <div className="setting__label">Wealth</div>
        <div className="seg seg--3">
          {WEALTHS.map((w) => (
            <button
              key={w}
              aria-pressed={w === settings.wealth}
              title="Also resets the rarity sliders"
              onClick={() => dispatch({ type: 'setWealth', wealth: w })}
            >
              {w}
            </button>
          ))}
        </div>
      </div>

      <fieldset className="setting rarity-sliders" disabled={settings.mundaneOnly}>
        <legend className="setting__label">Rarity Mix</legend>
        <div className="rarity-bar" role="img" aria-label="Rarity mix">
          {WEIGHTED_RARITIES.filter((r) => settings.rarityWeights[r] > 0).map((r) => (
            <div key={r} className={rarityClass(r)} style={{ flexGrow: settings.rarityWeights[r] }} title={`${titleCase(r)}: ${settings.rarityWeights[r]}%`} />
          ))}
          {total < 100 && <div className="r-common rarity-bar__fill" style={{ flexGrow: 100 - total }} title={`Unassigned ${100 - total}% → common`} />}
        </div>
        {WEIGHTED_RARITIES.map((r) => (
          <div key={r} className="slider-row">
            <label htmlFor={`w-${r}`} className={'slider-row__label ' + rarityClass(r)}>
              {titleCase(r)}
            </label>
            <input
              id={`w-${r}`}
              type="range"
              min={0}
              max={100}
              value={settings.rarityWeights[r]}
              onChange={(e) => dispatch({ type: 'setSlider', rarity: r, value: Number(e.target.value) })}
            />
            <PercentInput
              label={`${titleCase(r)} percent`}
              value={settings.rarityWeights[r]}
              onCommit={(v) => dispatch({ type: 'setSlider', rarity: r, value: v })}
            />
          </div>
        ))}
        <div className="slider-footer">
          <span className={total === 100 ? 'accent bold' : 'warn bold'} title={total < 100 ? 'The rest is filled with common items' : ''}>
            Total: {total}%
          </span>
          <button className="btn btn--secondary btn--sm" type="button" onClick={() => dispatch({ type: 'resetSliders' })}>
            ↺ Reset
          </button>
        </div>
      </fieldset>

      <label className="checkbox" title="Only mundane and common items; sliders are ignored">
        <input
          type="checkbox"
          checked={settings.mundaneOnly}
          onChange={(e) => dispatch({ type: 'setSettings', patch: { mundaneOnly: e.target.checked } })}
        />
        Mundane only
      </label>

      <div className="setting">
        <div className="setting__label">Tags</div>
        <div className="chips">
          {settings.tagFilters.map((t) => (
            <button key={t} className="chip chip--include" title="Remove" onClick={() => dispatch({ type: 'setTag', tag: t, state: 0 })}>
              + {t}
            </button>
          ))}
          {settings.tagExcludes.map((t) => (
            <button key={t} className="chip chip--exclude" title="Remove" onClick={() => dispatch({ type: 'setTag', tag: t, state: 0 })}>
              − {t}
            </button>
          ))}
          <button className="chip" onClick={() => setTagsOpen(true)}>
            Edit tags…
          </button>
        </div>
      </div>

      <label className="checkbox" title="Skip items from The Griffon's Saddlebag (TGS1–5)">
        <input
          type="checkbox"
          checked={settings.excludeHomebrew}
          onChange={(e) => dispatch({ type: 'setSettings', patch: { excludeHomebrew: e.target.checked } })}
        />
        Exclude homebrew
      </label>

      <TagEditor
        open={tagsOpen}
        onClose={() => setTagsOpen(false)}
        value={ctl.state.settings}
        onChange={(v) => ctl.dispatch({ type: 'setTags', tagFilters: v.tagFilters, tagExcludes: v.tagExcludes })}
      />
    </aside>
  )
}

/** Number box next to each slider; applies on Enter or when focus leaves. */
function PercentInput({ value, onCommit, label }: { value: number; onCommit: (v: number) => void; label: string }) {
  const [draft, setDraft] = useState<string | null>(null)
  const commit = () => {
    if (draft === null) return
    const n = Math.trunc(Number(draft.replace('%', '').trim()))
    if (Number.isFinite(n)) onCommit(Math.max(0, Math.min(100, n)))
    setDraft(null)
  }
  return (
    <input
      className="field slider-row__num"
      aria-label={label}
      inputMode="numeric"
      value={draft ?? String(value)}
      onChange={(e) => setDraft(e.target.value)}
      onBlur={commit}
      onKeyDown={(e) => {
        if (e.key === 'Enter') commit()
        if (e.key === 'Escape') setDraft(null)
      }}
    />
  )
}
