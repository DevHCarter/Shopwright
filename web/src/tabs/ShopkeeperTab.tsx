// Shopkeeper tab (shop.py `_build_shopkeeper_tab`) plus the shop's notes. Both are part of the
// shop, so a saved shop autosaves them.

import { useId } from 'react'
import type { Shopkeeper } from '../engine/index.ts'
import type { Prefs } from '../state/prefs.ts'
import type { ShopController } from '../state/useShopController.ts'

const EMPTY: Shopkeeper = { name: '', race: '', personality: '', appearance: '', quirk: '' }

export function ShopkeeperTab({ ctl, prefs }: { ctl: ShopController; prefs: Prefs }) {
  const sk = ctl.state.shopkeeper ?? EMPTY
  const racesId = useId()
  const set = (patch: Partial<Shopkeeper>) => ctl.dispatch({ type: 'setShopkeeper', shopkeeper: { ...sk, ...patch } })

  return (
    <div className="page">
      <div className="panel px page__panel">
        <h2 className="panel__title">Shopkeeper</h2>
        <p className="muted italic small">
          Generate a shopkeeper NPC for the current shop, or write your own. It’s kept with the shop
          {ctl.state.savedShopId ? ' and saves automatically.' : '.'}
        </p>
        <div className="form">
          <div className="form__cols">
            <label className="form__row">
              Name
              <input className="field" value={sk.name} onChange={(e) => set({ name: e.target.value })} />
            </label>
            <label className="form__row">
              Race
              <input className="field" list={racesId} value={sk.race} onChange={(e) => set({ race: e.target.value })} />
              <datalist id={racesId}>
                {prefs.shopkeeperRaces.map((r) => (
                  <option key={r} value={r} />
                ))}
              </datalist>
            </label>
          </div>
          <label className="form__row">
            Personality
            <textarea className="field" rows={3} value={sk.personality} onChange={(e) => set({ personality: e.target.value })} />
          </label>
          <label className="form__row">
            Appearance / quirk
            <textarea
              className="field"
              rows={3}
              value={[sk.appearance, sk.quirk].filter(Boolean).join('. ')}
              onChange={(e) => set({ appearance: e.target.value, quirk: '' })}
            />
          </label>
          <div className="row-gap">
            <button className="btn" onClick={ctl.generateKeeper}>
              ✦ Generate Shopkeeper
            </button>
            <button className="btn btn--secondary" onClick={() => ctl.dispatch({ type: 'setShopkeeper', shopkeeper: null })} disabled={!ctl.state.shopkeeper}>
              ✕ Clear
            </button>
          </div>
        </div>
      </div>

      <div className="panel px page__panel">
        <h2 className="panel__title">Shop Notes</h2>
        <textarea
          className="field notes"
          rows={8}
          aria-label="Shop notes"
          placeholder="Anything to remember about this shop: deals struck, rumours, who owes what…"
          value={ctl.state.notes}
          onChange={(e) => ctl.dispatch({ type: 'setNotes', notes: e.target.value })}
        />
      </div>
    </div>
  )
}
