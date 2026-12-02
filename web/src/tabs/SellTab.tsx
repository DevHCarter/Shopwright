// Sell Item tab (shop.py `_build_sell_tab`): a player sells an item to the shop. Search the
// item database, set the shop's buy cut (default from App Settings, shop.py: 80%), see the
// offer, and log the sale to the Transaction Log as "player sold".

import { useDeferredValue, useEffect, useMemo, useState } from 'react'
import { ItemDetails } from '../components/ItemDetails.tsx'
import { formatCurrency, parseGivenCost, rarityClass, type Item, type ItemDb } from '../engine/index.ts'
import type { Prefs } from '../state/prefs.ts'
import type { ShopController } from '../state/useShopController.ts'

const MAX_RESULTS = 80 // shop.py

interface SellTabProps {
  db: ItemDb | null
  ctl: ShopController
  prefs: Prefs
  signedIn: boolean
  onSignIn: () => void
}

export function SellTab({ db, ctl, prefs, signedIn, onSignIn }: SellTabProps) {
  const [query, setQuery] = useState('')
  const q = useDeferredValue(query.trim().toLowerCase())
  const [selected, setSelected] = useState<Item | null>(null)
  const [pct, setPct] = useState(prefs.sellPercent)
  const [qty, setQty] = useState(1)
  const [price, setPrice] = useState('')

  useEffect(() => setPct(prefs.sellPercent), [prefs.sellPercent])

  const results = useMemo(() => {
    if (!db || q.length < 2) return []
    const out: Item[] = []
    for (const it of db.all) {
      if (it.name.toLowerCase().includes(q)) out.push(it)
      if (out.length >= MAX_RESULTS) break
    }
    return out
  }, [db, q])

  const buy = selected ? (parseGivenCost(selected.value) ?? 0) : 0
  const offer = Math.max(0.01, (buy * pct) / 100)

  const select = (it: Item) => {
    setSelected(it)
    setQty(1)
    setPrice('')
  }

  return (
    <div className="split">
      <main className="panel px split__main">
        <h2 className="panel__title">Sell Item</h2>
        <p className="muted italic small">A player sells something to the shop. Search for the item:</p>
        <input
          className="field split__search"
          type="search"
          placeholder="Type at least 2 letters…"
          aria-label="Search items to sell"
          value={query}
          autoFocus
          onChange={(e) => setQuery(e.target.value)}
        />
        <div className="table-wrap px">
          <table className="item-table">
            <thead>
              <tr>
                <th>Name</th>
                <th className="c">Rarity</th>
                <th>Type</th>
                <th className="c">Price</th>
              </tr>
            </thead>
            <tbody>
              {results.map((it) => (
                <tr
                  key={it.id + it.name}
                  className={'row' + (selected === it ? ' row--selected' : '')}
                  onClick={() => select(it)}
                  aria-selected={selected === it}
                >
                  <td className={rarityClass(it.rarity)}>{it.name}</td>
                  <td className={'c ' + rarityClass(it.rarity)}>{it.rarity}</td>
                  <td>{it.type}</td>
                  <td className="c">{it.value || '—'}</td>
                </tr>
              ))}
            </tbody>
          </table>
          {q.length >= 2 && results.length === 0 && <p className="muted italic table-empty">No items match “{query}”.</p>}
          {results.length === MAX_RESULTS && <p className="muted small table-empty">Showing the first {MAX_RESULTS} matches; type more to narrow it down.</p>}
        </div>
      </main>

      <ItemDetails item={selected} title="Sell Price">
        {selected && (
          <div className="sell-box">
            <label className="form__row">
              <span>
                Shop’s buy cut: <span className="accent bold">{pct}%</span>
              </span>
              <input type="range" min={10} max={100} value={pct} aria-label="Shop's buy cut" onChange={(e) => setPct(Number(e.target.value))} />
            </label>
            <div>
              <div className="muted small">Offer to seller</div>
              <div className="sell-offer">{buy ? formatCurrency(offer) : '—'}</div>
              {!buy && <div className="muted small italic">This item has no listed price.</div>}
            </div>
            <div className="form__cols">
              <label className="form__row">
                Quantity
                <input className="field" type="number" min={1} max={999} value={qty} onChange={(e) => setQty(Number(e.target.value))} />
              </label>
              <label className="form__row">
                Price paid
                <input className="field" placeholder={buy ? formatCurrency(offer) : 'e.g. 25 gp'} value={price} onChange={(e) => setPrice(e.target.value)} />
              </label>
            </div>
            {signedIn ? (
              <button
                className="btn btn--sm"
                onClick={() => void ctl.logPlayerSale(selected, qty, price.trim() || (buy ? formatCurrency(offer) : '—'))}
              >
                📋 Log: Player Sold Item
              </button>
            ) : (
              <button className="btn btn--secondary btn--sm" onClick={onSignIn}>
                Sign in to keep a transaction log
              </button>
            )}
            <div className="muted small italic">{ctl.status.startsWith('📋') ? ctl.status : ''}</div>
          </div>
        )}
      </ItemDetails>
    </div>
  )
}
