import { useDeferredValue, useMemo, useState } from 'react'
import { RARITIES, normalizeRarity, rarityClass, type Item } from '../engine/index.ts'
import { Modal } from './Modal.tsx'

const MAX_RESULTS = 500 // same cap as shop.py
const titleCase = (s: string) => s.replace(/\b\w/g, (c) => c.toUpperCase())

interface AddItemDialogProps {
  open: boolean
  onClose: () => void
  allItems: Item[]
  /** Names already in the shop (can't be added twice). */
  inShop: Set<string>
  /** Returns false if the item couldn't be added. */
  onAdd: (item: Item) => boolean
}

/** shop.py `_open_add_item_dialog`: search the whole item database and add one item. */
export function AddItemDialog({ open, onClose, allItems, inShop, onAdd }: AddItemDialogProps) {
  const [query, setQuery] = useState('')
  const [rarity, setRarity] = useState('All')
  const [selectedId, setSelectedId] = useState<string | null>(null)
  const deferredQuery = useDeferredValue(query) // keeps typing smooth over 6,000+ items

  const results = useMemo(() => {
    const q = deferredQuery.trim().toLowerCase()
    const out: Item[] = []
    for (const it of allItems) {
      const r = normalizeRarity(it.rarity)
      if (rarity !== 'All' && r !== rarity) continue
      if (q && !it.name.toLowerCase().includes(q) && !it.type.toLowerCase().includes(q) && !r.includes(q) && !it.tags.join(', ').toLowerCase().includes(q)) continue
      out.push(it)
      if (out.length >= MAX_RESULTS) break
    }
    return out
  }, [allItems, deferredQuery, rarity])

  const selected = results.find((i) => i.id === selectedId) ?? null
  const add = (it: Item | null) => {
    if (it && !inShop.has(it.name) && onAdd(it)) onClose()
  }

  return (
    <Modal
      open={open}
      title="Add Item to Shop"
      onClose={onClose}
      width={780}
      footer={
        <>
          <span className="muted small add-hint">Double-click a row, or select it and press Add.</span>
          <button className="btn btn--secondary btn--sm" onClick={onClose}>
            Cancel
          </button>
          <button className="btn btn--sm" disabled={!selected || inShop.has(selected.name)} onClick={() => add(selected)}>
            ＋ Add to Shop
          </button>
        </>
      }
    >
      <div className="add-bar">
        <input
          className="field add-bar__search"
          placeholder="Search name, type, rarity or tag…"
          aria-label="Search items"
          value={query}
          autoFocus
          onChange={(e) => setQuery(e.target.value)}
        />
        <select className="field" aria-label="Rarity" value={rarity} onChange={(e) => setRarity(e.target.value)}>
          <option value="All">All rarities</option>
          {RARITIES.map((r) => (
            <option key={r} value={r}>
              {titleCase(r)}
            </option>
          ))}
        </select>
        <span className="muted small">
          {results.length}
          {results.length === MAX_RESULTS ? '+' : ''} result{results.length === 1 ? '' : 's'}
        </span>
      </div>
      <div className="add-results px">
        <table className="item-table">
          <thead>
            <tr>
              <th>Name</th>
              <th className="c">Rarity</th>
              <th>Type</th>
              <th className="c">Source</th>
              <th className="c">Value</th>
            </tr>
          </thead>
          <tbody>
            {results.map((it) => {
              const taken = inShop.has(it.name)
              return (
                <tr
                  key={it.id}
                  className={'row' + (it.id === selectedId ? ' row--selected' : '') + (taken ? ' row--taken' : '')}
                  title={taken ? 'Already in the shop' : ''}
                  onClick={() => setSelectedId(it.id)}
                  onDoubleClick={() => add(it)}
                >
                  <td className={rarityClass(it.rarity)}>{it.name}</td>
                  <td className={'c ' + rarityClass(it.rarity)}>{titleCase(it.rarity)}</td>
                  <td>{it.type}</td>
                  <td className="c">{it.source}</td>
                  <td className="c">{it.value || '—'}</td>
                </tr>
              )
            })}
          </tbody>
        </table>
      </div>
    </Modal>
  )
}
