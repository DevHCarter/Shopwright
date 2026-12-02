// Item Gallery (shop.py `_build_gallery_tab`): browse the whole item database. Filters: name
// search, rarity, source book, tags (include = any of, exclude = none of). Sortable columns.
//
// "Virtualized": the list scrolls through all ~6,400 items but only the rows on screen (plus a
// few extra) exist in the page at any time, so it stays fast. Rows have a fixed height, so the
// rows to draw follow from the scroll position: first = scrollTop / ROW_HEIGHT.

import { useDeferredValue, useLayoutEffect, useMemo, useRef, useState } from 'react'
import { ItemDetails } from '../components/ItemDetails.tsx'
import { TagEditor } from '../components/TagEditor.tsx'
import { SOURCE_BOOKS, normalizeRarity, parseGivenCost, rarityClass, rarityRank, type Item, type ItemDb } from '../engine/index.ts'
import type { TagFilters } from '../state/shop.ts'
import type { ShopController } from '../state/useShopController.ts'

const RARITIES = ['mundane', 'common', 'uncommon', 'rare', 'very rare', 'legendary', 'artifact']
const ROW_HEIGHT = 26 // px; must match .gallery-row in app.css
const OVERSCAN = 10
type Col = 'name' | 'rarity' | 'type' | 'source' | 'value'
const COLS: [Col, string][] = [
  ['name', 'Name'],
  ['rarity', 'Rarity'],
  ['type', 'Type'],
  ['source', 'Source'],
  ['value', 'Price'],
]

export function GalleryTab({ db, ctl }: { db: ItemDb | null; ctl: ShopController }) {
  const [query, setQuery] = useState('')
  const q = useDeferredValue(query.trim().toLowerCase())
  const [rarity, setRarity] = useState('')
  const [source, setSource] = useState('')
  const [tags, setTags] = useState<TagFilters>({ tagFilters: [], tagExcludes: [] })
  const [tagsOpen, setTagsOpen] = useState(false)
  const [sort, setSort] = useState<{ col: Col; asc: boolean }>({ col: 'name', asc: true })
  const [selected, setSelected] = useState<Item | null>(null)

  const sources = useMemo(() => [...new Set((db?.all ?? []).map((i) => i.source).filter(Boolean))].sort(), [db])

  const results = useMemo(() => {
    if (!db) return []
    const inc = new Set(tags.tagFilters)
    const exc = new Set(tags.tagExcludes)
    const rows = db.all.filter(
      (i) =>
        (!q || i.name.toLowerCase().includes(q)) &&
        (!rarity || normalizeRarity(i.rarity) === rarity) &&
        (!source || i.source === source) &&
        (!exc.size || !i.tags.some((t) => exc.has(t))) &&
        (!inc.size || i.tags.some((t) => inc.has(t))),
    )
    const name = (i: Item) => i.name.toLowerCase()
    const cmp = (a: Item, b: Item): number => {
      switch (sort.col) {
        case 'rarity':
          return rarityRank(a.rarity) - rarityRank(b.rarity) || name(a).localeCompare(name(b))
        case 'type':
          return a.type.localeCompare(b.type) || name(a).localeCompare(name(b))
        case 'source':
          return a.source.toLowerCase().localeCompare(b.source.toLowerCase()) || name(a).localeCompare(name(b))
        case 'value':
          return (parseGivenCost(a.value) ?? 0) - (parseGivenCost(b.value) ?? 0)
        default:
          return name(a).localeCompare(name(b))
      }
    }
    return rows.sort((a, b) => cmp(a, b) * (sort.asc ? 1 : -1))
  }, [db, q, rarity, source, tags, sort])

  // ── Virtual scrolling ──────────────────────────────────────────────────────
  const scrollRef = useRef<HTMLDivElement>(null)
  const [scrollTop, setScrollTop] = useState(0)
  const [viewHeight, setViewHeight] = useState(600)
  useLayoutEffect(() => {
    const el = scrollRef.current
    if (!el) return
    const ro = new ResizeObserver(() => setViewHeight(el.clientHeight))
    ro.observe(el)
    return () => ro.disconnect()
  }, [])
  useLayoutEffect(() => {
    // New filter → back to the top
    scrollRef.current?.scrollTo({ top: 0 })
    setScrollTop(0)
  }, [q, rarity, source, tags, sort])

  const first = Math.max(0, Math.floor(scrollTop / ROW_HEIGHT) - OVERSCAN)
  const last = Math.min(results.length, Math.ceil((scrollTop + viewHeight) / ROW_HEIGHT) + OVERSCAN)
  const visible = results.slice(first, last)

  const inShop = new Set(ctl.state.items.map((i) => i.name))
  const nTags = tags.tagFilters.length + tags.tagExcludes.length

  return (
    <div className="split">
      <main className="panel px split__main">
        <div className="gallery-bar">
          <h2 className="panel__title gallery-bar__title">Item Gallery</h2>
          <input
            className="field"
            type="search"
            placeholder="Search names…"
            aria-label="Search items"
            value={query}
            onChange={(e) => setQuery(e.target.value)}
          />
          <select className="field" aria-label="Rarity" value={rarity} onChange={(e) => setRarity(e.target.value)}>
            <option value="">All rarities</option>
            {RARITIES.map((r) => (
              <option key={r} value={r}>
                {r.replace(/\b\w/g, (c) => c.toUpperCase())}
              </option>
            ))}
          </select>
          <select className="field gallery-bar__source" aria-label="Source" value={source} onChange={(e) => setSource(e.target.value)}>
            <option value="">All sources</option>
            {sources.map((s) => (
              <option key={s} value={s}>
                {SOURCE_BOOKS[s] ? `${s} — ${SOURCE_BOOKS[s]}` : s}
              </option>
            ))}
          </select>
          <button className="btn btn--secondary btn--sm" onClick={() => setTagsOpen(true)}>
            Tags{nTags ? ` (${nTags})` : ''}…
          </button>
          <span className="muted small" role="status">
            {results.length.toLocaleString()} item{results.length === 1 ? '' : 's'}
          </span>
        </div>

        <div className="gallery-head" role="row">
          {COLS.map(([col, label]) => (
            <button
              key={col}
              className={'gallery-cell gallery-cell--' + col}
              aria-sort={sort.col === col ? (sort.asc ? 'ascending' : 'descending') : 'none'}
              onClick={() => setSort((s) => (s.col === col ? { col, asc: !s.asc } : { col, asc: true }))}
            >
              {label}
              {sort.col === col ? (sort.asc ? ' ▴' : ' ▾') : ''}
            </button>
          ))}
        </div>
        <div className="gallery-scroll px" ref={scrollRef} onScroll={(e) => setScrollTop(e.currentTarget.scrollTop)} role="list" aria-label="Items">
          <div style={{ height: results.length * ROW_HEIGHT, position: 'relative' }}>
            {visible.map((it, k) => {
              const i = first + k
              return (
                <div
                  key={it.id + it.name}
                  role="listitem"
                  className={'gallery-row' + (i % 2 ? ' gallery-row--even' : '') + (selected === it ? ' gallery-row--selected' : '')}
                  style={{ top: i * ROW_HEIGHT }}
                  onClick={() => setSelected(it)}
                >
                  <span className={'gallery-cell gallery-cell--name ' + rarityClass(it.rarity)}>{it.name}</span>
                  <span className={'gallery-cell gallery-cell--rarity ' + rarityClass(it.rarity)}>{it.rarity}</span>
                  <span className="gallery-cell gallery-cell--type">{it.type}</span>
                  <span className="gallery-cell gallery-cell--source">{it.source}</span>
                  <span className="gallery-cell gallery-cell--value">{it.value || '—'}</span>
                </div>
              )
            })}
          </div>
          {db && !results.length && <p className="muted italic table-empty">No items match these filters.</p>}
          {!db && <p className="muted italic table-empty">Loading item database…</p>}
        </div>
      </main>

      <ItemDetails item={selected}>
        {selected && (
          <div className="row-gap">
            <button className="btn btn--sm" disabled={inShop.has(selected.name)} onClick={() => ctl.addItem(selected)}>
              {inShop.has(selected.name) ? '✔ In current shop' : '＋ Add to current shop'}
            </button>
          </div>
        )}
      </ItemDetails>

      <TagEditor open={tagsOpen} onClose={() => setTagsOpen(false)} value={tags} onChange={setTags} />
    </div>
  )
}
