import { useEffect, useState } from 'react'
import { applyPriceMod, parsePipeTable, rarityClass, type ShopItem } from '../engine/index.ts'
import { loadItemText, type ItemText } from '../data/items.ts'
import { formatMarket } from './ItemTable.tsx'

interface InspectorProps {
  item: ShopItem | null
  priceMod: number
  onSetQuantity: (name: string, qty: number) => void
  onToggleLock: (name: string) => void
  onReroll: (name: string) => void
  onMarkSold: (name: string) => void
}

export const titleCase = (s: string) => s.replace(/\b\w/g, (c) => c.toUpperCase())

/** shop.py splits run-together sentences ("…end.Next…") into paragraphs. */
function toParagraphs(text: string): string[] {
  return text
    .replace(/(?<=[a-z])([.!?])(\)?)(?=[A-Z])/g, '$1$2\n\n')
    .split(/\n\s*\n/)
    .map((p) => p.trim())
    .filter(Boolean)
}

/** Weight to display: some item lists hold just "lb." with no number — show nothing then. */
export const showWeight = (w: string) => (/\d/.test(w) ? w : '')

export type TextState = { status: 'loading' } | { status: 'ok'; entry: ItemText | undefined } | { status: 'unavailable' }

export function useItemText(itemId: string | undefined): TextState {
  const [state, setState] = useState<TextState>({ status: 'loading' })
  useEffect(() => {
    if (!itemId) return
    let cancelled = false
    setState({ status: 'loading' })
    loadItemText()
      .then((all) => !cancelled && setState({ status: 'ok', entry: all[itemId] }))
      .catch(() => !cancelled && setState({ status: 'unavailable' }))
    return () => {
      cancelled = true
    }
  }, [itemId])
  return state
}

export function Inspector({ item, priceMod, onSetQuantity, onToggleLock, onReroll, onMarkSold }: InspectorProps) {
  const text = useItemText(item?.itemId)

  if (!item) {
    return (
      <aside className="panel px inspector" aria-label="Item inspector">
        <h2 className="panel__title">Item Details</h2>
        <p className="muted italic">Select an item to inspect it.</p>
      </aside>
    )
  }

  const rc = rarityClass(item.rarity)
  const cost = applyPriceMod(item.costGiven, priceMod)
  const source = [item.source, item.page && `p. ${item.page}`].filter(Boolean).join(' ')
  const stats: [string, string][] = (
    [
      ['Attunement', item.attunement || 'None'],
      ['Weight', showWeight(item.weight)],
      ['Damage', item.damage],
      ['Properties', item.properties],
      ['Mastery', item.mastery.replace(/^Mastery:\s*/, '')],
      ['DMG Price Range', item.marketPrice != null ? formatMarket(item.marketPrice) : ''],
    ] as [string, string][]
  ).filter(([, v]) => v)

  return (
    <aside className="panel px inspector" aria-label="Item inspector">
      <div className="inspector__head">
        <h2 className={'inspector__name ' + rc}>{item.name}</h2>
        {item.locked && <span className="badge">LOCKED</span>}
      </div>
      <div className="muted italic">
        {[item.itemType, titleCase(item.rarity), source].filter(Boolean).join(' · ')}
        {item.stapleType && <> · {item.stapleType === 'staple' ? '✦ Staple' : '✧ Semi-staple'}</>}
      </div>

      <div className="stat-grid">
        <div className="stat">
          <div className="muted">Cost</div>
          <div className="stat__big accent">{cost}</div>
          {priceMod !== 100 && item.costGiven && <div className="muted small">book: {item.costGiven}</div>}
        </div>
        <div className="stat">
          <label className="muted" htmlFor="insp-qty">
            Quantity
          </label>
          <QuantityEditor key={item.name} value={item.quantity} onCommit={(q) => onSetQuantity(item.name, q)} />
        </div>
        {stats.map(([label, value]) => (
          <div key={label} className={'stat' + (value.length > 24 ? ' stat--wide' : '')}>
            <div className="muted">{label}</div>
            <div className="bold">{value}</div>
          </div>
        ))}
      </div>

      <div className="inspector__actions">
        <button className="btn btn--sm" onClick={() => onMarkSold(item.name)}>
          Mark Sold
        </button>
        <button className="btn btn--secondary btn--sm" onClick={() => onReroll(item.name)} disabled={item.locked} title={item.locked ? 'Unlock to reroll' : ''}>
          ↻ Reroll Item
        </button>
        <button className="btn btn--secondary btn--sm" onClick={() => onToggleLock(item.name)}>
          {item.locked ? '◇ Unlock' : '◆ Lock'}
        </button>
      </div>

      <Description state={text} />

      {item.tags.length > 0 && (
        <div className="chips">
          {item.tags.map((t) => (
            <span key={t} className="chip">
              {t}
            </span>
          ))}
        </div>
      )}
      <div className="muted small">ID {item.itemId}</div>
    </aside>
  )
}

export function Description({ state }: { state: TextState }) {
  if (state.status === 'loading') return <div className="desc muted italic">Loading description…</div>
  if (state.status === 'unavailable') {
    return <div className="desc muted italic">No description — import an item list with a Text column to see descriptions here.</div>
  }
  const entry = state.entry
  if (!entry?.text && !entry?.table) return null
  return (
    <div className="desc">
      {entry.text && toParagraphs(entry.text).map((p, i) => <p key={i}>{p}</p>)}
      {parsePipeTable(entry.table).map((t, i) => (
        <table key={i} className="desc-table">
          <thead>
            <tr>
              {t.headers.map((h, j) => (
                <th key={j}>{h}</th>
              ))}
            </tr>
          </thead>
          <tbody>
            {t.rows.map((r, j) => (
              <tr key={j}>
                {t.headers.map((_, k) => (
                  <td key={k}>{r[k] ?? ''}</td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      ))}
    </div>
  )
}

/** −/+ stepper. Setting 0 removes the item from the shop (shop.py behavior). */
function QuantityEditor({ value, onCommit }: { value: number; onCommit: (q: number) => void }) {
  const [draft, setDraft] = useState<string | null>(null)
  const commit = () => {
    if (draft === null) return
    const n = Math.floor(Number(draft))
    setDraft(null)
    if (Number.isFinite(n) && n !== value) onCommit(Math.max(0, n))
  }
  return (
    <div className="qty">
      <button className="qty__btn" aria-label="Decrease quantity" title={value === 1 ? 'Removes the item' : ''} onClick={() => onCommit(value - 1)}>
        −
      </button>
      <input
        id="insp-qty"
        className="field qty__input"
        inputMode="numeric"
        value={draft ?? String(value)}
        onChange={(e) => setDraft(e.target.value.replace(/\D/g, ''))}
        onBlur={commit}
        onKeyDown={(e) => {
          if (e.key === 'Enter') commit()
          if (e.key === 'Escape') setDraft(null)
        }}
      />
      <button className="qty__btn" aria-label="Increase quantity" onClick={() => onCommit(value + 1)}>
        +
      </button>
    </div>
  )
}
