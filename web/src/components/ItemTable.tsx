import { useEffect, useRef } from 'react'
import { applyPriceMod, rarityClass, type ShopItem } from '../engine/index.ts'
import type { SortColumn, SortState } from '../state/shop.ts'

interface ItemTableProps {
  /** Already filtered and sorted. */
  items: ShopItem[]
  sort: SortState
  onSort: (column: SortColumn) => void
  selectedName: string | null
  onSelect: (name: string) => void
  onToggleLock: (name: string) => void
  onContextMenu: (name: string, x: number, y: number) => void
  priceMod: number
  showStapleIndicators: boolean
  /** App Settings → Table Display */
  showQuantity: boolean
  showMarket: boolean
  emptyMessage: string
}

const COLUMNS: { key: SortColumn; label: string; className?: string }[] = [
  { key: 'name', label: 'Name' },
  { key: 'rarity', label: 'Rarity', className: 'c' },
  { key: 'cost', label: 'Cost', className: 'c' },
  { key: 'market', label: 'DMG Price Range', className: 'c' },
  { key: 'quantity', label: 'Qty', className: 'c' },
  { key: 'locked', label: 'Lock', className: 'c' },
]

export const formatMarket = (n: number | null) => (n == null ? '—' : `${n.toLocaleString('en-US')} gp`)
const titleCase = (s: string) => s.replace(/\b\w/g, (c) => c.toUpperCase())

export function ItemTable(p: ItemTableProps) {
  const wrapRef = useRef<HTMLDivElement>(null)
  const columns = COLUMNS.filter((c) => (c.key !== 'quantity' || p.showQuantity) && (c.key !== 'market' || p.showMarket))

  // Keep the selected row visible (e.g. after arrow keys or a reroll)
  useEffect(() => {
    if (!p.selectedName) return
    const row = wrapRef.current?.querySelector<HTMLElement>(`[data-name="${CSS.escape(p.selectedName)}"]`)
    row?.scrollIntoView({ block: 'nearest' })
  }, [p.selectedName])

  const move = (delta: number) => {
    if (!p.items.length) return
    const idx = p.items.findIndex((i) => i.name === p.selectedName)
    const next = idx < 0 ? 0 : Math.max(0, Math.min(p.items.length - 1, idx + delta))
    p.onSelect(p.items[next].name)
  }

  return (
    <div
      ref={wrapRef}
      className="table-wrap px"
      tabIndex={0}
      aria-label="Shop inventory"
      onKeyDown={(e) => {
        if (e.key === 'ArrowDown') {
          e.preventDefault()
          move(1)
        } else if (e.key === 'ArrowUp') {
          e.preventDefault()
          move(-1)
        }
      }}
    >
      <table className="item-table">
        <thead>
          <tr>
            {columns.map((c) => (
              <th
                key={c.key}
                className={c.className}
                aria-sort={p.sort.column === c.key ? (p.sort.ascending ? 'ascending' : 'descending') : undefined}
              >
                <button className="th-btn" onClick={() => p.onSort(c.key)}>
                  {c.label}
                  {p.sort.column === c.key ? (p.sort.ascending ? ' ▴' : ' ▾') : ''}
                </button>
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {p.items.length === 0 ? (
            <tr>
              <td colSpan={columns.length} className="item-table__empty">
                {p.emptyMessage}
              </td>
            </tr>
          ) : (
            p.items.map((item) => {
              const rc = rarityClass(item.rarity)
              const indicator =
                p.showStapleIndicators && item.stapleType === 'staple' ? '✦ ' : p.showStapleIndicators && item.stapleType === 'semi' ? '✧ ' : ''
              const cls = ['row', item.locked ? 'row--locked' : '', item.name === p.selectedName ? 'row--selected' : ''].join(' ')
              return (
                <tr
                  key={item.name}
                  data-name={item.name}
                  className={cls}
                  aria-selected={item.name === p.selectedName}
                  onClick={() => p.onSelect(item.name)}
                  onDoubleClick={() => p.onToggleLock(item.name)}
                  onContextMenu={(e) => {
                    e.preventDefault()
                    p.onSelect(item.name)
                    p.onContextMenu(item.name, e.clientX, e.clientY)
                  }}
                >
                  <td className={rc}>
                    {indicator && <span className="staple-mark" title={item.stapleType === 'staple' ? 'Staple' : 'Semi-staple'}>{indicator}</span>}
                    {item.name}
                  </td>
                  <td className={'c ' + rc}>{titleCase(item.rarity)}</td>
                  <td className="c">{applyPriceMod(item.costGiven, p.priceMod)}</td>
                  {p.showMarket && <td className="c">{formatMarket(item.marketPrice)}</td>}
                  {p.showQuantity && <td className="c">{item.quantity}</td>}
                  <td className={'c ' + (item.locked ? 'accent' : 'muted')} title={item.locked ? 'Locked' : 'Unlocked'}>
                    {item.locked ? '◆' : '◇'}
                  </td>
                </tr>
              )
            })
          )}
        </tbody>
      </table>
    </div>
  )
}
