// Read-only details of a database item (Item Gallery and Sell Item), in the inspector style.

import type { ReactNode } from 'react'
import { rarityClass, type Item } from '../engine/index.ts'
import { Description, showWeight, titleCase, useItemText } from './Inspector.tsx'

export function ItemDetails({ item, children, title = 'Item Details' }: { item: Item | null; children?: ReactNode; title?: string }) {
  const text = useItemText(item?.id)
  if (!item) {
    return (
      <aside className="panel px inspector" aria-label={title}>
        <h2 className="panel__title">{title}</h2>
        <p className="muted italic">Select an item to see its details.</p>
      </aside>
    )
  }
  const source = [item.source, item.page && `p. ${item.page}`].filter(Boolean).join(' ')
  const stats = (
    [
      ['Price', item.value || '—'],
      ['Attunement', item.attunement || 'None'],
      ['Weight', showWeight(item.weight)],
      ['Damage', item.damage],
      ['Properties', item.properties],
      ['Mastery', item.mastery.replace(/^Mastery:\s*/, '')],
    ] as [string, string][]
  ).filter(([, v]) => v)
  return (
    <aside className="panel px inspector" aria-label={title}>
      <h2 className={'inspector__name ' + rarityClass(item.rarity)}>{item.name}</h2>
      <div className="muted italic">{[item.type, titleCase(item.rarity), source].filter(Boolean).join(' · ')}</div>
      <div className="stat-grid">
        {stats.map(([label, value]) => (
          <div key={label} className={'stat' + (value.length > 24 ? ' stat--wide' : '')}>
            <div className="muted">{label}</div>
            <div className="bold">{value}</div>
          </div>
        ))}
      </div>
      {children}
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
      <div className="muted small">ID {item.id}</div>
    </aside>
  )
}
