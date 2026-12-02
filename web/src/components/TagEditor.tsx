import { useState } from 'react'
import { TAG_CATEGORIES } from '../engine/index.ts'
import { tagState, withTagState, type TagFilters, type TagState } from '../state/shop.ts'
import { Modal } from './Modal.tsx'

const PREFIX: Record<TagState, string> = { 0: '', 1: '✓ ', 2: '✗ ' }
const NEXT: Record<TagState, TagState> = { 0: 1, 1: 2, 2: 0 }

/**
 * shop.py's tag filter panel: each tag cycles neutral → include → exclude.
 * Include = item must have at least one included tag. Exclude = item must have none.
 */
export function TagEditor({
  open,
  onClose,
  value: settings,
  onChange,
}: {
  open: boolean
  onClose: () => void
  value: TagFilters
  onChange: (v: TagFilters) => void
}) {
  const nInc = settings.tagFilters.length
  const nExc = settings.tagExcludes.length
  const allTags = Object.values(TAG_CATEGORIES).flat()
  // Categories start expanded if they have active filters; after that the user decides.
  const [openCats, setOpenCats] = useState<Set<string>>(
    () => new Set(Object.entries(TAG_CATEGORIES).filter(([, tags]) => tags.some((t) => tagState(settings, t) !== 0)).map(([c]) => c)),
  )

  return (
    <Modal
      open={open}
      title="Tag Filters"
      onClose={onClose}
      width={640}
      footer={
        <>
          <span className="muted small tag-summary">
            {[nInc && `${nInc} included`, nExc && `${nExc} excluded`].filter(Boolean).join(' / ') || 'No filters'}
          </span>
          <button className="btn btn--secondary btn--sm" onClick={() => onChange({ tagFilters: allTags, tagExcludes: [] })}>
            ☑ Include all
          </button>
          <button className="btn btn--secondary btn--sm" onClick={() => onChange({ tagFilters: [], tagExcludes: [] })}>
            ✕ Clear all
          </button>
          <button className="btn btn--sm" onClick={onClose}>
            Done
          </button>
        </>
      }
    >
      <p className="muted small tag-help">
        Click a tag to cycle: <span className="tag-state-1">✓ include</span> → <span className="tag-state-2">✗ exclude</span> → off.
        With any tag included, items need at least one included tag.
      </p>
      {Object.entries(TAG_CATEGORIES).map(([cat, tags]) => {
        const inc = tags.filter((t) => tagState(settings, t) === 1).length
        const exc = tags.filter((t) => tagState(settings, t) === 2).length
        return (
          <details
            key={cat}
            className="tag-cat"
            open={openCats.has(cat)}
            onToggle={(e) => {
              const isOpen = e.currentTarget.open
              setOpenCats((prev) => {
                const next = new Set(prev)
                if (isOpen) next.add(cat)
                else next.delete(cat)
                return next
              })
            }}
          >
            <summary className="tag-cat__header">
              <span>{cat}</span>
              <span className="warn small">{[inc && `${inc} incl`, exc && `${exc} excl`].filter(Boolean).join(' / ')}</span>
            </summary>
            <div className="tag-grid">
              {tags.map((t) => {
                const s = tagState(settings, t)
                return (
                  <button
                    key={t}
                    className={`tag-btn tag-state-${s}`}
                    aria-label={`${t}: ${['off', 'included', 'excluded'][s]}`}
                    onClick={() => onChange(withTagState({ tagFilters: settings.tagFilters, tagExcludes: settings.tagExcludes }, t, NEXT[s]))}
                  >
                    {PREFIX[s]}
                    {t}
                  </button>
                )
              })}
            </div>
          </details>
        )
      })}
    </Modal>
  )
}
