import { useEffect, useLayoutEffect, useRef, useState } from 'react'

export interface MenuEntry {
  label: string
  onSelect: () => void
  disabled?: boolean
  danger?: boolean
}

interface ContextMenuProps {
  x: number
  y: number
  entries: (MenuEntry | 'separator')[]
  onClose: () => void
}

/** Right-click menu at the mouse position. Closes on click elsewhere, Escape, scroll or resize. */
export function ContextMenu({ x, y, entries, onClose }: ContextMenuProps) {
  const ref = useRef<HTMLDivElement>(null)
  const [pos, setPos] = useState({ x, y })

  // Keep the menu inside the window
  useLayoutEffect(() => {
    const el = ref.current
    if (!el) return
    const r = el.getBoundingClientRect()
    setPos({
      x: Math.min(x, window.innerWidth - r.width - 4),
      y: Math.min(y, window.innerHeight - r.height - 4),
    })
    el.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus()
  }, [x, y])

  useEffect(() => {
    const close = (e: Event) => {
      if (e.type === 'mousedown' && ref.current?.contains(e.target as Node)) return
      onClose()
    }
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose()
    }
    window.addEventListener('mousedown', close)
    window.addEventListener('resize', close)
    window.addEventListener('scroll', close, true)
    window.addEventListener('keydown', onKey)
    return () => {
      window.removeEventListener('mousedown', close)
      window.removeEventListener('resize', close)
      window.removeEventListener('scroll', close, true)
      window.removeEventListener('keydown', onKey)
    }
  }, [onClose])

  return (
    <div ref={ref} className="ctx-menu px" role="menu" style={{ left: pos.x, top: pos.y }}>
      {entries.map((e, i) =>
        e === 'separator' ? (
          <div key={i} className="ctx-menu__sep" role="separator" />
        ) : (
          <button
            key={i}
            role="menuitem"
            className={'ctx-menu__item' + (e.danger ? ' ctx-menu__item--danger' : '')}
            disabled={e.disabled}
            onClick={() => {
              onClose()
              e.onSelect()
            }}
          >
            {e.label}
          </button>
        ),
      )}
    </div>
  )
}
