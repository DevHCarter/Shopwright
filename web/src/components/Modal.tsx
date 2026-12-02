import { useEffect, useRef, type ReactNode } from 'react'

interface ModalProps {
  open: boolean
  title: string
  onClose: () => void
  children: ReactNode
  /** Buttons row at the bottom. */
  footer?: ReactNode
  width?: number
  /** Set false for prompts that need an explicit choice (Escape won't close). */
  dismissable?: boolean
}

/**
 * Pixel-styled dialog using the browser's native <dialog> element, which traps keyboard
 * focus inside and closes on Escape.
 */
export function Modal({ open, title, onClose, children, footer, width = 420, dismissable = true }: ModalProps) {
  const ref = useRef<HTMLDialogElement>(null)

  useEffect(() => {
    const d = ref.current
    if (!d) return
    if (open && !d.open) d.showModal()
    if (!open && d.open) d.close()
  }, [open])

  return (
    <dialog
      ref={ref}
      className="modal px"
      style={{ width }}
      aria-label={title}
      onCancel={(e) => {
        e.preventDefault() // we control closing through `open`
        if (dismissable) onClose()
      }}
      onMouseDown={(e) => {
        if (dismissable && e.target === e.currentTarget) onClose() // click on the backdrop
      }}
    >
      {open && (
        <>
          <div className="modal__header">
            <h2 className="modal__title">{title}</h2>
            {dismissable && (
              <button className="modal__close" aria-label="Close" onClick={onClose}>
                ✕
              </button>
            )}
          </div>
          <div className="modal__body">{children}</div>
          {footer && <div className="modal__footer">{footer}</div>}
        </>
      )}
    </dialog>
  )
}
