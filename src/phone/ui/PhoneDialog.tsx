/**
 * A modal sheet for the phone layout: slides up from the bottom (or fills the screen),
 * named by its heading, takes focus when it opens, keeps Tab inside, closes on Esc and
 * the close button, and gives focus back to whatever opened it.
 */
import { type ReactNode, useEffect, useId, useRef } from 'react'
import { PhIcon } from './icons'

export interface PhoneDialogProps {
  title: string
  onClose: () => void
  children: ReactNode
  /** Full screen instead of a sheet from the bottom. */
  full?: boolean
  className?: string
  /** Extra buttons beside the close button. */
  actions?: ReactNode
  /** The element to focus first (default: the first control in the body, else the close button). */
  initialFocus?: () => HTMLElement | null
}

const FOCUSABLE = 'button:not([disabled]), [href], input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])'

export function PhoneDialog({ title, onClose, children, full, className, actions, initialFocus }: PhoneDialogProps) {
  const ref = useRef<HTMLDivElement>(null)
  const id = useId()
  const close = useRef(onClose)
  close.current = onClose

  useEffect(() => {
    const opener = document.activeElement instanceof HTMLElement ? document.activeElement : null
    const root = ref.current
    const first = initialFocus?.() ?? root?.querySelector<HTMLElement>(`.ph-dialog__body ${FOCUSABLE}`) ?? root?.querySelector<HTMLElement>(FOCUSABLE)
    first?.focus({ preventScroll: true })
    return () => {
      if (opener && opener.isConnected) opener.focus({ preventScroll: true })
    }
    // Focus moves once, when the dialog opens.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [])

  return (
    <div className="ph-scrim" onPointerDown={(event) => { if (event.target === event.currentTarget) onClose() }}>
      <div
        ref={ref}
        className={`ph-dialog${full ? ' ph-dialog--full' : ''}${className ? ` ${className}` : ''}`}
        role="dialog"
        aria-modal="true"
        aria-labelledby={id}
        onKeyDown={(event) => {
          if (event.key === 'Escape' && !event.defaultPrevented) {
            event.preventDefault()
            event.stopPropagation()
            close.current()
            return
          }
          if (event.key !== 'Tab') return
          const items = [...(ref.current?.querySelectorAll<HTMLElement>(FOCUSABLE) ?? [])].filter((el) => el.offsetParent !== null || el === document.activeElement)
          if (!items.length) return
          const firstItem = items[0]
          const lastItem = items[items.length - 1]
          if (event.shiftKey && document.activeElement === firstItem) {
            event.preventDefault()
            lastItem.focus()
          } else if (!event.shiftKey && document.activeElement === lastItem) {
            event.preventDefault()
            firstItem.focus()
          }
        }}
      >
        <div className="ph-dialog__head">
          <h2 id={id} className="ph-dialog__title">{title}</h2>
          {actions}
          <button type="button" className="ph-button ph-button--icon" aria-label="Close" title="Close" onClick={onClose}><PhIcon.Close /></button>
        </div>
        <div className="ph-dialog__body">{children}</div>
      </div>
    </div>
  )
}
