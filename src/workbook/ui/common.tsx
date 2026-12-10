import { type ReactNode, useEffect, useRef } from 'react'
import type { WorkbookServices } from '../services'

export interface DialogProps {
  services: WorkbookServices
}

/** A modal frame: Escape and the backdrop close it; focus starts inside. */
export function Dialog({ title, onClose, children, footer, className, labelledBy }: { title: ReactNode; onClose: () => void; children: ReactNode; footer?: ReactNode; className?: string; labelledBy?: string }) {
  const ref = useRef<HTMLDivElement>(null)
  useEffect(() => {
    const onKey = (event: KeyboardEvent) => {
      if (event.key === 'Escape') {
        event.preventDefault()
        event.stopPropagation()
        onClose()
      }
    }
    window.addEventListener('keydown', onKey, true)
    const first = ref.current?.querySelector<HTMLElement>('[data-autofocus], input, select, button.wb-primary, button')
    first?.focus()
    return () => window.removeEventListener('keydown', onKey, true)
  }, [onClose])
  return (
    <div className="wb-overlay" onMouseDown={(event) => event.target === event.currentTarget && onClose()}>
      <div ref={ref} className={`wb-dialog${className ? ` ${className}` : ''}`} role="dialog" aria-modal="true" aria-label={typeof title === 'string' ? title : labelledBy}>
        <div className="wb-dialog__head">
          <span>{title}</span>
          <button type="button" className="wb-link" aria-label="Close" onClick={onClose}>✕</button>
        </div>
        <div className="wb-dialog__body">{children}</div>
        {footer && <div className="wb-dialog__foot">{footer}</div>}
      </div>
    </div>
  )
}

export function formatTime(ms: number): string {
  const date = new Date(ms)
  const today = new Date()
  const sameDay = date.toDateString() === today.toDateString()
  return sameDay ? date.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit', second: '2-digit' }) : date.toLocaleString([], { month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit' })
}

export function formatSize(chars: number): string {
  if (chars < 1024) return `${chars} B`
  if (chars < 1024 * 1024) return `${(chars / 1024).toFixed(1)} KB`
  return `${(chars / 1024 / 1024).toFixed(1)} MB`
}
