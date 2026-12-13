import { useEffect, useRef } from 'react'

/** The parts of a key event that decide whether Esc should close a dialog. */
export interface EscapeKeyEvent {
  key: string
  defaultPrevented: boolean
  isComposing?: boolean
  target: EventTarget | null
}

interface ElementLike {
  closest(selector: string): unknown
  matches(selector: string): boolean
  isContentEditable?: boolean
}

const isElementLike = (target: unknown): target is ElementLike =>
  !!target && typeof (target as ElementLike).closest === 'function' && typeof (target as ElementLike).matches === 'function'

/**
 * Whether this key press should close the open dialog: Esc that nothing else has handled,
 * and not typed into a text field inside a dialog (there Esc belongs to the field: cancel a
 * rename, close a suggestion list).
 */
export function shouldCloseOnEscape(event: EscapeKeyEvent): boolean {
  if (event.key !== 'Escape' || event.defaultPrevented || event.isComposing) return false
  const target = event.target
  if (isElementLike(target) && target.closest('[role="dialog"]') && (target.matches('input, textarea, select') || target.isContentEditable)) return false
  return true
}

/**
 * Esc closes a dialog even when keyboard focus is outside it: a dialog opened from the
 * ribbon leaves focus on the grid, where the dialog's own key handler never sees the key.
 *
 * Listens on the window in the bubble phase, so anything inside the dialog that handles
 * Esc first (a menu, a nested form) and stops the event keeps it.
 */
export function useEscapeToClose(onClose: () => void, active = true): void {
  const latest = useRef(onClose)
  latest.current = onClose
  useEffect(() => {
    if (!active) return
    const onKeyDown = (event: KeyboardEvent) => {
      if (!shouldCloseOnEscape(event)) return
      event.preventDefault()
      latest.current()
    }
    window.addEventListener('keydown', onKeyDown)
    return () => window.removeEventListener('keydown', onKeyDown)
  }, [active])
}
