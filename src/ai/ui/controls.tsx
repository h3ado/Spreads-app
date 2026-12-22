/**
 * Small shared pieces of the Assistant panel: the segmented control, status chips, the spinner,
 * line glyphs, a sideways-scrolling box, and the hooks for popups, scrolling and late icon art.
 * Used by Panel.tsx, DockTools.tsx, Header.tsx and the task and audit views; imports none of them.
 */
import { type DependencyList, type KeyboardEvent, type ReactElement, type ReactNode, type Ref, type RefObject, useEffect, useLayoutEffect, useRef, useState } from 'react'
import { icon, loadAllArt } from '../../icons'
import type { Item } from '../loop'
import './icons'

// ---------------------------------------------------------------- marks

export type GlyphName = 'stop' | 'chevron' | 'up' | 'down' | 'close' | 'check' | 'alert'

/** A line glyph in the text colour. */
export function Glyph({ name, size = 12 }: { name: GlyphName; size?: number }): ReactElement | null {
  return icon(`ai-glyph-${name}`, size, { className: 'ai-glyph' })
}

export function Spinner(): ReactElement {
  return <span className="ai-spin" aria-hidden="true" />
}

export type ChipTone = 'wait' | 'ok' | 'bad' | 'run' | 'quiet'

/** A state in words, with a mark whose shape (not only its colour) says which state. */
export function StatusChip({ tone, children, className, tabIndex, ref }: { tone: ChipTone; children: ReactNode; className?: string; tabIndex?: number; ref?: Ref<HTMLSpanElement> }): ReactElement {
  return (
    <span ref={ref} tabIndex={tabIndex} className={`ai-chip ai-chip--${tone}${className ? ` ${className}` : ''}`}>
      {tone !== 'quiet' && (
        <span className="ai-chip__mark" aria-hidden="true">
          {tone === 'wait' ? <span className="ai-chip__ring" /> : tone === 'run' ? <Spinner /> : <Glyph name={tone === 'ok' ? 'check' : 'alert'} size={10} />}
        </span>
      )}
      {children}
    </span>
  )
}

// ---------------------------------------------------------------- segmented control

/** A radio group drawn as segments: arrows, Home and End move and select. */
export function Segmented<T extends string>({ label, value, options, onChange }: { label: string; value: T; options: Array<[value: T, label: string]>; onChange: (value: T) => void }): ReactElement {
  const ref = useRef<HTMLDivElement>(null)
  const keys = (e: KeyboardEvent) => {
    const at = options.findIndex(([v]) => v === value)
    let next = -1
    if (e.key === 'ArrowRight' || e.key === 'ArrowDown') next = (at + 1) % options.length
    else if (e.key === 'ArrowLeft' || e.key === 'ArrowUp') next = (at - 1 + options.length) % options.length
    else if (e.key === 'Home') next = 0
    else if (e.key === 'End') next = options.length - 1
    if (next < 0) return
    e.preventDefault()
    e.stopPropagation()
    onChange(options[next][0])
    ref.current?.querySelectorAll<HTMLButtonElement>('[role=radio]')[next]?.focus()
  }
  return (
    <div ref={ref} className="ai-seg" role="radiogroup" aria-label={label} onKeyDown={keys}>
      {options.map(([v, text]) => (
        <button key={v} type="button" role="radio" aria-checked={v === value} tabIndex={v === value ? 0 : -1} className="ai-seg__item" onClick={() => onChange(v)}>{text}</button>
      ))}
    </div>
  )
}

// ---------------------------------------------------------------- scrolling

/** A box that scrolls sideways; reachable by keyboard (and named) only while its content is wider than it. */
export function ScrollX({ children }: { children: ReactNode }): ReactElement {
  const ref = useRef<HTMLDivElement>(null)
  const [wide, setWide] = useState(false)
  useEffect(() => {
    const el = ref.current
    if (!el) return
    const measure = () => setWide(el.scrollWidth > el.clientWidth + 1)
    measure()
    if (typeof ResizeObserver === 'undefined') return
    const observer = new ResizeObserver(measure)
    observer.observe(el)
    return () => observer.disconnect()
  }, [children])
  return <div ref={ref} className="ai-scroll-x" {...(wide ? { tabIndex: 0, role: 'group', 'aria-label': 'Table' } : {})}>{children}</div>
}

/** The nearest ancestor that scrolls up and down (Univer's sidebar section). */
export function scrollerOf(el: Element | null): HTMLElement | null {
  for (let box = el?.parentElement ?? null; box; box = box.parentElement) {
    const overflow = getComputedStyle(box).overflowY
    if (overflow === 'auto' || overflow === 'scroll') return box
  }
  return null
}

const NEAR_END = 120

/**
 * Keeps the newest part in view when `deps` change, but only if the view was already within
 * 120 px of the end (reading back is not pulled down) or `force` changed (a new user message, a
 * proposal that starts waiting, a form opening). The sidebar is the scrolling box. With
 * `enabled` false nothing moves (the empty state reads from its top).
 */
export function usePinToEnd(ref: RefObject<HTMLElement | null>, deps: DependencyList, force: unknown = null, enabled = true): void {
  const near = useRef(true)
  const forced = useRef(force)
  useEffect(() => {
    const box = scrollerOf(ref.current)
    if (!box) return
    const onScroll = () => {
      near.current = box.scrollHeight - box.scrollTop - box.clientHeight < NEAR_END
    }
    box.addEventListener('scroll', onScroll, { passive: true })
    return () => box.removeEventListener('scroll', onScroll)
  }, [ref])
  useLayoutEffect(() => {
    const box = scrollerOf(ref.current)
    const must = forced.current !== force
    forced.current = force
    if (enabled && box && (must || near.current)) {
      box.scrollTop = box.scrollHeight
      near.current = true
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [...deps, force])
}

/** Ids of the items that open a Claude turn: the first thinking, step, non-empty text or proposal after each user message (and at the start); never a notice. */
export function turnStarts(items: readonly Item[]): Set<string> {
  const starts = new Set<string>()
  let open = true
  for (const item of items) {
    if (item.kind === 'user') {
      open = true
      continue
    }
    if (!open || item.kind === 'notice' || (item.kind === 'text' && !item.text)) continue
    starts.add(item.id)
    open = false
  }
  return starts
}

// ---------------------------------------------------------------- popups

/**
 * While `open`: Escape closes the popup and returns focus to its trigger (caught on `window` in
 * the capture phase, before Univer's own Escape listener, so the sidebar stays open); a press
 * outside, or focus moving outside, closes it.
 */
export function useDismiss(open: boolean, wrap: RefObject<HTMLElement | null>, trigger: () => HTMLElement | null, close: () => void): void {
  const latest = useRef({ trigger, close })
  latest.current = { trigger, close }
  useEffect(() => {
    if (!open) return
    const inside = (target: EventTarget | null) => target instanceof Node && !!wrap.current?.contains(target)
    const onKey = (e: globalThis.KeyboardEvent) => {
      if (e.key !== 'Escape') return
      e.stopPropagation()
      e.preventDefault()
      latest.current.close()
      latest.current.trigger()?.focus()
    }
    const onPointer = (e: PointerEvent) => {
      if (!inside(e.target)) latest.current.close()
    }
    const onFocusOut = (e: FocusEvent) => {
      if (inside(e.target) && e.relatedTarget && !inside(e.relatedTarget)) latest.current.close()
    }
    window.addEventListener('keydown', onKey, true)
    window.addEventListener('pointerdown', onPointer, true)
    window.addEventListener('focusout', onFocusOut, true)
    return () => {
      window.removeEventListener('keydown', onKey, true)
      window.removeEventListener('pointerdown', onPointer, true)
      window.removeEventListener('focusout', onFocusOut, true)
    }
  }, [open, wrap])
}

// ---------------------------------------------------------------- icon art

let artReady = false

/** Some of the panel's icons are in the kit's lazy drawings: fetch them once and draw again when they arrive. */
export function useKitArt(): void {
  const [, setReady] = useState(artReady)
  useEffect(() => {
    if (artReady) return
    let live = true
    void loadAllArt().then(() => {
      artReady = true
      if (live) setReady(true)
    }).catch(() => undefined)
    return () => {
      live = false
    }
  }, [])
}
