/**
 * Which layout the app shows: the desktop one (file bar, ribbon, formula bar, Univer's
 * sheet tabs) or the phone one (src/phone/ui: a compact top bar, a bottom sheet of tools,
 * a sheet strip, touch gestures on the grid, panels full screen).
 *
 * Auto picks the phone layout when the viewport is narrow (≤ 640 CSS px) AND the primary
 * pointer is coarse (a finger), so a narrow desktop window keeps the desktop layout and a
 * wide tablet too. Customise › Layout can force either one (ui-settings `layout`).
 *
 * In the entry chunk and tiny: the decision, a watcher on the two media queries and the
 * setting, and `data-layout` on <html> (app.css hides the desktop chrome from it before
 * the phone chunk arrives). The phone UI itself is a lazy chunk loaded only when needed.
 */
import { getUiSettings, type LayoutSetting, onUiSettings } from '../app/ui-settings'

export type Layout = 'desktop' | 'phone'

/** Widest viewport (CSS px) Auto still treats as a phone. */
export const PHONE_MAX_WIDTH = 640

/** The layout for a setting, a viewport width (CSS px) and whether the primary pointer is coarse. */
export function decideLayout(setting: LayoutSetting, width: number, coarsePointer: boolean): Layout {
  if (setting === 'phone') return 'phone'
  if (setting === 'desktop') return 'desktop'
  return Number.isFinite(width) && width > 0 && width <= PHONE_MAX_WIDTH && coarsePointer ? 'phone' : 'desktop'
}

const NARROW_QUERY = `(max-width: ${PHONE_MAX_WIDTH}px)`
const COARSE_QUERY = '(pointer: coarse)'

type Listener = (layout: Layout) => void
const listeners = new Set<Listener>()
let current: Layout | null = null
let started = false

function media(query: string): MediaQueryList | null {
  return typeof window !== 'undefined' && typeof window.matchMedia === 'function' ? window.matchMedia(query) : null
}

/** Works the layout out from the setting and the page's media queries. */
export function measureLayout(setting: LayoutSetting = getUiSettings().layout): Layout {
  if (setting !== 'auto') return decideLayout(setting, 0, false)
  const narrow = media(NARROW_QUERY)
  const coarse = media(COARSE_QUERY)
  // matchMedia gives the width test in CSS px already; innerWidth is the fallback.
  const width = narrow ? (narrow.matches ? PHONE_MAX_WIDTH : PHONE_MAX_WIDTH + 1) : typeof window !== 'undefined' ? window.innerWidth : 0
  return decideLayout(setting, width, !!coarse?.matches)
}

function mark(layout: Layout): void {
  if (typeof document === 'undefined') return
  if (layout === 'phone') document.documentElement.dataset.layout = 'phone'
  else delete document.documentElement.dataset.layout
}

function update(): void {
  const next = measureLayout()
  if (next === current) return
  current = next
  mark(next)
  for (const listener of [...listeners]) listener(next)
}

/** Starts following the setting and the media queries (once; before the first paint). */
export function startLayoutWatch(): Layout {
  if (!started) {
    started = true
    media(NARROW_QUERY)?.addEventListener('change', update)
    media(COARSE_QUERY)?.addEventListener('change', update)
    onUiSettings((next, previous) => {
      if (next.layout !== previous.layout) update()
    })
  }
  update()
  return current ?? 'desktop'
}

/** The layout in effect now. */
export function getLayout(): Layout {
  return current ?? measureLayout()
}

/** For useSyncExternalStore. */
export function subscribeLayout(onChange: () => void): () => void {
  const listener: Listener = () => onChange()
  listeners.add(listener)
  return () => {
    listeners.delete(listener)
  }
}

/** True when the phone layout is showing (features that open panels or dialogs can adapt). */
export function isPhoneLayout(): boolean {
  return getLayout() === 'phone'
}
