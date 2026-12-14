/**
 * Keyboard movement between the app's main areas, as in Excel: F6 moves focus
 * forward (Shift+F6 back) through
 *
 *   grid → sheet tabs and status bar → each open panel → app bar → ribbon → formula bar → grid
 *
 * Panels are the app's side panels and non-modal dialogs that are on screen.
 * Modal dialogs keep F6 to themselves (focus stays inside them).
 *
 * Focus return: when a dialog, menu or panel that held focus closes and focus
 * falls back to the page body, it goes back to where it was before the dialog
 * opened (usually the grid).
 */

const GRID_EDITOR_ID = '__editor___INTERNAL_EDITOR__DOCS_NORMAL'

export type Landmark = 'grid' | 'status' | 'panel' | 'appbar' | 'ribbon' | 'formula'

export const LANDMARK_ORDER: Landmark[] = ['grid', 'status', 'panel', 'appbar', 'ribbon', 'formula']

/** Containers that are a "panel" for F6 and for focus return. */
const PANEL_SELECTOR = [
  '[role=complementary][aria-label]',
  'section[data-u-comp=sidebar][aria-expanded=true]',
  '[role=dialog]:not([aria-modal=true])',
].join(', ')
const POPUP_SELECTOR = `${PANEL_SELECTOR}, [role=dialog], [role=menu], [role=listbox], [data-radix-popper-content-wrapper]`

const FOCUSABLE = 'button:not([disabled]), [href], input:not([disabled]):not([type=hidden]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"]), [contenteditable=true]'

function visible(el: Element): boolean {
  const box = (el as HTMLElement).getBoundingClientRect?.()
  return !!box && box.width > 0 && box.height > 0 && getComputedStyle(el).visibility !== 'hidden'
}

export function gridEditor(): HTMLElement | null {
  return document.getElementById(GRID_EDITOR_ID)
}

/** Puts keyboard focus on the grid (the active cell keeps its place). */
export function focusGrid(): boolean {
  const editor = gridEditor()
  if (!editor) return false
  editor.focus({ preventScroll: true })
  return document.activeElement === editor
}

function firstFocusable(root: Element): HTMLElement | null {
  // Resize handles (role=separator) are focusable but not where anyone wants to land.
  const usable = (el: Element) => visible(el) && el.getAttribute('role') !== 'separator'
  if (root.matches(FOCUSABLE) && usable(root)) return root as HTMLElement
  for (const el of root.querySelectorAll<HTMLElement>(FOCUSABLE)) if (usable(el)) return el
  return null
}

function panels(): HTMLElement[] {
  return [...document.querySelectorAll<HTMLElement>(PANEL_SELECTOR)].filter((el) => visible(el) && !!firstFocusable(el) && !el.parentElement?.closest(PANEL_SELECTOR))
}

/** The elements of one landmark, in order (several for panels). */
function targets(landmark: Landmark): HTMLElement[] {
  const one = (el: Element | null | undefined) => (el && visible(el) ? [el as HTMLElement] : [])
  switch (landmark) {
    case 'grid': {
      // The editor that takes the grid's keys is a 1-pixel hidden element: test the canvas for visibility.
      const editor = gridEditor()
      return editor && one(document.querySelector('canvas[id^=univer-sheet-main-canvas]')).length ? [editor] : []
    }
    case 'status': {
      const bar = document.querySelector('[data-u-comp=slide-tab-bar]')?.closest('footer')
      return bar ? one(bar.querySelector('[role=tab][aria-selected=true]') ?? firstFocusable(bar)) : []
    }
    case 'panel': return panels()
    case 'appbar': return one(document.querySelector('.app-bar__actions button'))
    case 'ribbon': return one(document.querySelector('[data-u-comp=ribbon-header-menu] [role=tab][aria-selected=true]'))
    case 'formula': return one(document.querySelector('[data-u-comp=defined-name] input'))
  }
}

/** The landmark (and panel index) that holds an element. */
export function landmarkOf(el: Element | null): { landmark: Landmark; index: number } | null {
  if (!el || el === document.body) return null
  if (el.id === GRID_EDITOR_ID || el.closest('canvas[id^=univer-sheet-main-canvas]')) return { landmark: 'grid', index: 0 }
  const list = panels()
  const panelIndex = list.findIndex((p) => p.contains(el))
  if (panelIndex >= 0) return { landmark: 'panel', index: panelIndex }
  if (el.closest('footer')?.querySelector('[data-u-comp=slide-tab-bar]')) return { landmark: 'status', index: 0 }
  if (el.closest('.app-bar')) return { landmark: 'appbar', index: 0 }
  if (el.closest('[data-u-comp=ribbon-header-menu], [data-u-comp=ribbon-toolbar], [data-u-comp=ribbon-grid-toolbar]')) return { landmark: 'ribbon', index: 0 }
  if (el.closest('[data-u-comp=formula-bar]')) return { landmark: 'formula', index: 0 }
  return null
}

/** Moves focus to the next (or previous) landmark; returns the one now focused. */
export function cycleLandmark(backwards = false): Landmark | null {
  const stops: Array<{ landmark: Landmark; el: HTMLElement }> = []
  for (const landmark of LANDMARK_ORDER) for (const el of targets(landmark)) stops.push({ landmark, el })
  if (!stops.length) return null
  const here = landmarkOf(document.activeElement)
  let at = -1
  if (here) {
    const same = stops.map((s, i) => ({ s, i })).filter(({ s }) => s.landmark === here.landmark)
    at = same[here.landmark === 'panel' ? Math.min(here.index, same.length - 1) : 0]?.i ?? -1
  }
  const step = backwards ? -1 : 1
  const start = at < 0 ? (backwards ? 0 : stops.length - 1) : at
  for (let n = 1; n <= stops.length; n++) {
    const stop = stops[(start + step * n + stops.length * n) % stops.length]
    const target = stop.landmark === 'panel' ? firstFocusable(stop.el) : stop.el
    if (!target) continue
    if (stop.landmark === 'grid') focusGrid()
    else target.focus()
    if (document.activeElement === target || (stop.landmark === 'grid' && document.activeElement === gridEditor())) return stop.landmark
  }
  return null
}

/**
 * Installs F6 / Shift+F6 and focus return. Listens on the window in the capture
 * phase so the grid's own key handling never sees F6.
 */
export function installLandmarks(): () => void {
  const onKeyDown = (event: KeyboardEvent) => {
    if (event.key !== 'F6' || event.altKey || event.ctrlKey || event.metaKey) return
    // A modal dialog keeps focus inside itself.
    if (document.activeElement?.closest('[role=dialog][aria-modal=true]')) return
    event.preventDefault()
    event.stopPropagation()
    cycleLandmark(event.shiftKey)
  }
  window.addEventListener('keydown', onKeyDown, true)

  // Focus return. `before` is the last element focused outside any popup.
  let before: HTMLElement | null = null
  let container: Element | null = null
  let timer: ReturnType<typeof setInterval> | null = null
  const stopWatching = () => {
    if (timer) clearInterval(timer)
    timer = null
    container = null
  }
  const watch = () => {
    // The popup is gone (or hidden) and focus fell to the page: put it back.
    if (container && (!container.isConnected || !visible(container))) {
      const lost = !document.activeElement || document.activeElement === document.body
      stopWatching()
      if (!lost) return
      // An auto-hiding file bar would stay out on focus; the grid is where Excel puts you after a pane closes.
      const inHidingBar = !!before?.closest('.app--autohide .app-bar')
      if (before?.isConnected && visible(before) && before.id !== GRID_EDITOR_ID && !inHidingBar) before.focus()
      else focusGrid()
    }
  }
  const onFocusIn = (event: FocusEvent) => {
    const target = event.target as HTMLElement | null
    if (!target || target === document.body) return
    const popup = target.closest(POPUP_SELECTOR)
    if (popup) {
      if (container !== popup) {
        stopWatching()
        container = popup
        timer = setInterval(watch, 150)
      }
    } else {
      stopWatching()
      before = target
    }
  }
  document.addEventListener('focusin', onFocusIn)

  return () => {
    window.removeEventListener('keydown', onKeyDown, true)
    document.removeEventListener('focusin', onFocusIn)
    stopWatching()
  }
}
