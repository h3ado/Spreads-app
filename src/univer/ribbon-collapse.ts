/**
 * Clicking the ribbon tab that is already open hides the ribbon's buttons, as in Excel; clicking
 * any tab brings them back. View state only: `data-ribbon-collapsed` on <html>, and one CSS rule
 * (ribbon-excel.css) hides the toolbar under the tabs. The grid takes the room.
 */
import type { IDisposable } from '@univerjs/presets'

const TABS = '[data-u-comp=ribbon-header-menu]'

const INSTALLED = Symbol.for('spreads.ribbon-collapse')
const HANDLED = Symbol.for('spreads.ribbon-collapse.handled')

export function installRibbonCollapse(): IDisposable {
  // Only ever one listener: a second one (the app set up again without a reload) would undo
  // every toggle the first makes.
  const slot = window as unknown as Record<symbol, IDisposable | undefined>
  slot[INSTALLED]?.dispose()
  /** The label of the tab whose buttons are showing; null until a tab is clicked (then the first tab is). */
  let open: string | null = null
  const root = document.documentElement
  /** True while the click being handled is the one sent for a pointer press. */
  let byPointer = false
  const tabOf = (target: EventTarget | null): HTMLElement | null => {
    const el = target instanceof Element ? target : null
    const header = el?.closest(TABS)
    if (!el || !header) return null
    return el.closest<HTMLElement>('[role=tab], button, [data-u-comp=ribbon-group-btn]') ?? null
  }
  const labelOf = (tab: HTMLElement) => (tab.textContent ?? '').trim()
  const onClick = (event: MouseEvent) => {
    const tab = tabOf(event.target)
    if (!tab) return
    // One click, one change, however many copies of this listener a hot reload has left behind.
    const seen = event as MouseEvent & { [HANDLED]?: boolean }
    if (seen[HANDLED]) return
    seen[HANDLED] = true
    const label = labelOf(tab)
    if (!label) return
    // The tab Univer marks as selected is the open one (it is marked before this click changes it).
    const selected = tab.closest(TABS)?.querySelector<HTMLElement>('[role=tab][aria-selected=true]')
    if (selected) open = labelOf(selected)
    else if (open === null) open = label
    const was = root.hasAttribute('data-ribbon-collapsed')
    // Only a pointer click on the open tab puts the tools away: Enter on a tab reached with the
    // arrow keys (already selected by then) must open it, not close it.
    if (label === open) { if (byPointer) root.toggleAttribute('data-ribbon-collapsed'); else root.removeAttribute('data-ribbon-collapsed') }
    else {
      open = label
      root.removeAttribute('data-ribbon-collapsed')
    }
    // The grid measures its room on resize: only when the tools really came or went. A plain tab
    // switch must not pay for a whole-window layout.
    if (root.hasAttribute('data-ribbon-collapsed') !== was) requestAnimationFrame(() => window.dispatchEvent(new Event('resize')))
  }
  /**
   * A tab answers on press, not on release. Univer switches tabs on `click`, which arrives only
   * when the button comes back up (often 80 to 120 ms later), and drawing a big tab's buttons
   * takes another 150 ms or so. So on pointer-down the tab is marked at once (its underline moves
   * in the same frame, ribbon-excel.css) and the click is sent straight away; the real click that
   * follows the release is swallowed.
   */
  let pressed: HTMLElement | null = null
  const clearPending = () => root.querySelectorAll('[data-tab-pending]').forEach((el) => el.removeAttribute('data-tab-pending'))
  const onDown = (event: PointerEvent) => {
    if (event.button !== 0 || event.ctrlKey || event.metaKey || event.shiftKey || event.altKey) return
    const tab = tabOf(event.target)
    if (!tab || tab.getAttribute('role') !== 'tab') return
    pressed = tab
    clearPending()
    if (tab.getAttribute('aria-selected') !== 'true') {
      tab.setAttribute('data-tab-pending', '')
      tab.closest(TABS)?.setAttribute('data-tabs-pending', '')
    }
    // After this frame has shown the mark, do the switch.
    requestAnimationFrame(() => {
      byPointer = true
      try {
        tab.click()
      } finally {
        byPointer = false
      }
      requestAnimationFrame(() => {
        clearPending()
        root.querySelectorAll('[data-tabs-pending]').forEach((el) => el.removeAttribute('data-tabs-pending'))
      })
    })
  }
  const swallow = (event: MouseEvent) => {
    // The click the browser sends on release, for a tab already handled on press (ours is not trusted).
    if (!event.isTrusted || !pressed) return
    const tab = tabOf(event.target)
    const same = tab === pressed
    pressed = null
    if (!same) return
    event.preventDefault()
    event.stopImmediatePropagation()
  }
  document.addEventListener('pointerdown', onDown, true)
  document.addEventListener('click', swallow, true)
  document.addEventListener('click', onClick, true)
  const handle: IDisposable = {
    dispose: () => {
      document.removeEventListener('click', onClick, true)
      document.removeEventListener('click', swallow, true)
      document.removeEventListener('pointerdown', onDown, true)
      root.removeAttribute('data-ribbon-collapsed')
      if (slot[INSTALLED] === handle) slot[INSTALLED] = undefined
    },
  }
  slot[INSTALLED] = handle
  return handle
}
