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
    if (label === open) root.toggleAttribute('data-ribbon-collapsed')
    else {
      open = label
      root.removeAttribute('data-ribbon-collapsed')
    }
    // The grid measures its room on resize.
    requestAnimationFrame(() => window.dispatchEvent(new Event('resize')))
  }
  document.addEventListener('click', onClick, true)
  const handle: IDisposable = {
    dispose: () => {
      document.removeEventListener('click', onClick, true)
      root.removeAttribute('data-ribbon-collapsed')
      if (slot[INSTALLED] === handle) slot[INSTALLED] = undefined
    },
  }
  slot[INSTALLED] = handle
  return handle
}
