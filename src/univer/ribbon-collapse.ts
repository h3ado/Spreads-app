/**
 * Clicking the ribbon tab that is already open hides the ribbon's buttons, as in Excel; clicking
 * any tab brings them back. View state only: `data-ribbon-collapsed` on <html>, and one CSS rule
 * (ribbon-excel.css) hides the toolbar under the tabs. The grid takes the room.
 */
import type { IDisposable } from '@univerjs/presets'

const TABS = '[data-u-comp=ribbon-header-menu]'

export function installRibbonCollapse(): IDisposable {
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
    const label = labelOf(tab)
    if (!label) return
    if (open === null) {
      // Nothing clicked yet: the first tab is the open one.
      const first = tab.closest(TABS)?.querySelector<HTMLElement>('[role=tab], button')
      open = first ? labelOf(first) : label
    }
    if (label === open) root.toggleAttribute('data-ribbon-collapsed')
    else {
      open = label
      root.removeAttribute('data-ribbon-collapsed')
    }
    // The grid measures its room on resize.
    requestAnimationFrame(() => window.dispatchEvent(new Event('resize')))
  }
  document.addEventListener('click', onClick, true)
  return {
    dispose: () => {
      document.removeEventListener('click', onClick, true)
      root.removeAttribute('data-ribbon-collapsed')
    },
  }
}
