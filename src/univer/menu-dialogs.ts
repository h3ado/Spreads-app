/**
 * A dialog opened from a ribbon dropdown (Finance › Build Model ▾ › Three-Statement Model…,
 * Data › Get Data ▾ › Company Financials (SEC)…) closes the dropdown first.
 *
 * Univer closes its dropdown after the menu item's command runs, but the menu then plays a
 * fade-out before it unmounts. When that animation is slow or held back (a busy main thread
 * while a lazy dialog chunk mounts, or a page that isn't painting), the menu stayed on screen
 * behind the dialog until the dialog closed. One central fix instead of one per dialog:
 * whenever a dialog appears while a menu is on screen,
 *   1. Univer's menu host closes every toolbar dropdown and context menu that is still open
 *      (`IContextMenuHostService.closeAll`, which also stops the menu returning focus to its
 *      trigger, so the dialog keeps focus), and
 *   2. menus that are closing are hidden at once and their exit animation is finished, so
 *      Radix unmounts them without waiting for the fade.
 *
 * Menus inside the dialog itself are left alone.
 */
import { IContextMenuHostService } from '@univerjs/preset-sheets-core'
import type { Univer } from '@univerjs/presets'

const MENU = '[role=menu]'
const DIALOG = '[role=dialog], [role=alertdialog]'

/** Whether the added node is, or contains, a dialog that is not part of a menu. */
export function addsDialog(node: Node): boolean {
  if (!(node instanceof Element)) return false
  // The fading copy a closed dialog leaves behind (src/app/motion.ts) is not a new dialog.
  if (node.hasAttribute('data-sa-exit')) return false
  const dialog = node.matches(DIALOG) ? node : node.querySelector(DIALOG)
  return !!dialog && !dialog.closest(MENU)
}

/** Hides a closing menu and ends its exit animation, so it unmounts now. */
export function settleClosingMenu(menu: HTMLElement): void {
  if (menu.dataset.state !== 'closed') return
  // CSS (src/app/app.css) hides it only while it is closing, so a menu reopened mid-fade shows.
  menu.setAttribute('data-sa-dismissed', '')
  for (const animation of menu.getAnimations?.() ?? []) {
    try {
      animation.finish()
    } catch {
      // An infinite animation can't finish; the menu is hidden anyway.
    }
  }
}

/** Menus on screen that are not inside a dialog. */
function openMenus(doc: Document): HTMLElement[] {
  return [...doc.querySelectorAll<HTMLElement>(MENU)].filter((menu) => !menu.closest(DIALOG))
}

const XHTML = 'http://www.w3.org/1999/xhtml'

export function installMenuDialogGuard(engine: { univer: Univer }): () => void {
  if (typeof document === 'undefined' || typeof MutationObserver === 'undefined') return () => {}
  const host = engine.univer.__getInjector().get(IContextMenuHostService)
  const timers = new Set<number>()

  const settle = () => {
    for (const menu of openMenus(document)) settleClosingMenu(menu)
  }
  const closeMenus = () => {
    if (!openMenus(document).length) return
    host.closeAll()
    settle()
    // React commits the close on its next pass: hide those menus as soon as they are closing.
    for (const delay of [0, 50]) {
      const timer = window.setTimeout(() => {
        timers.delete(timer)
        settle()
      }, delay)
      timers.add(timer)
    }
  }

  const observer = new MutationObserver((records) => {
    // Cheap early exits, as this sees every change to the page (the grid's SVG layers change on
    // every scroll frame): only added HTML elements can be a dialog, and only open menus need closing.
    const added = records.some((record) => [...record.addedNodes].some((node) => node.nodeType === 1 && (node as Element).namespaceURI === XHTML))
    if (!added || !document.querySelector(MENU)) return
    for (const record of records) {
      for (const node of record.addedNodes) {
        if (addsDialog(node)) {
          closeMenus()
          return
        }
      }
    }
  })
  observer.observe(document.body, { childList: true, subtree: true })

  return () => {
    observer.disconnect()
    for (const timer of timers) clearTimeout(timer)
    timers.clear()
  }
}
