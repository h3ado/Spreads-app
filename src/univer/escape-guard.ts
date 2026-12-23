/**
 * Escape and the side panel. Univer closes its side panel on every Escape that reaches the page, so
 * Esc in Settings, in a dialog or a menu, or to cancel typing in a cell also closed the Assistant or
 * the PivotTable fields (and swallowed the key, so some dialogs stayed open instead). Now the panel
 * closes only when nothing in front of it wants the key.
 */
import { ISidebarService } from '@univerjs/preset-sheets-core'
import type { FUniver, Univer } from '@univerjs/presets'

export function installEscapeGuard({ univer, univerAPI }: { univer: Univer; univerAPI: FUniver }): () => void {
  const sidebar = univer.__getInjector().get(ISidebarService)
  let taken = false
  const inFront = () => [...document.querySelectorAll<HTMLElement>('[role=dialog], [role=menu]')].some((el) => el.offsetWidth > 0 && !el.closest('[data-sa-exit]') && !el.closest('[data-u-comp=sidebar]'))
  const take = () => {
    taken = true
    setTimeout(() => { taken = false }, 0)
  }
  const onKeyDown = (event: KeyboardEvent) => {
    if (event.key === 'Escape' && (inFront() || univerAPI.getActiveWorkbook()?.isCellEditing())) take()
  }
  // The key's own listener in Univer may run before this one: then the edit has just ended.
  const ended = univerAPI.addEvent(univerAPI.Event.SheetEditEnded, take)
  // Univer asks whether the panel is visible, then closes it: for this key press it is not.
  Object.defineProperty(sidebar, 'visible', { configurable: true, get: () => !taken && !!sidebar.options.visible })
  window.addEventListener('keydown', onKeyDown, true)
  return () => {
    window.removeEventListener('keydown', onKeyDown, true)
    ended.dispose()
    delete (sidebar as { visible?: boolean }).visible
  }
}
