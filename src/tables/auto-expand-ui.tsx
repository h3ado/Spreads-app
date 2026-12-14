/**
 * The AutoCorrect-style button Excel shows after a table grows by itself: a small button
 * beside the typed cell with "Undo table expansion" (the table goes back, the value stays)
 * and "Stop automatically expanding tables" (Customise › Features › Expand tables
 * automatically). Uses the suggestions button's look (src/suggest/suggest.css).
 *
 * The button stays until the next edit, another sheet, or undo/redo.
 */
import type { FUniver, ICommandService, IDisposable } from '@univerjs/presets'
import { useEffect, useRef, useState, useSyncExternalStore } from 'react'
import { setUiSettings } from '../app/ui-settings'
import { columnName } from '../io/a1'
import type { ExpansionInfo, TablesController } from './controller'
import { UNDO_EXPANSION_COMMAND } from './controller'

export const AUTO_EXPAND_COMPONENT = 'tables-auto-expand-button'

interface Host {
  controller: () => TablesController | null
  subscribe: (listener: () => void) => () => void
  snapshot: () => ExpansionInfo | null
}

function AutoExpandButton({ host, univerAPI }: { host: Host; univerAPI: FUniver }) {
  const info = useSyncExternalStore(host.subscribe, host.snapshot)
  const [open, setOpen] = useState(false)
  const box = useRef<HTMLDivElement>(null)
  useEffect(() => {
    if (!open) return
    const close = (event: MouseEvent) => {
      if (box.current && !box.current.contains(event.target as Node)) setOpen(false)
    }
    const escape = (event: KeyboardEvent) => {
      if (event.key === 'Escape') setOpen(false)
    }
    window.addEventListener('mousedown', close, true)
    window.addEventListener('keydown', escape, true)
    return () => {
      window.removeEventListener('mousedown', close, true)
      window.removeEventListener('keydown', escape, true)
    }
  }, [open])
  if (!info) return null
  const what = info.side === 'below' ? `row ${info.newRange.endRow + 1}` : `column ${columnName(info.newRange.endColumn)}`
  return (
    <div className="sg-wrap tb-autoexpand" ref={box} onMouseDown={(event) => event.stopPropagation()} data-auto-expand>
      <button type="button" className="sg-button" aria-haspopup="menu" aria-expanded={open} aria-label="AutoCorrect options" title={`${info.tableName} now includes ${what}`} onClick={() => setOpen((value) => !value)}>
        <svg viewBox="0 0 16 16" width="14" height="14" aria-hidden="true" fill="none" stroke="currentColor" strokeWidth="1.3" strokeLinecap="round" strokeLinejoin="round">
          <path d="M2.5 13.5l6-6" />
          <path d="M9.5 2v2M12.5 3.5l-1.4 1.4M14 6.5h-2M8 5.5l2.5 2.5" />
        </svg>
      </button>
      {open && (
        <div className="sg-menu" role="menu" aria-label="AutoCorrect options">
          <div className="sg-menu__title">{info.tableName} now includes {what}</div>
          <button type="button" role="menuitem" className="sg-menu__item" onClick={() => { setOpen(false); void univerAPI.executeCommand(UNDO_EXPANSION_COMMAND) }}>Undo table expansion</button>
          <div className="sg-menu__sep" role="separator" />
          <button type="button" role="menuitem" className="sg-menu__item sg-menu__item--quiet" onClick={() => {
            setOpen(false)
            setUiSettings({ tableAutoExpand: false })
            host.controller()?.forgetExpansion()
            univerAPI.showMessage({ content: 'Tables no longer expand automatically. Turn it back on in Customise › Features.', type: 'info' as never, duration: 4000 })
          }}>Stop automatically expanding tables</button>
        </div>
      )}
    </div>
  )
}

/** Shows the button beside the cell of each new expansion. */
export function installAutoExpandButton(univerAPI: FUniver, commands: ICommandService, controller: () => TablesController | null): IDisposable {
  const disposables: IDisposable[] = []
  const listeners = new Set<() => void>()
  let info: ExpansionInfo | null = null
  let popup: IDisposable | null = null
  let off: (() => void) | null = null
  let watched: TablesController | null = null
  const host: Host = {
    controller,
    subscribe: (listener) => {
      listeners.add(listener)
      return () => listeners.delete(listener)
    },
    snapshot: () => info,
  }
  const closePopup = () => {
    const old = popup
    popup = null
    if (old) setTimeout(() => old.dispose(), 0)
  }
  const sync = () => {
    const next = watched?.expansion ?? null
    if (next === info) return
    info = next
    closePopup()
    if (info) {
      try {
        popup = univerAPI.getWorkbook(info.unitId)?.getSheetBySheetId(info.subUnitId)?.getRange(info.row, info.column).attachPopup({ componentKey: AUTO_EXPAND_COMPONENT, direction: 'horizontal' }) ?? null
      } catch {
        popup = null
      }
    }
    listeners.forEach((listener) => listener())
  }
  const watch = () => {
    const current = controller()
    if (current === watched) return
    off?.()
    watched = current
    off = current ? current.onExpansion(sync) : null
  }
  watch()
  disposables.push(univerAPI.registerComponent(AUTO_EXPAND_COMPONENT, () => <AutoExpandButton host={host} univerAPI={univerAPI} />))
  disposables.push(univerAPI.addEvent(univerAPI.Event.LifeCycleChanged, watch))
  const forget = () => watched?.forgetExpansion()
  disposables.push(univerAPI.addEvent(univerAPI.Event.SheetEditStarted, forget))
  disposables.push(univerAPI.addEvent(univerAPI.Event.ActiveSheetChanged, forget))
  disposables.push(univerAPI.addEvent(univerAPI.Event.WorkbookDisposed, forget))
  disposables.push(commands.onCommandExecuted((command) => {
    if (command.id === 'univer.command.undo' || command.id === 'univer.command.redo') forget()
  }))
  return {
    dispose() {
      off?.()
      closePopup()
      disposables.forEach((d) => d.dispose())
    },
  }
}
