/**
 * Cell history (Review > Cell History, Show Changes; also the cell context menu).
 * Called once on the UI thread after the grid starts.
 *
 * Eager: the commands and menu entries, the overlay layer (highlights and the
 * "changed recently" ticks on shared workbooks), and the record of when each
 * document was last opened. The panels, the compare and the version reading are
 * a lazy chunk (controller.tsx). The server side is server/collab/history.mjs.
 *
 * `window.__history` (dev builds): `openCell()`, `cell()` (panel state),
 * `restore(summary)`, `openChanges()`, `showChanges({ time } | { versionId })`,
 * `changes()`, `clearChanges()`, `markup()` (overlay drawn now), `recent()`.
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { appActions, onDocumentEvent } from '../app/documents'
import { getCollab, onCollabChange } from '../collab/current'
import type { LogEntry } from '../collab/client'
import { mapIndex } from '../collab/ot/axis'
import { structuralOf } from '../collab/ot/structural'
import { MUT } from '../collab/ot/types'
import { docKeyOf } from '../workbook/versions/feature'
import { recordOpen } from './opened'
import { HistoryLayer, RECENT_MS, type RecentChange } from './overlay'
import './ui/history.css'

type Controller = import('./controller').HistoryController

export const CELL_HISTORY_COMMAND = 'history.open-cell'
export const SHOW_CHANGES_COMMAND = 'history.show-changes'
const ICON = 'history-cell-icon'
const CHANGES_ICON = 'history-changes-icon'

function HistoryIcon() {
  return createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true },
    createElement('path', { key: 'a', d: 'M2.5 8a5.5 5.5 0 1 0 1.6-3.9' }),
    createElement('path', { key: 'b', d: 'M2.2 2.5v2.2h2.2' }),
    createElement('path', { key: 'c', d: 'M8 5v3.2l2.2 1.4' }),
  )
}

function ChangesIcon() {
  return createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true },
    createElement('path', { key: 'a', d: 'M1.5 2.5h13v11h-13zM1.5 6h13M1.5 9.5h13M6 2.5v11M10.5 2.5v11' , strokeWidth: 0.9 }),
    createElement('rect', { key: 'b', x: 6.4, y: 6.4, width: 3.7, height: 2.7, fill: 'currentColor', opacity: 0.55, stroke: 'none' }),
  )
}

export function installHistory(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const commands = injector.get(ICommandService)
  const disposables: IDisposable[] = []
  const layer = new HistoryLayer(univerAPI)
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Controller | null> | null = null
  const load = (): Promise<Controller | null> => {
    loading ??= import('./controller').then((runtime) => {
      if (!disposed) controller = runtime.startHistory(univerAPI, layer, commands)
      return controller
    })
    return loading
  }

  disposables.push(injector.get(IconManager).register(ICON, HistoryIcon))
  disposables.push(injector.get(IconManager).register(CHANGES_ICON, ChangesIcon))
  disposables.push(commands.registerCommand({ id: CELL_HISTORY_COMMAND, type: CommandType.COMMAND, handler: () => { void load().then((c) => c?.openCell()); return true } }))
  disposables.push(commands.registerCommand({ id: SHOW_CHANGES_COMMAND, type: CommandType.COMMAND, handler: () => { void load().then((c) => c?.openChanges()); return true } }))
  const menus = injector.get(IMenuManagerService)
  menus.mergeMenu({
    ribbon: {
      'ribbon.review': {
        'ribbon.review.history': {
          order: 5,
          title: 'History',
          [CELL_HISTORY_COMMAND]: {
            order: 0,
            menuItemFactory: () => ({ id: CELL_HISTORY_COMMAND, type: MenuItemType.BUTTON, icon: ICON, title: 'Cell History', tooltip: 'Every change to the selected cell: when, who (shared workbooks), old and new value; restore an earlier value' }),
          },
          [SHOW_CHANGES_COMMAND]: {
            order: 1,
            menuItemFactory: () => ({ id: SHOW_CHANGES_COMMAND, type: MenuItemType.BUTTON, icon: CHANGES_ICON, title: 'Show Changes', tooltip: 'Highlight the cells changed since a time or a saved version, and list who changed them' }),
          },
        },
      },
    },
    'contextMenu.mainArea': {
      'contextMenu.others': {
        [CELL_HISTORY_COMMAND]: {
          order: 30,
          menuItemFactory: () => ({ id: CELL_HISTORY_COMMAND, type: MenuItemType.BUTTON, icon: ICON, title: 'Cell History…' }),
        },
      },
    },
  })

  // When each document was opened (for "since I last opened").
  const offDocuments = onDocumentEvent((event) => {
    if (event.type !== 'loaded') return
    setTimeout(() => {
      const unitId = univerAPI.getActiveWorkbook()?.getId() ?? ''
      recordOpen(unitId.startsWith('shared-') ? `shared:${unitId.slice(7)}` : docKeyOf(appActions()?.info().name ?? event.name))
    }, 0)
  })
  disposables.push({ dispose: offDocuments })

  // Cells someone else changed in the last few minutes (shared workbooks): a tick and a hover tip.
  let recent: RecentChange[] = []
  const prune = () => {
    const cutoff = Date.now() - RECENT_MS
    recent = recent.filter((change) => change.time >= cutoff)
  }
  const onRemote = (entry: LogEntry) => {
    const collab = getCollab()
    const doc = collab?.state.doc
    if (!doc || entry.userId === collab?.state.user?.id) return
    const member = collab.state.members.find((m) => m.id === entry.userId) ?? collab.state.peers.find((p) => p.user.id === entry.userId)?.user
    const unitId = `shared-${doc.id}`
    const now = Date.now()
    for (const mut of entry.muts) {
      if (mut.id !== MUT.setValues) continue
      const sheetId = mut.params?.subUnitId as string
      let count = 0
      for (const [row, columns] of Object.entries((mut.params?.cellValue ?? {}) as Record<string, Record<string, unknown>>)) {
        for (const col of Object.keys(columns ?? {})) {
          if (count++ > 500) break
          recent = recent.filter((c) => !(c.unitId === unitId && c.sheetId === sheetId && c.row === Number(row) && c.col === Number(col)))
          recent.push({ unitId, sheetId, row: Number(row), col: Number(col), time: now, who: member?.name ?? 'Someone', color: member?.color ?? '#888888' })
        }
      }
    }
    prune()
    layer.setRecent(recent.slice(-2000))
  }
  let watched: { remoteListeners: Set<(entry: LogEntry) => void> } | null = null
  const watch = () => {
    watched?.remoteListeners.delete(onRemote)
    watched = getCollab()
    watched?.remoteListeners.add(onRemote)
  }
  watch()
  disposables.push({ dispose: onCollabChange(watch) }, { dispose: () => watched?.remoteListeners.delete(onRemote) })
  // Rows and columns inserted, removed or moved (by anyone) carry the ticks with their cells.
  disposables.push(univerAPI.addEvent(univerAPI.Event.CommandExecuted, (command) => {
    if (command.type !== CommandType.MUTATION || !recent.length) return
    const op = structuralOf({ id: command.id, params: command.params })
    if (!op) return
    const unitId = (command.params as { unitId?: string } | undefined)?.unitId
    recent = recent.flatMap((change) => {
      if (change.unitId !== unitId || change.sheetId !== op.sheet) return [change]
      const index = mapIndex(op, op.axis === 'row' ? change.row : change.col)
      if (index === null) return []
      return [op.axis === 'row' ? { ...change, row: index } : { ...change, col: index }]
    })
    layer.setRecent(recent)
  }))

  if (import.meta.env.DEV) {
    ;(window as unknown as { __history?: unknown }).__history = {
      openCell: async () => (await load())?.openCell(),
      cell: async () => (await load())?.cell ?? null,
      restore: async (summary: import('./controller').Summary) => (await load())?.restore(summary),
      openChanges: async () => (await load())?.openChanges(),
      showChanges: async (choice: { time?: number; versionId?: string; label?: string }) => (await load())?.showChanges({ label: 'Since…', ...choice }),
      changes: async () => (await load())?.changes ?? null,
      clearChanges: async () => (await load())?.clearChanges(),
      markup: () => layer.markup(),
      recent: () => recent,
      controller: () => load(),
    }
  }

  return () => {
    disposed = true
    controller?.dispose()
    controller = null
    layer.dispose()
    disposables.forEach((d) => d.dispose())
  }
}
