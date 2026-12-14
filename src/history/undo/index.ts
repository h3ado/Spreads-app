/**
 * Undo history panel (Review › History › Undo History; command palette; Ctrl/Cmd+Alt+Z).
 * Called once on the UI thread after the grid starts.
 *
 * Eager (small): the command, ribbon button, shortcut and the recorder that notes when each
 * undo entry was made and by which command (recorder.ts). The panel, the labels and the
 * jump logic are a lazy chunk (panel.tsx, model.ts).
 *
 * `window.__undoHistory` (dev builds): `open()`, `rows()` (labels as listed), `jump(index)`.
 *
 * @returns a function that removes everything this installed.
 */
import { IconManager, IMenuManagerService, IShortcutService, KeyCode, MenuItemType, MetaKeys, whenSheetEditorFocused } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import { createElement } from 'react'
import { UndoRecorder } from './recorder'

type Panel = import('./panel').UndoHistoryController

export const UNDO_HISTORY_COMMAND = 'undo-history.open'
const ICON = 'undo-history-icon'

function UndoHistoryIcon() {
  return createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true },
    createElement('path', { key: 'a', d: 'M4.5 3.5L2 6l2.5 2.5' }),
    createElement('path', { key: 'b', d: 'M2.2 6H9a4 4 0 0 1 0 8H6' }),
    createElement('path', { key: 'c', d: 'M9.5 2.5h4.5M11 5h3', strokeWidth: 1 }),
  )
}

export function installUndoHistory(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const commands = injector.get(ICommandService)
  const recorder = new UndoRecorder(injector)
  const disposables: IDisposable[] = [recorder]
  let disposed = false
  let panel: Panel | null = null
  let loading: Promise<Panel | null> | null = null
  const load = (): Promise<Panel | null> => {
    loading ??= import('./panel').then((module) => {
      if (!disposed) panel = module.startUndoHistory(univerAPI, recorder, commands)
      return panel
    })
    return loading
  }

  disposables.push(injector.get(IconManager).register(ICON, UndoHistoryIcon))
  disposables.push(commands.registerCommand({
    id: UNDO_HISTORY_COMMAND,
    type: CommandType.COMMAND,
    handler: () => {
      void load().then((loaded) => loaded?.toggle())
      return true
    },
  }))
  injector.get(IMenuManagerService).mergeMenu({
    ribbon: {
      'ribbon.review': {
        'ribbon.review.history': {
          order: 5,
          title: 'History',
          [UNDO_HISTORY_COMMAND]: {
            order: 2,
            menuItemFactory: () => ({ id: UNDO_HISTORY_COMMAND, type: MenuItemType.BUTTON, icon: ICON, title: 'Undo History', tooltip: 'Every change you can undo or redo in this session; click one to go back or forward to it (Ctrl/Cmd+Alt+Z)' }),
          },
        },
      },
    },
  })
  disposables.push(injector.get(IShortcutService).registerShortcut({
    id: UNDO_HISTORY_COMMAND,
    binding: KeyCode.Z | MetaKeys.CTRL_COMMAND | MetaKeys.ALT,
    preconditions: whenSheetEditorFocused,
  }))

  if (import.meta.env.DEV) {
    ;(window as unknown as { __undoHistory?: unknown }).__undoHistory = {
      open: async () => (await load())?.show(),
      rows: async () => (await load())?.rows().map((row) => ({ kind: row.kind, steps: row.steps, label: row.label, sheet: row.sheet })) ?? [],
      jump: async (index: number) => {
        const loaded = await load()
        const row = loaded?.rows()[index]
        return row ? loaded!.jump(row) : false
      },
      recorder,
    }
  }

  return () => {
    disposed = true
    panel?.dispose()
    panel = null
    disposables.forEach((d) => d.dispose())
  }
}
