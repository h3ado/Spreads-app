/**
 * Excel's ribbon buttons that this app had no command for: Home (indent, the Underline, Merge &
 * Centre and Currency menus, Row Height, Column Width, Tab Colour, Move or Copy Sheet, Fill Up,
 * Left and Series, Clear Comments and Hyperlinks), Insert (the chart families, Recommended
 * PivotTables, Screenshot, WordArt, Equation, Symbol), Page Layout (headings), Formulas (Recently
 * Used, More Functions), Data (one Refresh All, connection Properties), Review (comment Delete,
 * Previous, Next and Show/Hide, Workbook Statistics, Always Open Read-Only) and View (Page Layout,
 * Zoom to Selection, New Window, the Show ticks). Buttons Excel has that are not built are in
 * their Excel place, greyed, saying so (`NOT_AVAILABLE` in src/univer/ribbon-layout.ts).
 *
 * Installed just before src/univer/ribbon-arrange.ts, which puts every button in Excel's place.
 * This file holds the menu items, the state they show and the command ids; what the commands do
 * (./actions.ts) and the dialogs (./dialogs.tsx) are lazy chunks, to keep start-up small.
 */
import { IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService, IContextService } from '@univerjs/presets'
import { BehaviorSubject, Observable, of } from 'rxjs'
import { appActions, onDocumentEvent } from '../app/documents'
import { testHooks } from '../app/test-hooks'
import { NOT_AVAILABLE } from '../univer/ribbon-layout'
import type { Handler, XlContext } from './actions'
import { CURRENCIES, DOUBLE, DOUBLE_ACCOUNTING, INSERT_FUNCTION, SET_HEADINGS } from './consts'
import { ReadOnlyFlag } from './flags'
import { ribbonNodes } from './nodes'
import { readRecent, withRecent, writeRecent } from './recent'

/** Started with this module, so it is here by the time the grid is. */
const otherTabs = import('./menus')

export const NOT_AVAILABLE_TOOLTIP = 'Not available in Spreads yet'

/** The commands of ./actions.ts (registered here, so they are in the command search from the start). */
const COMMANDS = [
  'xl.underline', 'xl.indent.increase', 'xl.indent.decrease', 'xl.merge-centre', 'xl.currency', 'xl.row-height', 'xl.column-width', 'xl.tab-colour',
  'xl.move-copy-sheet', 'xl.rename-sheet', 'xl.fill-up', 'xl.fill-left', 'xl.fill-series', 'xl.clear-comments', 'xl.clear-hyperlinks',
  'xl.recommended-pivots', 'xl.screenshot', 'xl.wordart', 'xl.equation', 'xl.symbol',
  'xl.toggle-headings', 'xl.zoom-selection', 'xl.view.page-layout', 'xl.show.ruler', 'xl.new-window', 'xl.fx.category',
  'xl.refresh-all', 'xl.connection-properties',
  'xl.comment.delete', 'xl.comment.previous', 'xl.comment.next', 'xl.comment.show-hide', 'xl.workbook-statistics', 'xl.read-only',
] as const

export function installExcelCommands({ univer, univerAPI }: { univer: Univer; univerAPI: FUniver }): () => void {
  const injector = univer.__getInjector()
  const menus = injector.get(IMenuManagerService)
  const commands = injector.get(ICommandService)
  const contexts = injector.get(IContextService)
  const disposables: IDisposable[] = []

  const workbook = () => univerAPI.getActiveWorkbook()
  const sheet = () => workbook()?.getActiveSheet() ?? null
  const target = () => ({ unitId: workbook()?.getId(), subUnitId: sheet()?.getSheetId() })
  const notify = (content: string, type: 'info' | 'success' | 'warning' | 'error' = 'info') => univerAPI.showMessage({ content, type: type as never, duration: type === 'error' ? 6000 : 3000 })
  const dialogs = () => import('./dialogs')
  const { button, menu } = ribbonNodes({ commands, contexts, disposables, target })

  /** Emits `read()` now, when the selection or the sheet in view changes, and after every change to the workbook. */
  const watch = <T,>(read: () => T) => new Observable<T>((subscriber) => {
    let last: string | undefined
    let queued = false
    const emit = () => {
      queued = false
      let value: T
      try {
        value = read()
      } catch {
        return
      }
      const key = JSON.stringify(value)
      if (key === last) return
      last = key
      subscriber.next(value)
    }
    const later = () => {
      if (queued) return
      queued = true
      queueMicrotask(emit)
    }
    emit()
    const stops = [
      univerAPI.addEvent(univerAPI.Event.SelectionChanged, later),
      univerAPI.addEvent(univerAPI.Event.ActiveSheetChanged, later),
      commands.onCommandExecuted((command) => { if (command.type === CommandType.MUTATION) later() }),
    ]
    return () => stops.forEach((stop) => stop.dispose())
  })

  // ------------------------------------------------------------------ Home

  const activeStyle = () => (sheet()?.getActiveRange()?.getCellStyleData() ?? null) as { ul?: { s?: number; t?: number }; pd?: object; ht?: number } | null
  const underlineOf = () => {
    const ul = activeStyle()?.ul
    return !ul?.s ? 'none' : ul.t === DOUBLE || ul.t === DOUBLE_ACCOUNTING ? 'double' : 'single'
  }
  let lastUnderline: 'single' | 'double' = 'single'
  const underline$ = new BehaviorSubject<string>(lastUnderline)

  // ------------------------------------------------------------------ Page Layout and View

  const headingsHidden = (fSheet = sheet()) => {
    const config = fSheet?.getSheet().getConfig()
    return !!(config?.rowHeader?.hidden || config?.columnHeader?.hidden)
  }
  disposables.push(commands.registerCommand({
    id: SET_HEADINGS,
    type: CommandType.MUTATION,
    handler: (_accessor, params?: { unitId: string; subUnitId: string; hidden: boolean }) => {
      const fSheet = params ? univerAPI.getWorkbook(params.unitId)?.getSheetBySheetId(params.subUnitId) : null
      if (!fSheet || !params) return false
      const config = fSheet.getSheet().getConfig()
      config.rowHeader = { ...config.rowHeader, hidden: params.hidden ? 1 : 0 }
      config.columnHeader = { ...config.columnHeader, hidden: params.hidden ? 1 : 0 }
      // The canvas follows through Univer's own header-size commands (they move the viewports).
      const sized = fSheet as unknown as { setRowHeaderWidth?(size: number): unknown; setColumnHeaderHeight?(size: number): unknown }
      try {
        sized.setRowHeaderWidth?.(params.hidden ? 0 : config.rowHeader.width || 46)
        sized.setColumnHeaderHeight?.(params.hidden ? 0 : config.columnHeader.height || 20)
      } catch {
        // No canvas (a workbook not on screen): the setting alone is enough.
      }
      return true
    },
  }))
  const headings$ = watch(() => !headingsHidden())

  // ------------------------------------------------------------------ Formulas

  const recent$ = new BehaviorSubject<string[]>(readRecent())
  disposables.push(commands.onCommandExecuted((command) => {
    if (command.id !== INSERT_FUNCTION) return
    const name = (command.params as { value?: unknown } | undefined)?.value
    if (typeof name !== 'string') return
    const next = withRecent(recent$.value, name)
    writeRecent(next)
    recent$.next(next)
  }))
  const recentOptions$ = new Observable<Array<{ label: string; value: string }>>((subscriber) => {
    const subscription = recent$.subscribe((list) => subscriber.next(list.map((name) => ({ label: name, value: name }))))
    return () => subscription.unsubscribe()
  })

  // ------------------------------------------------------------------ Review

  type Comment = { getRange(): { getRow(): number; getColumn(): number } | null; getCommentData(): { id: string } }
  const comments = (): Array<{ row: number; column: number; id: string }> => {
    const list = ((sheet() as unknown as { getComments?: () => Comment[] } | null)?.getComments?.() ?? [])
    const out: Array<{ row: number; column: number; id: string }> = []
    for (const comment of list) {
      const range = comment.getRange()
      if (range) out.push({ row: range.getRow(), column: range.getColumn(), id: comment.getCommentData().id })
    }
    // One stop per cell, in reading order.
    const seen = new Set<string>()
    return out.sort((a, b) => a.row - b.row || a.column - b.column).filter((c) => !seen.has(`${c.row}:${c.column}`) && !!seen.add(`${c.row}:${c.column}`))
  }
  const activeCell = () => {
    const cell = sheet()?.getSelection()?.getCurrentCell()
    return cell ? { row: cell.actualRow, column: cell.actualColumn } : null
  }
  const hasCommentHere = () => {
    const cell = activeCell()
    return !!cell && comments().some((c) => c.row === cell.row && c.column === cell.column)
  }
  const readOnly = new ReadOnlyFlag(injector)
  disposables.push({ dispose: () => readOnly.dispose() })
  const readOnly$ = new Observable<boolean>((subscriber) => {
    const emit = () => subscriber.next(!!workbook() && readOnly.get(workbook()!.getId()))
    emit()
    const stopStore = readOnly.subscribe(emit)
    const stopBook = univerAPI.addEvent(univerAPI.Event.WorkbookCreated, () => queueMicrotask(emit))
    return () => {
      stopStore()
      stopBook.dispose()
    }
  })
  // A workbook saved with the flag asks, when it is opened, whether to open it read-only.
  disposables.push({
    dispose: onDocumentEvent((event) => {
      if (event.type !== 'loaded' || event.shared) return
      const fWorkbook = workbook()
      if (!fWorkbook || !readOnly.get(fWorkbook.getId())) return
      const unitId = fWorkbook.getId()
      void dialogs().then(({ askYesNo }) => askYesNo({
        title: 'Open as Read-Only?',
        message: `The author would like you to open “${event.name}” as read-only, unless you need to make changes.`,
        yes: 'Open Read-Only',
        no: 'Edit Anyway',
      })).then((answer) => {
        const still = univerAPI.getWorkbook(unitId)
        if (answer === false || !still) return
        still.setEditable(false)
        notify('Opened read-only. Use Review › Always Open Read-Only to turn the question off, or open the file again to edit it.', 'info')
      })
    }),
  })

  // ------------------------------------------------------------------ commands

  // What the commands do is a lazy chunk (./actions.ts), loaded when one is first used.
  let actions: Promise<Record<string, Handler>> | null = null
  const context: XlContext = {
    univerAPI, injector, commands, disposables, notify, underlineOf, headingsHidden: () => headingsHidden(), comments, activeCell, hasCommentHere, readOnly,
    lastUnderline: (kind) => {
      if (kind) {
        lastUnderline = kind
        underline$.next(kind)
      }
      return lastUnderline
    },
  }
  const run = (id: string, params?: Record<string, unknown>) => (actions ??= import('./actions').then((module) => module.createActions(context))).then((all) => all[id]?.(params))
  for (const id of COMMANDS) {
    disposables.push(commands.registerCommand({
      id,
      type: CommandType.COMMAND,
      handler: (_accessor, params?: Record<string, unknown>) => {
        run(id, params).catch((error: unknown) => notify(error instanceof Error ? error.message : String(error), 'error'))
        return true
      },
    }))
  }
  // Excel's buttons that are not built: the command says so (it is in the command search too).
  for (const [id, title] of NOT_AVAILABLE) {
    disposables.push(commands.registerCommand({ id, type: CommandType.COMMAND, handler: () => (notify(`${title}: ${NOT_AVAILABLE_TOOLTIP.toLowerCase()}.`), true) }))
  }

  // ------------------------------------------------------------------ menu nodes

  const disabled$ = of(true)
  const missing = (id: string, icon: string, order: number) => {
    const title = NOT_AVAILABLE.find(([key]) => key === id)![1]
    return button(id, title, icon, `${title}: ${NOT_AVAILABLE_TOOLTIP}`, id, order, { disabled$ })
  }
  menus.mergeMenu({
    'ribbon.start': {
      'ribbon.start.format': {
        'xl.underline': {
          order: 2.5,
          menuItemFactory: () => ({
            id: 'xl.underline', type: MenuItemType.BUTTON_SELECTOR, icon: 'UnderlineIcon', tooltip: 'Underline',
            selections: [{ label: 'Underline', value: 'single' }, { label: 'Double Underline', value: 'double' }],
            value$: underline$,
            activated$: watch(() => underlineOf() !== 'none'),
          }),
        },
      },
      'ribbon.start.layout': {
        ...button('xl.indent.decrease', 'Decrease Indent', 'xl-indent-decrease-icon', 'Move the contents closer to the cell border', 'xl.indent.decrease', 6),
        ...button('xl.indent.increase', 'Increase Indent', 'xl-indent-increase-icon', 'Move the contents further from the cell border', 'xl.indent.increase', 7),
        ...menu('xl.merge', 'Merge & Center', 'MergeAllIcon', 'Join the selected cells into one, centred or not, or take a merge apart', 8, [
          ['centre', 'Merge & Center', 'xl.merge-centre'],
          ['across', 'Merge Across', 'sheet.command.add-worksheet-merge-horizontal'],
          ['cells', 'Merge Cells', 'sheet.command.add-worksheet-merge-all'],
          ['unmerge', 'Unmerge Cells', 'sheet.command.remove-worksheet-merge'],
        ]),
      },
      'ribbon.start.number': {
        'xl.currency': {
          order: -1,
          menuItemFactory: () => ({
            id: 'xl.currency', type: MenuItemType.BUTTON_SELECTOR, icon: 'DollarIcon', tooltip: 'Currency Format',
            selections: CURRENCIES.map(([value, label]) => ({ label, value })),
            value$: of(CURRENCIES[0][0]),
          }),
        },
      },
    },
  })

  // The other six tabs' buttons (./menus.ts): a chunk fetched while the grid starts, like the icon drawings.
  let disposed = false
  void otherTabs.then(({ installOtherTabs }) => {
    if (!disposed) installOtherTabs({ api: univerAPI, injector, commands, disposables, menus, button, menu, missing, watch, headings$, recentOptions$, readOnly$, comments, hasCommentHere })
  }).catch(() => undefined)

  // A window opened by New Window takes the workbook the first one left for it.
  if (typeof location !== 'undefined' && new URLSearchParams(location.search).has('window')) void import('./window').then(({ adoptWindowCopy }) => adoptWindowCopy(() => appActions()))

  if (testHooks()) (window as unknown as { __xl?: unknown }).__xl = { readOnly: (unitId: string) => readOnly.get(unitId), headingsHidden: () => headingsHidden(), comments, recent: () => recent$.value }

  return () => {
    disposed = true
    disposables.forEach((d) => d.dispose())
    if (testHooks()) delete (window as unknown as { __xl?: unknown }).__xl
  }
}
