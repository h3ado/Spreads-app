/**
 * Linked data types (Excel's Stocks and Geography): Data > Stocks / Geography
 * turn the selected text cells into linked cells, `=A2.Price` and
 * `=FIELDVALUE(A2,"Price")` read their fields, a card shows every field
 * (click the cell's icon, or Ctrl/Cmd+Shift+F5) and Insert Data writes one
 * next to the cell. Stocks come from the app's market-data server route
 * (docs/market-data.md); Geography from a table bundled with the app.
 *
 * Eager (small): the store (its resource must be in place before a workbook
 * loads), handing the entities to the formula worker and recalculating when
 * they change, the cell icons and padding, following inserted and deleted
 * rows and columns, ribbon, context menu, shortcut and click handling. The
 * conversion, lookups, the card and the Data Selector are a lazy chunk
 * (`runtime.tsx`); the country table is another (`geo.ts`), loaded by it.
 *
 * `window.__linked` (dev builds): `convert(type)`, `refresh()`, `openCard(ref?)`,
 * `insertField(ref, field)`, `entity(ref)`, `state()`, `selector()`, `store`.
 *
 * @returns a function that removes everything this installed.
 */
import {
  getTransformCoord, HoverManagerService, IconManager, IMenuManagerService, IRenderManagerService, IShortcutService, KeyCode, MenuItemType, MetaKeys,
  SheetSkeletonManagerService, SheetsRenderService, whenSheetEditorFocused,
} from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService, IConfigService } from '@univerjs/presets'
import { type ComponentType, createElement, lazy, Suspense } from 'react'
import { connectionsController } from '../connections'
import { followStructure } from '../util/follow-structure'
import { shiftIndex } from '../util/ref-shift'
import { LINKED_CACHE_MESSAGE, setLinkedEntities } from './function'
import { wrapSequenceNodes } from './lexer'
import { cellKey, isLinkedValue, type LinkedType, parseCellKey, type SheetEntities } from './model'
import { type CellMark, ICON_ZONE, interceptLinkedPadding, registerLinkedExtension, setMarkSource } from './render'
import { SET_LINKED_CELLS_MUTATION, LinkedStore } from './store'

type Controller = import('./runtime').LinkedController

export const LINKED_COMMANDS = {
  stocks: 'linked.convert-stocks',
  geography: 'linked.convert-geography',
  refresh: 'linked.refresh',
  card: 'linked.show-card',
  insert: 'linked.insert-data',
  selector: 'linked.data-selector',
} as const

/** Lays the sheet out again (padding of marked cells) when only session marks changed. */
const REFRESH_VIEW_OPERATION = 'linked.operation.refresh-view'

export const CARD_COMPONENT = 'linked-data-card'
export const BUTTON_COMPONENT = 'linked-data-insert-button'
export const SELECTOR_COMPONENT = 'linked-data-selector'

/** Text that could not be converted this session ("?" in the cell), by `unit|sheet` then cell key. */
export interface UnknownMark {
  type: LinkedType
  text: string
}

let currentStore: LinkedStore | null = null

/**
 * Stocks linked-data cells inside a range of a sheet (row, column, the cell's text and the company
 * name field), for builders that offer `=A2.Price` (src/finance/templates comps). Empty before the
 * feature is installed.
 */
export function stockCellsIn(unitId: string, sheetId: string, range: { startRow: number; endRow: number; startColumn: number; endColumn: number }): Array<{ row: number; column: number; display: string; name: string }> {
  const out: Array<{ row: number; column: number; display: string; name: string }> = []
  const cells = currentStore?.sheet(unitId, sheetId) ?? {}
  for (const [key, entity] of Object.entries(cells)) {
    const at = parseCellKey(key)
    if (!at || entity.type !== 'stock') continue
    if (at.row < range.startRow || at.row > range.endRow || at.column < range.startColumn || at.column > range.endColumn) continue
    const name = typeof entity.fields.Name === 'string' ? entity.fields.Name : entity.display
    out.push({ ...at, display: entity.display, name })
  }
  return out.sort((a, b) => a.row - b.row || a.column - b.column)
}

export function installLinkedData(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  const store = new LinkedStore(injector)
  currentStore = store
  disposables.push({ dispose: () => { if (currentStore === store) currentStore = null } })
  const unknown = new Map<string, Map<string, UnknownMark>>()
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Controller | null> | null = null

  // ---- what the painter and the padding interceptor ask
  setMarkSource({
    hasMarks: (unitId, sheetId) => Object.keys(store.sheet(unitId, sheetId)).length > 0 || !!unknown.get(`${unitId}|${sheetId}`)?.size,
    markAt: (unitId, sheetId, row, column, value): CellMark | null => {
      const key = cellKey(row, column)
      const entity = store.entity(unitId, sheetId, key)
      if (isLinkedValue(entity, value)) return entity.type
      const mark = unknown.get(`${unitId}|${sheetId}`)?.get(key)
      return mark && mark.text === value ? 'unknown' : null
    },
    cellsOf: (unitId, sheetId) => [
      ...Object.keys(store.sheet(unitId, sheetId)),
      ...(unknown.get(`${unitId}|${sheetId}`)?.keys() ?? []),
    ].map(parseCellKey).filter((at): at is { row: number; column: number } => at !== null),
  })
  registerLinkedExtension()

  // ---- the entities, on this thread and in the formula worker
  const worker = (injector.get(IConfigService).getConfig('rpc.main-thread.config') as { workerURL?: unknown } | undefined)?.workerURL
  let recalcTimer = 0
  let hadEntities = false
  const sync = () => {
    const units = store.all()
    setLinkedEntities(units)
    if (typeof Worker !== 'undefined' && worker instanceof Worker) worker.postMessage({ type: LINKED_CACHE_MESSAGE, units })
    const any = Object.values(units).some((state) => Object.keys(state.sheets).length > 0)
    // An ordinary workbook (no linked cells, never had any) costs no recalculation.
    if (!any && !hadEntities) return
    hadEntities = any
    clearTimeout(recalcTimer)
    // Every formula reading a field recalculates (the linked cell's own text has not changed).
    recalcTimer = window.setTimeout(() => univerAPI.getFormula().executeCalculation(), 30)
  }
  disposables.push({ dispose: () => clearTimeout(recalcTimer) })
  disposables.push({ dispose: store.subscribe(sync) })

  // ---- layout: marked cells get room for their icon
  const commands = injector.get(ICommandService)
  disposables.push(commands.registerCommand({ id: REFRESH_VIEW_OPERATION, type: CommandType.OPERATION, handler: () => true }))
  let rendering = false
  let padding = false
  let lexer = false
  const whenReady = () => {
    // Inserted rows, copy/paste and fill move the reference in =A2.Price (./lexer.ts).
    if (!lexer) lexer = wrapSequenceNodes(injector)
    if (!rendering) {
      try {
        disposables.push(injector.get(SheetsRenderService).registerSkeletonChangingMutations(SET_LINKED_CELLS_MUTATION))
        disposables.push(injector.get(SheetsRenderService).registerSkeletonChangingMutations(REFRESH_VIEW_OPERATION))
        rendering = true
      } catch {
        // The sheets UI is not up yet; a later lifecycle stage retries.
      }
    }
    if (!padding) {
      const handle = interceptLinkedPadding(injector)
      if (handle) {
        disposables.push(handle)
        padding = true
      }
    }
  }
  whenReady()
  disposables.push(univerAPI.addEvent(univerAPI.Event.LifeCycleChanged, whenReady))
  disposables.push(univerAPI.addEvent(univerAPI.Event.WorkbookCreated, whenReady))
  const refreshView = (unitId: string, subUnitId: string) => {
    void commands.executeCommand(REFRESH_VIEW_OPERATION, { unitId, subUnitId })
  }

  // ---- rows and columns inserted or deleted: linked cells move with their text, in the same undo step
  disposables.push(followStructure(injector, (event) => {
    if (event.kind !== 'insert' && event.kind !== 'remove') return null
    const cells = store.sheet(event.unitId, event.sheetId)
    if (!Object.keys(cells).length) return null
    const moved: SheetEntities = {}
    let changed = false
    for (const [key, entity] of Object.entries(cells)) {
      const at = parseCellKey(key)
      if (!at) continue
      const index = shiftIndex(event.axis === 'row' ? at.row : at.column, event)
      if (index === null) {
        changed = true
        continue
      }
      const next = event.axis === 'row' ? cellKey(index, at.column) : cellKey(at.row, index)
      if (next !== key) changed = true
      moved[next] = entity
    }
    if (!changed) return null
    const change = store.replace(event.unitId, event.sheetId, moved)
    return { redos: [change.redo], undos: [change.undo] }
  }))

  // ---- the lazy part
  const load = (): Promise<Controller | null> => {
    loading ??= import('./runtime').then((runtime) => {
      if (!disposed) {
        controller = runtime.startLinkedData(engine, store, {
          unknown,
          refreshView,
          components: { card: CARD_COMPONENT, button: BUTTON_COMPONENT, selector: SELECTOR_COMPONENT },
        })
      }
      return controller
    })
    return loading
  }
  const run = (work: (c: Controller) => unknown) => {
    void load().then((loaded) => {
      if (!loaded) return
      Promise.resolve().then(() => work(loaded)).catch((error: unknown) => {
        univerAPI.showMessage({ content: error instanceof Error ? error.message : String(error), type: 'error' as never })
      })
    })
  }

  // Popup and sidebar components: registered now (the shell renders them by key), their content loads with the chunk.
  const lazyComponent = (pick: (module: typeof import('./runtime')) => ComponentType) => {
    const Lazy = lazy(() => import('./runtime').then((module) => ({ default: pick(module) })))
    return () => createElement(Suspense, { fallback: null }, createElement(Lazy))
  }
  disposables.push(univerAPI.registerComponent(CARD_COMPONENT, lazyComponent((m) => m.LinkedCardPopup)))
  disposables.push(univerAPI.registerComponent(BUTTON_COMPONENT, lazyComponent((m) => m.InsertDataPopup)))
  disposables.push(univerAPI.registerComponent(SELECTOR_COMPONENT, lazyComponent((m) => m.DataSelectorPanel)))

  // ---- commands, ribbon, context menu, shortcut
  const register = (id: string, work: (c: Controller) => unknown) => {
    disposables.push(commands.registerCommand({ id, type: CommandType.COMMAND, handler: () => (run(work), true) }))
    return id
  }
  register(LINKED_COMMANDS.stocks, (c) => c.convertSelection('stock'))
  register(LINKED_COMMANDS.geography, (c) => c.convertSelection('geography'))
  register(LINKED_COMMANDS.refresh, (c) => c.refresh({ interactive: true }))
  register(LINKED_COMMANDS.card, (c) => c.openCardAtSelection())
  register(LINKED_COMMANDS.insert, (c) => c.openInsertMenuAtSelection())
  register(LINKED_COMMANDS.selector, (c) => c.openSelector())

  const icons = injector.get(IconManager)
  const svg = (...children: ReturnType<typeof createElement>[]) =>
    createElement('svg', { viewBox: '0 0 16 16', width: '1em', height: '1em', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, ...children)
  disposables.push(
    icons.register('linked-icon-stocks', () => svg(
      createElement('path', { key: 'a', d: 'M3.5 14.5v-12h6v12M9.5 6.5h3v8M2 14.5h12' }),
      createElement('path', { key: 'b', d: 'M5.5 5h2M5.5 8h2M5.5 11h2' }),
    )),
    icons.register('linked-icon-geography', () => svg(
      createElement('path', { key: 'a', d: 'M8 14.5s4.5-4.2 4.5-7.5a4.5 4.5 0 0 0-9 0c0 3.3 4.5 7.5 4.5 7.5z' }),
      createElement('circle', { key: 'b', cx: 8, cy: 7, r: 1.6 }),
    )),
    icons.register('linked-icon-refresh', () => svg(createElement('path', { d: 'M13 8a5 5 0 1 1-1.5-3.6M13 2.5v2.5h-2.5' }))),
  )
  const button = (id: string, order: number, title: string, tooltip: string, icon?: string) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, title, tooltip, icon }) },
  })
  const menus = injector.get(IMenuManagerService)
  menus.mergeMenu({
    'ribbon.data': {
      'ribbon.data.linked': {
        order: 0.5,
        title: 'Data Types',
        ...button(LINKED_COMMANDS.stocks, 0, 'Stocks', 'Convert the selected text (company names or tickers) to linked Stocks data', 'linked-icon-stocks'),
        ...button(LINKED_COMMANDS.geography, 1, 'Geography', 'Convert the selected text (country names) to linked Geography data', 'linked-icon-geography'),
        ...button(LINKED_COMMANDS.refresh, 2, 'Refresh Linked Data', 'Fetch the Stocks data of this workbook again (Refresh All Connections does this too)', 'linked-icon-refresh'),
        ...button(LINKED_COMMANDS.selector, 3, 'Data Selector', 'Choose what the cells that could not be converted mean'),
      },
    },
  })
  menus.mergeMenu({
    'contextMenu.mainArea': {
      'contextMenu.others': {
        'linked.context': {
          order: 22,
          menuItemFactory: () => ({ id: 'linked.context', type: MenuItemType.SUBITEMS, title: 'Data Type', icon: 'linked-icon-geography', tooltip: 'Linked data types: Stocks and Geography' }),
          ...button(LINKED_COMMANDS.card, 0, 'Show Card', 'All fields of the linked cell (Ctrl/Cmd+Shift+F5)'),
          ...button(LINKED_COMMANDS.insert, 1, 'Insert Data…', 'Put a field of the linked cell into the next empty cell to the right'),
          ...button(LINKED_COMMANDS.stocks, 2, 'Convert to Stocks', 'Convert the selected text to linked Stocks data'),
          ...button(LINKED_COMMANDS.geography, 3, 'Convert to Geography', 'Convert the selected text to linked Geography data'),
          ...button(LINKED_COMMANDS.refresh, 4, 'Refresh', 'Fetch the Stocks data of this workbook again'),
        },
      },
    },
  })
  disposables.push(injector.get(IShortcutService).registerShortcut({
    id: LINKED_COMMANDS.card,
    binding: KeyCode.F5 | MetaKeys.CTRL_COMMAND | MetaKeys.SHIFT,
    preconditions: whenSheetEditorFocused,
  }))

  // ---- clicking a cell's icon opens its card (a "?" opens the Data Selector)
  const activeMark = (unitId: string, sheetId: string, row: number, column: number): CellMark | null => {
    const fSheet = univerAPI.getWorkbook(unitId)?.getSheetBySheetId(sheetId)
    if (!fSheet) return null
    const value = fSheet.getSheet().getCellRaw(row, column)?.v
    const key = cellKey(row, column)
    const entity = store.entity(unitId, sheetId, key)
    if (isLinkedValue(entity, value)) return entity.type
    const mark = unknown.get(`${unitId}|${sheetId}`)?.get(key)
    return mark && mark.text === value ? 'unknown' : null
  }
  let clicks = false
  const listenToClicks = () => {
    if (clicks) return
    try {
      const hover = injector.get(HoverManagerService)
      const renders = injector.get(IRenderManagerService)
      clicks = true
      const subscription = hover.currentPointerDownCell$.subscribe((cell) => {
        const event = cell.event as { offsetX?: number; offsetY?: number; button?: number; shiftKey?: boolean; ctrlKey?: boolean; metaKey?: boolean }
        if (event.button || event.shiftKey || event.ctrlKey || event.metaKey || typeof event.offsetX !== 'number' || typeof event.offsetY !== 'number') return
        const mark = activeMark(cell.unitId, cell.subUnitId, cell.row, cell.col)
        if (!mark) return
        const render = renders.getRenderUnitById(cell.unitId)
        const skeleton = render?.with(SheetSkeletonManagerService).getCurrentSkeleton()
        if (!render || !skeleton) return
        // The pointer and the cell in sheet coordinates (zoom and scrolling taken out).
        const { x } = getTransformCoord(event.offsetX, event.offsetY, render.scene, skeleton)
        const box = skeleton.getCellWithCoordByIndex(cell.row, cell.col)
        const left = box.isMergedMainCell || box.isMerged ? box.mergeInfo.startX : box.startX
        const inside = x - left
        if (inside < 0 || inside > ICON_ZONE) return
        const at = { unitId: cell.unitId, sheetId: cell.subUnitId, row: cell.row, column: cell.col }
        // After Univer has moved the selection to the clicked cell.
        setTimeout(() => run((c) => (mark === 'unknown' ? c.openSelector(at) : c.openCard(at))), 0)
      })
      disposables.push({ dispose: () => subscription.unsubscribe() })
    } catch {
      // The sheets UI is not up yet; a later lifecycle stage retries.
    }
  }
  listenToClicks()
  disposables.push(univerAPI.addEvent(univerAPI.Event.LifeCycleChanged, listenToClicks))

  // ---- selecting a linked cell offers Insert Data (the runtime shows the button once loaded)
  disposables.push(univerAPI.addEvent(univerAPI.Event.SelectionChanged, () => {
    const fWorkbook = univerAPI.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    const range = fSheet?.getSelection()?.getActiveRange()?.getRange()
    const single = range && range.startRow === range.endRow && range.startColumn === range.endColumn
    const linked = !!(fWorkbook && fSheet && single && activeMark(fWorkbook.getId(), fSheet.getSheetId(), range.startRow, range.startColumn) && activeMark(fWorkbook.getId(), fSheet.getSheetId(), range.startRow, range.startColumn) !== 'unknown')
    if (linked) run((c) => c.selectionChanged())
    else controller?.selectionChanged()
  }))

  // ---- Data > Refresh All Connections refreshes Stocks too
  const connections = connectionsController()
  if (connections) {
    disposables.push({
      dispose: connections.onRefreshed(async (event) => {
        if (!event.all) return { refreshed: 0, failed: 0 }
        const hasStocks = Object.values(store.get(event.unitId).sheets).some((cells) => Object.values(cells).some((entity) => entity.type === 'stock'))
        if (!hasStocks) return { refreshed: 0, failed: 0 }
        const loaded = await load()
        if (!loaded) return { refreshed: 0, failed: 0 }
        const result = await loaded.refresh({ interactive: false, unitId: event.unitId })
        return { refreshed: result.refreshed, failed: result.failed }
      }),
    })
  }

  if (import.meta.env.DEV) {
    ;(window as unknown as { __linked?: unknown }).__linked = {
      store,
      state: () => store.all(),
      convert: async (type: LinkedType) => (await load())?.convertSelection(type),
      refresh: async () => (await load())?.refresh({ interactive: true }),
      openCard: async (ref?: string) => (await load())?.openCardByRef(ref),
      insertField: async (ref: string, field: string) => (await load())?.insertFieldByRef(ref, field),
      entity: async (ref: string) => (await load())?.entityByRef(ref),
      selector: async () => (await load())?.selectorState(),
      load,
    }
  }

  return () => {
    disposed = true
    controller?.dispose()
    controller = null
    disposables.forEach((d) => d.dispose())
    setMarkSource(null)
    store.dispose()
    if (import.meta.env.DEV) delete (window as unknown as { __linked?: unknown }).__linked
  }
}
