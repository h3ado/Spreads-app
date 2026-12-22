import { IconManager, IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService, IConfigService, IResourceManagerService, UniverInstanceType } from '@univerjs/presets'
import { type ComponentType, createElement, lazy, Suspense } from 'react'
import { attachSqlWorker, setSqlHost } from '../functions/sql'
import { DATA_RESOURCE, type PersistedState } from './db/persist'
import { followStructure } from '../util/follow-structure'
import { followPivots } from './pivot/follow'
import { SLICER_COMPONENT_KEY } from './pivot/slicers'
import { DataStore, MODEL_MUTATIONS, SET_DATA_SHEET_MUTATION, SET_PIVOT_MUTATION, SET_TABLE_MUTATION, type SetModelParams, type SetPivotParams, type SetTableParams } from './store'
import { testHooks } from '../app/test-hooks'

type Runtime = typeof import('./runtime')
type Controller = import('./runtime').DataController

const ICON_KEY = 'sheet-data-icon'
const PIVOT_ICON_KEY = 'sheet-data-pivot-icon'
const MODEL_ICON_KEY = 'sheet-data-model-icon'
/** The "Fields, Items & Sets" dropdown of PivotTable Analyze. */
const PIVOT_CALC_MENU = 'sheet-data.menu.pivot-calc'
/** Same key as in `controller.ts`; repeated here so the menus do not import the runtime. */
const SIDEBAR_COMPONENT_KEY = 'sheet-data-sidebar'

function DataIcon() {
  const ring = (cy: number) => createElement('ellipse', { cx: 8, cy, rx: 5, ry: 1.9, fill: 'none', stroke: 'currentColor', strokeWidth: 1.2 })
  return createElement(
    'svg',
    { viewBox: '0 0 16 16', width: '1em', height: '1em', 'aria-hidden': true },
    ring(3.6),
    createElement('path', { d: 'M3 3.6v8.8c0 1 2.2 1.9 5 1.9s5-.9 5-1.9V3.6M3 8c0 1 2.2 1.9 5 1.9s5-.9 5-1.9', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2 }),
  )
}

function PivotIcon() {
  return createElement(
    'svg',
    { viewBox: '0 0 16 16', width: '1em', height: '1em', 'aria-hidden': true },
    createElement('rect', { x: 2, y: 2, width: 12, height: 12, rx: 1.2, fill: 'none', stroke: 'currentColor', strokeWidth: 1.2 }),
    createElement('path', { d: 'M2 5.6h12M5.6 2v12', fill: 'none', stroke: 'currentColor', strokeWidth: 1.2 }),
    createElement('path', { d: 'M8 11.5h3.2V8.6M9.8 10l1.4 1.5 1.4-1.5', fill: 'none', stroke: 'currentColor', strokeWidth: 1.1, strokeLinecap: 'round', strokeLinejoin: 'round' }),
  )
}

function ModelIcon() {
  const box = (x: number, y: number) => createElement('rect', { x, y, width: 5, height: 4.4, rx: 0.8, fill: 'none', stroke: 'currentColor', strokeWidth: 1.2 })
  return createElement(
    'svg',
    { viewBox: '0 0 16 16', width: '1em', height: '1em', 'aria-hidden': true },
    box(1.5, 2), box(9.5, 2), box(5.5, 9.6),
    createElement('path', { d: 'M6.5 4.2h3M4 6.4l2.6 3.2M12 6.4l-2.6 3.2', fill: 'none', stroke: 'currentColor', strokeWidth: 1.1 }),
  )
}

/** The slicer frame from the dashboards chunk, with a placeholder until it arrives. */
function dashboardSlicer(fallback: ReturnType<typeof createElement>) {
  const Loaded = lazy(() => import('../dashboard/ui/SlicerFrame'))
  return (props: Record<string, unknown>) => createElement(Suspense, { fallback }, createElement(Loaded, props))
}

/** Starts the data feature if needed and gives its controller (data connections load into DuckDB through it). */
let dataControllerLoader: (() => Promise<Controller>) | null = null
export function loadDataController(): Promise<Controller> {
  if (!dataControllerLoader) return Promise.reject(new Error('The data feature is not running.'))
  return dataControllerLoader()
}

/** The running data store (null before `installData` or after it shut down), for features built on data tables (src/bigsheet). */
let currentStore: DataStore | null = null
export function dataStore(): DataStore | null {
  return currentStore
}

/**
 * Big data and pivot tables: DuckDB-backed data tables, the pivot builder, slicers and =SQL().
 * Called once on the UI thread after the grid starts. Workbooks are replaced when the
 * user opens a file or starts a new one, so anything installed here must follow the
 * active workbook rather than capture it.
 *
 * Installed eagerly: the menus, the state store with its two mutations and the
 * workbook resource (so a file with data tables can be opened and saved again
 * without the database ever starting), and the host end of `=SQL()`.
 * Everything else (the controller, DuckDB, the panel, the viewer) is a separate
 * chunk, loaded the first time a data feature is used or a workbook that contains
 * data tables or pivots is opened.
 *
 * @returns a function that removes everything this installed.
 */
export function installData(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Runtime> | null = null
  const store = new DataStore()
  currentStore = store

  const load = (): Promise<Runtime> => {
    loading ??= import('./runtime').then((runtime) => {
      // The grid may have been torn down while the chunk was downloading.
      if (!disposed) controller = runtime.startData(engine, store)
      return runtime
    })
    return loading
  }
  const withController = async (): Promise<Controller> => {
    await load()
    if (!controller) throw new Error('The spreadsheet was closed.')
    return controller
  }

  dataControllerLoader = withController

  // ---- state: mutations and the workbook resource
  const commands = injector.get(ICommandService)
  disposables.push(
    commands.registerCommand({ id: SET_TABLE_MUTATION, type: CommandType.MUTATION, handler: (_accessor, params: SetTableParams) => store.setTable(params) }),
    commands.registerCommand({ id: SET_PIVOT_MUTATION, type: CommandType.MUTATION, handler: (_accessor, params: SetPivotParams) => store.setPivot(params) }),
    // The data model: relationships, measures, calculated columns, diagram positions.
    // Data sheets (src/bigsheet): which sheet tabs show a data table, and how.
    commands.registerCommand({ id: SET_DATA_SHEET_MUTATION, type: CommandType.MUTATION, handler: (_accessor, params: SetModelParams<import('../bigsheet/model').DataSheetDef>) => store.setDataSheet(params) }),
    ...Object.entries(MODEL_MUTATIONS).map(([id, part]) => commands.registerCommand({ id, type: CommandType.MUTATION, handler: (_accessor, params: SetModelParams<unknown>) => store.setModel(part, params) })),
    injector.get(IResourceManagerService).registerPluginResource<PersistedState>({
      pluginName: DATA_RESOURCE,
      businesses: [UniverInstanceType.UNIVER_SHEET],
      toJson: (unitId) => (store.isEmpty(unitId) ? '' : store.serialize(unitId)),
      parseJson: (text) => store.parse(text),
      onLoad: (unitId, state) => store.load(unitId, state),
      onUnLoad: (unitId) => store.unload(unitId),
    }),
  )
  // A workbook that already holds tables or pivots needs the implementation straight away.
  disposables.push({
    dispose: store.subscribe((event) => {
      if (event.type === 'load' && !store.isEmpty(event.unitId)) void load()
    }),
  })
  // Pivots follow inserted/deleted rows and columns and deleted sheets in the same undo step.
  disposables.push(followStructure(injector, (event) => followPivots(store, event)))

  // ---- =SQL(): this thread hosts the database; the formula worker gets a private port to it
  setSqlHost(async (request) => (await withController()).runFormula(request))
  const worker = (injector.get(IConfigService).getConfig('rpc.main-thread.config') as { workerURL?: unknown } | undefined)?.workerURL
  if (typeof Worker !== 'undefined' && worker instanceof Worker) disposables.push({ dispose: attachSqlWorker(worker) })

  // ---- components Univer mounts: thin placeholders until the chunk arrives
  const lazyComponent = (pick: (runtime: Runtime) => ComponentType<Record<string, unknown>>, fallback: ReturnType<typeof createElement>) => {
    const Loaded = lazy(() => load().then((runtime) => ({ default: pick(runtime) })))
    return (props: Record<string, unknown>) => createElement(Suspense, { fallback }, createElement(Loaded, props))
  }
  const box = createElement('div', { style: { width: '100%', height: '100%', boxSizing: 'border-box', background: '#fff', border: '1px solid #d9dce1', borderRadius: 6 } })
  disposables.push(
    univerAPI.registerComponent(SIDEBAR_COMPONENT_KEY, lazyComponent((runtime) => runtime.DataSidebar as ComponentType<Record<string, unknown>>, createElement('div', null, 'Loading…'))),
    // Every slicer (pivot-bound or not) is drawn by the dashboards feature's frame (src/dashboard/ui/SlicerFrame.tsx).
    univerAPI.registerComponent(SLICER_COMPONENT_KEY, dashboardSlicer(box)),
    injector.get(IconManager).register(ICON_KEY, DataIcon),
    injector.get(IconManager).register(PIVOT_ICON_KEY, PivotIcon),
    injector.get(IconManager).register(MODEL_ICON_KEY, ModelIcon),
  )

  // ---- menus
  const report = (error: unknown) => console.error('Data feature', error)
  const actions: Array<{ id: string; title: string; tooltip: string; icon: string; run(controller: Controller): unknown }> = [
    { id: 'sheet-data.open-panel', title: 'Data tables', tooltip: 'Import big CSV, Parquet or JSON files and work with them beside the sheet', icon: ICON_KEY, run: (c) => c.openPanel({ kind: 'tables' }) },
    { id: 'sheet-data.import', title: 'Import data file', tooltip: 'Import a CSV, TSV, Parquet or JSON file as a data table', icon: 'sheet-data-import-icon', run: (c) => (c.openPanel({ kind: 'tables' }), c.pickAndImport()) },
    { id: 'sheet-data.pivot', title: 'Pivot table', tooltip: 'Summarise the selected cells or a data table', icon: PIVOT_ICON_KEY, run: (c) => c.createPivotFromContext() },
    { id: 'sheet-data.refresh-all', title: 'Refresh all pivots', tooltip: 'Recalculate every pivot table from its source', icon: 'sheet-data-pivot-refresh-icon', run: (c) => c.pivots.refreshAll() },
    { id: 'sheet-data.relationships', title: 'Relationships', tooltip: 'Relate data tables, and define measures and calculated columns (the data model)', icon: MODEL_ICON_KEY, run: (c) => c.model.openDialog() },
    // PivotTable Analyze: act on the pivot whose builder is open, or the one at the selected cell.
    { id: 'sheet-data.pivot-calc-field', title: 'Calculated Field…', tooltip: 'Add a field to the PivotTable calculated from the sums of other fields, such as = Revenue - Cost', icon: 'sheet-data-calc-field-icon', run: (c) => c.pivots.openDialog({ kind: 'field' }) },
    { id: 'sheet-data.pivot-calc-item', title: 'Calculated Item…', tooltip: 'Add an item to a row or column field calculated from its other items, such as = North + South', icon: 'sheet-data-calc-item-icon', run: (c) => c.pivots.openDialog({ kind: 'item' }) },
    {
      id: 'sheet-data.pivot-refresh',
      title: 'Refresh PivotTable',
      tooltip: 'Recalculate the selected PivotTable from its source',
      icon: 'sheet-data-pivot-refresh-icon',
      run: (c) => {
        const id = c.pivots.currentPivotId()
        if (id) return c.pivots.refresh(id, { announce: true })
        c.notify('Select a cell in a PivotTable first.', 'info')
      },
    },
    {
      id: 'sheet-data.pivot-chart',
      title: 'PivotChart',
      tooltip: 'Insert a chart of the selected PivotTable that follows it as it changes',
      icon: 'sheet-data-pivot-chart-icon',
      run: (c) => {
        const id = c.pivots.currentPivotId()
        if (id) return c.pivots.insertChart(id)
        c.notify('Select a cell in a PivotTable first.', 'info')
      },
    },
    {
      id: 'sheet-data.pivot-auto-refresh',
      title: 'Refresh When Data Changes',
      tooltip: 'Turn on or off redrawing the selected PivotTable by itself when its source changes',
      icon: 'sheet-data-auto-refresh-icon',
      run: async (c) => {
        const id = c.pivots.currentPivotId()
        const def = id ? c.pivots.get(id) : null
        if (!id || !def) return c.notify('Select a cell in a PivotTable first.', 'info')
        const on = def.refreshOnChange === false
        await c.pivots.setRefreshOnChange(id, on)
        c.notify(`${def.name}: refresh when data changes is ${on ? 'on' : 'off'}.`, 'info')
      },
    },
  ]
  for (const action of actions) {
    disposables.push(commands.registerCommand({
      id: action.id,
      type: CommandType.COMMAND,
      handler: () => {
        void withController().then(action.run).catch(report)
        return true
      },
    }))
  }
  const button = (action: typeof actions[number], order: number, id = action.id) => ({
    [id]: { order, menuItemFactory: () => ({ id: action.id, type: MenuItemType.BUTTON, icon: action.icon, title: action.title, tooltip: action.tooltip }) },
  })
  const menus = injector.get(IMenuManagerService)
  menus.mergeMenu({ 'ribbon.data': { 'ribbon.data.analysis': { ...button(actions[0], 30), ...button(actions[1], 31), ...button(actions[2], 32), ...button(actions[3], 33), ...button(actions[4], 34) } } })
  menus.mergeMenu({ 'ribbon.insert': { 'ribbon.insert.tables': { order: 0, title: 'Tables', ...button(actions[2], 21) } } })
  menus.mergeMenu({ 'ribbon.insert': { 'ribbon.insert.charts': { ...button(actions.find((action) => action.id === 'sheet-data.pivot-chart')!, 30) } } })
  const byId = (id: string) => actions.find((action) => action.id === id)!
  menus.mergeMenu({
    'ribbon.insert': {
      'ribbon.insert.pivot-analyze': {
        order: 0.1,
        title: 'PivotTable Analyze',
        [PIVOT_CALC_MENU]: {
          order: 0,
          menuItemFactory: () => ({ id: PIVOT_CALC_MENU, type: MenuItemType.SUBITEMS, icon: 'sheet-data-calc-field-icon', title: 'Fields, Items & Sets', tooltip: 'Calculated fields and calculated items of the selected PivotTable' }),
          ...button(byId('sheet-data.pivot-calc-field'), 0),
          ...button(byId('sheet-data.pivot-calc-item'), 1),
        },
        ...button(byId('sheet-data.pivot-refresh'), 1),
        ...button(byId('sheet-data.refresh-all'), 2, 'sheet-data.refresh-all'),
        ...button(byId('sheet-data.pivot-auto-refresh'), 3),
      },
    },
  })
  menus.mergeMenu({ 'contextMenu.mainArea': { 'contextMenu.others': button(actions[2], 21) } })

  // In development, a way for tests and the console to start the feature without clicking a menu.
  if (testHooks()) (window as unknown as { __dataReady?: unknown }).__dataReady = withController

  return () => {
    disposed = true
    if (dataControllerLoader === withController) dataControllerLoader = null
    if (currentStore === store) currentStore = null
    setSqlHost(null)
    controller?.dispose()
    controller = null
    disposables.forEach((d) => d.dispose())
  }
}
