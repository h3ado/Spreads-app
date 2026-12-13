/**
 * Data sheets: sheet tabs of a million rows or more, backed by a DuckDB data table
 * (src/data) instead of Univer cells. Called once on the UI thread after the grid
 * and the data feature start.
 *
 * Eager (small): the registry of data sheet names, kept in step with the workbook
 * and handed to the formula worker (formulas like `=SUM(BigData!C:C)` are rewritten
 * by it, see rewrite.ts); the host end of `__BIGSHEET`; the menu entries. The grid,
 * the controller and everything that talks to the database are a lazy chunk
 * (runtime.tsx), loaded once a workbook has a data sheet or one is made.
 *
 * `window.__bigsheet` (dev builds): `ready()` gives the controller; `open(file)`,
 * `fromTable(tableId)`, `generate(rows, name?)` (a synthetic table for benchmarks),
 * `registry()`.
 *
 * @returns a function that removes everything this installed.
 */
import { IMenuManagerService, MenuItemType } from '@univerjs/preset-sheets-core'
import type { FUniver, IDisposable, Univer } from '@univerjs/presets'
import { CommandType, ICommandService, IConfigService } from '@univerjs/presets'
import { dataStore, loadDataController } from '../data'
import type { DataStore } from '../data/store'
import { attachBigsheetWorker, clearBigsheetCache, postRegistry, setBigsheetHost } from './function'
import { registry, type RegistryEntry, setRegistry } from './registry'

type Controller = import('./controller').BigSheetController

export const OPEN_DATA_SHEET_COMMAND = 'bigsheet.open-file'
export const CONVERT_TABLE_COMMAND = 'bigsheet.convert-table'
export const EXPORT_PARQUET_COMMAND = 'bigsheet.export-parquet'

let controllerLoader: (() => Promise<Controller>) | null = null
/** The data sheet controller, started if needed (for the app shell's file opening). */
export function loadBigsheet(): Promise<Controller> {
  if (!controllerLoader) return Promise.reject(new Error('Data sheets are not running.'))
  return controllerLoader()
}

export function installBigsheet(engine: { univer: Univer; univerAPI: FUniver }): () => void {
  const { univerAPI } = engine
  const injector = engine.univer.__getInjector()
  const disposables: IDisposable[] = []
  let disposed = false
  let controller: Controller | null = null
  let loading: Promise<Controller> | null = null

  const load = (): Promise<Controller> => {
    loading ??= Promise.all([import('./runtime'), loadDataController()]).then(([runtime, data]) => {
      if (disposed) throw new Error('The spreadsheet was closed.')
      controller = runtime.startBigsheet(univerAPI, data)
      return controller
    })
    loading.catch(() => {
      loading = null
    })
    return loading
  }
  controllerLoader = load

  // ---- the registry: which sheet names are data sheets, here and in the formula worker
  const worker = (injector.get(IConfigService).getConfig('rpc.main-thread.config') as { workerURL?: unknown } | undefined)?.workerURL
  const hasWorker = typeof Worker !== 'undefined' && worker instanceof Worker
  /** Bumped when a table's rows or calculated columns change, so cached answers are not reused. */
  const tableVersions = new Map<string, number>()
  let recalcTimer = 0
  let hadEntries = false

  const compute = (store: DataStore): RegistryEntry[] => {
    const entries: RegistryEntry[] = []
    for (const unitId of store.unitIds()) {
      const workbook = univerAPI.getWorkbook(unitId)
      if (!workbook) continue
      for (const def of store.dataSheets(unitId)) {
        const sheet = workbook.getSheetBySheetId(def.id)
        const table = store.table(unitId, def.tableId)
        if (!sheet || !table) continue
        const calc = store.calculatedColumns(unitId, table.id).map((column) => `${column.name}=${column.expression}`).join('|')
        entries.push({ unitId, sheetId: def.id, name: sheet.getSheetName(), version: `${table.id}:${tableVersions.get(`${unitId}|${table.id}`) ?? 0}:${table.rowCount}:${table.columns.length}:${calc}` })
      }
    }
    return entries
  }

  const sync = () => {
    const store = dataStore()
    if (!store || disposed) return
    const before = registry()
    const next = compute(store)
    setRegistry(next)
    if (registry() === before) return
    clearBigsheetCache()
    if (hasWorker) postRegistry(worker as Worker, next)
    // A workbook with data sheets needs the grid and the database.
    if (next.length) void load().catch(() => {})
    if (!next.length && !hadEntries) return
    hadEntries = next.length > 0
    window.clearTimeout(recalcTimer)
    recalcTimer = window.setTimeout(() => {
      try {
        univerAPI.getFormula().executeCalculation()
      } catch {
        // No workbook at the moment.
      }
    }, 60)
  }

  const store = dataStore()
  if (store) {
    disposables.push({
      dispose: store.subscribe((event) => {
        if (event.type === 'table') tableVersions.set(`${event.unitId}|${event.id}`, (tableVersions.get(`${event.unitId}|${event.id}`) ?? 0) + 1)
        if (event.type === 'model' && event.part === 'calculatedColumn') {
          const tableId = ((event.after ?? event.before) as { tableId?: string } | null)?.tableId
          if (tableId) tableVersions.set(`${event.unitId}|${tableId}`, (tableVersions.get(`${event.unitId}|${tableId}`) ?? 0) + 1)
        }
        if (event.type === 'load' && store.dataSheets(event.unitId).length) void load().catch(() => {})
        // After the mutation finished (the workbook may not show the new sheet yet).
        queueMicrotask(sync)
      }),
    })
  }
  disposables.push(univerAPI.addEvent(univerAPI.Event.CommandExecuted, (command) => {
    if (/^sheet\.mutation\.(set-worksheet-name|insert-sheet|remove-sheet)/.test(command.id)) queueMicrotask(sync)
  }))
  disposables.push(univerAPI.addEvent(univerAPI.Event.WorkbookCreated, () => queueMicrotask(sync)))
  disposables.push(univerAPI.addEvent(univerAPI.Event.WorkbookDisposed, () => queueMicrotask(sync)))
  disposables.push({ dispose: () => window.clearTimeout(recalcTimer) })

  // ---- __BIGSHEET: this thread answers; the formula worker gets a private port
  setBigsheetHost(async (request) => (await load()).answer(request))
  if (hasWorker) disposables.push({ dispose: attachBigsheetWorker(worker as Worker) })

  // ---- commands and menus
  const commands = injector.get(ICommandService)
  const report = (error: unknown) => console.error('Data sheets', error)
  const notify = (text: string) => {
    try {
      univerAPI.showMessage({ content: text, type: 'warning' as never, duration: 5000 })
    } catch {
      console.warn(text)
    }
  }
  disposables.push(
    commands.registerCommand({
      id: OPEN_DATA_SHEET_COMMAND,
      type: CommandType.COMMAND,
      handler: () => {
        void load().then((c) => c.pickAndOpen()).catch(report)
        return true
      },
    }),
    commands.registerCommand({
      id: CONVERT_TABLE_COMMAND,
      type: CommandType.COMMAND,
      handler: (_accessor, params?: { tableId?: string }) => {
        void load().then(async (c) => {
          const unitId = c.data.activeUnitId()
          const tables = unitId ? c.data.store.tables(unitId) : []
          const tableId = params?.tableId ?? (tables.length === 1 ? tables[0].id : null)
          if (!tableId) {
            c.data.openPanel({ kind: 'tables' })
            notify(tables.length ? 'Choose "Data sheet" on one of the data tables.' : 'Import a data file first (Data › Import data file), or use Open as data sheet.')
            return
          }
          c.convertTable(tableId)
        }).catch(report)
        return true
      },
    }),
    commands.registerCommand({
      id: EXPORT_PARQUET_COMMAND,
      type: CommandType.COMMAND,
      handler: () => {
        void load().then(async (c) => {
          const active = c.active()
          if (!active) {
            notify('Select a data sheet first.')
            return
          }
          const bytes = await c.exportParquet(active.unitId, active.sheetId)
          const url = URL.createObjectURL(new Blob([bytes as unknown as BlobPart], { type: 'application/vnd.apache.parquet' }))
          const link = document.createElement('a')
          link.href = url
          link.download = `${active.name}.parquet`
          link.click()
          setTimeout(() => URL.revokeObjectURL(url), 10_000)
        }).catch(report)
        return true
      },
    }),
  )
  const button = (id: string, order: number, title: string, tooltip: string, icon: string) => ({
    [id]: { order, menuItemFactory: () => ({ id, type: MenuItemType.BUTTON, icon, title, tooltip }) },
  })
  injector.get(IMenuManagerService).mergeMenu({
    'ribbon.data': {
      'ribbon.data.analysis': {
        ...button(OPEN_DATA_SHEET_COMMAND, 35, 'Open as data sheet', 'Open a CSV, Parquet or JSON file of any size as a sheet backed by the database (millions of rows)', 'bigsheet-open-icon'),
        ...button(CONVERT_TABLE_COMMAND, 36, 'Convert to data sheet', 'Show a data table as a sheet tab: scroll, sort, filter and use its columns in formulas', 'bigsheet-convert-icon'),
        ...button(EXPORT_PARQUET_COMMAND, 37, 'Export data sheet as Parquet', 'Every row of the active data sheet as a Parquet file', 'bigsheet-export-icon'),
      },
    },
  })

  // A workbook already open with data sheets.
  queueMicrotask(sync)

  if (import.meta.env.DEV) {
    ;(window as unknown as { __bigsheet?: unknown }).__bigsheet = {
      ready: load,
      registry: () => registry(),
      open: async (file: File) => (await load()).openFile(file),
      fromTable: async (tableId: string) => (await load()).convertTable(tableId),
      generate: async (rows: number, name?: string) => (await load()).generate(rows, name),
    }
  }

  return () => {
    disposed = true
    if (controllerLoader === load) controllerLoader = null
    setBigsheetHost(null)
    setRegistry([])
    controller?.dispose()
    controller = null
    disposables.forEach((d) => d.dispose())
  }
}
