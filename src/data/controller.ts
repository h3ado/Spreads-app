/**
 * The glue between the database and the spreadsheet engine, for data tables.
 *
 * It follows workbooks as they come and go (each gets its own schema and
 * connection, dropped when the workbook is disposed), loads and saves table rows,
 * runs imports, answers `=SQL()` and owns what the side panel and the viewer show.
 * Pivots and slicers live in `pivots.ts`, which hangs off this controller.
 *
 * Table definitions change only through the `set-table` mutation (see `store.ts`),
 * so undo/redo and the unsaved-changes marker work as for any other edit. The rows
 * themselves are not part of undo: deleting a table removes its definition and
 * keeps the rows until the workbook closes, so undo can bring it straight back.
 */
import { nameUndoEntry } from '../history/undo/recorder'
import type { FUniver, ICommandInfo, IDisposable, IMutationInfo, Injector, IWorksheetData, Univer } from '@univerjs/presets'
import { CommandType, ICommandService, IUndoRedoService, mergeWorksheetSnapshotWithDefault } from '@univerjs/presets'
import { InsertSheetMutation, InsertSheetUndoMutationFactory, SetWorksheetActiveOperation } from '@univerjs/sheets'
import type { SqlFunctionRequest, SqlFunctionResponse } from '../functions/sql'
import { type Connection, Engine, type ExtensionOrigin } from './db/engine'
import { bindArguments, checkAst, guardSelect, type SqlArgument } from './db/guard'
import { fingerprint } from './db/hash'
import { exportCsvSql, exportParquetSql, extensionFor, importSql, readerSql } from './db/import'
import { listOpfs, readOpfs, removeOpfs, writeOpfs } from './db/opfs'
import { fromBase64, planStorage, toBase64 } from './db/persist'
import { createRangeTableSql, rangeTable } from './db/range-table'
import { ident, inline, int, join, type Sql, sql } from './db/sql'
import {
  type CellScalar, type Column, type DataTable, formatCount, formatFromFileName, isoDate, isoDateTime, kindOfType, newId, serialFromEpochMs,
  type SourceFormat, type StorageMode, tableNameFromFile, tableNameProblem, uniqueName,
} from './model'
import { compileExpression } from '../query/expr'
import { ModelManager } from './model/manager'
import type { CalculatedColumn } from './model/types'
import { PivotManager } from './pivots'
import { DaxError } from './model/dax/parser'
import { type DataStore, SET_TABLE_MUTATION, type SetTableParams, type StoreEvent } from './store'
import { PAGE_SIZE, type ViewerSource, ViewSession } from './viewer/session'

export type TableState = 'loading' | 'ready' | 'missing' | 'error'

export interface TableStatus {
  state: TableState
  message?: string
}

export interface TableInfo {
  table: DataTable
  status: TableStatus
  /** How the rows will be written on the next save; null while the export is still being prepared. */
  storage: StorageMode | null
  /** Size of the Parquet export, when known. */
  bytes: number | null
}

export interface ImportJob {
  id: string
  fileName: string
  /** 0..1 when the database reports progress. */
  fraction: number | null
  stage: 'starting' | 'reading' | 'finishing'
  cancel(): void
}

export type PanelState = { kind: 'tables' } | { kind: 'pivot'; pivotId: string } | null

interface UnitRuntime {
  unitId: string
  /** Schema of the views the user's SQL sees (one per table, by its name). */
  schema: string
  /** Schema of the tables that hold the rows (named by table id). */
  dataSchema: string
  connection: Connection
  status: Map<string, TableStatus>
  /** View currently defined for each table id. */
  views: Map<string, string>
  /** Tables whose rows are read through a view that adds their calculated columns (`v_<id>` in the data schema). */
  calcViews: Set<string>
  /** Calculated columns that could not be added, with the reason. */
  calcProblems: Map<string, string>
  /** Files picked in this session, for "refresh from file". */
  files: Map<string, File | FileSystemFileHandle>
  /** Tables the last save wrote as a reference; their rows must be in OPFS. */
  referenced: Set<string>
  /** Tables whose rows are known to be in OPFS. */
  inOpfs: Set<string>
  ready: Promise<void>
  disposed: boolean
}

export const SIDEBAR_COMPONENT_KEY = 'sheet-data-sidebar'
const SIDEBAR_ID = 'sheet-data-sidebar'

/** `=SQL()` results larger than this are refused with #NUM!. */
export const SQL_ROW_LIMIT = 100_000
/** Rows an ad-hoc query in the viewer may keep. */
export const VIEWER_RESULT_LIMIT = 1_000_000
/** Copying to a sheet asks for confirmation above this many rows. */
export const COPY_WARN_ROWS = 100_000
/** A sheet cannot usefully hold more rows than Excel's limit. */
export const COPY_MAX_ROWS = 1_048_575

export class DataController {
  readonly pivots: PivotManager
  readonly model: ModelManager
  readonly injector: Injector
  readonly commands: ICommandService
  private readonly undoRedo: IUndoRedoService
  private readonly disposables: IDisposable[] = []
  private readonly listeners = new Set<() => void>()
  private readonly units = new Map<string, UnitRuntime>()
  private readonly attaching = new Map<string, Promise<UnitRuntime | null>>()
  private engine: Promise<Engine> | null = null
  private version = 0
  private unitSeq = 0
  private tempSeq = 0
  private panel: PanelState = null
  private sidebar: IDisposable | null = null
  private viewerSource: ViewerSource | null = null
  private readonly jobs = new Map<string, ImportJob>()
  private readonly sqlUnits = new Set<string>()
  private recalcTimer: ReturnType<typeof setTimeout> | null = null
  private readonly sqlErrors = new Map<string, string>()
  private extensionOrigin: ExtensionOrigin | null = null
  disposed = false

  constructor(readonly univer: Univer, readonly api: FUniver, readonly store: DataStore) {
    this.injector = univer.__getInjector()
    this.commands = this.injector.get(ICommandService)
    this.undoRedo = this.injector.get(IUndoRedoService)
    this.pivots = new PivotManager(this)
    this.model = new ModelManager(this)

    this.disposables.push({ dispose: store.subscribe((event) => this.onStore(event)) })
    store.onSerialize = (unitId, referenced) => this.onSerialize(unitId, referenced)
    this.disposables.push(api.addEvent(api.Event.ActiveSheetChanged, () => this.bump()))
    // Workbooks that are already open and hold data need their rows loaded.
    for (const unitId of store.unitIds()) if (!store.isEmpty(unitId)) void this.attach(unitId)
  }

  dispose(): void {
    if (this.disposed) return
    this.disposed = true
    this.pivots.dispose()
    this.model.dispose()
    this.closePanel()
    this.closeViewer()
    for (const job of this.jobs.values()) job.cancel()
    this.store.onSerialize = null
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.listeners.clear()
    if (this.recalcTimer) clearTimeout(this.recalcTimer)
    this.units.clear()
    void this.engine?.then((engine) => engine.dispose(), () => {})
    this.engine = null
  }

  // ------------------------------------------------------------ subscribing

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = (): number => this.version

  bump(): void {
    this.version += 1
    this.listeners.forEach((listener) => listener())
  }

  notify(text: string, kind: 'error' | 'info' | 'warning' | 'success' = 'info'): void {
    try {
      this.api.showMessage({ content: text, type: kind as never, duration: kind === 'error' ? 8000 : 4000 })
    } catch {
      console.warn(text)
    }
  }

  activeUnitId(): string | null {
    return this.api.getActiveWorkbook()?.getId() ?? null
  }

  // ----------------------------------------------------------------- engine

  /** The database, started on first use. */
  db(): Promise<Engine> {
    if (!this.engine) {
      this.engine = Engine.start()
      this.engine.catch(() => {
        // Let a later attempt try again (e.g. after a network hiccup while fetching the binary).
        this.engine = null
      })
    }
    return this.engine
  }

  /** Whether Parquet/JSON support came from this origin or from DuckDB's repository; null before it was needed. */
  extensionSource(): ExtensionOrigin | null {
    return this.extensionOrigin
  }

  private async extension(name: 'parquet' | 'json'): Promise<void> {
    const engine = await this.db()
    const origin = await engine.ensureExtension(name)
    if (this.extensionOrigin !== 'remote') this.extensionOrigin = origin
  }

  /** The runtime of a workbook, created on first use. Null when the workbook is gone. */
  attach(unitId: string): Promise<UnitRuntime | null> {
    const existing = this.units.get(unitId)
    if (existing) return Promise.resolve(existing)
    let pending = this.attaching.get(unitId)
    if (!pending) {
      pending = this.createUnit(unitId).finally(() => this.attaching.delete(unitId))
      this.attaching.set(unitId, pending)
    }
    return pending
  }

  private async createUnit(unitId: string): Promise<UnitRuntime | null> {
    const engine = await this.db()
    if (this.disposed || !this.api.getWorkbook(unitId)) return null
    const n = ++this.unitSeq
    const schema = `wb_${n}`
    const dataSchema = `wb_${n}_data`
    await engine.exec(sql`CREATE SCHEMA ${ident(schema)}`)
    await engine.exec(sql`CREATE SCHEMA ${ident(dataSchema)}`)
    const connection = await engine.connect()
    // Unqualified names in a user's query resolve to this workbook's views only.
    await connection.query(inline(sql`SET schema = ${schema}`))
    const unit: UnitRuntime = {
      unitId, schema, dataSchema, connection, status: new Map(), views: new Map(), calcViews: new Set(), calcProblems: new Map(), files: new Map(),
      referenced: new Set(), inOpfs: new Set(), ready: Promise.resolve(), disposed: false,
    }
    // The workbook may have been closed while the database was starting.
    if (this.disposed || !this.api.getWorkbook(unitId)) {
      await this.dropUnit(unit)
      return null
    }
    this.units.set(unitId, unit)
    unit.ready = Promise.all(this.store.tables(unitId).map((table) => this.restore(unit, table))).then(() => {})
    this.bump()
    return unit
  }

  private async dropUnit(unit: UnitRuntime): Promise<void> {
    unit.disposed = true
    try {
      const engine = await this.db()
      await unit.connection.close().catch(() => {})
      await engine.exec(sql`DROP SCHEMA IF EXISTS ${ident(unit.schema)} CASCADE`)
      await engine.exec(sql`DROP SCHEMA IF EXISTS ${ident(unit.dataSchema)} CASCADE`)
    } catch {
      // The database is going away too.
    }
  }

  /** Resolves when every table of the workbook has finished loading (or failed to). */
  async ready(unitId: string): Promise<void> {
    const unit = await this.attach(unitId)
    await unit?.ready
  }

  runtime(unitId: string): UnitRuntime | null {
    return this.units.get(unitId) ?? null
  }

  /** The table that holds a data table's rows. */
  physical(unit: UnitRuntime, tableId: string): Sql {
    return ident(unit.dataSchema, `t_${tableId}`)
  }

  /** What a data table's rows are read from: the table itself, or the view that adds its calculated columns. */
  relationOf(unit: UnitRuntime, tableId: string): Sql {
    return unit.calcViews.has(tableId) ? ident(unit.dataSchema, `v_${tableId}`) : this.physical(unit, tableId)
  }

  /** Why a calculated column is not available, or null. */
  calculatedColumnProblem(unitId: string, columnId: string): string | null {
    return this.units.get(unitId)?.calcProblems.get(columnId) ?? null
  }

  /**
   * The calculated columns of a table that compile against its columns, in order, each
   * able to use the ones before it. The rest are reported in `problems`.
   */
  calculatedSelect(table: DataTable, calculated: readonly CalculatedColumn[], problems?: Map<string, string>): { list: Sql[]; columns: Column[] } {
    const available: Column[] = [...table.columns]
    const list: Sql[] = []
    const columns: Column[] = []
    for (const column of calculated) {
      if (available.some((other) => other.name.toLowerCase() === column.name.toLowerCase())) {
        problems?.set(column.id, `"${table.name}" already has a column named "${column.name}".`)
        continue
      }
      const compiled = compileExpression(column.expression, available)
      if (!compiled.ok) {
        problems?.set(column.id, compiled.error)
        continue
      }
      list.push(sql`${compiled.sql} AS ${ident(column.name)}`)
      const added: Column = { name: column.name, type: column.type, kind: kindOfType(column.type) }
      available.push(added)
      columns.push(added)
    }
    return { list, columns }
  }

  /** Rebuilds a table's views after its calculated columns changed. */
  async rebuildViews(unitId: string, tableId: string): Promise<void> {
    const unit = this.units.get(unitId)
    const table = this.store.table(unitId, tableId)
    if (!unit || unit.disposed || !table || unit.status.get(tableId)?.state !== 'ready') return
    await this.createView(unit, table)
    this.scheduleRecalculation(unitId)
    this.bump()
  }

  // ------------------------------------------------------------ store events

  private onStore(event: StoreEvent): void {
    if (event.type === 'load') {
      if (!this.store.isEmpty(event.unitId)) void this.attach(event.unitId)
      this.bump()
      return
    }
    if (event.type === 'unload') {
      const unit = this.units.get(event.unitId)
      this.units.delete(event.unitId)
      this.sqlUnits.delete(event.unitId)
      if (unit) void this.dropUnit(unit)
      if (this.viewerSource?.unitId === event.unitId) this.closeViewer()
      for (const job of this.jobs.values()) job.cancel()
      this.pivots.dropUnit(event.unitId)
      this.closePanel()
      this.bump()
      return
    }
    if (event.type === 'table') {
      void this.syncTable(event.unitId, event.id, event.before, event.after)
      this.bump()
      return
    }
    if (event.type === 'model') {
      if (!this.store.isEmpty(event.unitId)) void this.attach(event.unitId)
      this.model.onStore(event)
      this.bump()
      return
    }
    // Data sheets are followed by src/bigsheet, which subscribes to the store itself.
    if (event.type === 'dataSheet') {
      this.bump()
      return
    }
    this.pivots.onStore(event)
    this.bump()
  }

  /** Brings the database in line with a table definition that was added, renamed, removed or restored by undo. */
  private async syncTable(unitId: string, id: string, before: DataTable | null, after: DataTable | null): Promise<void> {
    const unit = await this.attach(unitId)
    if (!unit || unit.disposed) return
    try {
      if (!after) {
        await this.dropView(unit, id)
      } else if (unit.status.get(id)?.state === 'ready') {
        if (before?.name !== after.name || !unit.views.has(id)) await this.createView(unit, after)
      } else if (!unit.status.has(id)) {
        await this.restore(unit, after)
      }
      await this.replan(unit)
    } catch (error) {
      console.warn('Could not update the data table', error)
    }
    this.scheduleRecalculation(unitId)
    this.bump()
  }

  private async createView(unit: UnitRuntime, table: DataTable): Promise<void> {
    const engine = await this.db()
    const previous = unit.views.get(table.id)
    if (previous && previous !== table.name) await engine.exec(sql`DROP VIEW IF EXISTS ${ident(unit.schema, previous)}`)
    // Calculated columns: a view over the rows that adds them (DuckDB lets each use the ones before it).
    for (const column of this.store.calculatedColumns(unit.unitId, table.id)) unit.calcProblems.delete(column.id)
    const { list } = this.calculatedSelect(table, this.store.calculatedColumns(unit.unitId, table.id), unit.calcProblems)
    const calcView = ident(unit.dataSchema, `v_${table.id}`)
    unit.calcViews.delete(table.id)
    if (list.length) {
      try {
        // A view cannot hold bound parameters: the expressions' values are written as literals (`inline` quotes them).
        await engine.exec(inlineOf(sql`CREATE OR REPLACE VIEW ${calcView} AS SELECT *, ${join(list)} FROM ${this.physical(unit, table.id)}`))
        // A view is only checked when it is read.
        await engine.exec(sql`SELECT * FROM ${calcView} LIMIT 0`)
        unit.calcViews.add(table.id)
      } catch (error) {
        for (const column of this.store.calculatedColumns(unit.unitId, table.id)) if (!unit.calcProblems.has(column.id)) unit.calcProblems.set(column.id, messageOf(error))
        await engine.exec(sql`DROP VIEW IF EXISTS ${calcView}`).catch(() => {})
      }
    } else {
      await engine.exec(sql`DROP VIEW IF EXISTS ${calcView}`)
    }
    await engine.exec(sql`CREATE OR REPLACE VIEW ${ident(unit.schema, table.name)} AS SELECT * FROM ${this.relationOf(unit, table.id)}`)
    unit.views.set(table.id, table.name)
  }

  private async dropView(unit: UnitRuntime, tableId: string): Promise<void> {
    const name = unit.views.get(tableId)
    if (!name) return
    unit.views.delete(tableId)
    const engine = await this.db()
    await engine.exec(sql`DROP VIEW IF EXISTS ${ident(unit.schema, name)}`)
  }

  // ---------------------------------------------------------- load and save

  private setStatus(unit: UnitRuntime, tableId: string, status: TableStatus): void {
    unit.status.set(tableId, status)
    this.bump()
  }

  /** Loads a saved table's rows: from the workbook file when embedded, else from OPFS. */
  private async restore(unit: UnitRuntime, table: DataTable): Promise<void> {
    this.setStatus(unit, table.id, { state: 'loading' })
    try {
      const engine = await this.db()
      const payload = this.store.payload(unit.unitId, table.id)
      const name = engine.fileName('parquet')
      if (payload?.storage === 'embedded' && payload.data) {
        await engine.registerBuffer(name, fromBase64(payload.data))
      } else {
        const file = await readOpfs(table.id)
        if (!file) {
          this.setStatus(unit, table.id, { state: 'missing' })
          return
        }
        unit.inOpfs.add(table.id)
        await engine.registerFile(name, file)
        this.store.setPayload(unit.unitId, table.id, { storage: 'opfs', bytes: file.size })
      }
      try {
        await this.extension('parquet')
        await engine.exec(importSql(this.physical(unit, table.id), name, 'parquet'))
      } finally {
        await engine.dropFile(name)
      }
      if (unit.disposed) return
      // The definition may have been removed (undo) while the rows were loading.
      const current = this.store.table(unit.unitId, table.id)
      if (current) await this.createView(unit, current)
      this.setStatus(unit, table.id, { state: 'ready' })
      this.scheduleRecalculation(unit.unitId)
    } catch (error) {
      this.setStatus(unit, table.id, { state: 'error', message: messageOf(error) })
    }
  }

  // ----------------------------------------------------------- Parquet files (Open / Export)

  /** The first `limit` rows of a Parquet file and how many it has, for opening it as a sheet. */
  async readParquet(bytes: Uint8Array, limit: number): Promise<{ columns: Column[]; rows: CellScalar[][]; total: number }> {
    const engine = await this.db()
    await this.extension('parquet')
    const name = engine.fileName('parquet')
    // A copy: the buffer is handed over to the database worker, and the caller may still need the bytes.
    await engine.registerBuffer(name, bytes.slice())
    try {
      const reader = readerSql(name, 'parquet')
      const total = await engine.count(reader)
      const result = await engine.query(sql`SELECT * FROM ${reader} LIMIT ${int(limit)}`)
      return { columns: result.columns, rows: result.rows, total }
    } finally {
      await engine.dropFile(name)
    }
  }

  /**
   * Cells of a sheet range (column types inferred: number, date, boolean, text) or a data
   * table, written as a Parquet file. Without `header`, the columns are named column_1….
   */
  async exportParquet(source: { kind: 'range'; sheetId: string; range: { startRow: number; endRow: number; startColumn: number; endColumn: number }; header: boolean } | { kind: 'table'; tableId: string }): Promise<Uint8Array> {
    const unitId = this.activeUnitId()
    if (!unitId) throw new Error('No workbook is open.')
    const engine = await this.db()
    await this.extension('parquet')
    const out = engine.fileName('parquet')
    if (source.kind === 'table') {
      const unit = await this.attach(unitId)
      if (!unit) throw new Error('The workbook was closed.')
      if (!this.store.table(unitId, source.tableId)) throw new Error('That data table no longer exists.')
      try {
        await engine.exec(inlineOf(exportParquetSql(sql`(SELECT * FROM ${this.relationOf(unit, source.tableId)})`, out)))
        return await engine.readFile(out)
      } finally {
        await engine.dropFile(out)
      }
    }
    const { rows, isDate } = this.pivots.readCells(unitId, { sheetId: source.sheetId, range: source.range })
    const width = source.range.endColumn - source.range.startColumn + 1
    const cells = rangeTable(source.header ? rows : [new Array(width).fill(null), ...rows], isDate)
    if (cells.columns.length === 0) throw new Error('The range is empty.')
    const temp = ident(`__parquet_export_${newId('x').replace(/\W/g, '_')}`)
    const file = engine.fileName('csv')
    try {
      if (cells.rowCount) await engine.registerText(file, cells.csv)
      await engine.exec(createRangeTableSql(temp, cells, file, true))
      await engine.exec(inlineOf(exportParquetSql(temp, out)))
      return await engine.readFile(out)
    } finally {
      await engine.dropFile(file)
      await engine.dropFile(out)
      await engine.exec(sql`DROP TABLE IF EXISTS ${temp}`).catch(() => {})
    }
  }

  /** Writes a table as Parquet and stores it where the next save expects it. */
  private async exportTable(unit: UnitRuntime, tableId: string): Promise<void> {
    const engine = await this.db()
    await this.extension('parquet')
    const name = engine.fileName('parquet')
    let bytes: Uint8Array
    try {
      await engine.exec(inlineOf(exportParquetSql(this.physical(unit, tableId), name)))
      bytes = await engine.readFile(name)
    } finally {
      await engine.dropFile(name)
    }
    if (unit.disposed) return
    const sizes = this.store.tables(unit.unitId)
      .map((table) => ({ id: table.id, bytes: table.id === tableId ? bytes.length : this.store.payload(unit.unitId, table.id)?.bytes ?? 0 }))
    const mode = planStorage(sizes).get(tableId) ?? 'embedded'
    if (mode === 'opfs' || unit.referenced.has(tableId)) {
      if (await writeOpfs(tableId, bytes)) unit.inOpfs.add(tableId)
      else if (mode === 'opfs') this.notify('This browser could not store the table\'s data, so it will not be saved with the workbook. Keep the original file to re-link it.', 'warning')
    }
    this.store.setPayload(unit.unitId, tableId, mode === 'embedded' ? { storage: 'embedded', data: toBase64(bytes), bytes: bytes.length } : { storage: 'opfs', bytes: bytes.length })
    await this.replan(unit)
    this.bump()
  }

  /**
   * Re-decides which tables are embedded after the set of tables changed, moving
   * rows between the file (base64 in memory) and OPFS as needed.
   */
  private async replan(unit: UnitRuntime): Promise<void> {
    const tables = this.store.tables(unit.unitId)
    const known = tables.filter((table) => typeof this.store.payload(unit.unitId, table.id)?.bytes === 'number')
    const plan = planStorage(known.map((table) => ({ id: table.id, bytes: this.store.payload(unit.unitId, table.id)!.bytes! })))
    for (const table of known) {
      const payload = this.store.payload(unit.unitId, table.id)!
      const mode = plan.get(table.id)!
      if (mode === payload.storage && (mode === 'opfs' || payload.data)) continue
      if (mode === 'opfs' && payload.data) {
        if (await writeOpfs(table.id, fromBase64(payload.data))) {
          unit.inOpfs.add(table.id)
          this.store.setPayload(unit.unitId, table.id, { storage: 'opfs', bytes: payload.bytes })
        }
      } else if (mode === 'embedded' && !payload.data) {
        const file = await readOpfs(table.id)
        if (file) this.store.setPayload(unit.unitId, table.id, { storage: 'embedded', data: toBase64(new Uint8Array(await file.arrayBuffer())), bytes: file.size })
      }
    }
  }

  /** A save wrote these tables as references: make sure OPFS really has their rows. */
  private onSerialize(unitId: string, referenced: string[]): void {
    const unit = this.units.get(unitId)
    if (!unit) return
    unit.referenced = new Set(referenced)
    for (const tableId of referenced) {
      if (unit.inOpfs.has(tableId)) continue
      const payload = this.store.payload(unitId, tableId)
      // Embedded data that a concurrent change turned into a reference, or an export still running:
      // the export writes to OPFS when it finishes because the table is now in `referenced`.
      if (payload?.data) void writeOpfs(tableId, fromBase64(payload.data)).then((ok) => ok && unit.inOpfs.add(tableId))
    }
  }

  // ------------------------------------------------------------------ tables

  /** Tables of a workbook with their status, for the panel. */
  tables(unitId = this.activeUnitId()): TableInfo[] {
    if (!unitId) return []
    const unit = this.units.get(unitId)
    return this.store.tables(unitId).map((table) => {
      const payload = this.store.payload(unitId, table.id)
      const status = unit?.status.get(table.id) ?? { state: 'loading' as const }
      const exported = typeof payload?.bytes === 'number'
      return { table, status, storage: exported ? payload!.storage : null, bytes: exported ? payload!.bytes! : null }
    })
  }

  table(tableId: string, unitId = this.activeUnitId()): DataTable | null {
    return unitId ? this.store.table(unitId, tableId) : null
  }

  importJobs(): ImportJob[] {
    return [...this.jobs.values()]
  }

  /** Runs a mutation that changes a table definition, with an undo step unless told otherwise. */
  private applyTable(unitId: string, id: string, table: DataTable | null, undoable: boolean): void {
    const before = this.store.table(unitId, id)
    const redo: IMutationInfo<SetTableParams> = { id: SET_TABLE_MUTATION, params: { unitId, id, table } }
    const undo: IMutationInfo<SetTableParams> = { id: SET_TABLE_MUTATION, params: { unitId, id, table: before } }
    this.commands.syncExecuteCommand(redo.id, redo.params)
    if (undoable) this.undoRedo.pushUndoRedo({ unitID: unitId, undoMutations: [undo], redoMutations: [redo] })
  }

  /**
   * Imports a file as a new table, or as new rows for an existing one (`replaceId`).
   * The database reads the `File` itself, in pieces; nothing is loaded into a string.
   */
  async importFile(file: File, options: { name?: string; replaceId?: string; handle?: FileSystemFileHandle; format?: SourceFormat } = {}): Promise<DataTable> {
    const unitId = this.activeUnitId()
    if (!unitId) throw new Error('No workbook is open.')
    const format = options.format ?? formatFromFileName(file.name)
    if (!format) throw new Error(`"${file.name}" is not a CSV, TSV, Parquet or JSON file.`)

    const abort = new AbortController()
    const job: ImportJob = { id: newId('job'), fileName: file.name, fraction: null, stage: 'starting', cancel: () => abort.abort() }
    this.jobs.set(job.id, job)
    this.bump()

    let stopProgress = () => {}
    let registered: string | null = null
    let connection: Connection | null = null
    let staging: Sql | null = null
    let engine: Engine | null = null
    try {
      engine = await this.db()
      const unit = await this.attach(unitId)
      if (!unit) throw new Error('The workbook was closed.')
      const extension = extensionFor(format)
      if (extension) await this.extension(extension)

      registered = engine.fileName(format === 'parquet' ? 'parquet' : format === 'json' || format === 'ndjson' ? 'json' : 'csv')
      await engine.registerFile(registered, file)
      const hash = fingerprint(file)
      // Do not let a failed fingerprint reject unhandled while the import is still running.
      hash.catch(() => {})

      connection = await engine.connect()
      // DuckDB only reports progress for connections that ask for its progress bar.
      await connection.query('SET enable_progress_bar = true')
      await connection.query('SET progress_bar_time = 200')
      staging =ident(unit.dataSchema, `import_${job.id}`)
      stopProgress = engine.onProgress(({ fraction }) => {
        if (fraction === null || fraction === job.fraction) return
        job.fraction = fraction
        this.bump()
      })
      job.stage = 'reading'
      this.bump()
      await engine.runCancellable(importSql(staging, registered, format), connection, abort.signal)
      stopProgress()
      job.stage = 'finishing'
      job.fraction = 1
      this.bump()

      const columns = await engine.describe(staging)
      if (columns.length === 0) throw new Error('The file has no columns.')
      const rowCount = await engine.count(staging)
      if (abort.signal.aborted || unit.disposed) throw new DOMException('Cancelled', 'AbortError')

      const existing = options.replaceId ? this.store.table(unitId, options.replaceId) : null
      const id = existing?.id ?? newId('tbl')
      const taken = this.store.tables(unitId).filter((other) => other.id !== id).map((other) => other.name)
      const name = existing?.name ?? uniqueName(options.name?.trim() || tableNameFromFile(file.name), taken)
      const table: DataTable = {
        id,
        name,
        source: { fileName: file.name, format, size: file.size, hash: await hash.catch(() => '') },
        columns,
        rowCount,
      }
      const swapping = staging
      staging = null
      await this.swapIn(unit, swapping, table, !existing)
      unit.files.set(id, options.handle ?? file)
      return table
    } catch (error) {
      if (abort.signal.aborted) throw new DOMException('The import was cancelled.', 'AbortError')
      throw error
    } finally {
      stopProgress()
      this.jobs.delete(job.id)
      if (engine) {
        if (staging) await engine.exec(sql`DROP TABLE IF EXISTS ${staging}`).catch(() => {})
        if (registered) await engine.dropFile(registered)
      }
      await connection?.close().catch(() => {})
      this.bump()
    }
  }

  /**
   * Puts rows loaded into `staging` in place as the table's rows and saves the
   * definition (one undo step for a new table; replacing rows cannot be undone).
   * Then everything that reads the table follows: views, saving, pivots, =SQL().
   */
  private async swapIn(unit: UnitRuntime, staging: Sql, table: DataTable, undoable: boolean): Promise<void> {
    const engine = await this.db()
    const { id } = table
    // Swap the new rows in; the view is rebuilt because its column list is fixed when it is created.
    await this.dropView(unit, id)
    await engine.exec(sql`DROP TABLE IF EXISTS ${this.physical(unit, id)}`)
    await engine.exec(sql`ALTER TABLE ${staging} RENAME TO ${ident(`t_${id}`)}`)
    unit.files.delete(id)
    unit.inOpfs.delete(id)
    this.store.setPayload(unit.unitId, id, null)
    unit.status.set(id, { state: 'ready' })
    this.applyTable(unit.unitId, id, table, undoable)
    await this.createView(unit, table)
    void this.exportTable(unit, id).catch((error: unknown) => {
      this.notify(`"${table.name}" was loaded, but its data could not be prepared for saving: ${messageOf(error)}`, 'warning')
    })
    this.pivots.onTableData(unit.unitId, id)
    this.scheduleRecalculation(unit.unitId)
  }

  /**
   * Makes a data table from cells of a sheet (the first row holds the column names), or
   * re-reads them into an existing one (`replaceId`). The table remembers the range and
   * is re-read when those cells change, so it can take part in relationships like any table.
   */
  async importRange(source: NonNullable<DataTable['source']['range']>, options: { name?: string; replaceId?: string } = {}): Promise<DataTable> {
    const unitId = this.activeUnitId()
    if (!unitId) throw new Error('No workbook is open.')
    const unit = await this.attach(unitId)
    if (!unit) throw new Error('The workbook was closed.')
    const engine = await this.db()
    const { rows, isDate } = this.pivots.readCells(unitId, source)
    const cells = rangeTable(rows, isDate)
    if (cells.columns.length === 0) throw new Error('The range is empty.')
    const sheetName = this.api.getWorkbook(unitId)?.getSheetBySheetId(source.sheetId)?.getSheetName() ?? 'Sheet'
    const label = `${sheetName}!${columnLetters(source.range.startColumn)}${source.range.startRow + 1}:${columnLetters(source.range.endColumn)}${source.range.endRow + 1}`
    const staging = ident(unit.dataSchema, `import_${newId('range')}`)
    const file = engine.fileName('csv')
    try {
      if (cells.rowCount) await engine.registerText(file, cells.csv)
      await engine.exec(createRangeTableSql(staging, cells, file, false))
    } finally {
      await engine.dropFile(file)
    }
    try {
      const existing = options.replaceId ? this.store.table(unitId, options.replaceId) : null
      const id = existing?.id ?? newId('tbl')
      const taken = this.store.tables(unitId).filter((other) => other.id !== id).map((other) => other.name)
      const name = existing?.name ?? uniqueName(options.name?.trim() || tableNameFromFile(sheetName), taken)
      const table: DataTable = {
        id,
        name,
        source: { fileName: label, format: 'csv', size: cells.csv.length, hash: '', range: { sheetId: source.sheetId, range: { ...source.range } } },
        columns: cells.columns,
        rowCount: cells.rowCount,
      }
      await this.swapIn(unit, staging, table, !existing)
      return table
    } catch (error) {
      await engine.exec(sql`DROP TABLE IF EXISTS ${staging}`).catch(() => {})
      throw error
    }
  }

  /**
   * Makes a new data table from rows of text (row 0 = column names; every column VARCHAR, so
   * nothing is guessed: dates and amounts are read later by query steps). Used by the bank
   * import (src/finance/imports). Saved with the workbook like an imported file; one undo step.
   */
  async importRows(rows: readonly string[][], options: { name: string; label: string }): Promise<DataTable> {
    const unitId = this.activeUnitId()
    if (!unitId) throw new Error('No workbook is open.')
    const unit = await this.attach(unitId)
    if (!unit) throw new Error('The workbook was closed.')
    await unit.ready
    const engine = await this.db()
    const cells = rangeTable(rows, [])
    if (cells.columns.length === 0) throw new Error('The file has no columns.')
    // Every column is text: a column whose values are all empty would otherwise be typed by the reader too.
    const typed = { ...cells, types: cells.types.map(() => 'VARCHAR' as const), columns: cells.columns.map((c) => ({ ...c, type: 'VARCHAR', kind: 'text' as const })) }
    const staging = ident(unit.dataSchema, `import_${newId('rows')}`)
    const file = engine.fileName('csv')
    try {
      if (typed.rowCount) await engine.registerText(file, typed.csv)
      await engine.exec(createRangeTableSql(staging, typed, file, false))
    } finally {
      await engine.dropFile(file)
    }
    try {
      const id = newId('tbl')
      const taken = this.store.tables(unitId).map((other) => other.name)
      const table: DataTable = {
        id,
        name: uniqueName(tableNameFromFile(options.name), taken),
        source: { fileName: options.label, format: 'csv', size: typed.csv.length, hash: '' },
        columns: await engine.describe(staging),
        rowCount: typed.rowCount,
      }
      await this.swapIn(unit, staging, table, true)
      return table
    } catch (error) {
      await engine.exec(sql`DROP TABLE IF EXISTS ${staging}`).catch(() => {})
      throw error
    }
  }

  /**
   * Makes a new data table from a SELECT the app built (never typed text), e.g. a date
   * table. Its rows are saved with the workbook like an imported file's; one undo step.
   */
  async createTableFromQuery(select: Sql, options: { name: string; label: string }): Promise<DataTable> {
    const unitId = this.activeUnitId()
    if (!unitId) throw new Error('No workbook is open.')
    const unit = await this.attach(unitId)
    if (!unit) throw new Error('The workbook was closed.')
    await unit.ready
    const engine = await this.db()
    const staging = ident(unit.dataSchema, `import_${newId('gen')}`)
    try {
      await engine.exec(sql`CREATE TABLE ${staging} AS ${select}`, unit.connection)
      const columns = await engine.describe(staging)
      const rowCount = await engine.count(staging)
      const id = newId('tbl')
      const taken = this.store.tables(unitId).map((other) => other.name)
      const table: DataTable = {
        id,
        name: uniqueName(options.name, taken),
        source: { fileName: options.label, format: 'csv', size: 0, hash: '' },
        columns,
        rowCount,
      }
      await this.swapIn(unit, staging, table, true)
      return table
    } catch (error) {
      await engine.exec(sql`DROP TABLE IF EXISTS ${staging}`).catch(() => {})
      throw error
    }
  }

  /** Runs a SELECT the app built against a workbook's database. */
  async queryModel(unitId: string, statement: Sql): Promise<{ columns: Column[]; rows: CellScalar[][] }> {
    const unit = await this.attach(unitId)
    if (!unit) throw new Error('The workbook is not open.')
    await unit.ready
    const engine = await this.db()
    return engine.query(statement, unit.connection)
  }

  /** The "Add range as table" button: the selected cells (or the block around the active cell) become a data table. */
  async importSelection(): Promise<DataTable | null> {
    const selection = this.pivots.selectionSource()
    if (!selection || selection.kind !== 'range') {
      this.notify('Select cells with a header row and at least one row of data first.', 'warning')
      return null
    }
    try {
      const table = await this.importRange({ sheetId: selection.sheetId, range: selection.range })
      this.notify(`Added "${table.name}" from ${table.source.fileName}: ${formatCount(table.rowCount)} rows. It follows edits to those cells.`, 'success')
      return table
    } catch (error) {
      this.notify(`Could not add the range as a table: ${messageOf(error)}`, 'error')
      return null
    }
  }

  /** Asks for a file. Uses the File System Access picker when there is one, so "refresh" can re-read the file later. */
  async pickFile(): Promise<{ file: File; handle?: FileSystemFileHandle } | null> {
    const picker = (window as unknown as { showOpenFilePicker?: (options: unknown) => Promise<FileSystemFileHandle[]> }).showOpenFilePicker
    if (picker) {
      try {
        const [handle] = await picker({
          multiple: false,
          types: [{ description: 'Data files', accept: { 'text/csv': ['.csv', '.tsv', '.txt'], 'application/json': ['.json', '.ndjson', '.jsonl'], 'application/octet-stream': ['.parquet'] } }],
        })
        return { file: await handle.getFile(), handle }
      } catch (error) {
        if ((error as DOMException).name === 'AbortError') return null
        // Fall through to the plain input (e.g. the picker is blocked in an embedded frame).
      }
    }
    return new Promise((resolve) => {
      const input = document.createElement('input')
      input.type = 'file'
      input.accept = '.csv,.tsv,.txt,.parquet,.json,.ndjson,.jsonl'
      input.onchange = () => resolve(input.files?.[0] ? { file: input.files[0] } : null)
      input.oncancel = () => resolve(null)
      input.click()
    })
  }

  /** The Import button: pick a file and import it, reporting problems as messages. */
  async pickAndImport(): Promise<DataTable | null> {
    const picked = await this.pickFile()
    if (!picked) return null
    return this.importReporting(picked.file, { handle: picked.handle })
  }

  private async importReporting(file: File, options: Parameters<DataController['importFile']>[1]): Promise<DataTable | null> {
    try {
      const table = await this.importFile(file, options)
      this.notify(`${options?.replaceId ? 'Refreshed' : 'Imported'} "${table.name}": ${formatCount(table.rowCount)} rows.`, 'success')
      return table
    } catch (error) {
      if ((error as DOMException).name !== 'AbortError') this.notify(`Could not import ${file.name}: ${messageOf(error)}`, 'error')
      return null
    }
  }

  renameTable(tableId: string, name: string): string | null {
    const unitId = this.activeUnitId()
    const table = unitId && this.store.table(unitId, tableId)
    if (!unitId || !table) return 'The table no longer exists.'
    const wanted = name.trim()
    if (wanted === table.name) return null
    const problem = tableNameProblem(wanted, this.store.tables(unitId).filter((other) => other.id !== tableId).map((other) => other.name))
    if (problem) return problem
    // Pivot fields and measures that name the table (`Old[Column]`) follow, in the same undo step.
    const follow = this.model.renameMutations(unitId, table.name, wanted)
    const redo: IMutationInfo<SetTableParams> = { id: SET_TABLE_MUTATION, params: { unitId, id: tableId, table: { ...table, name: wanted } } }
    const undo: IMutationInfo<SetTableParams> = { id: SET_TABLE_MUTATION, params: { unitId, id: tableId, table } }
    this.execute(unitId, [redo, ...follow.redo], [...follow.undo, undo], true)
    return null
  }

  deleteTable(tableId: string): void {
    const unitId = this.activeUnitId()
    if (!unitId || !this.store.table(unitId, tableId)) return
    this.applyTable(unitId, tableId, null, true)
  }

  /** Re-reads a table from its file: the one picked earlier in this session, or one the user picks now. */
  async refreshTable(tableId: string): Promise<DataTable | null> {
    const unitId = this.activeUnitId()
    const unit = unitId ? await this.attach(unitId) : null
    const table = unitId && this.store.table(unitId, tableId)
    if (!unit || !table) return null
    if (table.source.range) {
      try {
        const refreshed = await this.importRange(table.source.range, { replaceId: tableId })
        this.notify(`Refreshed "${refreshed.name}" from ${refreshed.source.fileName}: ${formatCount(refreshed.rowCount)} rows.`, 'success')
        return refreshed
      } catch (error) {
        this.notify(`Could not refresh "${table.name}": ${messageOf(error)}`, 'error')
        return null
      }
    }
    const held = unit.files.get(tableId)
    let file: File | null = null
    let handle: FileSystemFileHandle | undefined
    try {
      if (held instanceof File) file = held
      else if (held) {
        handle = held
        file = await held.getFile()
      }
      // A File from a plain input goes stale when the file changes on disk; reading a byte finds out.
      if (file) await file.slice(0, 1).arrayBuffer()
    } catch {
      file = null
    }
    if (!file) {
      const picked = await this.pickFile()
      if (!picked) return null
      file = picked.file
      handle = picked.handle
    }
    return this.importReporting(file, { replaceId: tableId, handle, format: formatFromFileName(file.name) ?? table.source.format })
  }

  /**
   * Gives a table whose rows are not on this machine its file back. The file must be
   * the one the table was imported from, unless `force` is set.
   * @returns 'different' when the file's fingerprint does not match and nothing was done
   */
  async relinkTable(tableId: string, file: File, options: { force?: boolean; handle?: FileSystemFileHandle } = {}): Promise<'ok' | 'different' | 'failed'> {
    const unitId = this.activeUnitId()
    const table = unitId && this.store.table(unitId, tableId)
    if (!table) return 'failed'
    if (!options.force && table.source.hash && (await fingerprint(file)) !== table.source.hash) return 'different'
    const imported = await this.importReporting(file, { replaceId: tableId, handle: options.handle, format: formatFromFileName(file.name) ?? table.source.format })
    return imported ? 'ok' : 'failed'
  }

  /** OPFS files that no table of the open workbook uses, and their total size. */
  async unusedStorage(): Promise<{ ids: string[]; bytes: number }> {
    const unitId = this.activeUnitId()
    const used = new Set(unitId ? this.store.tables(unitId).map((table) => table.id) : [])
    const files = (await listOpfs()).filter((entry) => !used.has(entry.tableId))
    return { ids: files.map((entry) => entry.tableId), bytes: files.reduce((sum, entry) => sum + entry.bytes, 0) }
  }

  async clearUnusedStorage(): Promise<void> {
    const { ids } = await this.unusedStorage()
    await Promise.all(ids.map(removeOpfs))
    this.bump()
  }

  // ------------------------------------------------------------------ viewer

  getViewer = (): ViewerSource | null => this.viewerSource

  /** Opens the viewer on a data table. */
  async openTableViewer(tableId: string): Promise<void> {
    const unitId = this.activeUnitId()
    const unit = unitId ? await this.attach(unitId) : null
    const table = unitId && this.store.table(unitId, tableId)
    if (!unit || !table) return
    if (unit.status.get(tableId)?.state !== 'ready') {
      this.notify(`The data of "${table.name}" is not available.`, 'warning')
      return
    }
    const { relation, release } = await this.viewable(unit.unitId, this.relationOf(unit, tableId))
    this.openViewer({ unitId: unit.unitId, title: table.name, relation, columns: this.model.tableColumns(unit.unitId, table), baseFilters: [], totalRows: table.rowCount, release })
  }

  /**
   * The viewer pages through rows by `rowid`, which only tables have. A view (calculated
   * columns) or a join (a multi-table pivot's drill-down) is copied into a temporary
   * table first, dropped when the viewer closes.
   */
  async viewable(unitId: string, relation: Sql): Promise<{ relation: Sql; release?: () => void }> {
    const unit = this.units.get(unitId)
    if (!unit) throw new Error('The workbook was closed.')
    const isTable = this.store.tables(unitId).some((table) => this.physical(unit, table.id).text === relation.text) || relation.text.startsWith('"__')
    if (isTable) return { relation }
    const engine = await this.db()
    const target = ident(`__view_${++this.tempSeq}`)
    await engine.exec(sql`CREATE OR REPLACE TEMP TABLE ${target} AS SELECT * FROM ${relation} AS q`, unit.connection)
    return { relation: target, release: () => void engine.exec(sql`DROP TABLE IF EXISTS ${target}`, unit.connection).catch(() => {}) }
  }

  /** The database side of one open viewer. */
  async createSession(source: ViewerSource): Promise<ViewSession> {
    const unit = await this.attach(source.unitId)
    if (!unit) throw new Error('The workbook was closed.')
    return new ViewSession(await this.db(), unit.connection, source)
  }

  openViewer(source: ViewerSource): void {
    this.viewerSource?.release?.()
    this.viewerSource = source
    this.bump()
  }

  closeViewer(): void {
    if (!this.viewerSource) return
    this.viewerSource = null
    this.bump()
  }

  /**
   * Runs an ad-hoc SELECT for the viewer and keeps its result as a temporary table
   * (capped), so the result can be scrolled, sorted and filtered like any table.
   */
  async queryToViewer(unitId: string, query: string): Promise<ViewerSource> {
    const unit = await this.attach(unitId)
    if (!unit) throw new Error('The workbook was closed.')
    await unit.ready
    const engine = await this.db()
    const statement = await this.guarded(unit, query, [])
    const name = `__result_${++this.tempSeq}`
    const target = ident(name)
    await engine.exec(sql`CREATE OR REPLACE TEMP TABLE ${target} AS SELECT * FROM (${statement}) AS q LIMIT ${int(VIEWER_RESULT_LIMIT + 1)}`, unit.connection)
    const total = await engine.count(target, unit.connection)
    const columns = await engine.describe(target, unit.connection)
    const capped = total > VIEWER_RESULT_LIMIT
    return {
      unitId,
      title: 'Query result',
      relation: target,
      columns,
      baseFilters: [],
      totalRows: Math.min(total, VIEWER_RESULT_LIMIT),
      note: capped ? `Showing the first ${formatCount(VIEWER_RESULT_LIMIT)} rows of a larger result.` : query.trim().replace(/\s+/g, ' ').slice(0, 200),
      release: () => void engine.exec(sql`DROP TABLE IF EXISTS ${target}`, unit.connection).catch(() => {}),
    }
  }

  /** A statement's rows as CSV bytes, written by the database. */
  async exportCsv(unitId: string, rows: Sql): Promise<Uint8Array> {
    const unit = await this.attach(unitId)
    if (!unit) throw new Error('The workbook was closed.')
    const engine = await this.db()
    const name = engine.fileName('csv')
    try {
      await unit.connection.query(inline(exportCsvSql(sql`(${rows})`, name)))
      return await engine.readFile(name)
    } finally {
      await engine.dropFile(name)
    }
  }

  /**
   * Writes a statement's rows into a new sheet, with a header row. One undo step.
   * Asks first above `COPY_WARN_ROWS` rows and refuses above what a sheet can hold.
   */
  async copyToSheet(unitId: string, rows: Sql, columns: Column[], rowCount: number, title: string): Promise<boolean> {
    if (rowCount > COPY_MAX_ROWS) {
      this.notify(`${formatCount(rowCount)} rows do not fit on a sheet (the limit is ${formatCount(COPY_MAX_ROWS)}). Filter the rows or summarise them with a pivot table first.`, 'error')
      return false
    }
    if (rowCount > COPY_WARN_ROWS && !window.confirm(`This copies ${formatCount(rowCount)} rows into cells.\n\nA sheet this large makes the workbook slow to edit, save and open, and uses a lot of memory. A pivot table or =SQL() can summarise the data without copying it.\n\nCopy all ${formatCount(rowCount)} rows anyway?`)) return false
    const unit = await this.attach(unitId)
    const workbook = this.api.getWorkbook(unitId)
    if (!unit || !workbook) return false
    const engine = await this.db()

    const dateStyle = 'data-date'
    const dateTimeStyle = 'data-datetime'
    const cellData: Record<number, Record<number, { v: string | number; t?: number; s?: string }>> = {}
    cellData[0] = Object.fromEntries(columns.map((column, c) => [c, { v: column.name, t: 1, s: 'data-header' }]))
    let r = 1
    await engine.stream(rows, (batch) => {
      for (const row of batch) {
        const line: Record<number, { v: string | number; t?: number; s?: string }> = {}
        for (let c = 0; c < columns.length; c++) {
          const value = row[c]
          if (value === null) continue
          const kind = columns[c].kind
          if (kind === 'date') line[c] = { v: serialFromEpochMs(value as number), t: 2, s: dateStyle }
          else if (kind === 'datetime') line[c] = { v: serialFromEpochMs(value as number), t: 2, s: dateTimeStyle }
          else if (typeof value === 'boolean') line[c] = { v: value ? 1 : 0, t: 3 }
          else if (typeof value === 'number') line[c] = { v: value, t: 2 }
          else line[c] = { v: value, t: 1 }
        }
        cellData[r++] = line
      }
    }, unit.connection)

    const sheetId = newId('sheet')
    const name = this.freeSheetName(unitId, title)
    const sheet = mergeWorksheetSnapshotWithDefault({
      id: sheetId,
      name,
      rowCount: Math.max(r + 20, 100),
      columnCount: Math.max(columns.length + 2, 26),
      cellData: cellData as IWorksheetData['cellData'],
    })
    const redo = {
      unitId,
      index: workbook.getSheets().length,
      sheet,
      styles: {
        'data-header': { bl: 1 },
        [dateStyle]: { n: { pattern: 'yyyy-mm-dd' } },
        [dateTimeStyle]: { n: { pattern: 'yyyy-mm-dd hh:mm:ss' } },
      },
    }
    const undo = InsertSheetUndoMutationFactory(this.injector, redo)
    this.commands.syncExecuteCommand(InsertSheetMutation.id, redo)
    this.undoRedo.pushUndoRedo({
      unitID: unitId,
      undoMutations: [{ id: 'sheet.mutation.remove-sheet', params: undo }],
      redoMutations: [{ id: InsertSheetMutation.id, params: redo }],
    })
    this.commands.syncExecuteCommand(SetWorksheetActiveOperation.id, { unitId, subUnitId: sheetId })
    return true
  }

  /** A sheet name that is not taken: `base`, `base 2`, … */
  freeSheetName(unitId: string, base: string): string {
    const clean = base.replace(/[\\/?*:[\]']/g, ' ').trim().slice(0, 28) || 'Data'
    const taken = new Set((this.api.getWorkbook(unitId)?.getSheets() ?? []).map((sheet) => sheet.getSheetName().toLowerCase()))
    if (!taken.has(clean.toLowerCase())) return clean
    for (let n = 2; ; n++) if (!taken.has(`${clean} ${n}`.toLowerCase())) return `${clean} ${n}`
  }

  /** Copies a whole data table to a new sheet. */
  async copyTableToSheet(tableId: string): Promise<boolean> {
    const unitId = this.activeUnitId()
    const unit = unitId ? await this.attach(unitId) : null
    const table = unitId && this.store.table(unitId, tableId)
    if (!unit || !table || unit.status.get(tableId)?.state !== 'ready') return false
    return this.copyToSheet(unit.unitId, sql`SELECT * FROM ${this.physical(unit, tableId)}`, table.columns, table.rowCount, table.name)
  }

  // --------------------------------------------------------------- user SQL

  /** Names a user's query may read: the workbook's tables whose rows are loaded. */
  private readableTables(unit: UnitRuntime): string[] {
    return this.store.tables(unit.unitId).filter((table) => unit.status.get(table.id)?.state === 'ready').map((table) => table.name)
  }

  /**
   * Checks a user's query (lexically, then against DuckDB's own parse tree) and
   * returns it as a statement. Throws a `GuardError` with the reason otherwise.
   */
  private async guarded(unit: UnitRuntime, query: string, args: SqlArgument[]): Promise<Sql> {
    const lexical = guardSelect(query)
    if (!lexical.ok) throw new GuardError(lexical.reason)
    const bound = bindArguments(lexical.statement, args)
    if (!bound.ok) throw new GuardError(bound.reason)
    const engine = await this.db()
    // DuckDB's statement serialiser is part of its json extension. Without it the structural
    // check cannot run, and then the query does not run either.
    try {
      await this.extension('json')
    } catch (error) {
      throw new GuardError(`The query could not be checked, so it was not run (${cleanDbMessage(error)}).`)
    }
    const tree = await engine.query(sql`SELECT json_serialize_sql(CAST(${bound.sql.text} AS VARCHAR)) AS tree`, unit.connection)
    const allowed = [...this.readableTables(unit), ...args.filter((arg) => arg.kind === 'table').map((arg) => (arg as { name: string }).name)]
    const problem = checkAst(String(tree.rows[0]?.[0] ?? ''), allowed)
    if (problem) {
      // Say "not loaded" rather than "no such table" for a table that exists but has no rows here.
      const missing = this.store.tables(unit.unitId).find((table) => unit.status.get(table.id)?.state !== 'ready' && problem.includes(`"${table.name}"`))
      if (missing) throw new GuardError(`The data of "${missing.name}" is not available on this computer.`, 'na')
      throw new GuardError(problem)
    }
    return bound.sql
  }

  /** The host of `=SQL()`: runs one formula's query and returns its rows under a header row. */
  async runFormula(request: SqlFunctionRequest): Promise<SqlFunctionResponse> {
    const key = `${request.unitId}|${request.sheetId}|${request.row}|${request.column}`
    const fail = (error: 'value' | 'na' | 'num', message: string): SqlFunctionResponse => {
      // Shown once per cell and reason, not on every recalculation.
      if (this.sqlErrors.get(key) !== message) {
        this.sqlErrors.set(key, message)
        this.notify(`=${request.measure?.fn ?? 'SQL'}() in ${this.cellName(request)}: ${message}`, 'error')
      }
      return { ok: false, error, message }
    }
    if (request.measure) {
      // =MEASURE() / =CUBEVALUE(): a data-model measure, compiled here; nothing typed becomes SQL.
      this.sqlUnits.add(request.unitId)
      const measure = this.model.measureByName(request.unitId, request.measure.name)
      if (!measure) return fail('na', `There is no measure named "${request.measure.name}".`)
      try {
        const value = await this.model.evaluateMeasure(request.unitId, measure, request.measure.filters)
        this.sqlErrors.delete(key)
        return { ok: true, rows: [[value]] }
      } catch (error) {
        return fail('value', error instanceof DaxError ? `Measure "${measure.name}": ${error.message}` : cleanDbMessage(error))
      }
    }
    const unit = await this.attach(request.unitId)
    if (!unit) return fail('value', 'The workbook is not open.')
    this.sqlUnits.add(request.unitId)
    await unit.ready
    const engine = await this.db()
    const temporary: string[] = []
    const files: string[] = []
    try {
      const args: SqlArgument[] = []
      for (const arg of request.args) {
        if (arg.kind === 'value') {
          args.push({ kind: 'value', value: arg.value })
          continue
        }
        const name = `__arg_${++this.tempSeq}`
        const table = rangeTable(arg.rows as CellScalar[][])
        const file = engine.fileName('csv')
        files.push(file)
        if (table.rowCount) await engine.registerText(file, table.csv)
        await engine.exec(createRangeTableSql(ident(name), table, file, true), unit.connection)
        temporary.push(name)
        args.push({ kind: 'table', name })
      }
      const statement = await this.guarded(unit, request.query, args)
      const result = await engine.query(sql`SELECT * FROM (${statement}) AS q LIMIT ${int(SQL_ROW_LIMIT + 1)}`, unit.connection)
      if (result.rows.length > SQL_ROW_LIMIT) {
        return fail('num', `The result has more than ${formatCount(SQL_ROW_LIMIT)} rows. Aggregate or filter it, or open the table in the viewer.`)
      }
      const rows: CellScalar[][] = [result.columns.map((column) => column.name)]
      for (const row of result.rows) {
        rows.push(row.map((value, c) => {
          if (value === null) return null
          const kind = result.columns[c].kind
          // Formula results carry no number format, so dates are returned as readable text.
          if (kind === 'date') return isoDate(value as number)
          if (kind === 'datetime') return isoDateTime(value as number)
          return value
        }))
      }
      this.sqlErrors.delete(key)
      return { ok: true, rows }
    } catch (error) {
      if (error instanceof GuardError) return fail(error.kind, error.message)
      return fail('value', cleanDbMessage(error))
    } finally {
      for (const name of temporary) await engine.exec(sql`DROP TABLE IF EXISTS ${ident(name)}`, unit.connection).catch(() => {})
      for (const file of files) await engine.dropFile(file)
    }
  }

  /** Last error message of each `=SQL()` cell, keyed `unit|sheet|row|column`. For tests and probes. */
  formulaErrors(): Record<string, string> {
    return Object.fromEntries(this.sqlErrors)
  }

  private cellName(request: SqlFunctionRequest): string {
    const sheet = this.api.getWorkbook(request.unitId)?.getSheetBySheetId(request.sheetId)
    const column = columnLetters(request.column)
    return `${sheet ? `${sheet.getSheetName()}!` : ''}${column}${request.row + 1}`
  }

  /**
   * Recalculates formulas after table data changed, so `=SQL()` cells pick it up.
   * Only for workbooks that have actually used `=SQL()`; debounced, because an
   * import changes several things in a row.
   */
  scheduleRecalculation(unitId: string): void {
    if (!this.sqlUnits.has(unitId) || this.disposed) return
    if (this.recalcTimer) clearTimeout(this.recalcTimer)
    this.recalcTimer = setTimeout(() => {
      this.recalcTimer = null
      if (this.disposed || this.activeUnitId() !== unitId) return
      try {
        this.api.getFormula().executeCalculation()
      } catch (error) {
        console.warn('Could not recalculate after a data change', error)
      }
    }, 150)
  }

  /** Runs a guarded SELECT and returns at most `limit` rows. For tests and console probes. */
  async select(query: string, limit = PAGE_SIZE): Promise<{ columns: Column[]; rows: CellScalar[][] }> {
    const unitId = this.activeUnitId()
    const unit = unitId ? await this.attach(unitId) : null
    if (!unit) throw new Error('No workbook is open.')
    await unit.ready
    const engine = await this.db()
    const statement = await this.guarded(unit, query, [])
    return engine.query(sql`SELECT * FROM (${statement}) AS q LIMIT ${int(limit)}`, unit.connection)
  }

  // ------------------------------------------------------------------- panel

  getPanel = (): PanelState => this.panel

  openPanel(panel: Exclude<PanelState, null> = { kind: 'tables' }): void {
    this.panel = panel
    if (!this.sidebar) {
      this.sidebar = this.api.openSidebar({
        id: SIDEBAR_ID,
        header: { title: 'Data' },
        children: { label: SIDEBAR_COMPONENT_KEY },
        width: 360,
        onClose: () => {
          this.sidebar = null
          this.panel = null
          this.bump()
        },
      })
    }
    this.bump()
  }

  /**
   * The "Pivot table" menu entry: pivots the selected cells when they hold a table of
   * data, otherwise the workbook's data table when there is exactly one, otherwise
   * opens the panel so the user can choose.
   */
  async createPivotFromContext(): Promise<void> {
    const unitId = this.activeUnitId()
    if (!unitId) return
    const selection = this.pivots.selectionSource()
    const sheet = selection?.kind === 'range' ? this.api.getWorkbook(unitId)?.getSheetBySheetId(selection.sheetId)?.getSheet() : null
    const hasData = !!selection && selection.kind === 'range' && !!sheet && [0, 1].every((offset) => {
      const cell = sheet.getCellRaw(selection.range.startRow + offset, selection.range.startColumn)
      return cell?.v !== undefined && cell.v !== null && cell.v !== ''
    })
    // Not a pivot of a pivot: a selection inside a pivot's own output opens that pivot instead.
    const inPivot = selection?.kind === 'range' ? this.pivots.pivotAt(unitId, selection.sheetId, selection.range.startRow, selection.range.startColumn) : null
    if (inPivot) {
      this.openPanel({ kind: 'pivot', pivotId: inPivot.id })
      return
    }
    if (selection && hasData) {
      await this.pivots.create(selection)
      return
    }
    const tables = this.store.tables(unitId)
    if (tables.length === 1) {
      await this.pivots.create({ kind: 'table', tableId: tables[0].id })
      return
    }
    this.openPanel({ kind: 'tables' })
    this.notify(tables.length ? 'Choose "Create pivot" on a data table, or select a range of cells with a header row first.' : 'Select a range of cells with a header row, or import a data file, then create the pivot.', 'info')
  }

  /** Shows a pivot: activates its sheet, selects its first cell and opens its builder. */
  selectPivot(pivotId: string): void {
    const unitId = this.activeUnitId()
    const pivot = unitId ? this.store.pivot(unitId, pivotId) : null
    const fWorkbook = unitId ? this.api.getWorkbook(unitId) : null
    const fSheet = pivot && fWorkbook?.getSheetBySheetId(pivot.anchor.sheetId)
    if (!pivot) return
    if (fWorkbook && fSheet) {
      fWorkbook.setActiveSheet(fSheet)
      fSheet.setActiveRange(fSheet.getRange(pivot.anchor.row, pivot.anchor.column))
    }
    this.openPanel({ kind: 'pivot', pivotId })
  }

  closePanel(): void {
    const sidebar = this.sidebar
    this.sidebar = null
    this.panel = null
    sidebar?.dispose()
  }

  /** Runs a command's mutations and records them as one undo step. */
  /** Runs mutations; when `undoable`, as one undo step, named `label` in the undo history when given. */
  execute(unitId: string, redo: IMutationInfo[], undo: IMutationInfo[], undoable: boolean, label?: string): void {
    for (const mutation of redo) this.commands.syncExecuteCommand(mutation.id, mutation.params)
    if (!undoable) return
    const item = { unitID: unitId, undoMutations: undo, redoMutations: redo }
    this.undoRedo.pushUndoRedo(item)
    if (label) nameUndoEntry(item, label)
  }

  onCommand(listener: (command: ICommandInfo) => void): IDisposable {
    return this.api.addEvent(this.api.Event.CommandExecuted, (command) => {
      if ((command as ICommandInfo).type === CommandType.MUTATION) listener(command as ICommandInfo)
    })
  }

  undo(): void {
    void this.api.undo()
  }

  redo(): void {
    void this.api.redo()
  }
}

export class GuardError extends Error {
  constructor(message: string, readonly kind: 'value' | 'na' = 'value') {
    super(message)
  }
}

function inlineOf(statement: Sql): Sql {
  // COPY cannot take bound parameters; the only one here is a file name this code generated.
  return { text: inline(statement), params: [] }
}

export function messageOf(error: unknown): string {
  return cleanDbMessage(error)
}

/** A database error without the engine's decoration, short enough for a toast. */
export function cleanDbMessage(error: unknown): string {
  const raw = error instanceof Error ? error.message : String(error)
  const firstLine = raw.split('\n').find((line) => line.trim()) ?? raw
  return firstLine.replace(/^(Invalid Input Error|Binder Error|Parser Error|Catalog Error|Conversion Error|IO Error|Invalid Error|Error):\s*/i, '').slice(0, 300)
}

function columnLetters(index: number): string {
  let out = ''
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) out = String.fromCharCode(65 + ((n - 1) % 26)) + out
  return out
}
