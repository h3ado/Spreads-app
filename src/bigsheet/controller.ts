/**
 * Data sheets on the UI thread: creating them, the grid drawn over the sheet
 * canvas while one is active, the operations its toolbar offers, answering the
 * formulas that read them, and filling their rows into exported files.
 *
 * A data sheet is a real Univer sheet tab (so renaming, moving, deleting, undo and
 * collaboration treat it like any sheet) that holds no cells; its rows are a data
 * table (src/data), and its definition and view live in SHEET_DATA_PLUGIN. While it
 * is the active sheet, `ui/DataSheetGrid.tsx` covers the canvas.
 */
import type { FUniver, ICellData, IDisposable, IMutationInfo, IWorkbookData, IWorksheetData } from '@univerjs/presets'
import { mergeWorksheetSnapshotWithDefault } from '@univerjs/presets'
import { InsertSheetMutation, InsertSheetUndoMutationFactory, SetWorksheetActiveOperation } from '@univerjs/sheets'
import type { DataController } from '../data/controller'
import { cleanDbMessage } from '../data/controller'
import { ident, int, join, type Sql, sql } from '../data/db/sql'
import { type CellScalar, type Column, type DataTable, formatCount, kindOfType, newId, uniqueName } from '../data/model'
import type { FileReport } from '../io/xlsx/report'
import { SET_DATA_SHEET_MUTATION, type SetModelParams, type StoreEvent } from '../data/store'
import { type BigsheetRequest, type BigsheetResponse, FormulaAnswerer } from './answer'
import { cellValue } from './criteria'
import { setSnapshotFiller } from './export-hook'
import { type DataSheetDef, type DataSheetView, EMPTY_VIEW, EXCEL_MAX_ROWS, EXTRACT_MAX_ROWS, COPY_MAX_CELLS, columnLetters } from './model'
import { allColumns, AGGREGATE_LABELS, RID, rowsRelation, type SheetSource, summarySql, type SummarySpec } from './queries'
import { entryFor } from './registry'
import { SheetSession } from './session'

type UnitRuntime = NonNullable<ReturnType<DataController['runtime']>>

export interface ActiveDataSheet {
  unitId: string
  sheetId: string
  def: DataSheetDef
  table: DataTable
  name: string
}

export class BigSheetController {
  private readonly disposables: IDisposable[] = []
  private readonly listeners = new Set<() => void>()
  private readonly sessions = new Map<string, Promise<SheetSession>>()
  private readonly answerers = new Map<string, FormulaAnswerer>()
  private readonly errors = new Map<string, string>()
  private version = 0
  private disposed = false

  constructor(readonly api: FUniver, readonly data: DataController) {
    this.disposables.push({ dispose: data.store.subscribe((event) => this.onStore(event)) })
    this.disposables.push({ dispose: data.subscribe(() => this.bump()) })
    this.disposables.push(api.addEvent(api.Event.ActiveSheetChanged, () => this.bump()))
    this.disposables.push(api.addEvent(api.Event.CommandExecuted, (command) => {
      if (/^sheet\.mutation\.(set-worksheet-name|insert-sheet|remove-sheet)/.test(command.id)) this.bump()
    }))
    setSnapshotFiller((format, snapshot, report, activeSheetId) => this.fillSnapshot(format, snapshot, report, activeSheetId))
  }

  dispose(): void {
    this.disposed = true
    setSnapshotFiller(null)
    this.disposables.forEach((d) => d.dispose())
    for (const session of this.sessions.values()) void session.then((s) => s.dispose(), () => {})
    this.sessions.clear()
    this.listeners.clear()
  }

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = (): number => this.version

  private bump(): void {
    this.version++
    this.listeners.forEach((listener) => listener())
  }

  private onStore(event: StoreEvent): void {
    if (event.type === 'table' || (event.type === 'model' && event.part === 'calculatedColumn')) {
      // Rows or columns changed: open sessions read again.
      const tableId = event.type === 'table' ? event.id : ((event.after ?? event.before) as { tableId?: string } | null)?.tableId
      for (const [key, pending] of this.sessions) {
        if (!key.startsWith(`${event.unitId}|`)) continue
        void pending.then(async (session) => {
          const def = this.data.store.dataSheet(event.unitId, key.split('|')[1])
          if (!def || (tableId && def.tableId !== tableId)) return
          const fresh = await this.sourceOf(event.unitId, def.tableId)
          if (fresh) await session.reset(fresh.source, fresh.table.rowCount)
          this.bump()
        }).catch(() => {})
      }
      this.answerers.get(event.unitId)?.clear()
    }
    if (event.type === 'unload') {
      for (const key of [...this.sessions.keys()]) if (key.startsWith(`${event.unitId}|`)) this.sessions.delete(key)
      this.answerers.delete(event.unitId)
    }
    this.bump()
  }

  notify(text: string, kind: 'error' | 'info' | 'warning' | 'success' = 'info'): void {
    this.data.notify(text, kind)
  }

  // ------------------------------------------------------------------ state

  /** The active sheet when it is a data sheet. */
  active(): ActiveDataSheet | null {
    const workbook = this.api.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    if (!workbook || !sheet) return null
    const unitId = workbook.getId()
    const def = this.data.store.dataSheet(unitId, sheet.getSheetId())
    const table = def ? this.data.store.table(unitId, def.tableId) : null
    if (!def || !table) return null
    return { unitId, sheetId: def.id, def, table, name: sheet.getSheetName() }
  }

  isDataSheet(unitId: string, sheetId: string): boolean {
    return !!this.data.store.dataSheet(unitId, sheetId)
  }

  /** Where a data table's rows are read from, with its calculated columns; null while they are not loaded. */
  async sourceOf(unitId: string, tableId: string): Promise<{ unit: UnitRuntime; table: DataTable; source: SheetSource } | null> {
    const unit = await this.data.attach(unitId)
    if (!unit) return null
    await unit.ready
    const table = this.data.store.table(unitId, tableId)
    if (!table || unit.status.get(tableId)?.state !== 'ready') return null
    const calculated = this.data.store.calculatedColumns(unitId, tableId).filter((column) => !this.data.calculatedColumnProblem(unitId, column.id))
    const { list, columns } = this.data.calculatedSelect(table, calculated)
    return { unit, table, source: { table: this.data.physical(unit, tableId), base: table.columns, calc: list, calcColumns: columns } }
  }

  /** The session of a data sheet (created on first use). */
  session(unitId: string, sheetId: string): Promise<SheetSession> {
    const key = `${unitId}|${sheetId}`
    let pending = this.sessions.get(key)
    if (!pending) {
      pending = (async () => {
        const def = this.data.store.dataSheet(unitId, sheetId)
        if (!def) throw new Error('This is not a data sheet.')
        const found = await this.sourceOf(unitId, def.tableId)
        if (!found) throw new Error(`The data of "${this.data.store.table(unitId, def.tableId)?.name ?? 'this sheet'}" is not loaded.`)
        const engine = await this.data.db()
        const connection = found.unit.connection
        return new SheetSession({ query: (statement) => engine.query(statement, connection) }, found.source, found.table.rowCount)
      })()
      pending.catch(() => this.sessions.delete(key))
      this.sessions.set(key, pending)
    }
    return pending
  }

  // --------------------------------------------------------------- creating

  /** Adds a sheet tab showing a data table. One undo step. Returns the sheet id. */
  createDataSheet(unitId: string, tableId: string, name?: string): string | null {
    const workbook = this.api.getWorkbook(unitId)
    const table = this.data.store.table(unitId, tableId)
    if (!workbook || !table) return null
    const sheetId = `bigsheet_${Math.random().toString(36).slice(2, 10)}`
    // A small placeholder grid: the rows are drawn from the database, never stored in cells.
    const sheet = mergeWorksheetSnapshotWithDefault({
      id: sheetId,
      name: this.data.freeSheetName(unitId, name ?? table.name),
      rowCount: 100,
      columnCount: Math.max(26, table.columns.length + 1),
      freeze: { xSplit: 0, ySplit: 1, startRow: 1, startColumn: 0 },
    } as Partial<IWorksheetData>)
    const insert = { unitId, index: workbook.getSheets().length, sheet }
    const def: DataSheetDef = { id: sheetId, tableId, view: { ...EMPTY_VIEW, sort: [], filters: [], widths: {} } }
    const redo: IMutationInfo[] = [
      { id: InsertSheetMutation.id, params: insert },
      { id: SET_DATA_SHEET_MUTATION, params: { unitId, id: sheetId, value: def } satisfies SetModelParams<DataSheetDef> },
    ]
    const undo: IMutationInfo[] = [
      { id: SET_DATA_SHEET_MUTATION, params: { unitId, id: sheetId, value: null } satisfies SetModelParams<DataSheetDef> },
      { id: 'sheet.mutation.remove-sheet', params: InsertSheetUndoMutationFactory(this.data.injector, insert) },
    ]
    this.data.execute(unitId, redo, undo, true)
    this.data.commands.syncExecuteCommand(SetWorksheetActiveOperation.id, { unitId, subUnitId: sheetId })
    return sheetId
  }

  /** "Convert to data sheet" on a data table. */
  convertTable(tableId: string): string | null {
    const unitId = this.data.activeUnitId()
    if (!unitId) return null
    const existing = this.data.store.dataSheets(unitId).find((def) => def.tableId === tableId && this.api.getWorkbook(unitId)?.getSheetBySheetId(def.id))
    if (existing) {
      this.data.commands.syncExecuteCommand(SetWorksheetActiveOperation.id, { unitId, subUnitId: existing.id })
      return existing.id
    }
    return this.createDataSheet(unitId, tableId)
  }

  /** Imports a CSV/TSV/Parquet/JSON file into the database and shows it as a data sheet. */
  async openFile(file: File, options: { handle?: FileSystemFileHandle } = {}): Promise<string | null> {
    const unitId = this.data.activeUnitId()
    if (!unitId) return null
    try {
      const table = await this.data.importFile(file, { handle: options.handle })
      return this.createDataSheet(unitId, table.id)
    } catch (error) {
      if ((error as { name?: string }).name !== 'AbortError') this.notify(`Could not open ${file.name}: ${cleanDbMessage(error)}`, 'error')
      return null
    }
  }

  async pickAndOpen(): Promise<string | null> {
    const picked = await this.data.pickFile()
    return picked ? this.openFile(picked.file, { handle: picked.handle }) : null
  }

  /**
   * A synthetic table of `rows` rows made in the database and shown as a data sheet,
   * for benchmarks and demos (dev builds: `__bigsheet.generate(1e6)`).
   */
  async generate(rows: number, name = 'BigData'): Promise<{ tableId: string; sheetId: string | null; ms: number }> {
    const unitId = this.data.activeUnitId()
    const unit = unitId ? await this.data.attach(unitId) : null
    if (!unitId || !unit) throw new Error('No workbook is open.')
    const started = performance.now()
    const engine = await this.data.db()
    const id = newId('tbl')
    const staging = ident(unit.dataSchema, `generate_${id}`)
    await engine.exec(sql`CREATE TABLE ${staging} AS SELECT
      i + 1 AS id,
      ['East', 'West', 'North', 'South'][1 + CAST(i % 4 AS INTEGER)] AS region,
      'P' || CAST((i * 37) % 500 AS VARCHAR) AS product,
      CAST((i * 7919) % 100000 AS DOUBLE) / 100 AS amount,
      CAST(1 + (i * 13) % 20 AS INTEGER) AS qty,
      DATE '2020-01-01' + CAST(i % 1826 AS INTEGER) AS day,
      'C' || CAST((i * 2654435761) % 1000003 AS VARCHAR) AS customer
      FROM range(${int(Math.max(1, Math.floor(rows)))}) AS t(i)`)
    const columns = await engine.describe(staging)
    const taken = this.data.store.tables(unitId).map((table) => table.name)
    const table: DataTable = { id, name: uniqueName(name, taken), source: { fileName: `${name}.generated`, format: 'parquet', size: 0, hash: '' }, columns, rowCount: Math.floor(rows) }
    // The same path an import takes: the rows become the table's, the definition is one undo step.
    await (this.data as unknown as { swapIn(unit: UnitRuntime, staging: Sql, table: DataTable, undoable: boolean): Promise<void> }).swapIn(unit, staging, table, true)
    const sheetId = this.createDataSheet(unitId, id, table.name)
    return { tableId: id, sheetId, ms: performance.now() - started }
  }

  // ----------------------------------------------------------------- views

  /** Changes a data sheet's sort, filters, search or widths. One undo step unless `undoable` is false. */
  setView(unitId: string, sheetId: string, change: Partial<DataSheetView>, undoable = true): void {
    const before = this.data.store.dataSheet(unitId, sheetId)
    if (!before) return
    const after: DataSheetDef = { ...before, view: { ...before.view, ...change } }
    if (JSON.stringify(after.view) === JSON.stringify(before.view)) return
    const mutation = (value: DataSheetDef): IMutationInfo => ({ id: SET_DATA_SHEET_MUTATION, params: { unitId, id: sheetId, value } satisfies SetModelParams<DataSheetDef> })
    this.data.execute(unitId, [mutation(after)], [mutation(before)], undoable)
  }

  // ------------------------------------------------------------- operations

  /** Adds a calculated column to the sheet's table (safe expression language, src/query/expr.ts). */
  async addComputedColumn(tableId: string, name: string, expression: string): Promise<string | null> {
    const result = await this.data.model.addCalculatedColumn({ tableId, name, expression })
    return result.ok ? null : result.errors.join(' ')
  }

  /** Copies display rows (and columns) as tab-separated text. Capped at COPY_MAX_CELLS. */
  async copyRows(unitId: string, sheetId: string, start: number, count: number, columns: string[], withHeader: boolean): Promise<string> {
    const session = await this.session(unitId, sheetId)
    const cells = count * Math.max(1, columns.length)
    let rows = count
    if (cells > COPY_MAX_CELLS) {
      rows = Math.floor(COPY_MAX_CELLS / Math.max(1, columns.length))
      this.notify(`Copied the first ${formatCount(rows)} of ${formatCount(count)} rows (at most ${formatCount(COPY_MAX_CELLS)} cells go to the clipboard). Use Extract or Export as Parquet for more.`, 'warning')
    }
    const engine = await this.data.db()
    const unit = await this.data.attach(unitId)
    if (!unit) return ''
    const kinds = columns.map((name) => session.columns().find((column) => column.name === name)?.kind ?? 'text')
    const lines: string[] = withHeader ? [columns.join('\t')] : []
    await engine.stream(session.rowsSql(start, rows, columns), (batch) => {
      for (const row of batch) lines.push(row.map((value, i) => tsvCell(value, kinds[i])).join('\t'))
    }, unit.connection)
    return lines.join('\n')
  }

  /** Display rows `start`… (or every row in view) to a new normal sheet, with a header row. */
  async extract(unitId: string, sheetId: string, start: number, count: number): Promise<boolean> {
    const session = await this.session(unitId, sheetId)
    const def = this.data.store.dataSheet(unitId, sheetId)
    const table = def && this.data.store.table(unitId, def.tableId)
    if (!table) return false
    if (count > EXTRACT_MAX_ROWS) {
      this.notify(`${formatCount(count)} rows are more than a normal sheet handles well (the limit for Extract is ${formatCount(EXTRACT_MAX_ROWS)}). Filter the rows first, or summarise them.`, 'error')
      return false
    }
    const sheetName = this.api.getWorkbook(unitId)?.getSheetBySheetId(sheetId)?.getSheetName() ?? table.name
    return this.data.copyToSheet(unitId, session.rowsSql(start, count), session.columns(), count, `${sheetName} extract`)
  }

  /** Group-by summary of the rows in view, written to a new normal sheet. */
  async summarize(unitId: string, sheetId: string, spec: SummarySpec): Promise<boolean> {
    const session = await this.session(unitId, sheetId)
    const def = this.data.store.dataSheet(unitId, sheetId)
    if (!def) return false
    const columns = session.columns()
    const statement = summarySql(session.source, def.view, spec, EXTRACT_MAX_ROWS)
    const engine = await this.data.db()
    const unit = await this.data.attach(unitId)
    if (!unit) return false
    const count = Number((await engine.query(sql`SELECT CAST(count(*) AS DOUBLE) FROM (${statement}) AS q`, unit.connection)).rows[0]?.[0] ?? 0)
    if (count > EXTRACT_MAX_ROWS) {
      this.notify(`The summary has more than ${formatCount(EXTRACT_MAX_ROWS)} groups. Group by fewer or coarser columns.`, 'error')
      return false
    }
    const find = (name: string) => columns.find((column) => column.name === name)!
    const outColumns: Column[] = [
      ...spec.groups.map(find),
      ...(spec.values.length ? spec.values : [{ column: '', aggregate: 'count' as const }]).map(({ column, aggregate }) => {
        const source = column ? find(column) : null
        const keepsKind = source && (aggregate === 'min' || aggregate === 'max')
        return { name: source ? `${AGGREGATE_LABELS[aggregate]} of ${source.name}` : 'Rows', type: keepsKind ? source.type : 'DOUBLE', kind: keepsKind ? source.kind : kindOfType('DOUBLE') }
      }),
    ]
    const sheetName = this.api.getWorkbook(unitId)?.getSheetBySheetId(sheetId)?.getSheetName() ?? 'Data'
    return this.data.copyToSheet(unitId, statement, outColumns, count, `${sheetName} summary`)
  }

  /** The sheet's table (every row, storage order, calculated columns included) as Parquet bytes. */
  async exportParquet(unitId: string, sheetId: string): Promise<Uint8Array> {
    const def = this.data.store.dataSheet(unitId, sheetId)
    if (!def) throw new Error('This is not a data sheet.')
    return this.data.exportParquet({ kind: 'table', tableId: def.tableId })
  }

  // ------------------------------------------------------------- formulas

  /** The host of `__BIGSHEET`: answers one formula over a data sheet. */
  async answer(request: BigsheetRequest): Promise<BigsheetResponse> {
    const entry = entryFor(request.unitId, request.sheet)
    const def = entry ? this.data.store.dataSheet(entry.unitId, entry.sheetId) : null
    if (!entry || !def) return { ok: false, error: 'ref', message: `"${request.sheet}" is not a data sheet.` }
    const found = await this.sourceOf(entry.unitId, def.tableId)
    if (!found) return { ok: false, error: 'na', message: `The data of "${request.sheet}" is not loaded.` }
    let answerer = this.answerers.get(entry.unitId)
    if (!answerer) {
      const engine = await this.data.db()
      const connection = found.unit.connection
      answerer = new FormulaAnswerer((statement) => engine.query(statement, connection))
      this.answerers.set(entry.unitId, answerer)
    }
    try {
      const response = await answerer.answer(request, { source: found.source, rowCount: found.table.rowCount, key: entry.version })
      if (!response.ok) this.reportError(request, response.message)
      return response
    } catch (error) {
      this.reportError(request, cleanDbMessage(error))
      return { ok: false, error: 'value', message: cleanDbMessage(error) }
    }
  }

  private reportError(request: BigsheetRequest, message: string): void {
    const key = `${request.op}|${request.sheet}|${request.ranges}`
    if (this.errors.get(key) === message) return
    this.errors.set(key, message)
    // #N/A from a lookup that found nothing is a normal answer, not worth a message.
    if (message === 'No match.') return
    this.notify(`${request.op} on ${request.sheet}: ${message}`, 'warning')
  }

  /** Last message per formula shape. For tests and probes. */
  formulaErrors(): Record<string, string> {
    return Object.fromEntries(this.errors)
  }

  // ----------------------------------------------------------------- export

  /**
   * The snapshot with each data sheet's rows as cell values (field names in row 1),
   * up to Excel's 1,048,576 rows, and a report line per sheet.
   */
  async fillSnapshot(format: string, snapshot: IWorkbookData, report?: FileReport, activeSheetId?: string): Promise<IWorkbookData> {
    const unitId = snapshot.id
    // CSV holds one sheet: only the active one is filled.
    const defs = this.data.store.dataSheets(unitId).filter((def) => snapshot.sheets[def.id] && (format !== 'csv' || def.id === (activeSheetId ?? snapshot.sheetOrder[0])))
    if (!defs.length) return snapshot
    const sheets = { ...snapshot.sheets }
    const styles = { ...(snapshot.styles ?? {}), 'bigsheet-date': { n: { pattern: 'yyyy-mm-dd' } }, 'bigsheet-datetime': { n: { pattern: 'yyyy-mm-dd hh:mm:ss' } }, 'bigsheet-header': { bl: 1 } }
    const engine = await this.data.db()
    for (const def of defs) {
      const found = await this.sourceOf(unitId, def.tableId)
      const sheet = sheets[def.id]
      const name = sheet.name ?? 'Data'
      if (!found) {
        report?.dropped('Data sheets', `"${name}": the data is not loaded on this computer, so the sheet was written empty`)
        continue
      }
      const columns = allColumns(found.source)
      const limit = Math.min(found.table.rowCount, EXCEL_MAX_ROWS - 1)
      const cellData: Record<number, Record<number, ICellData>> = { 0: Object.fromEntries(columns.map((column, c) => [c, { v: column.name, t: 1, s: 'bigsheet-header' }])) }
      let r = 1
      const picks = join(columns.map((column) => cellValue(column)))
      await engine.stream(sql`SELECT ${picks} FROM ${rowsRelation(found.source)} AS s ORDER BY ${ident(RID)} LIMIT ${int(limit)}`, (batch) => {
        for (const row of batch) {
          const line: Record<number, ICellData> = {}
          row.forEach((value, c) => {
            if (value === null) return
            const kind = columns[c].kind
            if (typeof value === 'number') line[c] = { v: value, t: 2, ...(kind === 'date' ? { s: 'bigsheet-date' } : kind === 'datetime' ? { s: 'bigsheet-datetime' } : {}) }
            else if (typeof value === 'boolean') line[c] = { v: value ? 1 : 0, t: 3 }
            else line[c] = { v: value, t: 1 }
          })
          cellData[r++] = line
        }
      }, found.unit.connection)
      sheets[def.id] = { ...sheet, cellData, rowCount: Math.max(r, sheet.rowCount ?? 0), columnCount: Math.max(columns.length, sheet.columnCount ?? 0) }
      const total = found.table.rowCount
      if (total > limit) {
        report?.approximated('Data sheets', `"${name}": the first ${formatCount(limit)} of ${formatCount(total)} rows were written as values (the format's limit is ${formatCount(EXCEL_MAX_ROWS)} rows including the field names). Export as Parquet keeps every row`)
      } else {
        report?.info('Data sheets', `"${name}": ${formatCount(total)} rows written as values, field names in row 1 (sort and filters are not exported)`)
      }
    }
    return { ...snapshot, sheets, styles }
  }
}

function tsvCell(value: CellScalar, kind: Column['kind']): string {
  if (value === null) return ''
  if (kind === 'date' && typeof value === 'number') return new Date(value).toISOString().slice(0, 10)
  if (kind === 'datetime' && typeof value === 'number') return new Date(value).toISOString().replace('T', ' ').replace(/\.\d+Z$/, '').replace(/ 00:00:00$/, '')
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  const text = String(value)
  return /[\t\n"]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text
}

/** Letters of the columns, for headers and messages. */
export function letterOf(index: number): string {
  return columnLetters(index)
}

export type { Sql }
