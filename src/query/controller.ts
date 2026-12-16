/**
 * Queries in the running app: creating, editing (through the editor's drafts),
 * previewing, refreshing and loading results into cells, a DuckDB table or
 * nowhere ("connection only"). `window.__query` drives it in development builds.
 *
 * Refreshing a query refreshes the data connections it reads first (through
 * src/connections' controller), then runs its steps and loads the result the way
 * connections do (src/connections/sheet.ts: one undo step, old area cleared,
 * asks before overwriting other cells, optional table). Queries that use it are
 * re-run after it, in dependency order. Refreshing a connection re-runs the
 * queries that read it, and Refresh All includes every query.
 */
import type { FUniver, Injector, Univer, Workbook } from '@univerjs/presets'
import { IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import type { FetchedTable } from '../connections/client'
import type { RefreshedEvent } from '../connections/controller'
import { loadIntoSheetChecked, tableManager } from '../connections/sheet'
import type { QueryResult } from '../data/db/rows'
import { type CellScalar, type Column, isoDate, tableNameProblem } from '../data/model'
import type { QueryBackend } from './backend'
import { type CategoryRule, rulesFromRows } from './bank-steps'
import type { CompiledQuery, MergeReport, SourceRows } from './compile'
import { connectionsOf, directDependents, queriesInCycles, refreshOrder } from './deps'
import {
  type CellArea, combineRefs, type CombineRef, newQueryId, newStepId, type Query, type QueryDestination, type QuerySource, referencedQueries, refSource, sourceRef, type Step, type StepBody,
  type StepType, uniqueQueryName,
} from './model'
import type { QueryStore } from './store'

type Engine = { univer: Univer; univerAPI: FUniver }

export const PREVIEW_ROWS = 1000
/** Rows a sheet can take under a header. */
const SHEET_MAX_ROWS = 1_048_575

/** The parts of the connections controller (src/connections) used here. */
export interface ConnectionsLike {
  store: { list(unitId: string): Array<{ id: string; name: string; destination: { kind: string }; area?: { sheetId: string; row: number; column: number; rows: number; columns: number } | null; tableId?: string | null }> }
  refresh(id: string, options?: { interactive?: boolean; dependents?: boolean }): Promise<boolean>
  onRefreshed(hook: (event: RefreshedEvent) => Promise<{ refreshed: number; failed: number }>): () => void
  /** A collaborator changed a query: automatic refresh waits for the user again (src/connections/controller.ts). */
  remoteChange?(unitId: string, what: 'connection' | 'query', id: string): void
}

export interface QueryControllerOptions {
  backend: QueryBackend
  connections?: () => ConnectionsLike | null
  confirm?: (message: string) => boolean
  notify?: (text: string, kind: 'success' | 'info' | 'warning' | 'error') => void
  now?: () => Date
  /** Opens the editor for a draft (the app's dialog; tests leave it out), optionally with a step's form open. */
  openEditor?: (draft: Query, isNew: boolean, form?: StepType) => void
  /** Opens the Queries & Connections panel. */
  openPanel?: () => void
}

export interface RefreshQueryOptions {
  interactive?: boolean
  /** Refresh the data connections the query reads first (default true). */
  sources?: boolean
  /** Re-run the queries that use this one afterwards (default true). */
  dependents?: boolean
}

export interface Preview {
  compiled: CompiledQuery
  /** The step shown (-1: the source). */
  at: number
  columns: Column[]
  rows: CellScalar[][]
  /** Why the rows cannot be shown, or null. */
  error: string | null
}

const messageOf = (error: unknown) => {
  const raw = error instanceof Error ? error.message : String(error)
  const firstLine = raw.split('\n').find((line) => line.trim()) ?? raw
  return firstLine.replace(/^(Invalid Input Error|Binder Error|Parser Error|Catalog Error|Conversion Error|Out of Range Error|IO Error|Error):\s*/i, '').slice(0, 300)
}

const sourceKey = (source: QuerySource) => JSON.stringify(source)

const pad = (n: number, width = 2) => String(n).padStart(width, '0')
function isoDateTimeT(ms: number): string {
  const d = new Date(ms)
  return `${isoDate(ms)}T${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}:${pad(d.getUTCSeconds())}`
}

/** A query result as the connections' cell writer takes it (dates as ISO text). */
export function fetchedTableOf(result: QueryResult): FetchedTable {
  const types = result.columns.map((c) => (c.kind === 'number' || c.kind === 'boolean' || c.kind === 'date' || c.kind === 'datetime' ? c.kind : 'text'))
  const rows = result.rows.map((row) => row.map((value, i) => {
    if (value === null) return null
    if (types[i] === 'date') return isoDate(value as number)
    if (types[i] === 'datetime') return isoDateTimeT(value as number)
    return value
  }))
  return { columns: result.columns.map((c, i) => ({ name: c.name, type: types[i] })), rows, truncated: false }
}

export class QueryController {
  private readonly listeners = new Set<() => void>()
  private version = 0
  private readonly running = new Map<string, Promise<boolean>>()
  private readonly stops: Array<() => void> = []
  /** Source rows per workbook and source, until the next refresh or "Refresh preview". */
  private readonly sources = new Map<string, Promise<SourceRows | string>>()
  private hooked: ConnectionsLike | null = null

  constructor(private readonly engine: Engine, readonly store: QueryStore, private readonly options: QueryControllerOptions) {
    this.stops.push(store.subscribe((event) => {
      // A collaborator's new or changed query must not run here before the user allows refresh again.
      if (event.type === 'changed' && event.remote && event.definitionChanged) this.options.connections?.()?.remoteChange?.(event.unitId, 'query', event.id)
      this.bump()
    }))
    this.hookConnections()
  }

  /** Follows connection refreshes (the connections feature may install after this one). */
  hookConnections(): void {
    const connections = this.options.connections?.() ?? null
    if (!connections || connections === this.hooked) return
    this.hooked = connections
    this.stops.push(connections.onRefreshed((event) => this.afterConnections(event)))
  }

  private get injector(): Injector {
    return this.engine.univer.__getInjector()
  }

  // ------------------------------------------------------------ state for the UI

  readonly subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  readonly getVersion = (): number => this.version

  bump(): void {
    this.version++
    for (const listener of [...this.listeners]) listener()
  }

  activeUnitId(): string | null {
    return this.engine.univerAPI.getActiveWorkbook()?.getId() ?? null
  }

  list(): Query[] {
    const unitId = this.activeUnitId()
    return unitId ? this.store.list(unitId) : []
  }

  get(id: string): Query | null {
    const unitId = this.activeUnitId()
    return unitId ? this.store.query(unitId, id) : null
  }

  isRunning(id: string): boolean {
    return this.running.has(id)
  }

  connections(): ReturnType<ConnectionsLike['store']['list']> {
    const unitId = this.activeUnitId()
    return unitId ? this.options.connections?.()?.store.list(unitId) ?? [] : []
  }

  async dataTables(): Promise<Array<{ id: string; name: string }>> {
    const unitId = this.activeUnitId()
    return unitId ? this.options.backend.dataTables(unitId) : []
  }

  /** The query whose loaded cells hold the active cell, if any (Edit Query). */
  queryAtSelection(): Query | null {
    const sheet = this.engine.univerAPI.getActiveWorkbook()?.getActiveSheet()
    const range = sheet?.getSelection()?.getActiveRange()
    if (!sheet || !range) return null
    const row = range.getRow()
    const column = range.getColumn()
    return this.list().find((q) => q.area && q.area.sheetId === sheet.getSheetId() && row >= q.area.row && row < q.area.row + q.area.rows && column >= q.area.column && column < q.area.column + q.area.columns) ?? null
  }

  sheets(): Array<{ id: string; name: string }> {
    return (this.engine.univerAPI.getActiveWorkbook()?.getSheets() ?? []).map((sheet) => ({ id: sheet.getSheetId(), name: sheet.getSheetName() }))
  }

  /** Adds a sheet for a result (its own undo step); returns its id. */
  newSheet(base: string): string | null {
    const workbook = this.engine.univerAPI.getActiveWorkbook()
    if (!workbook) return null
    const taken = new Set(workbook.getSheets().map((s) => s.getSheetName().toLowerCase()))
    const clean = base.replace(/[\\/?*:[\]']/g, ' ').trim().slice(0, 28) || 'Query'
    let name = clean
    for (let n = 2; taken.has(name.toLowerCase()); n++) name = `${clean} ${n}`
    const sheet = workbook.insertSheet(name)
    workbook.setActiveSheet(sheet)
    return sheet.getSheetId()
  }

  private notify(text: string, kind: 'success' | 'info' | 'warning' | 'error' = 'info'): void {
    if (this.options.notify) this.options.notify(text, kind)
    else this.engine.univerAPI.showMessage({ content: text, type: kind as never, duration: kind === 'error' ? 6000 : 4000 })
  }

  private confirm(message: string): boolean {
    return (this.options.confirm ?? ((text: string) => window.confirm(text)))(message)
  }

  private workbook(unitId: string): Workbook | null {
    return this.injector.get(IUniverInstanceService).getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET) ?? null
  }

  // ------------------------------------------------------------ describing

  sourceLabel(source: QuerySource): string {
    const unitId = this.activeUnitId()
    switch (source.kind) {
      case 'connection': return `Connection "${this.connections().find((c) => c.id === source.connectionId)?.name ?? '(deleted)'}"`
      case 'data-table': return `Data table "${(unitId && this.options.backend.dataTableName(unitId, source.tableId)) || source.tableId}"`
      case 'query': return `Query "${this.get(source.queryId)?.name ?? '(deleted)'}"`
      case 'sheet-table': {
        const table = unitId ? tableManager(this.injector)?.getTable(unitId, source.tableId) : null
        return `Table "${table?.getDisplayName() ?? '(deleted)'}"`
      }
      case 'range': {
        const sheet = this.sheets().find((s) => s.id === source.sheetId)
        const a = source.area
        return `${sheet ? `${sheet.name}!` : '(deleted sheet) '}${a1(a.row, a.column)}:${a1(a.row + a.rows - 1, a.column + a.columns - 1)}`
      }
    }
  }

  /** The name of what a merge or append reads: a query's name, or a table's. */
  refName(ref: CombineRef): string {
    const source = refSource(ref)
    return source ? this.defaultName(source) : this.get(ref)?.name ?? '(deleted query)'
  }

  /** What the current query can be merged with or appended: other queries, then data tables, sheet tables and connections. */
  async combineTargets(excludeId?: string): Promise<Array<{ ref: CombineRef; name: string; group: 'Queries' | 'Data tables' | 'Tables' | 'Connections' }>> {
    const unitId = this.activeUnitId()
    if (!unitId) return []
    const out: Array<{ ref: CombineRef; name: string; group: 'Queries' | 'Data tables' | 'Tables' | 'Connections' }> = []
    for (const q of this.list()) if (q.id !== excludeId) out.push({ ref: q.id, name: q.name, group: 'Queries' })
    for (const t of await this.dataTables().catch(() => [])) out.push({ ref: sourceRef({ kind: 'data-table', tableId: t.id }), name: t.name, group: 'Data tables' })
    const manager = tableManager(this.injector)
    for (const sheet of this.workbook(unitId)?.getSheets() ?? []) {
      for (const table of manager?.getTablesBySubunitId(unitId, sheet.getSheetId()) ?? []) {
        out.push({ ref: sourceRef({ kind: 'sheet-table', tableId: table.getId() }), name: table.getDisplayName(), group: 'Tables' })
      }
    }
    for (const c of this.connections()) out.push({ ref: sourceRef({ kind: 'connection', connectionId: c.id }), name: c.name, group: 'Connections' })
    return out
  }

  /** Columns of what a merge or append reads (a query's result, or a table's columns); empty when it cannot be read. */
  async refColumns(ref: CombineRef): Promise<Column[]> {
    const source = refSource(ref)
    const query = source ? { id: ref, name: this.refName(ref), source, steps: [], destination: { kind: 'none' as const } } : this.get(ref)
    if (!query) return []
    try {
      const compiled = await this.compile(query)
      return (source ? compiled.sourceColumns : compiled.columns) ?? []
    } catch {
      return []
    }
  }

  /**
   * Merge as New / Append as New: a new query that starts from `first` (a query or a table) and
   * opens in the editor with the merge or append form, so the current query is not changed.
   */
  combineAsNew(kind: 'merge' | 'append', first: CombineRef): Query | null {
    const source: QuerySource | null = refSource(first) ?? (this.get(first) ? { kind: 'query', queryId: first } : null)
    if (!source) return null
    const taken = this.list().map((q) => q.name)
    const base = kind === 'merge' ? 'Merge' : 'Append'
    let name = `${base}1`
    for (let n = 2; taken.some((t) => t.toLowerCase() === name.toLowerCase()); n++) name = `${base}${n}`
    const draft: Query = { id: newQueryId(), name, source, steps: [], destination: { kind: 'none' } }
    this.options.openEditor?.(draft, true, kind)
    return draft
  }

  destinationLabel(destination: QueryDestination): string {
    if (destination.kind === 'none') return 'Connection only'
    if (destination.kind === 'duckdb') return `Data table "${destination.table}"`
    const sheet = this.sheets().find((s) => s.id === destination.sheetId)
    return `${sheet?.name ?? '(deleted sheet)'}!${a1(destination.row, destination.column)}${destination.table ? ' (table)' : ''}`
  }

  // ------------------------------------------------------------ creating and editing

  /** A new query over a source; not saved until the editor's Close & Load (or `save`). */
  draft(source: QuerySource, name?: string): Query {
    const taken = this.list().map((q) => q.name)
    return { id: newQueryId(), name: uniqueQueryName(name ?? this.defaultName(source), taken), source, steps: [], destination: { kind: 'none' } }
  }

  private defaultName(source: QuerySource): string {
    switch (source.kind) {
      case 'connection': return this.connections().find((c) => c.id === source.connectionId)?.name ?? 'Query'
      case 'data-table': return (this.activeUnitId() && this.options.backend.dataTableName(this.activeUnitId()!, source.tableId)) || 'Query'
      case 'query': return this.get(source.queryId)?.name ?? 'Query'
      case 'sheet-table': {
        const unitId = this.activeUnitId()
        return (unitId && tableManager(this.injector)?.getTable(unitId, source.tableId)?.getDisplayName()) || 'Table'
      }
      case 'range': return 'Range'
    }
  }

  /**
   * The source for "From Table/Range": the Univer table under the active cell, else the
   * selection (a single cell grows to the block of filled cells around it).
   */
  selectionSource(): QuerySource | string {
    const workbook = this.engine.univerAPI.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    if (!workbook || !sheet) return 'No workbook is open.'
    const range = sheet.getSelection()?.getActiveRange()
    if (!range) return 'Select the cells to use first.'
    const unitId = workbook.getId()
    const sheetId = sheet.getSheetId()
    const row = range.getRow()
    const column = range.getColumn()
    const table = tableManager(this.injector)?.getTablesBySubunitId(unitId, sheetId).find((t) => {
      const r = t.getRange()
      return row >= r.startRow && row <= r.endRow && column >= r.startColumn && column <= r.endColumn
    })
    if (table) return { kind: 'sheet-table', tableId: table.getId() }
    let area: CellArea = { row, column, rows: range.getHeight(), columns: range.getWidth() }
    if (area.rows === 1 && area.columns === 1) area = this.currentRegion(unitId, sheetId, row, column)
    if (area.rows < 2) return 'Select a range with a header row and at least one row of data.'
    return { kind: 'range', sheetId, area }
  }

  /** The block of non-empty cells around a cell (Excel's current region). */
  private currentRegion(unitId: string, sheetId: string, row: number, column: number): CellArea {
    const sheet = this.workbook(unitId)?.getSheetBySheetId(sheetId)
    if (!sheet) return { row, column, rows: 1, columns: 1 }
    const filled = (r: number, c: number) => {
      const v = sheet.getCellRaw(r, c)?.v
      return v !== undefined && v !== null && v !== ''
    }
    let top = row
    let bottom = row
    let left = column
    let right = column
    let grew = true
    const maxRow = sheet.getRowCount() - 1
    const maxColumn = sheet.getColumnCount() - 1
    while (grew) {
      grew = false
      const rowHas = (r: number) => { for (let c = Math.max(0, left - 1); c <= Math.min(maxColumn, right + 1); c++) if (filled(r, c)) return true; return false }
      const colHas = (c: number) => { for (let r = Math.max(0, top - 1); r <= Math.min(maxRow, bottom + 1); r++) if (filled(r, c)) return true; return false }
      if (top > 0 && rowHas(top - 1)) { top--; grew = true }
      if (bottom < maxRow && rowHas(bottom + 1)) { bottom++; grew = true }
      if (left > 0 && colHas(left - 1)) { left--; grew = true }
      if (right < maxColumn && colHas(right + 1)) { right++; grew = true }
    }
    return { row: top, column: left, rows: bottom - top + 1, columns: right - left + 1 }
  }

  /**
   * Data › Clean by Example on a sheet: a new query over the table or block of cells around
   * the selected column (a one-column selection grows to its current region), and which
   * column of it to clean. The editor opens; the caller turns on by-example mode.
   */
  cleanByExampleFromSelection(): { draft: Query; columnIndex: number } | null {
    const workbook = this.engine.univerAPI.getActiveWorkbook()
    const sheet = workbook?.getActiveSheet()
    const range = sheet?.getSelection()?.getActiveRange()
    if (!workbook || !sheet || !range) {
      this.notify('Select a cell in the column to clean first.', 'warning')
      return null
    }
    const column = range.getColumn()
    let source = this.selectionSource()
    if (typeof source !== 'string' && source.kind === 'range' && range.getWidth() === 1) {
      const region = this.currentRegion(workbook.getId(), sheet.getSheetId(), range.getRow(), column)
      if (region.rows >= 2) source = { kind: 'range', sheetId: sheet.getSheetId(), area: region }
    }
    if (typeof source === 'string') {
      this.notify(source, 'warning')
      return null
    }
    let left = 0
    if (source.kind === 'range') left = source.area.column
    else if (source.kind === 'sheet-table') {
      const table = tableManager(this.injector)?.getTablesBySubunitId(workbook.getId(), sheet.getSheetId()).find((t) => t.getId() === (source as { tableId: string }).tableId)
      left = table?.getRange().startColumn ?? column
    }
    const draft = this.draft(source)
    this.options.openEditor?.(draft, true)
    return { draft, columnIndex: Math.max(0, column - left) }
  }

  /** Opens the editor on a new query over the selection (Data > From Table/Range). */
  fromSelection(): Query | null {
    const source = this.selectionSource()
    if (typeof source === 'string') {
      this.notify(source, 'warning')
      return null
    }
    const draft = this.draft(source)
    this.options.openEditor?.(draft, true)
    return draft
  }

  /** Opens the editor on a new query over a source. */
  createFrom(source: QuerySource): Query {
    const draft = this.draft(source)
    this.options.openEditor?.(draft, true)
    return draft
  }

  edit(id: string): void {
    const query = this.get(id)
    if (query) this.options.openEditor?.(structuredClone(query), false)
  }

  openPanel(): void {
    this.options.openPanel?.()
  }

  /** Why a query cannot be saved as it is, or null. */
  problem(query: Query): string | null {
    const unitId = this.activeUnitId()
    if (!unitId) return 'No workbook is open.'
    if (!query.name.trim()) return 'The query needs a name.'
    if (this.store.list(unitId).some((q) => q.id !== query.id && q.name.toLowerCase() === query.name.trim().toLowerCase())) return `There is already a query named "${query.name.trim()}".`
    if (query.destination.kind === 'duckdb') {
      const name = query.destination.table
      if (!/^[A-Za-z_][A-Za-z0-9_]*$/.test(name)) return 'A data table name uses letters, digits and _ and starts with a letter.'
      const problem = tableNameProblem(name, [])
      if (problem) return problem
    }
    if (query.destination.kind === 'sheet' && !this.sheets().some((s) => s.id === (query.destination as { sheetId: string }).sheetId)) return 'Choose the sheet to load into.'
    const all = [...this.store.list(unitId).filter((q) => q.id !== query.id), query]
    if (queriesInCycles(all).has(query.id)) return 'This query would refer to itself through other queries.'
    return null
  }

  /**
   * Saves a query (new or edited) as one undo step, keeping the status of an
   * existing one. Returns an error message, or null.
   */
  save(query: Query): string | null {
    const unitId = this.activeUnitId()
    if (!unitId) return 'No workbook is open.'
    const problem = this.problem(query)
    if (problem) return problem
    const existing = this.store.query(unitId, query.id)
    const next: Query = { ...query, name: query.name.trim() }
    if (existing) {
      for (const key of ['lastRefreshed', 'lastError', 'rowCount', 'area', 'tableId'] as const) {
        if (existing[key] !== undefined) (next as unknown as Record<string, unknown>)[key] = existing[key]
        else delete next[key]
      }
    }
    this.store.set(unitId, query.id, next)
    return null
  }

  rename(id: string, name: string): string | null {
    const query = this.get(id)
    if (!query) return 'The query no longer exists.'
    return this.save({ ...query, name })
  }

  /** Deletes a query (its loaded data stays). Refused while other queries use it. One undo step. */
  remove(id: string): string | null {
    const unitId = this.activeUnitId()
    if (!unitId) return 'No workbook is open.'
    const users = directDependents(this.store.list(unitId), id)
    if (users.length) return `It is used by ${users.map((q) => `"${q.name}"`).join(', ')}. Change or delete ${users.length === 1 ? 'that query' : 'those queries'} first.`
    this.store.set(unitId, id, null)
    return null
  }

  duplicate(id: string): Query | null {
    const unitId = this.activeUnitId()
    const query = unitId ? this.store.query(unitId, id) : null
    if (!unitId || !query) return null
    const copy: Query = {
      id: newQueryId(),
      name: uniqueQueryName(`${query.name} (copy)`, this.store.list(unitId).map((q) => q.name)),
      source: structuredClone(query.source),
      steps: query.steps.map((s) => ({ ...structuredClone(s), id: newStepId() })),
      destination: { kind: 'none' },
    }
    this.store.set(unitId, copy.id, copy)
    return copy
  }

  /** A new connection-only query that starts from this one's result. */
  reference(id: string): Query | null {
    const unitId = this.activeUnitId()
    const query = unitId ? this.store.query(unitId, id) : null
    if (!unitId || !query) return null
    const ref = this.draft({ kind: 'query', queryId: id }, query.name)
    this.store.set(unitId, ref.id, ref)
    return ref
  }

  /** Adds a step at the end of a saved query (for scripts and the console). */
  addStep(id: string, body: StepBody, name?: string): Step | null {
    const query = this.get(id)
    if (!query) return null
    const step = { ...body, id: newStepId(), ...(name ? { name } : {}) } as Step
    const error = this.save({ ...query, steps: [...query.steps, step] })
    if (error) throw new Error(error)
    return step
  }

  // ------------------------------------------------------------ sources

  /** Forgets the source rows read so far (the next preview reads them again). */
  forgetSources(unitId = this.activeUnitId()): void {
    for (const key of [...this.sources.keys()]) if (!unitId || key.startsWith(`${unitId}|`)) this.sources.delete(key)
  }

  readCells(unitId: string, sheetId: string, area: CellArea): { rows: CellScalar[][]; isDate: boolean[] } | string {
    const workbook = this.workbook(unitId)
    const sheet = workbook?.getSheetBySheetId(sheetId)
    if (!workbook || !sheet) return 'The sheet it reads was deleted.'
    const styles = workbook.getStyles()
    const endRow = Math.min(area.row + area.rows - 1, sheet.getRowCount() - 1)
    const endColumn = Math.min(area.column + area.columns - 1, sheet.getColumnCount() - 1)
    const rows: CellScalar[][] = []
    const isDate: boolean[] = []
    for (let r = area.row; r <= endRow; r++) {
      const line: CellScalar[] = []
      for (let c = area.column; c <= endColumn; c++) {
        const cell = sheet.getCellRaw(r, c)
        const value = !cell || cell.v === undefined || cell.v === null ? null : cell.t === 3 ? Boolean(cell.v) : (cell.v as CellScalar)
        line.push(value)
        const at = c - area.column
        if (r > area.row && isDate[at] === undefined && value !== null) {
          const pattern = typeof value === 'number' ? styles.getStyleByCell(cell!)?.n?.pattern ?? '' : ''
          isDate[at] = /[yd]|mmm/i.test(pattern.replace(/"[^"]*"|\[[^\]]*\]/g, ''))
        }
      }
      rows.push(line)
    }
    // Trailing rows with nothing in them are not data.
    while (rows.length > 1 && rows[rows.length - 1].every((v) => v === null || v === '')) rows.pop()
    return { rows, isDate: isDate.map(Boolean) }
  }

  private async resolveSource(unitId: string, source: QuerySource): Promise<SourceRows | string> {
    const backend = this.options.backend
    const cells = async (sheetId: string, area: CellArea) => {
      const read = this.readCells(unitId, sheetId, area)
      if (typeof read === 'string') return read
      return backend.cellsTable(unitId, sourceKey(source), read.rows, read.isDate)
    }
    switch (source.kind) {
      case 'data-table': return backend.dataTable(unitId, source.tableId)
      case 'range': return cells(source.sheetId, source.area)
      case 'sheet-table': {
        const table = tableManager(this.injector)?.getTable(unitId, source.tableId)
        if (!table) return 'The table it reads was deleted.'
        const r = table.getRange()
        return cells(table.getSubunitId(), { row: r.startRow, column: r.startColumn, rows: r.endRow - r.startRow + 1, columns: r.endColumn - r.startColumn + 1 })
      }
      case 'connection': {
        const connection = this.options.connections?.()?.store.list(unitId).find((c) => c.id === source.connectionId)
        if (!connection) return 'The data connection it reads was deleted.'
        if (connection.destination.kind === 'duckdb' && connection.tableId) return backend.dataTable(unitId, connection.tableId)
        if (connection.destination.kind === 'sheet' && connection.area) return cells(connection.area.sheetId, connection.area)
        return `Refresh the connection "${connection.name}" first: it has no data yet.`
      }
      case 'query': return 'A query source is compiled, not read.'
    }
  }

  /** Reads (or reuses) the rows of every source the query needs, its referenced queries' included. */
  private async prepare(unitId: string, query: Query, fresh: boolean): Promise<Map<string, SourceRows | string>> {
    const all = this.store.list(unitId)
    const byId = new Map(all.map((q) => [q.id, q]))
    byId.set(query.id, query)
    const needed = new Map<string, QuerySource>()
    const seen = new Set<string>()
    const visit = (q: Query) => {
      if (seen.has(q.id)) return
      seen.add(q.id)
      if (q.source.kind !== 'query') needed.set(sourceKey(q.source), q.source)
      for (const ref of combineRefs(q)) {
        const source = refSource(ref)
        if (source) needed.set(sourceKey(source), source)
      }
      for (const id of referencedQueries(q)) {
        const other = byId.get(id)
        if (other) visit(other)
      }
    }
    visit(query)
    const out = new Map<string, SourceRows | string>()
    for (const [key, source] of needed) {
      const cacheKey = `${unitId}|${key}`
      let pending = fresh ? undefined : this.sources.get(cacheKey)
      if (!pending) {
        pending = this.resolveSource(unitId, source).catch((error: unknown) => `Could not read the source: ${messageOf(error)}`)
        this.sources.set(cacheKey, pending)
      }
      const resolved = await pending
      // A failure is tried again next time.
      if (typeof resolved === 'string') this.sources.delete(cacheKey)
      out.set(key, resolved)
    }
    return out
  }

  /** Compiles a query (a draft or a saved one) against the workbook's sources. */
  async compile(query: Query, options: { fresh?: boolean; unitId?: string } = {}): Promise<CompiledQuery> {
    const unitId = options.unitId ?? this.activeUnitId()
    if (!unitId) throw new Error('No workbook is open.')
    const sources = await this.prepare(unitId, query, !!options.fresh)
    const all = this.store.list(unitId)
    // The compiler (and the expression language) load with the first query that runs.
    const { compileQuery } = await import('./compile')
    return compileQuery(query, {
      source: (q) => sources.get(sourceKey(q.source)) ?? 'The source could not be read.',
      query: (id) => (id === query.id ? query : all.find((q) => q.id === id) ?? null),
      categoryRules: (name) => this.categoryRules(unitId, name),
      refName: (ref) => this.refName(ref),
    })
  }

  /** What the merge step at `at` matched (row counts, approximate pairs of a fuzzy merge), or why it cannot say. */
  async mergeReport(compiled: CompiledQuery, at: number): Promise<MergeReport | string> {
    const unitId = this.activeUnitId()
    const statements = compiled.mergeReport(at)
    if (!unitId) return 'No workbook is open.'
    if (!statements) return compiled.steps[at]?.error ?? compiled.error ?? 'The merge cannot run yet.'
    try {
      const stats = (await this.options.backend.query(unitId, statements.stats)).rows[0] ?? []
      const fuzzy = statements.fuzzy ? (await this.options.backend.query(unitId, statements.fuzzy)).rows : null
      return {
        leftRows: Number(stats[0] ?? 0),
        leftMatched: Number(stats[1] ?? 0),
        rightRows: Number(stats[2] ?? 0),
        rightMatched: Number(stats[3] ?? 0),
        fuzzy: fuzzy ? { pairs: fuzzy.map((r) => ({ left: String(r[0] ?? ''), right: String(r[1] ?? ''), score: Number(r[2]) })), total: Number(fuzzy[0]?.[3] ?? 0) } : null,
      }
    } catch (error) {
      return messageOf(error)
    }
  }

  /** The rows of a sheet table (found by name, without case) as category rules, for Categorise steps. */
  categoryRules(unitId: string, name: string): CategoryRule[] | string {
    const found = this.findSheetTable(unitId, name)
    if (!found) return `There is no table named "${name}" (the category rules table).`
    const read = this.readCells(unitId, found.sheetId, found.area)
    if (typeof read === 'string') return read
    return rulesFromRows(read.rows).rules
  }

  /** A Univer table of the workbook by its name (compared without case). */
  findSheetTable(unitId: string, name: string): { tableId: string; sheetId: string; area: CellArea } | null {
    const manager = tableManager(this.injector)
    const workbook = this.workbook(unitId)
    if (!manager || !workbook) return null
    for (const sheet of workbook.getSheets()) {
      for (const table of manager.getTablesBySubunitId(unitId, sheet.getSheetId())) {
        if (table.getDisplayName().toLowerCase() !== name.toLowerCase()) continue
        const r = table.getRange()
        return { tableId: table.getId(), sheetId: sheet.getSheetId(), area: { row: r.startRow, column: r.startColumn, rows: r.endRow - r.startRow + 1, columns: r.endColumn - r.startColumn + 1 } }
      }
    }
    return null
  }

  // ------------------------------------------------------------ preview

  /** The first rows after step `at` (default: the last step), for the editor. */
  async preview(query: Query, at = query.steps.length - 1, options: { fresh?: boolean; limit?: number } = {}): Promise<Preview> {
    const unitId = this.activeUnitId()
    if (!unitId) throw new Error('No workbook is open.')
    const compiled = await this.compile(query, { fresh: options.fresh, unitId })
    const columns = at === -1 ? compiled.sourceColumns : compiled.steps[at]?.columns
    const statement = compiled.select(at, { limit: options.limit ?? PREVIEW_ROWS })
    if (!statement || !columns) {
      const error = at === -1 ? compiled.sourceError : compiled.steps[at]?.error ?? (compiled.steps[at]?.blocked ? 'An earlier step has an error.' : compiled.error)
      return { compiled, at, columns: columns ?? [], rows: [], error: error ?? 'This step cannot be shown.' }
    }
    try {
      const result = await this.options.backend.query(unitId, statement)
      return { compiled, at, columns, rows: result.rows, error: null }
    } catch (error) {
      return { compiled, at, columns, rows: [], error: messageOf(error) }
    }
  }

  async count(compiled: CompiledQuery, at: number): Promise<number | null> {
    const unitId = this.activeUnitId()
    const statement = compiled.count(at)
    if (!unitId || !statement) return null
    try {
      return Number((await this.options.backend.query(unitId, statement)).rows[0]?.[0] ?? 0)
    } catch {
      return null
    }
  }

  /** Values that failed to convert in a change-type step, per changed column. */
  async conversionErrors(compiled: CompiledQuery, at: number): Promise<number[] | null> {
    const unitId = this.activeUnitId()
    const statement = compiled.errorCounts(at)
    if (!unitId || !statement) return null
    try {
      return (await this.options.backend.query(unitId, statement)).rows[0]?.map(Number) ?? null
    } catch {
      return null
    }
  }

  async distinctValues(compiled: CompiledQuery, at: number, column: string, limit = 1000): Promise<string[]> {
    const unitId = this.activeUnitId()
    const statement = compiled.distinct(at, column, limit)
    if (!unitId || !statement) return []
    return (await this.options.backend.query(unitId, statement)).rows.map((r) => String(r[0]))
  }

  // ------------------------------------------------------------ refresh

  /**
   * Refreshes one query: its connection sources, then the steps, then the load.
   * Then the queries that use it, in order. Resolves true when this query succeeded.
   */
  refresh(id: string, options: RefreshQueryOptions = {}): Promise<boolean> {
    const running = this.running.get(id)
    if (running) return running
    const unitId = this.activeUnitId()
    const promise = this.doRefresh(id, options).then(async (ok) => {
      if (ok && unitId && options.dependents !== false) {
        const { order } = refreshOrder(this.store.list(unitId), [id])
        for (const other of order.filter((x) => x !== id)) await this.refresh(other, { ...options, sources: false, dependents: false })
      }
      return ok
    }).finally(() => {
      this.running.delete(id)
      this.bump()
    })
    this.running.set(id, promise)
    this.bump()
    return promise
  }

  /** Refreshes every query of the active workbook (dependency order), after their connections. */
  async refreshAll(options: { interactive?: boolean } = { interactive: true }): Promise<{ refreshed: number; failed: number }> {
    const unitId = this.activeUnitId()
    if (!unitId) return { refreshed: 0, failed: 0 }
    const queries = this.store.list(unitId)
    const connectionIds = new Set(queries.flatMap((q) => connectionsOf(queries, q)))
    const connections = this.options.connections?.()
    if (connections) for (const id of connectionIds) await connections.refresh(id, { interactive: options.interactive, dependents: false })
    const result = await this.runAll(unitId, queries.map((q) => q.id), !!options.interactive)
    if (options.interactive) this.notify(result.failed ? `${result.refreshed} refreshed, ${result.failed} failed. See Data > Queries & Connections.` : `Refreshed ${result.refreshed} quer${result.refreshed === 1 ? 'y' : 'ies'}.`, result.failed ? 'warning' : 'success')
    return result
  }

  /** Runs these queries (and whatever uses them) once each, in dependency order, sources not refreshed. */
  private async runAll(unitId: string, ids: string[], interactive: boolean): Promise<{ refreshed: number; failed: number }> {
    const { order, cyclic } = refreshOrder(this.store.list(unitId), ids)
    let refreshed = 0
    let failed = 0
    for (const id of cyclic) {
      this.store.update(unitId, id, { lastError: 'The queries refer to each other in a circle.' }, { undoable: false })
      failed++
    }
    for (const id of order) {
      if (this.activeUnitId() !== unitId) break
      ;(await this.refresh(id, { interactive, sources: false, dependents: false })) ? refreshed++ : failed++
    }
    return { refreshed, failed }
  }

  /** Connections were refreshed: re-run the queries that read them (all queries for Refresh All). */
  private async afterConnections(event: RefreshedEvent): Promise<{ refreshed: number; failed: number }> {
    if (this.activeUnitId() !== event.unitId) return { refreshed: 0, failed: 0 }
    const queries = this.store.list(event.unitId)
    const ids = event.all
      ? queries.map((q) => q.id)
      : queries.filter((q) => q.loadOptions?.refreshWithSource !== false && connectionsOf(queries, q).some((c) => event.connectionIds.includes(c))).map((q) => q.id)
    if (!ids.length) return { refreshed: 0, failed: 0 }
    return this.runAll(event.unitId, ids, event.interactive)
  }

  private status(rowCount: number): Partial<Query> {
    return { lastRefreshed: (this.options.now?.() ?? new Date()).toISOString(), lastError: null, rowCount }
  }

  private async doRefresh(id: string, options: RefreshQueryOptions): Promise<boolean> {
    const unitId = this.activeUnitId()
    const query = unitId ? this.store.query(unitId, id) : null
    if (!unitId || !query) return false
    const fail = (message: string) => {
      if (this.store.query(unitId, id)) this.store.update(unitId, id, { lastError: message }, { undoable: false })
      if (options.interactive) this.notify(`${query.name}: ${message}`, 'error')
      return false
    }
    try {
      if (options.sources !== false) {
        const connections = this.options.connections?.()
        for (const connectionId of connectionsOf(this.store.list(unitId), query)) {
          if (connections && !(await connections.refresh(connectionId, { interactive: options.interactive, dependents: false }))) {
            return fail('Its data connection could not be refreshed (see Data > Connections).')
          }
        }
      }
      const current = this.store.query(unitId, id)
      if (!current || this.activeUnitId() !== unitId) return false
      const compiled = await this.compile(current, { fresh: true, unitId })
      if (compiled.error) return fail(compiled.error)
      const last = current.steps.length - 1
      const statement = compiled.select(last)!
      const destination = current.destination
      if (destination.kind === 'none') {
        const rows = await this.count(compiled, last)
        if (rows === null) return fail('The query could not run.')
        this.store.update(unitId, id, this.status(rows), { undoable: false })
        return true
      }
      if (destination.kind === 'duckdb') {
        const saved = await this.options.backend.saveTable(unitId, destination.table, statement, current.tableId ?? null)
        this.store.update(unitId, id, { ...this.status(saved.rowCount), tableId: saved.id, area: null }, { undoable: false })
        return true
      }
      const rows = await this.count(compiled, last)
      if (rows !== null && rows > SHEET_MAX_ROWS - destination.row) return fail(`The result has ${rows.toLocaleString()} rows, more than fit on a sheet below row ${destination.row + 1}. Load it into a data table instead.`)
      const result = await this.options.backend.query(unitId, statement)
      const table = fetchedTableOf(result)
      const latest = this.store.query(unitId, id)
      if (!latest || this.activeUnitId() !== unitId) return false
      const status = this.status(table.rows.length)
      const written = loadIntoSheetChecked(this.injector, unitId, { ...latest, newTableId: `query-table-${latest.id}` }, table, { interactive: options.interactive, confirm: (m) => this.confirm(m) }, (write) => {
        const { redo, undo } = this.store.mutations(unitId, id, { ...latest, ...status, area: write.area, tableId: write.tableId })
        return { redo, undo }
      })
      if (written === 'declined') {
        this.store.update(unitId, id, { lastError: 'Not refreshed: it would have overwritten other cells.' }, { undoable: false })
        return false
      }
      return true
    } catch (error) {
      return fail(messageOf(error))
    }
  }

  /** Saves a query from the editor and loads it (Close & Load). */
  async closeAndLoad(query: Query, options: { interactive?: boolean } = { interactive: true }): Promise<string | null> {
    const error = this.save(query)
    if (error) return error
    const ok = await this.refresh(query.id, { interactive: options.interactive, sources: false })
    return ok ? null : this.get(query.id)?.lastError ?? 'The query could not be loaded.'
  }

  dispose(): void {
    this.stops.forEach((stop) => stop())
    this.listeners.clear()
    this.sources.clear()
  }
}

function a1(row: number, column: number): string {
  let letters = ''
  for (let n = column + 1; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters
  return `${letters}${row + 1}`
}
