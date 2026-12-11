/**
 * Slicers beyond pivots: one slicer (a floating drawing whose `data.slicer` is its
 * spec, src/data/pivot/slicers.ts) filters Univer tables, sheet AutoFilters, charts
 * and data tables in the viewer, on any sheet, matched by column name. Pivots keep
 * following `pivotIds` through the data feature as before.
 *
 * How a selection reaches its targets: the slicer's drawing is written (one undo
 * step, saved, shared with collaborators); every drawing change makes this runtime
 * work out each target's filter again and apply what differs. Table and AutoFilter
 * criteria are mutations that follow the drawing without adding to the undo stack
 * (undoing the click restores the drawing, and the filters follow it back), the way
 * pivots follow their slicers. Charts and data tables are filtered in memory.
 *
 * Viewers of a shared workbook (collaboration "view" role) cannot write drawings.
 * Their slicer clicks go into a per-session overlay kept in this tab only: the
 * effective selection is the overlay over the stored one; table and AutoFilter
 * criteria are applied with `onlyLocal` mutations, which the replica never sends
 * and the view-role guard lets through; charts and data tables are in memory anyway.
 * Pivot tables are ordinary cells of the shared document, so a viewer's slicer does
 * not rewrite them (their cells would differ from the shared copy and the replica's
 * consistency check would reload it); the overlay is dropped when the tab closes.
 */
import type { ICommandInfo, IDisposable, Injector, Workbook } from '@univerjs/presets'
import { CommandType, ICommandService } from '@univerjs/presets'
import type { ISheetFloatDom } from '@univerjs/sheets-drawing'
// The non-UI package (the preset re-exports the same module), so this runs headless in tests.
import { ISheetDrawingService, RemoveSheetDrawingCommand, SetDrawingApplyMutation, SetSheetDrawingCommand } from '@univerjs/sheets-drawing'
import { SetSheetsFilterCriteriaMutation, SheetsFilterService } from '@univerjs/sheets-filter'
import { SetSheetTableFilterMutation, TableManager } from '@univerjs/sheets-table'
import { CHART_COMPONENT_KEY } from '../charts/catalog'
import { clearChartRowFilters, setChartRowFilter } from '../charts/row-filters'
import type { DataController } from '../data/controller'
import type { CellScalar, Column, Filter } from '../data/model'
import type { CellRange } from '../data/pivot/model'
import { migrateSlicer, SLICER_COMPONENT_KEY, type SlicerSource, type SlicerSpec, type SlicerTarget } from '../data/pivot/slicers'
import {
  autoFilterColumn, cellMatcher, columnItems, columnPeriods, dataFilter, type ColumnCell, periodsWithData, sameColumn, tableColumnFilter,
} from './keys'
import {
  autoFilterDataset, type Dataset, datasetAt, listTables, readColumn, sourceDataset, tableDataset, workbookOf,
} from './sheet-data'

const DRAWING_TYPE_DOM = 8

export interface SlicerRef {
  id: string
  unitId: string
  sheetId: string
  /** What is saved in the drawing. */
  stored: SlicerSpec
  /** What is in effect here: the stored spec with this session's overlay (viewers) on top. */
  spec: SlicerSpec
}

export interface SlicerItemView {
  key: CellScalar
  label: string
  count: number
  hasData: boolean
}

export interface SlicerItemsResult {
  items: SlicerItemView[]
  complete: boolean
  problem?: string
}

/** A thing a slicer could be connected to, for the Report Connections dialog. */
export interface ConnectionCandidate {
  key: string
  kind: 'pivot' | SlicerTarget['kind']
  label: string
  sheetName: string
  connected: boolean
  target?: SlicerTarget
  pivotId?: string
}

export interface RuntimeHost {
  injector: Injector
  /** The workbook the user is looking at. */
  activeUnitId(): string | null
  /** Whether this session only views the workbook (collaboration view role). */
  isViewer(unitId: string): boolean
  /** The data feature, starting it if needed (pivots and data tables). */
  dataController(): Promise<DataController | null>
  /** The data feature if it is already running. */
  peekDataController(): DataController | null
  notify(text: string, kind?: 'info' | 'warning' | 'error'): void
}

type SelectionChange = Partial<Pick<SlicerSpec, 'selected' | 'from' | 'to' | 'unit'>>

const keyOfTarget = (target: SlicerTarget) => (target.kind === 'chart' ? `chart:${target.chartId}` : target.kind === 'range' ? `range:${target.sheetId}` : `${target.kind}:${target.tableId}`)

/** The targets a slicer filters: its own list, or by default the table or range it reads from. */
export function targetsOf(spec: SlicerSpec): SlicerTarget[] {
  if (spec.targets) return spec.targets
  if (spec.source?.kind === 'table') return [{ kind: 'table', tableId: spec.source.tableId }]
  if (spec.source?.kind === 'range') return [{ kind: 'range', sheetId: spec.source.sheetId }]
  if (spec.source?.kind === 'dataTable') return [{ kind: 'dataTable', tableId: spec.source.tableId }]
  return []
}

const sourceKey = (source: SlicerSource | undefined) => (!source ? 'pivot' : source.kind === 'range' ? `range:${source.sheetId}:${source.range.startRow}:${source.range.startColumn}` : `${source.kind}:${source.tableId}`)

export class SlicerRuntime {
  /** Viewer selections, by unit then slicer id. Never saved, never sent. */
  private readonly overlay = new Map<string, Map<string, SelectionChange>>()
  private readonly index = new Map<string, SlicerRef[]>()
  /** Table columns and AutoFilter columns this runtime set, so it can clear them again. */
  private readonly appliedTables = new Map<string, Set<number>>()
  private readonly appliedAuto = new Map<string, Set<number>>()
  private readonly appliedCharts = new Set<string>()
  /** Filters on data tables, by table id. */
  private dataTableFilters = new Map<string, Filter[]>()
  private readonly listeners = new Set<() => void>()
  private readonly disposables: IDisposable[] = []
  private version = 0
  private timer: ReturnType<typeof setTimeout> | null = null
  private pending: { unitId: string; shared: boolean } | null = null
  private applying = false
  private dataUnsubscribe: (() => void) | null = null
  private readonly commands: ICommandService

  constructor(private readonly host: RuntimeHost) {
    this.commands = host.injector.get(ICommandService)
    this.disposables.push(this.commands.onCommandExecuted((info, options) => this.onCommand(info, options as { fromCollab?: boolean; onlyLocal?: boolean } | undefined)))
  }

  /** The drawing service registers after the grid starts; looked up when needed. */
  private get drawings(): ISheetDrawingService {
    return this.host.injector.get(ISheetDrawingService)
  }

  dispose(): void {
    if (this.timer) clearTimeout(this.timer)
    this.disposables.forEach((d) => d.dispose())
    this.dataUnsubscribe?.()
    this.listeners.clear()
    clearChartRowFilters()
  }

  // ---------------------------------------------------------------- state

  subscribe = (listener: () => void): (() => void) => {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  getVersion = (): number => this.version

  private bump(): void {
    this.version += 1
    for (const listener of [...this.listeners]) listener()
  }

  /** Every slicer in a workbook, on any sheet, with this session's overlay applied. */
  slicers(unitId = this.host.activeUnitId()): SlicerRef[] {
    if (!unitId) return []
    const cached = this.index.get(unitId)
    if (cached) return cached
    const refs: SlicerRef[] = []
    const overlay = this.overlay.get(unitId)
    for (const sheet of workbookOf(this.host.injector, unitId)?.getSheets() ?? []) {
      const sheetId = sheet.getSheetId()
      for (const drawing of Object.values(this.drawings.getDrawingData(unitId, sheetId) ?? {})) {
        const dom = drawing as ISheetFloatDom
        if (dom.componentKey !== SLICER_COMPONENT_KEY) continue
        const spec = migrateSlicer((dom.data as { slicer?: unknown } | undefined)?.slicer)
        if (!spec) continue
        const stored = { ...spec, id: dom.drawingId }
        refs.push({ id: dom.drawingId, unitId, sheetId, stored, spec: { ...stored, ...overlay?.get(dom.drawingId) } })
      }
    }
    this.index.set(unitId, refs)
    return refs
  }

  slicer(id: string, unitId = this.host.activeUnitId()): SlicerRef | null {
    return this.slicers(unitId).find((ref) => ref.id === id) ?? null
  }

  /** Whether this session's view of a slicer differs from the saved one (a viewer clicked it). */
  isLocal(id: string, unitId = this.host.activeUnitId()): boolean {
    return !!unitId && !!this.overlay.get(unitId)?.has(id)
  }

  // ---------------------------------------------------------------- changing slicers

  /**
   * Changes what a slicer selects. Editors write the drawing (one undo step; the
   * targets follow). Viewers keep the change in this tab only.
   */
  setSelection(id: string, change: SelectionChange, unitId = this.host.activeUnitId()): boolean {
    const ref = unitId ? this.slicer(id, unitId) : null
    if (!ref || !unitId) return false
    if (this.host.isViewer(unitId)) {
      const map = this.overlay.get(unitId) ?? new Map<string, SelectionChange>()
      const merged = { ...map.get(id), ...change }
      // Back to what is saved: no overlay at all.
      const same = (['selected', 'from', 'to', 'unit'] as const).every((key) => !(key in merged) || JSON.stringify(merged[key] ?? null) === JSON.stringify(ref.stored[key] ?? null))
      if (same) map.delete(id)
      else map.set(id, merged)
      this.overlay.set(unitId, map)
      this.index.delete(unitId)
      this.bump()
      this.apply(unitId, { local: true })
      return true
    }
    return this.update(id, change, unitId)
  }

  /** Changes a slicer's spec (targets, look, title...). One undo step. Not for viewers. */
  update(id: string, change: Partial<SlicerSpec>, unitId = this.host.activeUnitId()): boolean {
    const ref = unitId ? this.slicer(id, unitId) : null
    if (!ref || !unitId) return false
    if (this.host.isViewer(unitId)) {
      this.host.notify('You can view this workbook but not change its slicers.', 'warning')
      return false
    }
    const drawing = this.drawings.getDrawingByParam({ unitId, subUnitId: ref.sheetId, drawingId: id }) as ISheetFloatDom | undefined
    if (!drawing) return false
    const next: SlicerSpec = { ...ref.stored, ...change, id }
    if (JSON.stringify(next) === JSON.stringify(ref.stored)) return false
    return this.commands.syncExecuteCommand(SetSheetDrawingCommand.id, { unitId, drawings: [{ ...drawing, data: { slicer: next } }] })
  }

  remove(id: string, unitId = this.host.activeUnitId()): boolean {
    const ref = unitId ? this.slicer(id, unitId) : null
    if (!ref || !unitId) return false
    return this.commands.syncExecuteCommand(RemoveSheetDrawingCommand.id, {
      unitId,
      drawings: [{ unitId, subUnitId: ref.sheetId, drawingId: id, drawingType: DRAWING_TYPE_DOM }],
    })
  }

  // ---------------------------------------------------------------- items

  /** Rows of a sheet source that the other slicers reading the same data keep. */
  private crossFilter(ref: SlicerRef, data: Dataset): boolean[] | undefined {
    const others = this.slicers(ref.unitId).filter((other) => other.id !== ref.id && sourceKey(other.spec.source) === sourceKey(ref.spec.source))
    let visible: boolean[] | undefined
    for (const other of others) {
      const matcher = cellMatcher(other.spec)
      const column = matcher && readColumn(this.host.injector, ref.unitId, data, other.spec.column)
      if (!matcher || !column) continue
      visible ??= column.cells.map(() => true)
      column.cells.forEach((cell, i) => {
        if (!matcher(cell)) visible![i] = false
      })
    }
    return visible
  }

  /** What a slicer offers: items with counts (greyed when the other slicers leave them no rows), or timeline periods. */
  async items(id: string, unitId = this.host.activeUnitId()): Promise<SlicerItemsResult> {
    const ref = unitId ? this.slicer(id, unitId) : null
    if (!ref || !unitId) return { items: [], complete: true, problem: 'This slicer was removed.' }
    const { spec } = ref
    if (!spec.source) return this.pivotItems(ref)
    if (spec.source.kind === 'dataTable') return this.dataTableItems(ref, spec.source.tableId)
    const data = sourceDataset(this.host.injector, unitId, spec.source)
    if (!data) return { items: [], complete: true, problem: spec.source.kind === 'table' ? 'The table this slicer reads was deleted.' : 'The sheet this slicer reads was deleted.' }
    const column = readColumn(this.host.injector, unitId, data, spec.column)
    if (!column) return { items: [], complete: true, problem: `The column "${spec.column}" is not in the data any more.` }
    const visible = this.crossFilter(ref, data)
    if (spec.kind === 'timeline') {
      const unit = spec.unit ?? 'month'
      const withData = periodsWithData(column.cells, unit, visible)
      return { items: columnPeriods(column.cells, unit).map((key) => ({ key, label: key, count: 0, hasData: withData.has(key) })), complete: true }
    }
    const items = columnItems(column.cells, spec.group, visible, spec.look?.sort ?? 'asc')
    const limit = 2000
    return { items: items.slice(0, limit), complete: items.length <= limit }
  }

  private async pivotItems(ref: SlicerRef): Promise<SlicerItemsResult> {
    const controller = await this.host.dataController()
    if (!controller) return { items: [], complete: true, problem: 'The data feature is not available.' }
    // The pivots manager indexes slicers itself; it finds this one by id.
    const result = await controller.pivots.slicerItems(ref.id)
    let items = result.items.map((item) => ({ ...item, hasData: true }))
    if (ref.spec.look?.sort === 'desc') items = [...items].reverse()
    return { items, complete: result.complete, problem: result.problem }
  }

  private async dataTableItems(ref: SlicerRef, tableId: string): Promise<SlicerItemsResult> {
    const controller = await this.host.dataController()
    const table = controller?.table(tableId, ref.unitId)
    const unit = controller && (await controller.attach(ref.unitId))
    if (!controller || !table || !unit) return { items: [], complete: true, problem: 'The data table this slicer reads was deleted.' }
    const column = table.columns.find((candidate) => sameColumn(candidate.name, ref.spec.column))
    if (!column) return { items: [], complete: true, problem: `The column "${ref.spec.column}" is not in ${table.name} any more.` }
    try {
      await unit.ready
      const engine = await controller.db()
      const relation = controller.physical(unit, tableId)
      const { itemsSql } = await import('../data/pivot/sql')
      const { keyLabel } = await import('../data/db/filters')
      const { isoDate } = await import('../data/model')
      if (ref.spec.kind === 'timeline') {
        const { ident, sql } = await import('../data/db/sql')
        const col = ident(column.name)
        const result = await engine.query(sql`SELECT CAST(epoch_ms(CAST(min(${col}) AS TIMESTAMP)) AS DOUBLE), CAST(epoch_ms(CAST(max(${col}) AS TIMESTAMP)) AS DOUBLE) FROM ${relation}`, unit.connection)
        const [min, max] = result.rows[0] ?? []
        if (typeof min !== 'number' || typeof max !== 'number') return { items: [], complete: true }
        const { periodsBetween } = await import('../data/pivot/slicers')
        return { items: periodsBetween(isoDate(min), isoDate(max), ref.spec.unit ?? 'month').map((key) => ({ key, label: key, count: 0, hasData: true })), complete: true }
      }
      const limit = 1000
      const others = this.slicers(ref.unitId).filter((other) => other.id !== ref.id && sourceKey(other.spec.source) === sourceKey(ref.spec.source))
      const filters = others.map((other) => dataFilter(other.spec)).filter((f): f is Filter => f !== null && table.columns.some((c) => c.name === f.column))
      const all = await engine.query(itemsSql(column, ref.spec.group, relation, limit + 1), unit.connection)
      const kept = filters.length ? new Set((await engine.query(itemsSql(column, ref.spec.group, relation, limit + 1, filters, table.columns as Column[]), unit.connection)).rows.map((row) => JSON.stringify(row[0]))) : null
      let items = all.rows.slice(0, limit).map((row) => ({ key: row[0], label: keyLabel(row[0], ref.spec.group), count: Number(row[1]), hasData: !kept || kept.has(JSON.stringify(row[0])) }))
      if (ref.spec.look?.sort === 'desc') items = items.reverse()
      return { items, complete: all.rows.length <= limit }
    } catch (error) {
      return { items: [], complete: true, problem: error instanceof Error ? error.message : String(error) }
    }
  }

  // ---------------------------------------------------------------- applying to targets

  /** The rows a chart reads, as a dataset: the table or AutoFilter around its source, else the source range itself. */
  chartDataset(unitId: string, chartId: string): Dataset | null {
    const chart = this.chartSource(unitId, chartId)
    if (!chart) return null
    const at = datasetAt(this.host.injector, unitId, chart.sheetId, { ...chart.range, endRow: Math.max(chart.range.endRow, chart.range.startRow + 1) })
    // A chart over a plain range reads its own range: its first row holds the headers.
    if (at && at.source.kind === 'range' && !autoFilterDataset(this.host.injector, unitId, chart.sheetId)) {
      const data = sourceDataset(this.host.injector, unitId, { kind: 'range', sheetId: chart.sheetId, range: chart.range })
      return data
    }
    return at?.data ?? null
  }

  private chartSource(unitId: string, chartId: string): { sheetId: string; range: CellRange } | null {
    for (const sheet of workbookOf(this.host.injector, unitId)?.getSheets() ?? []) {
      const drawing = this.drawings.getDrawingByParam({ unitId, subUnitId: sheet.getSheetId(), drawingId: chartId }) as ISheetFloatDom | undefined
      if (drawing?.componentKey !== CHART_COMPONENT_KEY) continue
      const source = (drawing.data as { spec?: { source?: { sheetId?: string; range?: CellRange } } } | undefined)?.spec?.source
      if (source?.sheetId && source.range) return { sheetId: source.sheetId, range: source.range }
    }
    return null
  }

  /** Schedules `apply` (many drawing changes in one tick cost one pass). */
  schedule(unitId: string, options: { shared?: boolean } = {}): void {
    const shared = this.pending?.unitId === unitId ? this.pending.shared && !!options.shared : !!options.shared
    this.pending = { unitId, shared }
    if (this.timer) return
    this.timer = setTimeout(() => {
      this.timer = null
      const pending = this.pending
      this.pending = null
      if (pending) this.apply(pending.unitId, { memoryOnly: pending.shared })
    }, 0)
  }

  /**
   * Works out every target's filter from the slicers and applies what differs.
   * `memoryOnly`: charts and data tables only (a collaborator's change, whose own
   * table and AutoFilter criteria arrive as their own mutations). `local`: table
   * and AutoFilter criteria as local-only mutations (viewers).
   */
  apply(unitId: string, options: { memoryOnly?: boolean; local?: boolean } = {}): void {
    if (this.applying) return
    const workbook = workbookOf(this.host.injector, unitId)
    if (!workbook) return
    const local = options.local || this.host.isViewer(unitId)
    const tables = new Map<string, Map<number, ReturnType<typeof tableColumnFilter>>>()
    const auto = new Map<string, Map<number, ReturnType<typeof autoFilterColumn>>>()
    const chartRows = new Map<string, Set<number>>()
    const dataFilters = new Map<string, Filter[]>()
    const injector = this.host.injector
    const columnCache = new Map<string, { index: number; cells: ColumnCell[] } | null>()
    const column = (key: string, data: Dataset | null, name: string) => {
      const cacheKey = `${key}|${name.toLowerCase()}`
      if (!columnCache.has(cacheKey)) columnCache.set(cacheKey, data ? readColumn(injector, unitId, data, name) : null)
      return columnCache.get(cacheKey)!
    }
    for (const ref of this.slicers(unitId)) {
      const { spec } = ref
      const matcher = cellMatcher(spec)
      for (const target of targetsOf(spec)) {
        if (target.kind === 'table') {
          const data = tableDataset(injector, unitId, target.tableId)
          const col = column(`t:${target.tableId}`, data, spec.column)
          if (!col) continue
          const map = tables.get(target.tableId) ?? new Map()
          map.set(col.index, tableColumnFilter(col.cells, matcher))
          tables.set(target.tableId, map)
        } else if (target.kind === 'range') {
          const data = autoFilterDataset(injector, unitId, target.sheetId)
          const col = column(`r:${target.sheetId}`, data, spec.column)
          if (!col || !data) continue
          const map = auto.get(target.sheetId) ?? new Map()
          map.set(data.startColumn + col.index, autoFilterColumn(data.startColumn + col.index, col.cells, matcher))
          auto.set(target.sheetId, map)
        } else if (target.kind === 'chart') {
          const data = this.chartDataset(unitId, target.chartId)
          const col = column(`c:${target.chartId}`, data, spec.column)
          const rows = chartRows.get(target.chartId) ?? new Set<number>()
          chartRows.set(target.chartId, rows)
          if (!col || !data || !matcher) continue
          col.cells.forEach((cell, i) => {
            if (!matcher(cell)) rows.add(data.startRow + i)
          })
        } else if (target.kind === 'dataTable') {
          const filter = dataFilter(spec)
          const list = dataFilters.get(target.tableId) ?? []
          if (filter) list.push(filter)
          dataFilters.set(target.tableId, list)
        }
      }
    }

    // Charts and data tables: in memory.
    for (const chartId of new Set([...this.appliedCharts, ...chartRows.keys()])) {
      setChartRowFilter(chartId, chartRows.get(chartId) ?? null)
      if (chartRows.has(chartId)) this.appliedCharts.add(chartId)
      else this.appliedCharts.delete(chartId)
    }
    this.dataTableFilters = dataFilters
    this.watchDataViewer(dataFilters.size > 0)
    this.syncDataViewer()
    if (options.memoryOnly) {
      this.bump()
      return
    }

    // Tables and AutoFilters: mutations for what differs.
    const mutationOptions = local ? { onlyLocal: true } : undefined
    this.applying = true
    try {
      const tableManager = this.service<TableManager>(TableManager)
      for (const tableId of new Set([...this.appliedTables.keys(), ...tables.keys()])) {
        const table = tableManager?.getTable(unitId, tableId)
        const wanted = tables.get(tableId) ?? new Map()
        const columns = new Set([...(this.appliedTables.get(tableId) ?? []), ...wanted.keys()])
        if (!table) {
          this.appliedTables.delete(tableId)
          continue
        }
        for (const index of columns) {
          const want = wanted.get(index)
          const current = table.getTableFilterColumn(index)
          if (JSON.stringify(current ?? null) === JSON.stringify(want ?? null)) continue
          this.commands.syncExecuteCommand(SetSheetTableFilterMutation.id, { unitId, tableId, column: index, tableFilter: want }, mutationOptions)
        }
        if (wanted.size) this.appliedTables.set(tableId, new Set(wanted.keys()))
        else this.appliedTables.delete(tableId)
      }
      const filters = this.service<SheetsFilterService>(SheetsFilterService)
      for (const sheetId of new Set([...this.appliedAuto.keys(), ...auto.keys()])) {
        const model = filters?.getFilterModel(unitId, sheetId)
        const wanted = auto.get(sheetId) ?? new Map()
        const columns = new Set([...(this.appliedAuto.get(sheetId) ?? []), ...wanted.keys()])
        if (!model) {
          this.appliedAuto.delete(sheetId)
          continue
        }
        for (const col of columns) {
          const want = wanted.get(col) ?? null
          const current = model.getFilterColumn(col)?.getColumnData() ?? null
          if (JSON.stringify(current) === JSON.stringify(want)) continue
          this.commands.syncExecuteCommand(SetSheetsFilterCriteriaMutation.id, { unitId, subUnitId: sheetId, col, criteria: want, reCalc: true }, mutationOptions)
        }
        if (wanted.size) this.appliedAuto.set(sheetId, new Set(wanted.keys()))
        else this.appliedAuto.delete(sheetId)
      }
    } finally {
      this.applying = false
    }
    this.bump()
  }

  private service<T>(token: unknown): T | null {
    try {
      return this.host.injector.get(token as never) as T
    } catch {
      return null
    }
  }

  /** Filters the data viewer shows for slicers connected to its table. */
  dataTableFilter(tableId: string): Filter[] {
    return this.dataTableFilters.get(tableId) ?? []
  }

  private watchDataViewer(on: boolean): void {
    if (!on) return
    const controller = this.host.peekDataController()
    if (!controller || this.dataUnsubscribe) return
    this.dataUnsubscribe = controller.subscribe(() => this.syncDataViewer())
  }

  /** Puts the slicers' filters on the data viewer when it shows a connected data table. */
  private syncDataViewer(): void {
    const controller = this.host.peekDataController()
    const source = controller?.getViewer()
    if (!controller || !source) return
    const table = controller.tables(source.unitId).find((info) => info.table.name === source.title)?.table
    if (!table) return
    const marker = '__slicer'
    const own = source.baseFilters.filter((filter) => !(marker in filter))
    const slicer = this.dataTableFilter(table.id).filter((filter) => table.columns.some((c) => c.name === filter.column)).map((filter) => ({ ...filter, [marker]: true }))
    const next = [...own, ...slicer]
    if (JSON.stringify(next) === JSON.stringify(source.baseFilters)) return
    controller.openViewer({ ...source, baseFilters: next as Filter[], note: slicer.length ? 'Filtered by slicers' : source.note })
  }

  // ---------------------------------------------------------------- reacting

  private onCommand(info: ICommandInfo, options: { fromCollab?: boolean; onlyLocal?: boolean } | undefined): void {
    if (info.type !== CommandType.MUTATION || this.applying) return
    const unitId = (info.params as { unitId?: string } | undefined)?.unitId
    if (!unitId) return
    if (info.id === SetDrawingApplyMutation.id) {
      this.index.delete(unitId)
      if (!this.slicers(unitId).length && !this.appliedCharts.size && !this.appliedTables.size && !this.appliedAuto.size) {
        this.bump()
        return
      }
      // A collaborator's click arrives with its own filter mutations; only in-memory targets follow here.
      this.schedule(unitId, { shared: !!options?.fromCollab && !this.overlay.get(unitId)?.size })
      return
    }
    if (!this.slicers(unitId).length) return
    // Data under a slicer changed: its items and the charts it filters follow.
    if (info.id === 'sheet.mutation.set-range-values' || info.id.includes('table') || info.id.includes('filter') || info.id.startsWith('sheet.mutation.insert') || info.id.startsWith('sheet.mutation.remove')) {
      // A collaborator's (or a viewer's own replica) filter change: put a viewer's local choice back on top.
      const viewerOverlay = !!this.overlay.get(unitId)?.size && !!options?.fromCollab && /filter/.test(info.id)
      this.schedule(unitId, { shared: !viewerOverlay })
      return
    }
  }

  /** A workbook was opened: in-memory targets (charts, data tables) need the saved selections applied. */
  loaded(unitId: string): void {
    this.index.delete(unitId)
    this.appliedTables.clear()
    this.appliedAuto.clear()
    // Columns already filtered by a saved slicer count as this runtime's, so clearing the slicer clears them.
    for (const ref of this.slicers(unitId)) {
      for (const target of targetsOf(ref.spec)) {
        if (target.kind === 'table') {
          const data = tableDataset(this.host.injector, unitId, target.tableId)
          const index = data ? data.headers.findIndex((h) => sameColumn(h, ref.spec.column)) : -1
          if (index >= 0) this.appliedTables.set(target.tableId, new Set([...(this.appliedTables.get(target.tableId) ?? []), index]))
        } else if (target.kind === 'range') {
          const data = autoFilterDataset(this.host.injector, unitId, target.sheetId)
          const index = data ? data.headers.findIndex((h) => sameColumn(h, ref.spec.column)) : -1
          if (data && index >= 0) this.appliedAuto.set(target.sheetId, new Set([...(this.appliedAuto.get(target.sheetId) ?? []), data.startColumn + index]))
        }
      }
    }
    if (this.slicers(unitId).length) this.apply(unitId, { memoryOnly: true })
  }

  unloaded(unitId: string): void {
    this.index.delete(unitId)
    this.overlay.delete(unitId)
    clearChartRowFilters()
    this.appliedCharts.clear()
  }

  /** Viewers: forget this tab's slicer choices and show the shared ones again. */
  resetOverlay(unitId = this.host.activeUnitId()): void {
    if (!unitId || !this.overlay.get(unitId)?.size) return
    this.overlay.delete(unitId)
    this.index.delete(unitId)
    this.apply(unitId, { local: true })
  }

  // ---------------------------------------------------------------- connections

  /** Everything a slicer could filter, and whether it does. */
  candidates(id: string, unitId = this.host.activeUnitId()): ConnectionCandidate[] {
    const ref = unitId ? this.slicer(id, unitId) : null
    if (!ref || !unitId) return []
    const workbook = workbookOf(this.host.injector, unitId) as Workbook
    const sheetName = (sheetId: string) => workbook.getSheetBySheetId(sheetId)?.getName() ?? ''
    const current = new Set(targetsOf(ref.stored).map(keyOfTarget))
    const out: ConnectionCandidate[] = []
    const column = ref.stored.column
    const add = (target: SlicerTarget, label: string, sheetId: string) => out.push({ key: keyOfTarget(target), kind: target.kind, label, sheetName: sheetName(sheetId), connected: current.has(keyOfTarget(target)), target })
    for (const table of listTables(this.host.injector, unitId)) {
      const data = tableDataset(this.host.injector, unitId, table.id)
      if (data?.headers.some((h) => sameColumn(h, column))) add({ kind: 'table', tableId: table.id }, `Table ${table.name}`, table.sheetId)
    }
    for (const sheet of workbook.getSheets()) {
      const data = autoFilterDataset(this.host.injector, unitId, sheet.getSheetId())
      if (data?.headers.some((h) => sameColumn(h, column))) add({ kind: 'range', sheetId: sheet.getSheetId() }, `AutoFilter on ${sheet.getName()}`, sheet.getSheetId())
      for (const drawing of Object.values(this.drawings.getDrawingData(unitId, sheet.getSheetId()) ?? {})) {
        const dom = drawing as ISheetFloatDom
        if (dom.componentKey !== CHART_COMPONENT_KEY) continue
        const data = this.chartDataset(unitId, dom.drawingId)
        if (!data?.headers.some((h) => sameColumn(h, column))) continue
        const spec = (dom.data as { spec?: { title?: string | null; type?: string } } | undefined)?.spec
        add({ kind: 'chart', chartId: dom.drawingId }, `Chart${spec?.title ? ` "${spec.title}"` : ` (${spec?.type ?? 'chart'})`}`, sheet.getSheetId())
      }
    }
    const data = this.host.peekDataController()
    if (data) {
      for (const info of data.tables(unitId)) {
        if (info.table.columns.some((c) => sameColumn(c.name, column))) add({ kind: 'dataTable', tableId: info.table.id }, `Data table ${info.table.name}`, '')
      }
      for (const pivot of data.pivots.list(unitId)) {
        if (!data.pivots.fields(pivot, unitId).some((f) => sameColumn(f.name, column))) continue
        out.push({ key: `pivot:${pivot.id}`, kind: 'pivot', label: `Pivot table ${pivot.name}`, sheetName: sheetName(pivot.anchor.sheetId), connected: ref.stored.pivotIds.includes(pivot.id), pivotId: pivot.id })
      }
    }
    return out
  }

  /** Sets what a slicer filters (Report Connections). One undo step. */
  setConnections(id: string, keys: readonly string[], unitId = this.host.activeUnitId()): boolean {
    const candidates = this.candidates(id, unitId)
    const chosen = new Set(keys)
    const targets = candidates.filter((c) => c.target && chosen.has(c.key)).map((c) => c.target!)
    const pivotIds = candidates.filter((c) => c.pivotId && chosen.has(c.key)).map((c) => c.pivotId!)
    // Targets that exist but are not offered now (a chart whose data moved) are kept as they were.
    const ref = unitId ? this.slicer(id, unitId) : null
    if (!ref) return false
    const offered = new Set(candidates.map((c) => c.key))
    const kept = targetsOf(ref.stored).filter((t) => !offered.has(keyOfTarget(t)))
    return this.update(id, { targets: [...kept, ...targets], pivotIds: [...ref.stored.pivotIds.filter((p) => !offered.has(`pivot:${p}`)), ...pivotIds] }, unitId)
  }
}
