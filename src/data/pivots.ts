/**
 * Pivot tables and slicers against the spreadsheet engine.
 *
 * A pivot is a definition (saved in the workbook, changed only through the
 * `set-pivot` mutation) and a block of ordinary cells written at its anchor. A
 * change made by the user is one undo step holding both: the cell writes and the
 * definition. Refreshes that merely follow something else (a source cell changed,
 * a slicer was clicked, an undo restored an older definition) rewrite the cells
 * without adding to the undo stack, the way a chart follows its data.
 *
 * A slicer is a floating drawing whose `data` holds its spec, exactly like a chart,
 * so saving, undo and moving it around come from the drawing machinery.
 */
import type { ICellData, ICommandInfo, IDisposable, IMutationInfo, IObjectMatrixPrimitiveType, Nullable, Workbook, Worksheet } from '@univerjs/presets'
import { mergeWorksheetSnapshotWithDefault } from '@univerjs/presets'
import type { ISheetFloatDom } from '@univerjs/preset-sheets-drawing'
import {
  DrawingApplyType, ISheetDrawingService, RemoveSheetDrawingCommand, SetDrawingApplyMutation, SetSheetDrawingCommand,
} from '@univerjs/preset-sheets-drawing'
import {
  generateNullCell, InsertSheetMutation, InsertSheetUndoMutationFactory, SetRangeValuesMutation, SetRangeValuesUndoMutationFactory,
  SetWorksheetActiveOperation, SetWorksheetColumnCountMutation, SetWorksheetColumnCountUndoMutationFactory, SetWorksheetRowCountMutation,
  SetWorksheetRowCountUndoMutationFactory,
} from '@univerjs/sheets'
import { withChartAltText } from '../charts/alt-text'
import { CHART_COMPONENT_KEY } from '../charts/catalog'
import type { DataController } from './controller'
import { cleanDbMessage } from './controller'
import { keyLabel, validFilters } from './db/filters'
import { createRangeTableSql, rangeTable } from './db/range-table'
import { ident, type Sql, sql } from './db/sql'
import { type CellScalar, type Column, type Filter, isoDate, newId } from './model'
import { type CellRef, drillFilters, type GridCell, layoutPivot, type PivotGrid } from './pivot/layout'
import { parseCalc, refsOf } from './pivot/calc'
import {
  type CalculatedField, type CalculatedItem, type CellRange, DEFAULT_OPTIONS, type PivotDef, type PivotSource, refreshesOnChange, type ValueField,
} from './pivot/model'
import { followTable, tableForRange, tableSourceRange } from './pivot/shift'
import { AUTO_REFRESH_DELAY_MS } from './model/auto-refresh'
import { onTableLayoutChange, type TableLayout, tableLayout } from '../tables/layout'
import { type FieldGroup, ModelError } from './model/joins'
import { type CompiledMeasure, compileMeasure } from './model/measures'
import { DaxCompiler } from './model/dax/compile'
import { DaxError } from './model/dax/parser'
import { type DaxMeasureQuery, daxPivotSql, mergeMeasureRows } from './model/dax/pivot'
import type { Measure } from './model/types'
import {
  migrateSlicer, periodsBetween, SLICER_COMPONENT_KEY, slicerFilters, type SlicerSpec, type TimelineUnit,
} from './pivot/slicers'
import { itemsSql, type MeasureCompiler, pivotSql } from './pivot/sql'
import { SET_PIVOT_MUTATION, type SetPivotParams, type StoreEvent } from './store'
import { distinctSql } from './viewer/queries'
import { PICK_LIST_LIMIT } from './viewer/session'

export interface SlicerRef {
  id: string
  unitId: string
  sheetId: string
  spec: SlicerSpec
}

export interface SlicerItem {
  key: CellScalar
  label: string
  count: number
}

/** What a pivot with DAX measures needs to build its query (see model/dax/pivot.ts). */
interface DaxSource {
  compiler: DaxCompiler
  daxMeasure(value: ValueField): Measure | null
  locate(field: string): { tableId: string; column: string } | null
}

/** A problem the user can do something about; shown as a message, never thrown past the manager. */
export class PivotError extends Error {}

const DRAWING_TYPE_DOM = 8
const STRING = 1
const NUMBER = 2

const HEADER_STYLE = { bl: 1, bg: { rgb: '#eef1f5' }, vt: 2 }
const TOTAL_STYLE = { bl: 1, bd: { t: { s: 1, cl: { rgb: '#8a93a2' } } } }
const SUBTOTAL_STYLE = { bl: 1 }
const PLACEHOLDER_STYLE = { it: 1, cl: { rgb: '#6b7280' } }

function intersects(a: CellRange, b: CellRange): boolean {
  return a.startRow <= b.endRow && b.startRow <= a.endRow && a.startColumn <= b.endColumn && b.startColumn <= a.endColumn
}

function inside(range: CellRange, row: number, column: number): boolean {
  return row >= range.startRow && row <= range.endRow && column >= range.startColumn && column <= range.endColumn
}

/** The cells a pivot occupies, or null when it has not been written yet. */
export function footprintOf(def: PivotDef): CellRange | null {
  if (!def.footprint) return null
  return {
    startRow: def.anchor.row,
    endRow: def.anchor.row + def.footprint.rows - 1,
    startColumn: def.anchor.column,
    endColumn: def.anchor.column + def.footprint.columns - 1,
  }
}

function a1(row: number, column: number): string {
  let letters = ''
  for (let n = column + 1; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + ((n - 1) % 26)) + letters
  return `${letters}${row + 1}`
}

function isFilled(cell: Nullable<ICellData>): boolean {
  if (!cell) return false
  return (cell.v !== undefined && cell.v !== null && cell.v !== '') || !!cell.f || !!cell.si
}

function matrixBounds(matrix: Record<string, Record<string, unknown>> | undefined): CellRange | null {
  if (!matrix) return null
  let startRow = Infinity
  let endRow = -Infinity
  let startColumn = Infinity
  let endColumn = -Infinity
  for (const rowKey in matrix) {
    const row = Number(rowKey)
    startRow = Math.min(startRow, row)
    endRow = Math.max(endRow, row)
    for (const columnKey in matrix[rowKey]) {
      const column = Number(columnKey)
      startColumn = Math.min(startColumn, column)
      endColumn = Math.max(endColumn, column)
    }
  }
  return Number.isFinite(startRow) && Number.isFinite(startColumn) ? { startRow, endRow, startColumn, endColumn } : null
}

/** Which calculated-field or calculated-item dialog is open, for which pivot, editing what. */
export interface PivotDialog {
  kind: 'field' | 'item'
  pivotId: string
  /** Name of the calculated field or item being changed; new when absent. */
  edit?: string
  /** For an item: the field it belongs to. */
  field?: string
}

/** A pivot without value field `index`, with the sorts and Top N filters that pointed at it fixed. */
export function withoutValueAt(def: PivotDef, index: number): PivotDef {
  const fix = <T extends { sortBy?: { value: number }; top?: { count: number; value: number; bottom?: boolean } }>(field: T): T => {
    const next = { ...field }
    if (next.sortBy) {
      if (next.sortBy.value === index) delete next.sortBy
      else if (next.sortBy.value > index) next.sortBy = { value: next.sortBy.value - 1 }
    }
    if (next.top) {
      if (next.top.value === index) delete next.top
      else if (next.top.value > index) next.top = { ...next.top, value: next.top.value - 1 }
    }
    return next
  }
  return { ...def, values: def.values.filter((_, i) => i !== index), rows: def.rows.map(fix), columns: def.columns.map(fix) }
}

export class PivotManager {
  private readonly disposables: IDisposable[] = []
  private drawings!: ISheetDrawingService
  /** Layout of each pivot as last computed, for drill-down. */
  private readonly grids = new Map<string, PivotGrid>()
  /** Why a pivot could not be drawn, shown in its builder. */
  private readonly problems = new Map<string, string>()
  /** Notes from the last layout (truncated columns and the like). */
  private readonly notes = new Map<string, string[]>()
  /** Pivots whose data table changed since they were last drawn. */
  private readonly stale = new Set<string>()
  private readonly busy = new Set<string>()
  private readonly rangeColumns = new Map<string, Column[]>()
  private readonly slicerIndex = new Map<string, SlicerRef[]>()
  private readonly slicerSignatures = new Map<string, string>()
  private readonly timers = new Map<string, ReturnType<typeof setTimeout>>()
  /** Work on pivots runs one at a time, in order, so two quick edits cannot interleave their cell writes. */
  private queue: Promise<unknown> = Promise.resolve()
  /** True while this manager executes its own mutations, so its listeners can tell them from undo/redo. */
  private applying = false
  /** Selection changes caused by our own writes should not pop the builder open. */
  private quietUntil = 0

  constructor(private readonly controller: DataController) {
    // The controller is still being constructed; everything else waits for `start`.
    queueMicrotask(() => this.start())
  }

  private start(): void {
    const { controller } = this
    if (controller.disposed) return
    const { api } = controller
    this.drawings = controller.injector.get(ISheetDrawingService)
    this.disposables.push(
      controller.onCommand((command) => this.onMutation(command)),
      api.addEvent(api.Event.SelectionChanged, (params) => {
        const range = params.selections?.[0]
        if (!range || Date.now() < this.quietUntil) return
        if (range.startRow !== range.endRow || range.startColumn !== range.endColumn) return
        const pivot = this.pivotAt(params.workbook.getId(), params.worksheet.getSheetId(), range.startRow, range.startColumn)
        const panel = controller.getPanel()
        if (pivot && !(panel?.kind === 'pivot' && panel.pivotId === pivot.id)) controller.openPanel({ kind: 'pivot', pivotId: pivot.id })
      }),
      { dispose: onTableLayoutChange(() => this.onTables()) },
      api.addEvent(api.Event.BeforeSheetEditStart, (params) => {
        // 3 is a double-click; typing over a pivot cell is left alone (the next refresh rewrites it).
        if (params.eventType !== 3) return
        const unitId = params.workbook.getId()
        const pivot = this.pivotAt(unitId, params.worksheet.getSheetId(), params.row, params.column)
        if (!pivot) return
        const cell = this.grids.get(pivot.id)?.cells[params.row - pivot.anchor.row]?.[params.column - pivot.anchor.column]
        // Without a cached layout (a workbook just opened) the cell's role is unknown until it is computed.
        if (this.grids.has(pivot.id) && !cell?.ref) return
        params.cancel = true
        void this.drillAt(unitId, pivot.id, params.row, params.column)
      }),
    )
    for (const unitId of controller.store.unitIds()) this.primeSlicers(unitId)
  }

  dispose(): void {
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.timers.forEach((timer) => clearTimeout(timer))
    this.timers.clear()
  }

  dropUnit(unitId: string): void {
    this.slicerIndex.delete(unitId)
    // Ids are unique across workbooks, so stale entries for a closed one are harmless but pointless.
    this.grids.clear()
    this.problems.clear()
    this.notes.clear()
    this.stale.clear()
    this.rangeColumns.clear()
    this.slicerSignatures.clear()
  }

  // ---------------------------------------------------------------- lookups

  private get store() {
    return this.controller.store
  }

  list(unitId = this.controller.activeUnitId()): PivotDef[] {
    return unitId ? this.store.pivots(unitId) : []
  }

  get(pivotId: string, unitId = this.controller.activeUnitId()): PivotDef | null {
    return unitId ? this.store.pivot(unitId, pivotId) : null
  }

  problem(pivotId: string): string | null {
    return this.problems.get(pivotId) ?? null
  }

  notesOf(pivotId: string): string[] {
    return this.notes.get(pivotId) ?? []
  }

  isStale(pivotId: string): boolean {
    return this.stale.has(pivotId)
  }

  isBusy(pivotId: string): boolean {
    return this.busy.has(pivotId)
  }

  pivotAt(unitId: string, sheetId: string, row: number, column: number): PivotDef | null {
    for (const pivot of this.store.pivots(unitId)) {
      if (pivot.anchor.sheetId !== sheetId) continue
      const range = footprintOf(pivot) ?? { startRow: pivot.anchor.row, endRow: pivot.anchor.row, startColumn: pivot.anchor.column, endColumn: pivot.anchor.column }
      if (inside(range, row, column)) return pivot
    }
    return null
  }

  private workbook(unitId: string): Workbook | null {
    return this.controller.api.getWorkbook(unitId)?.getWorkbook() ?? null
  }

  /** What the source is called, for the builder's header. */
  sourceLabel(def: PivotDef, unitId = this.controller.activeUnitId()): string {
    if (!unitId) return ''
    if (def.source.kind === 'table') return this.store.table(unitId, def.source.tableId)?.name ?? '(deleted table)'
    if (def.source.deleted) return '#REF!'
    const source = this.effectiveRange(unitId, def.source)
    const sheet = this.workbook(unitId)?.getSheetBySheetId(source.sheetId)
    const { range } = source
    const table = source.table ? this.tables(unitId)?.find((candidate) => candidate.id === source.table) : null
    const where = `${sheet?.getName() ?? '(deleted sheet)'}!${a1(range.startRow, range.startColumn)}:${a1(range.endRow, range.endColumn)}`
    return table ? `${table.name} (${where})` : where
  }

  // ----------------------------------------------------------------- source

  /** Values of a range of cells, for a range table (see `DataController.importRange`). */
  readCells(unitId: string, source: { sheetId: string; range: CellRange }): { rows: CellScalar[][]; isDate: boolean[] } {
    return this.readRange(unitId, { kind: 'range', ...source })
  }

  /** Values of a range source, and which of its columns hold dates (by number format). */
  private readRange(unitId: string, given: Extract<PivotSource, { kind: 'range' }>): { rows: CellScalar[][]; isDate: boolean[] } {
    if (given.deleted) throw new PivotError("The PivotTable's source reference isn't valid: its rows or columns were deleted. Choose a new source.")
    const source = this.effectiveRange(unitId, given)
    const workbook = this.workbook(unitId)
    const sheet = workbook?.getSheetBySheetId(source.sheetId)
    if (!workbook || !sheet) throw new PivotError('The sheet this pivot reads from was deleted.')
    const styles = workbook.getStyles()
    const endRow = Math.min(source.range.endRow, sheet.getRowCount() - 1)
    const endColumn = Math.min(source.range.endColumn, sheet.getColumnCount() - 1)
    const rows: CellScalar[][] = []
    const isDate: boolean[] = []
    for (let r = source.range.startRow; r <= endRow; r++) {
      const line: CellScalar[] = []
      for (let c = source.range.startColumn; c <= endColumn; c++) {
        const cell = sheet.getCellRaw(r, c)
        const value = !cell || cell.v === undefined || cell.v === null ? null : cell.t === 3 ? Boolean(cell.v) : (cell.v as CellScalar)
        line.push(value)
        const at = c - source.range.startColumn
        // The first value under the header decides: a number shown with a date format is a date.
        if (r > source.range.startRow && isDate[at] === undefined && value !== null) {
          const pattern = typeof value === 'number' ? styles.getStyleByCell(cell)?.n?.pattern ?? '' : ''
          isDate[at] = /[yd]|mmm/i.test(pattern.replace(/"[^"]*"|\[[^\]]*\]/g, ''))
        }
      }
      rows.push(line)
    }
    return { rows, isDate: isDate.map(Boolean) }
  }

  /** Sheet tables of a workbook as pivots see them; null while the table layout does not know the workbook yet. */
  private tables(unitId: string): TableLayout[] | null {
    const layout = tableLayout()
    if (!layout.sheets[unitId]) return null
    return layout.tables.filter((table) => table.unitId === unitId)
  }

  /** A range source as it is now: a table-linked one reads the table's current range. */
  effectiveRange(unitId: string, source: Extract<PivotSource, { kind: 'range' }>): Extract<PivotSource, { kind: 'range' }> {
    if (!source.table) return source
    const table = this.tables(unitId)?.find((candidate) => candidate.id === source.table)
    const range = table && tableSourceRange(table)
    return range ? { ...source, sheetId: table.sheetId, range } : source
  }

  /** Sheet tables changed (grew, shrank, moved, deleted): table-linked sources follow, then redraw. */
  private onTables(): void {
    for (const unitId of this.store.unitIds()) {
      const tables = this.tables(unitId)
      if (!tables) continue
      for (const pivot of this.store.pivots(unitId)) {
        const source = followTable(pivot.source, tables)
        if (!source) continue
        this.rangeColumns.delete(pivot.id)
        this.run(() => this.controller.commands.syncExecuteCommand(SET_PIVOT_MUTATION, { unitId, id: pivot.id, pivot: { ...pivot, source }, follow: 'quiet' } satisfies SetPivotParams))
        this.sourceChanged(unitId, pivot.id)
      }
    }
  }

  /** The source of a pivot changed: redraw it after a pause, or mark it stale when "Refresh when data changes" is off. */
  private sourceChanged(unitId: string, pivotId: string): void {
    const pivot = this.store.pivot(unitId, pivotId)
    if (!pivot) return
    if (!refreshesOnChange(pivot)) {
      this.stale.add(pivotId)
      this.controller.bump()
      return
    }
    const pending = this.timers.get(pivotId)
    if (pending) clearTimeout(pending)
    this.timers.set(pivotId, setTimeout(() => {
      this.timers.delete(pivotId)
      if (this.controller.activeUnitId() === unitId) void this.refresh(pivotId)
    }, AUTO_REFRESH_DELAY_MS))
  }

  /** Calculated fields of a pivot, for the field list. */
  calculatedFields(def: PivotDef): CalculatedField[] {
    return def.calculatedFields ?? []
  }

  /** The fields a pivot can use. Synchronous, for the builder. */
  fields(def: PivotDef, unitId = this.controller.activeUnitId()): Column[] {
    if (!unitId) return []
    if (def.source.kind === 'table') {
      // The base table's columns (with calculated ones), then `Table[Column]` of every related table.
      try {
        return this.controller.model.pivotModel(unitId, def.source.tableId).columns()
      } catch {
        return []
      }
    }
    const cached = this.rangeColumns.get(def.id)
    if (cached) return cached
    try {
      const { rows, isDate } = this.readRange(unitId, def.source)
      const columns = rangeTable(rows, isDate).columns
      this.rangeColumns.set(def.id, columns)
      return columns
    } catch {
      return []
    }
  }

  /**
   * The field list grouped by table, for a pivot over a data table that has related
   * tables; null for a range source or a table without relationships.
   */
  fieldGroups(def: PivotDef, unitId = this.controller.activeUnitId()): FieldGroup[] | null {
    if (!unitId || def.source.kind !== 'table') return null
    try {
      const model = this.controller.model.pivotModel(unitId, def.source.tableId)
      return model.hasRelated ? model.groups() : null
    } catch {
      return null
    }
  }

  /** A value field as the layout shows it: a measure under its current name and format. */
  private displayDef(unitId: string, def: PivotDef): PivotDef {
    if (!def.values.some((value) => value.measure)) return def
    const measures = this.store.measures(unitId)
    return {
      ...def,
      values: def.values.map((value): ValueField => {
        const measure = value.measure ? measures.find((candidate) => candidate.id === value.measure) : null
        return measure ? { ...value, column: measure.name, format: value.format ?? measure.format } : value
      }),
    }
  }

  /**
   * The relation a pivot reads, loading a range source into a temporary table first.
   * For a data table, it joins the related tables whose fields the pivot (or `also`) uses.
   */
  private async source(unitId: string, def: PivotDef, also: readonly string[] = []): Promise<{ relation: Sql; columns: Column[]; totalRows: number; measures?: MeasureCompiler; dax?: DaxSource }> {
    const unit = await this.controller.attach(unitId)
    if (!unit) throw new PivotError('The workbook was closed.')
    const engine = await this.controller.db()
    if (def.source.kind === 'table') {
      await unit.ready
      const table = this.store.table(unitId, def.source.tableId)
      if (!table) throw new PivotError('The data table this pivot reads from was deleted.')
      if (unit.status.get(table.id)?.state !== 'ready') throw new PivotError(`The data of "${table.name}" is not available. Re-link its file in the Data panel.`)
      const model = this.controller.model.pivotModel(unitId, table.id)
      const allMeasures = this.store.measures(unitId)
      const compiled = new Map<ValueField, CompiledMeasure>()
      const measures: MeasureCompiler = (value) => {
        const known = compiled.get(value)
        if (known) return known
        const measure = allMeasures.find((candidate) => candidate.id === value.measure)
        if (!measure) throw new PivotError(`The measure "${value.column}" was deleted.`)
        try {
          const result = compileMeasure(measure, { measures: allMeasures, resolve: (home, ref) => model.resolve(home, ref) })
          compiled.set(value, result)
          return result
        } catch (error) {
          throw new PivotError(`Measure "${measure.name}": ${error instanceof Error ? error.message : String(error)}`)
        }
      }
      const used = new Set<string>([...def.rows, ...def.columns, ...def.filters].map((field) => field.column))
      const daxOf = (value: ValueField): Measure | null => {
        const measure = value.measure ? allMeasures.find((candidate) => candidate.id === value.measure) : null
        return measure?.language === 'dax' ? measure : null
      }
      for (const value of def.values) {
        if (value.measure) {
          // DAX measures read the model themselves; the older ones need their fields joined in.
          if (!daxOf(value)) measures(value).fields.forEach((field) => used.add(field))
        } else if (!value.calculated) used.add(value.column)
      }
      // Calculated fields read the fields their formulas name (other calculated fields are not columns).
      if (def.values.some((value) => value.calculated)) {
        for (const field of def.calculatedFields ?? []) {
          try {
            for (const name of refsOf(parseCalc(field.formula, (ref) => ref))) if (model.locate(name)) used.add(name)
          } catch {
            // The pivot query reports the formula's problem.
          }
        }
      }
      for (const filter of slicerFilters(this.slicers(unitId).map((slicer) => slicer.spec), def.id)) used.add(filter.column)
      also.forEach((field) => used.add(field))
      let joined: { relation: Sql; columns: Column[] }
      try {
        joined = model.relation(used)
      } catch (error) {
        if (error instanceof ModelError) throw new PivotError(error.message)
        throw error
      }
      // Related tables must have their rows here too.
      for (const field of used) {
        const located = model.locate(field)
        if (located && located.table.id !== table.id && unit.status.get(located.table.id)?.state !== 'ready') {
          throw new PivotError(`The data of "${located.table.name}" is not available. Re-link its file in the Data panel.`)
        }
      }
      let dax: DaxSource | undefined
      if (def.values.some((value) => daxOf(value))) {
        // Every table a DAX measure may read must have its rows here.
        for (const other of this.store.tables(unitId)) {
          if (unit.status.get(other.id)?.state !== 'ready') throw new PivotError(`The data of "${other.name}" is not available. Re-link its file in the Data panel.`)
        }
        dax = {
          compiler: new DaxCompiler(this.controller.model.daxModel(unitId)),
          daxMeasure: daxOf,
          locate: (field) => {
            const located = model.locate(field)
            return located ? { tableId: located.table.id, column: located.column.name } : null
          },
        }
      }
      return { relation: joined.relation, columns: joined.columns, totalRows: table.rowCount, measures, dax }
    }
    const { rows, isDate } = this.readRange(unitId, def.source)
    const table = rangeTable(rows, isDate)
    if (table.columns.length === 0) throw new PivotError('The source range is empty.')
    const name = `__pivot_${def.id}`
    const file = engine.fileName('csv')
    try {
      if (table.rowCount) await engine.registerText(file, table.csv)
      await engine.exec(createRangeTableSql(ident(name), table, file, true), unit.connection)
    } finally {
      await engine.dropFile(file)
    }
    this.rangeColumns.set(def.id, table.columns)
    return { relation: ident(name), columns: table.columns, totalRows: table.rowCount }
  }

  /** Runs the pivot's query and lays the result out. Writes nothing. */
  async compute(unitId: string, def: PivotDef): Promise<PivotGrid> {
    const { relation, columns, measures, dax } = await this.source(unitId, def)
    const unit = this.controller.runtime(unitId)
    if (!unit) throw new PivotError('The workbook was closed.')
    const engine = await this.controller.db()
    const extra = validFilters(slicerFilters(this.slicers(unitId).map((slicer) => slicer.spec), def.id), columns)
    const usable = { ...def, filters: validFilters(def.filters, columns) }
    let query: Sql
    let measureQueries: DaxMeasureQuery[] = []
    try {
      if (dax) {
        const built = daxPivotSql({ def: usable, columns, relation, extraFilters: extra, legacy: measures, ...dax })
        query = built.query
        measureQueries = built.measures
      } else {
        query = pivotSql(usable, columns, relation, extra, measures).query
      }
    } catch (error) {
      if (error instanceof DaxError) throw new PivotError(error.message)
      throw new PivotError(error instanceof Error ? error.message : String(error))
    }
    const result = await engine.query(query, unit.connection)
    if (measureQueries.length) {
      // DAX measures run one statement each (see model/dax/pivot.ts), then join the cells by key.
      const results = []
      for (const measure of measureQueries) results.push({ index: measure.index, rows: (await engine.query(measure.query, unit.connection)).rows })
      mergeMeasureRows(result.rows, def.rows.length + def.columns.length, results)
    }
    return layoutPivot(this.displayDef(unitId, def), result.rows)
  }

  // ---------------------------------------------------------------- writing

  private cellOf(cell: GridCell): ICellData {
    const style: Record<string, unknown> = {}
    if (cell.role === 'corner' || cell.role === 'columnHeader') Object.assign(style, HEADER_STYLE)
    else if (cell.role === 'total') Object.assign(style, TOTAL_STYLE)
    else if (cell.role === 'subtotal') Object.assign(style, SUBTOTAL_STYLE)
    if (cell.indent) style.pd = { l: 2 + cell.indent * 14 }
    if (cell.format && typeof cell.v === 'number') style.n = { pattern: cell.format }
    const out: ICellData = { v: cell.v, s: Object.keys(style).length ? style as ICellData['s'] : null }
    if (cell.v !== null) out.t = typeof cell.v === 'number' ? NUMBER : STRING
    return out
  }

  /**
   * Writes a pivot's cells and definition.
   * @param clear definitions whose footprints are cleared first (the pivot's previous states)
   * @throws PivotError when the output would overwrite cells that are not the pivot's own
   */
  private commit(unitId: string, def: PivotDef, grid: PivotGrid, clear: PivotDef[], options: { undoable: boolean; newSheet?: { id: string; name: string }; label?: string }): PivotDef {
    const { controller } = this
    const workbook = this.workbook(unitId)
    if (!workbook) throw new PivotError('The workbook was closed.')
    const sheetId = def.anchor.sheetId
    const sheet: Worksheet | null = options.newSheet ? null : workbook.getSheetBySheetId(sheetId) ?? null
    if (!options.newSheet && !sheet) throw new PivotError('The sheet this pivot is on was deleted.')

    const empty = def.rows.length + def.columns.length + def.values.length === 0
    const target: CellRange = {
      startRow: def.anchor.row,
      endRow: def.anchor.row + grid.rows - 1,
      startColumn: def.anchor.column,
      endColumn: def.anchor.column + grid.columns - 1,
    }
    if (def.source.kind === 'range' && def.source.sheetId === sheetId && intersects(def.source.range, target)) {
      throw new PivotError('The pivot would be written over its own source range. Move it to another place or sheet.')
    }
    const own = clear.map((previous) => (previous.anchor.sheetId === sheetId ? footprintOf(previous) : null)).filter((range): range is CellRange => range !== null)
    if (sheet) {
      for (let r = target.startRow; r <= target.endRow; r++) {
        for (let c = target.startColumn; c <= target.endColumn; c++) {
          if (own.some((range) => inside(range, r, c))) continue
          if (isFilled(sheet.getCellRaw(r, c))) {
            throw new PivotError(`The pivot needs ${a1(target.startRow, target.startColumn)}:${a1(target.endRow, target.endColumn)}, but ${a1(r, c)} already has content. Clear those cells or move the pivot; nothing was overwritten.`)
          }
        }
      }
      // Another pivot's cells are not this pivot's to take either, even where they are blank.
      for (const other of this.store.pivots(unitId)) {
        const range = other.id !== def.id && other.anchor.sheetId === sheetId ? footprintOf(other) : null
        if (range && intersects(range, target)) throw new PivotError(`The pivot would overlap "${other.name}". Move one of them.`)
      }
    }

    const next: PivotDef = {
      ...def,
      footprint: { rows: grid.rows, columns: grid.columns },
      chartArea: grid.chartArea,
    }
    const redo: IMutationInfo[] = []
    const undo: IMutationInfo[] = []

    if (options.newSheet) {
      const params = {
        unitId,
        index: workbook.getSheets().length,
        sheet: mergeWorksheetSnapshotWithDefault({
          id: options.newSheet.id,
          name: options.newSheet.name,
          rowCount: Math.max(1000, target.endRow + 50),
          columnCount: Math.max(26, target.endColumn + 5),
        }),
      }
      redo.push({ id: InsertSheetMutation.id, params })
      undo.unshift({ id: 'sheet.mutation.remove-sheet', params: InsertSheetUndoMutationFactory(controller.injector, params) })
    } else if (sheet) {
      if (target.endRow >= sheet.getRowCount()) {
        const params = { unitId, subUnitId: sheetId, rowCount: target.endRow + 50 }
        redo.push({ id: SetWorksheetRowCountMutation.id, params })
        undo.unshift({ id: SetWorksheetRowCountMutation.id, params: SetWorksheetRowCountUndoMutationFactory(controller.injector, params) })
      }
      if (target.endColumn >= sheet.getColumnCount()) {
        const params = { unitId, subUnitId: sheetId, columnCount: target.endColumn + 5 }
        redo.push({ id: SetWorksheetColumnCountMutation.id, params })
        undo.unshift({ id: SetWorksheetColumnCountMutation.id, params: SetWorksheetColumnCountUndoMutationFactory(controller.injector, params) })
      }
    }

    // Old cells first (possibly on another sheet when the pivot was moved), then the new block on top.
    const bySheet = new Map<string, IObjectMatrixPrimitiveType<Nullable<ICellData>>>()
    for (const previous of clear) {
      const range = footprintOf(previous)
      if (!range || !workbook.getSheetBySheetId(previous.anchor.sheetId)) continue
      const matrix = bySheet.get(previous.anchor.sheetId) ?? {}
      const blanks = generateNullCell([{ ...range }])
      for (const row in blanks) matrix[row] = { ...(matrix[row] ?? {}), ...blanks[row] }
      bySheet.set(previous.anchor.sheetId, matrix)
    }
    const matrix = bySheet.get(sheetId) ?? {}
    grid.cells.forEach((line, r) => {
      const row = matrix[def.anchor.row + r] ?? (matrix[def.anchor.row + r] = {})
      line.forEach((cell, c) => {
        row[def.anchor.column + c] = empty && r === 0 && c === 0
          ? { v: `${def.name}: choose fields in the panel`, t: STRING, s: PLACEHOLDER_STYLE as ICellData['s'] }
          : this.cellOf(cell)
      })
    })
    bySheet.set(sheetId, matrix)
    for (const [subUnitId, cellValue] of bySheet) {
      const params = { unitId, subUnitId, cellValue }
      redo.push({ id: SetRangeValuesMutation.id, params })
      // A sheet that is created by this very step has nothing to restore.
      if (!(options.newSheet && subUnitId === sheetId)) {
        undo.unshift({ id: SetRangeValuesMutation.id, params: SetRangeValuesUndoMutationFactory(controller.injector, params) })
      }
    }

    const before = this.store.pivot(unitId, def.id)
    redo.push({ id: SET_PIVOT_MUTATION, params: { unitId, id: def.id, pivot: next } satisfies SetPivotParams })
    undo.unshift({ id: SET_PIVOT_MUTATION, params: { unitId, id: def.id, pivot: before } satisfies SetPivotParams })

    for (const chart of this.chartUpdates(unitId, next)) {
      redo.push(chart.redo)
      undo.unshift(chart.undo)
    }

    this.run(() => controller.execute(unitId, redo, undo, options.undoable, options.label))
    this.grids.set(def.id, grid)
    this.notes.set(def.id, grid.messages)
    this.problems.delete(def.id)
    this.stale.delete(def.id)
    return next
  }

  /** Executes our own mutations with the flag that lets listeners tell them from undo/redo. */
  private run(action: () => void): void {
    this.applying = true
    this.quietUntil = Date.now() + 300
    try {
      action()
    } finally {
      this.applying = false
    }
  }

  private enqueue<T>(pivotId: string, work: () => Promise<T>): Promise<T> {
    const result = this.queue.then(async () => {
      this.busy.add(pivotId)
      this.controller.bump()
      try {
        return await work()
      } finally {
        this.busy.delete(pivotId)
        this.controller.bump()
      }
    })
    this.queue = result.catch(() => {})
    return result
  }

  private fail(pivotId: string, error: unknown, announce: boolean): void {
    const message = error instanceof PivotError ? error.message : cleanDbMessage(error)
    this.problems.set(pivotId, message)
    if (announce) this.controller.notify(message, 'error')
    this.controller.bump()
  }

  // --------------------------------------------------------------- commands

  /** The current selection as a pivot source: a single cell grows to the block of data around it. */
  selectionSource(): PivotSource | null {
    const fWorkbook = this.controller.api.getActiveWorkbook()
    const active = fWorkbook?.getActiveRange()
    if (!fWorkbook || !active) return null
    let range = active.getRange()
    if (range.startRow === range.endRow && range.startColumn === range.endColumn) range = active.getDataRegion().getRange()
    if (range.endRow - range.startRow < 1) return null
    return { kind: 'range', sheetId: active.getSheetId(), range: { startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn } }
  }

  /**
   * Creates an empty pivot and opens its builder. Without a target it goes on a new sheet.
   * One undo step (the sheet, the cell and the definition).
   */
  async create(source: PivotSource, target?: { sheetId: string; row: number; column: number }, initial: Partial<Pick<PivotDef, 'rows' | 'columns' | 'values' | 'filters' | 'options' | 'name'>> = {}): Promise<string | null> {
    const unitId = this.controller.activeUnitId()
    if (!unitId) return null
    const id = newId('pivot')
    const taken = new Set(this.store.pivots(unitId).map((pivot) => pivot.name.toLowerCase()))
    let name = initial.name ?? ''
    for (let n = 1; !name || taken.has(name.toLowerCase()); n++) name = `PivotTable${n}`
    const newSheet = target ? undefined : { id: newId('sheet'), name: this.controller.freeSheetName(unitId, 'Pivot') }
    // A range that is exactly a sheet table follows the table from now on.
    const table = tableForRange(source, this.tables(unitId) ?? [])
    if (table && source.kind === 'range') source = { ...source, sheetId: table.sheetId, range: tableSourceRange(table) ?? source.range, table: table.id }
    const def: PivotDef = {
      id,
      name,
      source,
      rows: initial.rows ?? [],
      columns: initial.columns ?? [],
      values: initial.values ?? [],
      filters: initial.filters ?? [],
      options: { ...DEFAULT_OPTIONS, ...initial.options },
      anchor: target ?? { sheetId: newSheet!.id, row: 0, column: 0 },
      footprint: null,
      chartArea: null,
      chartIds: [],
    }
    return this.enqueue(id, async () => {
      try {
        const grid = await this.compute(unitId, def)
        this.commit(unitId, def, grid, [], { undoable: true, newSheet })
      } catch (error) {
        this.fail(id, error, true)
        return null
      }
      if (newSheet) this.controller.commands.syncExecuteCommand(SetWorksheetActiveOperation.id, { unitId, subUnitId: newSheet.id })
      this.controller.openPanel({ kind: 'pivot', pivotId: id })
      return id
    })
  }

  /**
   * Changes a pivot and redraws it. One undo step. When the new definition cannot be
   * drawn (a conflict, missing data) the definition is still saved and the reason shown.
   */
  update(pivotId: string, change: Partial<PivotDef> | ((def: PivotDef) => PivotDef), label?: string): Promise<boolean> {
    const unitId = this.controller.activeUnitId()
    if (!unitId) return Promise.resolve(false)
    return this.enqueue(pivotId, async () => {
      const current = this.store.pivot(unitId, pivotId)
      if (!current) return false
      const next = typeof change === 'function' ? change(current) : { ...current, ...change }
      if (JSON.stringify(next) === JSON.stringify(current)) return false
      try {
        const grid = await this.compute(unitId, next)
        this.commit(unitId, next, grid, [current], { undoable: true, label })
        return true
      } catch (error) {
        // Keep the user's change (and the cells as they were) so the builder can show what is wrong.
        const kept: PivotDef = { ...next, footprint: current.footprint, anchor: current.anchor, chartArea: current.chartArea }
        this.run(() => this.controller.execute(
          unitId,
          [{ id: SET_PIVOT_MUTATION, params: { unitId, id: pivotId, pivot: kept } }],
          [{ id: SET_PIVOT_MUTATION, params: { unitId, id: pivotId, pivot: current } }],
          true,
          label,
        ))
        this.fail(pivotId, error, true)
        return false
      }
    })
  }

  // ------------------------------------------------- calculated fields and items

  /**
   * Adds a calculated field, or changes the one named `previous` (renaming it renames the
   * value fields that show it). New fields are added to Values, as in Excel. One undo step.
   */
  setCalculatedField(pivotId: string, field: CalculatedField, previous?: string): Promise<boolean> {
    const formula = field.formula.trim().replace(/^=?/, '=')
    const name = field.name.trim()
    return this.update(pivotId, (current) => {
      const list = current.calculatedFields ?? []
      const at = previous === undefined ? -1 : list.findIndex((entry) => entry.name === previous)
      const calculatedFields = at >= 0 ? list.map((entry, i) => (i === at ? { name, formula } : entry)) : [...list, { name, formula }]
      let values = current.values.map((value) => (value.calculated && at >= 0 && value.column === previous ? { ...value, column: name } : value))
      if (at < 0) values = [...values, { column: name, aggregate: 'sum', showAs: 'none', calculated: true }]
      return { ...current, calculatedFields, values }
    }, previous === undefined ? `Add calculated field ${name}` : `Change calculated field ${name}`)
  }

  /** Deletes a calculated field and the value fields that show it. One undo step. */
  removeCalculatedField(pivotId: string, name: string): Promise<boolean> {
    return this.update(pivotId, (current) => {
      let next: PivotDef = { ...current, calculatedFields: (current.calculatedFields ?? []).filter((entry) => entry.name !== name) }
      for (let i = next.values.length - 1; i >= 0; i--) if (next.values[i].calculated && next.values[i].column === name) next = withoutValueAt(next, i)
      if (!next.calculatedFields?.length) delete next.calculatedFields
      return next
    }, `Delete calculated field ${name}`)
  }

  /** Adds a calculated item, or changes the one named `previous` in the same field. One undo step. */
  setCalculatedItem(pivotId: string, item: CalculatedItem, previous?: string): Promise<boolean> {
    const next: CalculatedItem = { field: item.field, name: item.name.trim(), formula: item.formula.trim().replace(/^=?/, '=') }
    return this.update(pivotId, (current) => {
      const list = current.calculatedItems ?? []
      const at = previous === undefined ? -1 : list.findIndex((entry) => entry.field === item.field && entry.name === previous)
      return { ...current, calculatedItems: at >= 0 ? list.map((entry, i) => (i === at ? next : entry)) : [...list, next] }
    }, previous === undefined ? `Add calculated item ${next.name}` : `Change calculated item ${next.name}`)
  }

  removeCalculatedItem(pivotId: string, field: string, name: string): Promise<boolean> {
    return this.update(pivotId, (current) => {
      const calculatedItems = (current.calculatedItems ?? []).filter((entry) => !(entry.field === field && entry.name === name))
      const next: PivotDef = { ...current, calculatedItems }
      if (!calculatedItems.length) delete next.calculatedItems
      return next
    }, `Delete calculated item ${name}`)
  }

  /** Excel's "Refresh when data changes" for one pivot. One undo step. */
  setRefreshOnChange(pivotId: string, on: boolean): Promise<boolean> {
    return this.update(pivotId, (current) => {
      const next = { ...current }
      if (on) delete next.refreshOnChange
      else next.refreshOnChange = false
      return next
    }, on ? 'Refresh pivot when data changes' : 'Stop refreshing pivot when data changes')
  }

  /** The Calculated Field / Calculated Item dialog, when open. */
  private dialog: PivotDialog | null = null

  dialogState(): PivotDialog | null {
    return this.dialog
  }

  /**
   * Opens a calculated field or item dialog for the pivot the user is on (PivotTable
   * Analyze › Fields, Items & Sets), with its builder beside it.
   */
  openDialog(dialog: Omit<PivotDialog, 'pivotId'> & { pivotId?: string }): boolean {
    const pivotId = dialog.pivotId ?? this.currentPivotId()
    if (!pivotId) {
      this.controller.notify('Select a cell in a PivotTable first.', 'info')
      return false
    }
    this.dialog = { ...dialog, pivotId }
    const panel = this.controller.getPanel()
    if (!(panel?.kind === 'pivot' && panel.pivotId === pivotId)) this.controller.openPanel({ kind: 'pivot', pivotId })
    this.controller.bump()
    return true
  }

  closeDialog(): void {
    if (!this.dialog) return
    this.dialog = null
    this.controller.bump()
  }

  /** The pivot the user is working on: the open builder's, else the one at the selected cell. */
  currentPivotId(): string | null {
    const panel = this.controller.getPanel()
    if (panel?.kind === 'pivot' && this.get(panel.pivotId)) return panel.pivotId
    const fWorkbook = this.controller.api.getActiveWorkbook()
    const range = fWorkbook?.getActiveRange()?.getRange()
    if (!fWorkbook || !range) return null
    return this.pivotAt(fWorkbook.getId(), fWorkbook.getActiveSheet().getSheetId(), range.startRow, range.startColumn)?.id ?? null
  }

  /** Removes a pivot and clears its cells. One undo step. */
  remove(pivotId: string): Promise<boolean> {
    const unitId = this.controller.activeUnitId()
    if (!unitId) return Promise.resolve(false)
    return this.enqueue(pivotId, async () => {
      const current = this.store.pivot(unitId, pivotId)
      if (!current) return false
      const redo: IMutationInfo[] = []
      const undo: IMutationInfo[] = []
      const range = footprintOf(current)
      if (range && this.workbook(unitId)?.getSheetBySheetId(current.anchor.sheetId)) {
        const params = { unitId, subUnitId: current.anchor.sheetId, cellValue: generateNullCell([{ ...range }]) }
        redo.push({ id: SetRangeValuesMutation.id, params })
        undo.unshift({ id: SetRangeValuesMutation.id, params: SetRangeValuesUndoMutationFactory(this.controller.injector, params) })
      }
      redo.push({ id: SET_PIVOT_MUTATION, params: { unitId, id: pivotId, pivot: null } })
      undo.unshift({ id: SET_PIVOT_MUTATION, params: { unitId, id: pivotId, pivot: current } })
      this.run(() => this.controller.execute(unitId, redo, undo, true))
      this.grids.delete(pivotId)
      const panel = this.controller.getPanel()
      if (panel?.kind === 'pivot' && panel.pivotId === pivotId) this.controller.openPanel({ kind: 'tables' })
      return true
    })
  }

  /** Recomputes a pivot from its source and rewrites its cells, without an undo step. */
  refresh(pivotId: string, options: { announce?: boolean; also?: PivotDef | null } = {}): Promise<boolean> {
    const unitId = this.controller.activeUnitId()
    if (!unitId) return Promise.resolve(false)
    return this.enqueue(pivotId, async () => {
      const current = this.store.pivot(unitId, pivotId)
      if (!current) return false
      try {
        const grid = await this.compute(unitId, current)
        this.commit(unitId, current, grid, options.also ? [current, options.also] : [current], { undoable: false })
        return true
      } catch (error) {
        this.fail(pivotId, error, options.announce ?? false)
        return false
      }
    })
  }

  async refreshAll(): Promise<void> {
    await Promise.all(this.list().map((pivot) => this.refresh(pivot.id, { announce: true })))
  }

  // -------------------------------------------------------------- following

  /**
   * A data table got new rows. Pivots that read it (directly or through a relationship)
   * redraw by themselves after a pause, unless their "Refresh on change" is off: those
   * are marked stale for the user to refresh.
   */
  onTableData(unitId: string, tableId: string): void {
    for (const id of this.controller.model.followTable(unitId, tableId)) this.stale.add(id)
    this.controller.bump()
  }

  /** A pivot definition changed. Our own commands already wrote the cells; undo and redo are followed here. */
  onStore(event: Extract<StoreEvent, { type: 'pivot' }>): void {
    if (this.applying) return
    const { unitId, id, before, after } = event
    if (event.follow && after) {
      // Rows or columns moved the cells already; only a split output or deleted source rows need drawing again.
      if (JSON.stringify(before?.source) !== JSON.stringify(after.source)) this.rangeColumns.delete(id)
      if (event.follow === 'refresh') this.sourceChanged(unitId, id)
      else this.controller.bump()
      return
    }
    if (!after) {
      this.grids.delete(id)
      if (before) this.clearSilently(unitId, before)
      const panel = this.controller.getPanel()
      if (panel?.kind === 'pivot' && panel.pivotId === id) this.controller.openPanel({ kind: 'tables' })
      return
    }
    // The undo step restored the cells of that time; the data may have moved on since, so redraw.
    void this.refresh(id, { also: before })
  }

  private clearSilently(unitId: string, def: PivotDef): void {
    const range = footprintOf(def)
    if (!range || !this.workbook(unitId)?.getSheetBySheetId(def.anchor.sheetId)) return
    this.run(() => this.controller.commands.syncExecuteCommand(SetRangeValuesMutation.id, { unitId, subUnitId: def.anchor.sheetId, cellValue: generateNullCell([{ ...range }]) }))
  }

  private onMutation(command: ICommandInfo): void {
    if (this.applying) return
    const params = command.params as { unitId?: string; subUnitId?: string; cellValue?: Record<string, Record<string, unknown>> } | undefined
    const unitId = params?.unitId
    if (!unitId) return
    if (command.id === SetDrawingApplyMutation.id) {
      this.onDrawings(unitId)
      return
    }
    if (command.id !== SetRangeValuesMutation.id || !params.subUnitId) return
    const bounds = matrixBounds(params.cellValue)
    if (!bounds) return
    for (const pivot of this.store.pivots(unitId)) {
      if (pivot.source.kind !== 'range' || pivot.source.deleted) continue
      const source = this.effectiveRange(unitId, pivot.source)
      if (source.sheetId !== params.subUnitId || !intersects(source.range, bounds)) continue
      this.rangeColumns.delete(pivot.id)
      // Typing down a column fires one mutation per cell; one refresh after a pause covers them all.
      this.sourceChanged(unitId, pivot.id)
    }
  }

  // ---------------------------------------------------------------- drilling

  /** Opens the viewer on the source rows behind a value cell. */
  async drillAt(unitId: string, pivotId: string, row: number, column: number): Promise<boolean> {
    const def = this.store.pivot(unitId, pivotId)
    if (!def) return false
    try {
      let grid = this.grids.get(pivotId)
      if (!grid) {
        grid = await this.compute(unitId, def)
        this.grids.set(pivotId, grid)
      }
      const ref = grid.cells[row - def.anchor.row]?.[column - def.anchor.column]?.ref
      if (!ref) return false
      await this.drill(unitId, def, ref)
      return true
    } catch (error) {
      this.fail(pivotId, error, true)
      return false
    }
  }

  private async drill(unitId: string, def: PivotDef, ref: CellRef): Promise<void> {
    const { relation, columns, totalRows } = await this.source(unitId, def)
    const filters: Filter[] = validFilters([
      ...def.filters,
      ...slicerFilters(this.slicers(unitId).map((slicer) => slicer.spec), def.id),
      ...drillFilters(def, ref),
    ], columns)
    const where = [...ref.rowPath, ...ref.columnPath].map((key) => (key === null ? '(blank)' : String(key))).join(' / ')
    const viewable = await this.controller.viewable(unitId, relation)
    this.controller.openViewer({
      unitId,
      title: `${def.name}: ${where || 'all rows'}`,
      relation: viewable.relation,
      release: viewable.release,
      columns,
      baseFilters: filters,
      totalRows,
      note: `Rows of ${this.sourceLabel(def, unitId)} behind the selected value.`,
    })
  }

  /** Distinct values of one source column with row counts, for a filter's pick list. */
  async fieldItems(pivotId: string, column: string): Promise<{ values: Array<{ value: CellScalar; count: number }>; complete: boolean }> {
    const unitId = this.controller.activeUnitId()
    const def = unitId ? this.store.pivot(unitId, pivotId) : null
    if (!unitId || !def) return { values: [], complete: true }
    const { relation, columns } = await this.source(unitId, def, [column])
    const unit = this.controller.runtime(unitId)
    if (!unit) return { values: [], complete: true }
    const engine = await this.controller.db()
    const result = await engine.query(distinctSql(relation, columns, column, PICK_LIST_LIMIT), unit.connection)
    return {
      values: result.rows.slice(0, PICK_LIST_LIMIT).map((row) => ({ value: row[0], count: Number(row[1]) })),
      complete: result.rows.length <= PICK_LIST_LIMIT,
    }
  }

  // ----------------------------------------------------------------- slicers

  private primeSlicers(unitId: string): void {
    const slicers = this.slicers(unitId).map((slicer) => slicer.spec)
    for (const pivot of this.store.pivots(unitId)) this.slicerSignatures.set(pivot.id, JSON.stringify(slicerFilters(slicers, pivot.id)))
  }

  /** Every slicer in a workbook, on any sheet. */
  slicers(unitId = this.controller.activeUnitId()): SlicerRef[] {
    if (!unitId || !this.drawings) return []
    const cached = this.slicerIndex.get(unitId)
    if (cached) return cached
    const refs: SlicerRef[] = []
    for (const sheet of this.workbook(unitId)?.getSheets() ?? []) {
      const sheetId = sheet.getSheetId()
      const drawings = this.drawings.getDrawingData(unitId, sheetId) ?? {}
      for (const drawing of Object.values(drawings)) {
        const dom = drawing as ISheetFloatDom
        if (dom.componentKey !== SLICER_COMPONENT_KEY) continue
        const spec = migrateSlicer((dom.data as { slicer?: unknown } | undefined)?.slicer)
        if (spec) refs.push({ id: dom.drawingId, unitId, sheetId, spec: { ...spec, id: dom.drawingId } })
      }
    }
    this.slicerIndex.set(unitId, refs)
    return refs
  }

  slicer(slicerId: string, unitId = this.controller.activeUnitId()): SlicerRef | null {
    return this.slicers(unitId).find((slicer) => slicer.id === slicerId) ?? null
  }

  /** Drawings changed: find the pivots whose slicer filters are different now and redraw them. */
  private onDrawings(unitId: string): void {
    this.slicerIndex.delete(unitId)
    const slicers = this.slicers(unitId).map((slicer) => slicer.spec)
    for (const pivot of this.store.pivots(unitId)) {
      const signature = JSON.stringify(slicerFilters(slicers, pivot.id))
      const previous = this.slicerSignatures.get(pivot.id) ?? '[]'
      this.slicerSignatures.set(pivot.id, signature)
      if (signature !== previous && this.controller.activeUnitId() === unitId) void this.refresh(pivot.id, { announce: true })
    }
    this.controller.bump()
  }

  /** Adds a slicer for one field of a pivot, floating beside it. */
  addSlicer(pivotId: string, column: string, kind: 'list' | 'timeline' = 'list'): string | null {
    const unitId = this.controller.activeUnitId()
    const def = unitId ? this.store.pivot(unitId, pivotId) : null
    const fSheet = def && this.controller.api.getWorkbook(unitId!)?.getSheetBySheetId(def.anchor.sheetId)
    if (!def || !fSheet) return null
    const field = this.fields(def).find((candidate) => candidate.name === column)
    if (!field) return null
    if (kind === 'timeline' && field.kind !== 'date' && field.kind !== 'datetime') {
      this.controller.notify(`"${column}" is not a date field, so it cannot have a timeline.`, 'warning')
      return null
    }
    const id = newId('slicer')
    const spec: SlicerSpec = kind === 'timeline'
      ? { id, pivotIds: [pivotId], column, kind, selected: null, unit: 'month', from: null, to: null }
      : { id, pivotIds: [pivotId], column, kind, selected: null, group: field.kind === 'date' || field.kind === 'datetime' ? { kind: 'date', by: 'month' } : undefined }
    const size = kind === 'timeline' ? { width: 460, height: 120 } : { width: 190, height: 240 }
    const skeleton = fSheet.getSkeleton()
    const range = footprintOf(def)
    const column0 = Math.min((range?.endColumn ?? def.anchor.column) + 2, fSheet.getSheet().getColumnCount() - 1)
    const count = this.slicers(unitId!).filter((slicer) => slicer.sheetId === def.anchor.sheetId).length
    const x = (skeleton && column0 > 0 ? skeleton.columnWidthAccumulation[column0 - 1] : 300) + (skeleton?.rowHeaderWidth ?? 46) + 8 + count * 24
    const y = (skeleton && def.anchor.row > 0 ? skeleton.rowHeightAccumulation[def.anchor.row - 1] : 0) + (skeleton?.columnHeaderHeight ?? 20) + 8 + count * 24
    const added = fSheet.addFloatDomToPosition({
      componentKey: SLICER_COMPONENT_KEY,
      initPosition: { startX: x, endX: x + size.width, startY: y, endY: y + size.height },
      data: { slicer: spec } as unknown as ISheetFloatDom['data'],
      allowTransform: true,
    }, id)
    return added ? id : null
  }

  /** Changes a slicer (its selection, its pivots). One undo step; bound pivots follow. */
  updateSlicer(slicerId: string, change: Partial<SlicerSpec>): boolean {
    const ref = this.slicer(slicerId)
    if (!ref) return false
    const drawing = this.drawings.getDrawingByParam({ unitId: ref.unitId, subUnitId: ref.sheetId, drawingId: ref.id }) as ISheetFloatDom | undefined
    if (!drawing) return false
    const next = { ...ref.spec, ...change, id: ref.id }
    if (JSON.stringify(next) === JSON.stringify(ref.spec)) return false
    return this.controller.commands.syncExecuteCommand(SetSheetDrawingCommand.id, {
      unitId: ref.unitId,
      drawings: [{ ...drawing, data: { slicer: next } }],
    })
  }

  removeSlicer(slicerId: string): boolean {
    const ref = this.slicer(slicerId)
    if (!ref) return false
    return this.controller.commands.syncExecuteCommand(RemoveSheetDrawingCommand.id, {
      unitId: ref.unitId,
      drawings: [{ unitId: ref.unitId, subUnitId: ref.sheetId, drawingId: ref.id, drawingType: DRAWING_TYPE_DOM }],
    })
  }

  /**
   * What a slicer offers to pick: a list slicer's items with row counts, or a
   * timeline's periods from the earliest to the latest date in the source.
   */
  async slicerItems(slicerId: string): Promise<{ items: SlicerItem[]; complete: boolean; problem?: string }> {
    const ref = this.slicer(slicerId)
    const def = ref && ref.spec.pivotIds.map((id) => this.store.pivot(ref.unitId, id)).find((pivot) => !!pivot)
    if (!ref || !def) return { items: [], complete: true, problem: 'This slicer is not connected to a pivot table.' }
    try {
      const { relation, columns } = await this.source(ref.unitId, def, [ref.spec.column])
      const column = columns.find((candidate) => candidate.name === ref.spec.column)
      if (!column) return { items: [], complete: true, problem: `The field "${ref.spec.column}" is not in the source any more.` }
      const unit = this.controller.runtime(ref.unitId)
      const engine = await this.controller.db()
      if (!unit) return { items: [], complete: true }
      if (ref.spec.kind === 'timeline') {
        const col = ident(column.name)
        const result = await engine.query(sql`SELECT CAST(epoch_ms(CAST(min(${col}) AS TIMESTAMP)) AS DOUBLE), CAST(epoch_ms(CAST(max(${col}) AS TIMESTAMP)) AS DOUBLE) FROM ${relation}`, unit.connection)
        const [min, max] = result.rows[0] ?? []
        if (typeof min !== 'number' || typeof max !== 'number') return { items: [], complete: true }
        const unitOfTime: TimelineUnit = ref.spec.unit ?? 'month'
        return { items: periodsBetween(isoDate(min), isoDate(max), unitOfTime).map((key) => ({ key, label: key, count: 0 })), complete: true }
      }
      const limit = 1000
      const result = await engine.query(itemsSql(column, ref.spec.group, relation, limit + 1), unit.connection)
      return {
        items: result.rows.slice(0, limit).map((row) => ({ key: row[0], label: keyLabel(row[0], ref.spec.group), count: Number(row[1]) })),
        complete: result.rows.length <= limit,
      }
    } catch (error) {
      return { items: [], complete: true, problem: error instanceof PivotError ? error.message : cleanDbMessage(error) }
    }
  }

  // ------------------------------------------------------------------ charts

  private chartDrawing(unitId: string, chartId: string): ISheetFloatDom | null {
    for (const sheet of this.workbook(unitId)?.getSheets() ?? []) {
      const drawing = this.drawings.getDrawingByParam({ unitId, subUnitId: sheet.getSheetId(), drawingId: chartId }) as ISheetFloatDom | undefined
      if (drawing?.componentKey === CHART_COMPONENT_KEY) return drawing
    }
    return null
  }

  private chartIdsOn(unitId: string, sheetId: string): string[] {
    const drawings = this.drawings.getDrawingData(unitId, sheetId) ?? {}
    return Object.values(drawings).filter((drawing) => (drawing as ISheetFloatDom).componentKey === CHART_COMPONENT_KEY).map((drawing) => drawing.drawingId)
  }

  /** The range a pivot's charts should plot. */
  private chartRange(def: PivotDef): CellRange | null {
    if (!def.chartArea) return null
    return {
      startRow: def.anchor.row + def.chartArea.startRow,
      endRow: def.anchor.row + def.chartArea.endRow,
      startColumn: def.anchor.column + def.chartArea.startColumn,
      endColumn: def.anchor.column + def.chartArea.endColumn,
    }
  }

  /** Mutations that point a pivot's charts at its (new) output range. */
  private chartUpdates(unitId: string, def: PivotDef): Array<{ redo: IMutationInfo; undo: IMutationInfo }> {
    const range = this.chartRange(def)
    if (!range || !def.chartIds?.length) return []
    const out: Array<{ redo: IMutationInfo; undo: IMutationInfo }> = []
    for (const chartId of def.chartIds) {
      const drawing = this.chartDrawing(unitId, chartId)
      const spec = (drawing?.data as { spec?: { source?: { sheetId: string; range: CellRange } } } | undefined)?.spec
      if (!drawing || !spec?.source) continue
      if (spec.source.sheetId === def.anchor.sheetId && JSON.stringify(spec.source.range) === JSON.stringify(range)) continue
      const next = { ...drawing, data: { spec: { ...spec, source: { sheetId: def.anchor.sheetId, range } } } as unknown as ISheetFloatDom['data'] }
      const op = this.drawings.getBatchUpdateOp([next])
      if (!op.redo) continue
      const base = { unitId: op.unitId, subUnitId: op.subUnitId, objects: op.objects, type: DrawingApplyType.UPDATE }
      out.push({
        redo: { id: SetDrawingApplyMutation.id, params: { ...base, op: op.redo } },
        undo: { id: SetDrawingApplyMutation.id, params: { ...base, op: op.undo } },
      })
    }
    return out
  }

  /**
   * Inserts a chart of the pivot's output through the charts feature's own insert
   * command, then remembers it so its source range follows the pivot's size.
   */
  async insertChart(pivotId: string): Promise<string | null> {
    const { controller } = this
    const unitId = controller.activeUnitId()
    const def = unitId ? this.store.pivot(unitId, pivotId) : null
    const range = def && this.chartRange(def)
    const fWorkbook = unitId ? controller.api.getWorkbook(unitId) : null
    const fSheet = def && fWorkbook?.getSheetBySheetId(def.anchor.sheetId)
    if (!unitId || !def || !range || !fWorkbook || !fSheet) {
      controller.notify('Add a value field to the pivot before charting it.', 'warning')
      return null
    }
    const before = new Set(this.chartIdsOn(unitId, def.anchor.sheetId))
    fWorkbook.setActiveSheet(fSheet)
    this.quietUntil = Date.now() + 1500
    fSheet.setActiveRange(fSheet.getRange(range.startRow, range.startColumn, range.endRow - range.startRow + 1, range.endColumn - range.startColumn + 1))
    // Alt text for the accessibility checker (src/charts/alt-text.ts).
    const values = def.values.map((v) => v.label || `${v.aggregate} of ${v.column}`).join(', ')
    const rows = [...def.rows, ...def.columns].map((f) => f.column).join(' and ')
    const altText = `PivotChart of the pivot table ${def.name}${values ? `: ${values}` : ''}${rows ? ` by ${rows}` : ''}. It follows the pivot table.`
    // The charts feature loads on first use and inserts asynchronously; wait for its drawing to appear.
    let chartId: string | null = null
    await withChartAltText(altText, async () => {
      await controller.commands.executeCommand('sheet-chart.ribbon.recommended')
      for (let i = 0; i < 100 && !chartId; i++) {
        chartId = this.chartIdsOn(unitId, def.anchor.sheetId).find((id) => !before.has(id)) ?? null
        if (!chartId) await new Promise((resolve) => setTimeout(resolve, 100))
      }
    })
    const current = this.store.pivot(unitId, pivotId)
    if (!chartId || !current) return null
    const pivot = { ...current, chartIds: [...(current.chartIds ?? []), chartId] }
    this.run(() => controller.commands.syncExecuteCommand(SET_PIVOT_MUTATION, { unitId, id: pivotId, pivot } satisfies SetPivotParams))
    controller.bump()
    return chartId
  }
}
