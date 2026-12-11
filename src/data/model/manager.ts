/**
 * The data model against the workbook: relationships, measures, calculated columns
 * and diagram positions, each changed through its own mutation (one undo step per
 * user change, collaboration-keyed by id), plus what follows from a change: views
 * rebuilt for calculated columns, dependent pivots redrawn, range tables re-read
 * when their cells change. Hangs off the data controller, like the pivot manager.
 */
import type { ICommandInfo, IDisposable, IMutationInfo } from '@univerjs/presets'
import { SetRangeValuesMutation } from '@univerjs/sheets'
import { createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { columnTypeName, compileExpression, tokenize } from '../../query/expr'
import type { DataController } from '../controller'
import { cleanDbMessage } from '../controller'
import { ident, join, sql } from '../db/sql'
import { type Column, type DataTable, newId } from '../model'
import {
  type ModelPart, SET_CALCULATED_COLUMN_MUTATION, SET_DIAGRAM_POSITION_MUTATION, SET_MEASURE_MUTATION, SET_RELATIONSHIP_MUTATION,
  type SetModelParams, type StoreEvent,
} from '../store'
import { dependentPivots, RefreshScheduler } from './auto-refresh'
import { PivotModel, type SourceTable } from './joins'
import { measureProblem } from './measures'
import { checkRelationship, pickSuggestions, type Suggestion, suggestionCandidates, uniquenessWarning } from './relationships'
import {
  type CalculatedColumn, type DiagramPosition, type Measure, modelNameProblem, type ModelTable, qualifiedName, type Relationship,
  splitQualified,
} from './types'

const MUTATION_OF: Record<ModelPart, string> = {
  relationship: SET_RELATIONSHIP_MUTATION,
  measure: SET_MEASURE_MUTATION,
  calculatedColumn: SET_CALCULATED_COLUMN_MUTATION,
  diagram: SET_DIAGRAM_POSITION_MUTATION,
}

export interface ModelResult {
  ok: boolean
  errors: string[]
  warnings: string[]
  id?: string
}

/** Read-only description of the model, for scripts and the AI assistant. */
export interface ModelDescription {
  tables: Array<{ name: string; rows: number; columns: Array<{ name: string; type: string; calculated?: string }> }>
  relationships: Array<{ from: string; to: string; cardinality: string; active: boolean; crossFilter: string }>
  measures: Array<{ table: string; name: string; expression: string; format: string | null }>
}

/** A range table is re-read this long after its cells stop changing. */
const RANGE_FOLLOW_MS = 400

export class ModelManager {
  private readonly disposables: IDisposable[] = []
  readonly scheduler: RefreshScheduler
  private readonly rangeTimers = new Map<string, ReturnType<typeof setTimeout>>()
  private readonly uniqueCache = new Map<string, number>()
  private dialogRoot: Root | null = null
  private dialogHost: HTMLElement | null = null
  private dialogOpen = false
  private dialogTab: 'diagram' | 'list' | 'measures' = 'diagram'

  constructor(private readonly controller: DataController) {
    this.scheduler = new RefreshScheduler((pivotId) => {
      if (!controller.disposed && controller.pivots.get(pivotId)) void controller.pivots.refresh(pivotId)
    })
    // The controller is still being constructed; listeners wait for it.
    queueMicrotask(() => {
      if (controller.disposed) return
      this.disposables.push(controller.onCommand((command) => this.onMutation(command)))
    })
  }

  dispose(): void {
    this.scheduler.dispose()
    this.rangeTimers.forEach((timer) => clearTimeout(timer))
    this.rangeTimers.clear()
    this.disposables.forEach((d) => d.dispose())
    this.disposables.length = 0
    this.closeDialog()
    this.dialogRoot?.unmount()
    this.dialogHost?.remove()
    this.dialogRoot = null
  }

  private get store() {
    return this.controller.store
  }

  private unitId(): string | null {
    return this.controller.activeUnitId()
  }

  // ------------------------------------------------------------------ reads

  relationships(unitId = this.unitId()): Relationship[] {
    return unitId ? this.store.relationships(unitId) : []
  }

  measures(unitId = this.unitId()): Measure[] {
    return unitId ? this.store.measures(unitId) : []
  }

  calculatedColumns(tableId?: string, unitId = this.unitId()): CalculatedColumn[] {
    return unitId ? this.store.calculatedColumns(unitId, tableId) : []
  }

  diagram(unitId = this.unitId()): Map<string, DiagramPosition> {
    return unitId ? this.store.diagram(unitId) : new Map()
  }

  /** A table's columns as pivots and the viewer see them: its own, then its working calculated columns. */
  tableColumns(unitId: string, table: DataTable): Column[] {
    const calculated = this.store.calculatedColumns(unitId, table.id).filter((column) => !this.controller.calculatedColumnProblem(unitId, column.id))
    return [...table.columns, ...this.controller.calculatedSelect(table, calculated).columns]
  }

  /** Every data table as the model sees it. */
  tables(unitId = this.unitId()): ModelTable[] {
    if (!unitId) return []
    return this.store.tables(unitId).map((table) => ({ id: table.id, name: table.name, columns: this.tableColumns(unitId, table) }))
  }

  /** The model as seen from one base table (relations filled in when the workbook's database is running). */
  pivotModel(unitId: string, baseId: string): PivotModel {
    const unit = this.controller.runtime(unitId)
    const tables: SourceTable[] = this.store.tables(unitId).map((table) => ({
      id: table.id,
      name: table.name,
      columns: this.tableColumns(unitId, table),
      relation: unit ? this.controller.relationOf(unit, table.id) : ident(`t_${table.id}`),
    }))
    return new PivotModel(baseId, tables, this.store.relationships(unitId))
  }

  /** Read-only summary for scripts and the AI assistant. */
  describe(unitId = this.unitId()): ModelDescription {
    if (!unitId) return { tables: [], relationships: [], measures: [] }
    const nameOf = (id: string) => this.store.table(unitId, id)?.name ?? '(deleted table)'
    return {
      tables: this.store.tables(unitId).map((table) => {
        const calculated = this.store.calculatedColumns(unitId, table.id)
        return {
          name: table.name,
          rows: table.rowCount,
          columns: [
            ...table.columns.map((column) => ({ name: column.name, type: column.type })),
            ...calculated.map((column) => ({ name: column.name, type: column.type, calculated: column.expression })),
          ],
        }
      }),
      relationships: this.store.relationships(unitId).map((rel) => ({
        from: qualifiedName(nameOf(rel.fromTable), rel.fromColumn),
        to: qualifiedName(nameOf(rel.toTable), rel.toColumn),
        cardinality: rel.cardinality,
        active: rel.active,
        crossFilter: rel.crossFilter,
      })),
      measures: this.store.measures(unitId).map((measure) => ({ table: nameOf(measure.tableId), name: measure.name, expression: measure.expression, format: measure.format ?? null })),
    }
  }

  // ---------------------------------------------------------------- writing

  /** One model change as one undo step (or none). */
  private apply<T>(unitId: string, part: ModelPart, id: string, value: T | null, undoable = true): void {
    const before = this.currentOf(unitId, part, id)
    const id_ = MUTATION_OF[part]
    const redo: IMutationInfo<SetModelParams<T>> = { id: id_, params: { unitId, id, value } }
    const undo: IMutationInfo<SetModelParams<unknown>> = { id: id_, params: { unitId, id, value: before } }
    this.controller.execute(unitId, [redo], [undo], undoable)
  }

  private currentOf(unitId: string, part: ModelPart, id: string): unknown {
    const unit = this.store.unit(unitId)
    const map = (part === 'relationship' ? unit.relationships : part === 'measure' ? unit.measures : part === 'calculatedColumn' ? unit.calculatedColumns : unit.diagram) as Map<string, unknown>
    return map.get(id) ?? null
  }

  // ---------------------------------------------------------- relationships

  /** Repeated values in a column (0 when unique), from the database; null when the rows are not loaded. */
  async duplicates(tableId: string, column: string, unitId = this.unitId()): Promise<number | null> {
    if (!unitId) return null
    const key = `${unitId}|${tableId}|${column}|${this.store.table(unitId, tableId)?.rowCount}`
    if (this.uniqueCache.has(key)) return this.uniqueCache.get(key)!
    const unit = await this.controller.attach(unitId)
    if (!unit) return null
    await unit.ready
    if (unit.status.get(tableId)?.state !== 'ready') return null
    const engine = await this.controller.db()
    const col = ident(column)
    const result = await engine.query(sql`SELECT CAST(count(${col}) - count(DISTINCT ${col}) AS DOUBLE) FROM ${this.controller.relationOf(unit, tableId)}`, unit.connection)
    const count = Number(result.rows[0]?.[0] ?? 0)
    this.uniqueCache.set(key, count)
    return count
  }

  /** Checks a relationship (types, duplicates on the "one" side) without creating it. */
  async check(input: Omit<Relationship, 'id'>, editing?: string): Promise<ModelResult & { inactive: boolean }> {
    const unitId = this.unitId()
    if (!unitId) return { ok: false, errors: ['No workbook is open.'], warnings: [], inactive: false }
    const existing = this.store.relationships(unitId).filter((rel) => rel.id !== editing)
    const result = checkRelationship(input, this.tables(unitId), existing)
    const warnings = [...result.warnings]
    if (result.errors.length === 0) {
      try {
        const duplicates = await this.duplicates(input.toTable, input.toColumn, unitId)
        const warning = duplicates === null ? null : uniquenessWarning(this.store.table(unitId, input.toTable)?.name ?? '', input.toColumn, duplicates)
        if (warning) warnings.push(warning)
        if (duplicates === null) warnings.push('The lookup table\'s rows are not loaded, so its column could not be checked for repeated values.')
      } catch (error) {
        warnings.push(`The lookup column could not be checked for repeated values: ${cleanDbMessage(error)}`)
      }
    }
    return { ok: result.errors.length === 0, errors: result.errors, warnings, inactive: result.inactive }
  }

  /** Creates a relationship (one undo step). Inactive when another active route already joins the tables. */
  async addRelationship(input: Omit<Relationship, 'id' | 'cardinality' | 'active' | 'crossFilter'> & Partial<Pick<Relationship, 'cardinality' | 'active' | 'crossFilter'>>): Promise<ModelResult> {
    const unitId = this.unitId()
    if (!unitId) return { ok: false, errors: ['No workbook is open.'], warnings: [] }
    const rel: Omit<Relationship, 'id'> = { cardinality: 'many-to-one', active: true, crossFilter: 'single', ...input }
    const result = await this.check(rel)
    if (!result.ok) return result
    const id = newId('rel')
    this.apply<Relationship>(unitId, 'relationship', id, { ...rel, id, active: rel.active && !result.inactive })
    return { ...result, id }
  }

  /** Changes a relationship's columns, cardinality, direction or active flag. */
  async updateRelationship(id: string, change: Partial<Omit<Relationship, 'id'>>): Promise<ModelResult> {
    const unitId = this.unitId()
    const current = unitId ? this.store.unit(unitId).relationships.get(id) : null
    if (!unitId || !current) return { ok: false, errors: ['The relationship no longer exists.'], warnings: [] }
    const next: Relationship = { ...current, ...change, id }
    const result = await this.check(next, id)
    if (!result.ok) return result
    if (next.active && result.inactive) {
      return { ok: false, errors: ['Another active relationship already joins these tables. Make that one inactive first.'], warnings: result.warnings }
    }
    this.apply(unitId, 'relationship', id, next)
    return result
  }

  removeRelationship(id: string): void {
    const unitId = this.unitId()
    if (unitId && this.store.unit(unitId).relationships.has(id)) this.apply<Relationship>(unitId, 'relationship', id, null)
  }

  /** Same-name columns whose lookup side is unique and that are not related yet. */
  async suggestions(): Promise<Suggestion[]> {
    const unitId = this.unitId()
    if (!unitId) return []
    const tables = this.tables(unitId)
    const candidates = suggestionCandidates(tables, this.store.relationships(unitId))
    const unique = new Map<string, boolean>()
    for (const candidate of candidates) {
      for (const [tableId, column] of [[candidate.toTable, candidate.toColumn], [candidate.fromTable, candidate.fromColumn]]) {
        const key = `${tableId}|${column}`
        if (unique.has(key)) continue
        try {
          const duplicates = await this.duplicates(tableId, column, unitId)
          unique.set(key, duplicates === 0)
        } catch {
          unique.set(key, false)
        }
      }
    }
    return pickSuggestions(candidates, (tableId, column) => unique.get(`${tableId}|${column}`) ?? false, (tableId) => this.store.table(unitId, tableId)?.rowCount ?? 0)
  }

  // ---------------------------------------------------------------- measures

  /** Why a measure cannot be saved, or null. */
  measureProblem(input: Omit<Measure, 'id'>, editing?: string): string | null {
    const unitId = this.unitId()
    if (!unitId) return 'No workbook is open.'
    const table = this.store.table(unitId, input.tableId)
    if (!table) return 'Choose the table the measure belongs to.'
    const others = this.store.measures(unitId).filter((measure) => measure.id !== editing)
    const nameProblem = modelNameProblem(input.name, [...others.map((measure) => measure.name), ...this.tableColumns(unitId, table).map((column) => column.name)], 'measure')
    if (nameProblem) return nameProblem
    const model = this.pivotModel(unitId, input.tableId)
    const id = editing ?? '__new__'
    return measureProblem({ ...input, id, name: input.name.trim() }, { measures: [...others, { ...input, id }], resolve: (home, ref) => model.resolve(home, ref) })
  }

  addMeasure(input: Omit<Measure, 'id'>): ModelResult {
    const unitId = this.unitId()
    const problem = this.measureProblem(input)
    if (!unitId || problem) return { ok: false, errors: [problem ?? 'No workbook is open.'], warnings: [] }
    const id = newId('measure')
    const { format, ...rest } = input
    this.apply<Measure>(unitId, 'measure', id, { ...rest, id, name: input.name.trim(), ...(format ? { format } : {}) })
    return { ok: true, errors: [], warnings: [], id }
  }

  updateMeasure(id: string, change: Partial<Omit<Measure, 'id'>>): ModelResult {
    const unitId = this.unitId()
    const current = unitId ? this.store.unit(unitId).measures.get(id) : null
    if (!unitId || !current) return { ok: false, errors: ['The measure no longer exists.'], warnings: [] }
    const next: Measure = { ...current, ...change, id }
    if (!next.format) delete next.format
    const problem = this.measureProblem(next, id)
    if (problem) return { ok: false, errors: [problem], warnings: [] }
    this.apply(unitId, 'measure', id, { ...next, name: next.name.trim() })
    return { ok: true, errors: [], warnings: [] }
  }

  removeMeasure(id: string): void {
    const unitId = this.unitId()
    if (unitId && this.store.unit(unitId).measures.has(id)) this.apply<Measure>(unitId, 'measure', id, null)
  }

  // ------------------------------------------------------ calculated columns

  /** Checks a calculated column: its name, its expression, and that the database accepts it. */
  async calculatedColumnProblem(input: Omit<CalculatedColumn, 'id' | 'type'>, editing?: string): Promise<{ problem: string | null; type: string }> {
    const unitId = this.unitId()
    const table = unitId ? this.store.table(unitId, input.tableId) : null
    if (!unitId || !table) return { problem: 'Choose a table.', type: 'VARCHAR' }
    const siblings = this.store.calculatedColumns(unitId, table.id).filter((column) => column.id !== editing)
    const nameProblem = modelNameProblem(input.name, [...table.columns.map((column) => column.name), ...siblings.map((column) => column.name), ...this.store.measures(unitId).map((m) => m.name)], 'column')
    if (nameProblem) return { problem: nameProblem, type: 'VARCHAR' }
    const before = editing ? siblings.filter((column) => this.store.calculatedColumns(unitId, table.id).findIndex((c) => c.id === column.id) < this.store.calculatedColumns(unitId, table.id).findIndex((c) => c.id === editing)) : siblings
    const available = [...table.columns, ...this.controller.calculatedSelect(table, before).columns]
    const compiled = compileExpression(input.expression, available)
    if (!compiled.ok) return { problem: compiled.error, type: 'VARCHAR' }
    const type = columnTypeName(compiled.type)
    // The database has the last word (e.g. a date that cannot be built from the data).
    const unit = await this.controller.attach(unitId)
    if (unit && unit.status.get(table.id)?.state === 'ready') {
      try {
        const engine = await this.controller.db()
        const { list } = this.controller.calculatedSelect(table, [...before, { ...input, id: '__check__', type }])
        await engine.query(sql`SELECT * FROM (SELECT *, ${list.length ? join(list) : sql`1`} FROM ${this.controller.physical(unit, table.id)}) AS q LIMIT 1`, unit.connection)
      } catch (error) {
        return { problem: cleanDbMessage(error), type }
      }
    }
    return { problem: null, type }
  }

  async addCalculatedColumn(input: Omit<CalculatedColumn, 'id' | 'type'>): Promise<ModelResult> {
    const unitId = this.unitId()
    const { problem, type } = await this.calculatedColumnProblem(input)
    if (!unitId || problem) return { ok: false, errors: [problem ?? 'No workbook is open.'], warnings: [] }
    const id = newId('calc')
    this.apply<CalculatedColumn>(unitId, 'calculatedColumn', id, { ...input, name: input.name.trim(), id, type })
    return { ok: true, errors: [], warnings: [], id }
  }

  async updateCalculatedColumn(id: string, change: Partial<Pick<CalculatedColumn, 'name' | 'expression'>>): Promise<ModelResult> {
    const unitId = this.unitId()
    const current = unitId ? this.store.unit(unitId).calculatedColumns.get(id) : null
    if (!unitId || !current) return { ok: false, errors: ['The column no longer exists.'], warnings: [] }
    const next = { ...current, ...change }
    const { problem, type } = await this.calculatedColumnProblem(next, id)
    if (problem) return { ok: false, errors: [problem], warnings: [] }
    this.apply(unitId, 'calculatedColumn', id, { ...next, name: next.name.trim(), type })
    return { ok: true, errors: [], warnings: [] }
  }

  removeCalculatedColumn(id: string): void {
    const unitId = this.unitId()
    if (unitId && this.store.unit(unitId).calculatedColumns.has(id)) this.apply<CalculatedColumn>(unitId, 'calculatedColumn', id, null)
  }

  // ----------------------------------------------------------------- diagram

  /** Saves where a table's box sits in the diagram (an undoable move, like dragging a drawing). */
  setPosition(tableId: string, position: DiagramPosition): void {
    const unitId = this.unitId()
    if (!unitId) return
    const current = this.store.unit(unitId).diagram.get(tableId)
    const next = { x: Math.round(position.x), y: Math.round(position.y) }
    if (current && current.x === next.x && current.y === next.y) return
    this.apply(unitId, 'diagram', tableId, next)
  }

  // --------------------------------------------------------------- following

  /** A model mutation ran (a change, an undo, a redo or a collaborator's edit). */
  onStore(event: Extract<StoreEvent, { type: 'model' }>): void {
    const { unitId, part } = event
    if (part === 'diagram') return
    if (part === 'calculatedColumn') {
      const tableId = ((event.after ?? event.before) as CalculatedColumn | null)?.tableId
      if (tableId) void this.controller.rebuildViews(unitId, tableId).then(() => this.followTable(unitId, tableId))
      return
    }
    // Relationships and measures change what pivots can read and compute.
    if (part === 'relationship') {
      for (const rel of [event.before, event.after] as Array<Relationship | null>) {
        if (rel) this.followTable(unitId, rel.fromTable)
      }
      return
    }
    const measure = (event.after ?? event.before) as Measure | null
    if (!measure) return
    const using = this.store.pivots(unitId).filter((pivot) => pivot.values.some((value) => value.measure === measure.id))
    this.scheduler.schedule(using.filter((pivot) => pivot.refreshOnChange !== false).map((pivot) => pivot.id))
  }

  /** Redraws, after a pause, the pivots that read a table and redraw on change; marks the others stale. */
  followTable(unitId: string, tableId: string): string[] {
    const pivots = dependentPivots(this.store.pivots(unitId), tableId, this.tables(unitId), this.store.relationships(unitId))
    const auto = pivots.filter((pivot) => pivot.refreshOnChange !== false).map((pivot) => pivot.id)
    if (this.controller.activeUnitId() === unitId) this.scheduler.schedule(auto)
    return pivots.filter((pivot) => pivot.refreshOnChange === false).map((pivot) => pivot.id)
  }

  /** Range tables follow their cells: an edit inside one re-reads it after a pause. */
  private onMutation(command: ICommandInfo): void {
    if (command.id !== SetRangeValuesMutation.id) return
    const params = command.params as { unitId?: string; subUnitId?: string; cellValue?: Record<string, Record<string, unknown>> } | undefined
    if (!params?.unitId || !params.subUnitId || !params.cellValue) return
    const { unitId, subUnitId } = params
    const rows = Object.keys(params.cellValue).map(Number)
    if (!rows.length) return
    const columns = Object.values(params.cellValue).flatMap((row) => Object.keys(row).map(Number))
    const touched = { startRow: Math.min(...rows), endRow: Math.max(...rows), startColumn: Math.min(...columns), endColumn: Math.max(...columns) }
    for (const table of this.store.tables(unitId)) {
      const source = table.source.range
      if (!source || source.sheetId !== subUnitId) continue
      const r = source.range
      if (touched.endRow < r.startRow || touched.startRow > r.endRow || touched.endColumn < r.startColumn || touched.startColumn > r.endColumn) continue
      const pending = this.rangeTimers.get(table.id)
      if (pending) clearTimeout(pending)
      this.rangeTimers.set(table.id, setTimeout(() => {
        this.rangeTimers.delete(table.id)
        const current = this.store.table(unitId, table.id)
        if (!current?.source.range || this.controller.activeUnitId() !== unitId) return
        void this.controller.importRange(current.source.range, { replaceId: table.id }).catch((error: unknown) => {
          this.controller.notify(`"${current.name}" could not be re-read from its cells: ${cleanDbMessage(error)}`, 'warning')
        })
      }, RANGE_FOLLOW_MS))
    }
  }

  /**
   * After a table was renamed: pivots' `Old[Column]` fields and measures' `Old[Column]`
   * references are rewritten to the new name, as mutations for the same undo step.
   */
  renameMutations(unitId: string, oldName: string, newName: string): { redo: IMutationInfo[]; undo: IMutationInfo[] } {
    const redo: IMutationInfo[] = []
    const undo: IMutationInfo[] = []
    const field = (name: string) => {
      const parts = splitQualified(name)
      return parts && parts.table.toLowerCase() === oldName.toLowerCase() ? qualifiedName(newName, parts.column) : name
    }
    for (const pivot of this.store.pivots(unitId)) {
      const next = {
        ...pivot,
        rows: pivot.rows.map((f) => ({ ...f, column: field(f.column) })),
        columns: pivot.columns.map((f) => ({ ...f, column: field(f.column) })),
        values: pivot.values.map((f) => (f.measure ? f : { ...f, column: field(f.column) })),
        filters: pivot.filters.map((f) => ({ ...f, column: field(f.column) })),
      }
      if (JSON.stringify(next) === JSON.stringify(pivot)) continue
      redo.push({ id: 'data.mutation.set-pivot', params: { unitId, id: pivot.id, pivot: next } })
      undo.unshift({ id: 'data.mutation.set-pivot', params: { unitId, id: pivot.id, pivot } })
    }
    for (const measure of this.store.measures(unitId)) {
      const expression = renameTableIn(measure.expression, oldName, newName)
      if (expression === measure.expression) continue
      redo.push({ id: SET_MEASURE_MUTATION, params: { unitId, id: measure.id, value: { ...measure, expression } } })
      undo.unshift({ id: SET_MEASURE_MUTATION, params: { unitId, id: measure.id, value: measure } })
    }
    return { redo, undo }
  }

  // ------------------------------------------------------------------ dialog

  isDialogOpen(): boolean {
    return this.dialogOpen
  }

  dialogView(): 'diagram' | 'list' | 'measures' {
    return this.dialogTab
  }

  setDialogView(view: 'diagram' | 'list' | 'measures'): void {
    this.dialogTab = view
    this.controller.bump()
  }

  /** Data > Relationships: the diagram and the list of relationships, measures and calculated columns. */
  async openDialog(view: 'diagram' | 'list' | 'measures' = this.dialogTab): Promise<void> {
    this.dialogTab = view
    this.dialogOpen = true
    if (!this.dialogRoot) {
      const { RelationshipsHost } = await import('../ui/Relationships')
      if (this.controller.disposed) return
      this.dialogHost = document.createElement('div')
      this.dialogHost.className = 'sd-model-host'
      document.body.appendChild(this.dialogHost)
      this.dialogRoot = createRoot(this.dialogHost)
      this.dialogRoot.render(createElement(RelationshipsHost, { controller: this.controller }))
    }
    const unitId = this.unitId()
    if (unitId) void this.controller.attach(unitId)
    this.controller.bump()
  }

  closeDialog(): void {
    if (!this.dialogOpen) return
    this.dialogOpen = false
    this.controller.bump()
  }
}

/** `Old[Column]` -> `New[Column]` in an expression, touching only table references. */
export function renameTableIn(expression: string, oldName: string, newName: string): string {
  let tokens
  try {
    tokens = tokenize(expression)
  } catch {
    return expression
  }
  let out = ''
  let last = 0
  for (let i = 0; i < tokens.length - 1; i++) {
    const token = tokens[i]
    const next = tokens[i + 1]
    if (token.kind === 'word' && token.text.toLowerCase() === oldName.toLowerCase() && next.kind === 'col' && next.at === token.at + token.text.length) {
      out += expression.slice(last, token.at) + newName
      last = token.at + token.text.length
    }
  }
  return out + expression.slice(last)
}
