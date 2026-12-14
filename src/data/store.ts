/**
 * The data feature's state per workbook: table definitions, pivot definitions and
 * the saved bytes of each table. This is the model behind the workbook resource and
 * the two mutations; it is small, has no engine or UI imports, and is loaded eagerly
 * so a workbook with data tables can be opened and saved again even before (or
 * without) the database starting.
 */
import { decodeState, emptyState, encodeState, type PersistedState, STATE_VERSION, tableOf } from './db/persist'
import type { DataTable, PersistedTable, StorageMode } from './model'
import type { PivotDef } from './pivot/model'
import type { DataSheetDef } from '../bigsheet/model'
import { type CalculatedColumn, type DateTableMark, type DiagramPosition, emptyModel, type Measure, type ModelState, type Relationship } from './model/types'

/** Saved form of a table's rows. Not part of undo: it always describes the rows as they are now. */
export interface Payload {
  storage: StorageMode
  /** Parquet export as base64, when the table is embedded in the file. */
  data?: string
  bytes?: number
}

export interface UnitState {
  tables: Map<string, DataTable>
  pivots: Map<string, PivotDef>
  payloads: Map<string, Payload>
  relationships: Map<string, Relationship>
  measures: Map<string, Measure>
  calculatedColumns: Map<string, CalculatedColumn>
  /** Diagram box positions, by table id. */
  diagram: Map<string, DiagramPosition>
  /** Tables marked as date tables, by table id. */
  dateTables: Map<string, DateTableMark>
  /** Data sheets (src/bigsheet), by sheet id. */
  dataSheets: Map<string, DataSheetDef>
}

/** The data model's parts, each changed by its own mutation. */
export type ModelPart = 'relationship' | 'measure' | 'calculatedColumn' | 'diagram' | 'dateTable'

export type StoreEvent =
  | { type: 'load'; unitId: string }
  | { type: 'unload'; unitId: string }
  | { type: 'table'; unitId: string; id: string; before: DataTable | null; after: DataTable | null }
  | { type: 'pivot'; unitId: string; id: string; before: PivotDef | null; after: PivotDef | null; follow?: 'refresh' | 'quiet' }
  | { type: 'model'; unitId: string; part: ModelPart; id: string; before: unknown; after: unknown }
  | { type: 'dataSheet'; unitId: string; id: string; before: DataSheetDef | null; after: DataSheetDef | null }

export const SET_TABLE_MUTATION = 'data.mutation.set-table'
export const SET_PIVOT_MUTATION = 'data.mutation.set-pivot'
export const SET_RELATIONSHIP_MUTATION = 'data.mutation.set-relationship'
export const SET_MEASURE_MUTATION = 'data.mutation.set-measure'
export const SET_CALCULATED_COLUMN_MUTATION = 'data.mutation.set-calculated-column'
export const SET_DIAGRAM_POSITION_MUTATION = 'data.mutation.set-diagram-position'
/** Marks (or unmarks, `value: null`) a table as a date table; keyed by table id. */
export const SET_DATE_TABLE_MUTATION = 'data.mutation.set-date-table'
/** A data sheet's definition and view (sort, filters, widths), keyed by sheet id. */
export const SET_DATA_SHEET_MUTATION = 'data.mutation.set-data-sheet'

/**
 * Params of the model mutations: one item by id (a relationship, measure or
 * calculated column id; a table id for a diagram position or a date-table mark), `value: null` removes it.
 * Collaboration keys `data.*` mutations by `id` (src/collab/ot/keyed.ts).
 */
export interface SetModelParams<T> {
  unitId: string
  id: string
  value: T | null
}

/** Mutation id -> model part, for registering the handlers. */
export const MODEL_MUTATIONS: Record<string, ModelPart> = {
  [SET_RELATIONSHIP_MUTATION]: 'relationship',
  [SET_MEASURE_MUTATION]: 'measure',
  [SET_CALCULATED_COLUMN_MUTATION]: 'calculatedColumn',
  [SET_DIAGRAM_POSITION_MUTATION]: 'diagram',
  [SET_DATE_TABLE_MUTATION]: 'dateTable',
}

export interface SetTableParams {
  unitId: string
  id: string
  table: DataTable | null
}

export interface SetPivotParams {
  unitId: string
  id: string
  pivot: PivotDef | null
  /**
   * Set when the definition follows a structural change (inserted/deleted rows or columns,
   * a deleted sheet; see pivot/shift.ts) or a sheet table's new range: the cells moved by
   * themselves, so the pivot is only redrawn when `refresh`, never cleared at its old place.
   */
  follow?: 'refresh' | 'quiet'
}

export class DataStore {
  private readonly units = new Map<string, UnitState>()
  private readonly listeners = new Set<(event: StoreEvent) => void>()
  /** Told which tables a save wrote as references, so their rows can be put where the reference points. */
  onSerialize: ((unitId: string, referenced: string[]) => void) | null = null

  subscribe(listener: (event: StoreEvent) => void): () => void {
    this.listeners.add(listener)
    return () => this.listeners.delete(listener)
  }

  private emit(event: StoreEvent): void {
    this.listeners.forEach((listener) => listener(event))
  }

  unitIds(): string[] {
    return [...this.units.keys()]
  }

  has(unitId: string): boolean {
    return this.units.has(unitId)
  }

  unit(unitId: string): UnitState {
    let unit = this.units.get(unitId)
    if (!unit) {
      unit = { tables: new Map(), pivots: new Map(), payloads: new Map(), relationships: new Map(), measures: new Map(), calculatedColumns: new Map(), diagram: new Map(), dateTables: new Map(), dataSheets: new Map() }
      this.units.set(unitId, unit)
    }
    return unit
  }

  isEmpty(unitId: string): boolean {
    const unit = this.units.get(unitId)
    return !unit || (unit.tables.size === 0 && unit.pivots.size === 0 && unit.relationships.size === 0 && unit.measures.size === 0 && unit.calculatedColumns.size === 0 && unit.dateTables.size === 0 && unit.dataSheets.size === 0)
  }

  tables(unitId: string): DataTable[] {
    return [...(this.units.get(unitId)?.tables.values() ?? [])]
  }

  pivots(unitId: string): PivotDef[] {
    return [...(this.units.get(unitId)?.pivots.values() ?? [])]
  }

  table(unitId: string, id: string): DataTable | null {
    return this.units.get(unitId)?.tables.get(id) ?? null
  }

  pivot(unitId: string, id: string): PivotDef | null {
    return this.units.get(unitId)?.pivots.get(id) ?? null
  }

  relationships(unitId: string): Relationship[] {
    return [...(this.units.get(unitId)?.relationships.values() ?? [])]
  }

  measures(unitId: string): Measure[] {
    return [...(this.units.get(unitId)?.measures.values() ?? [])]
  }

  calculatedColumns(unitId: string, tableId?: string): CalculatedColumn[] {
    const all = [...(this.units.get(unitId)?.calculatedColumns.values() ?? [])]
    return tableId ? all.filter((column) => column.tableId === tableId) : all
  }

  dataSheets(unitId: string): DataSheetDef[] {
    return [...(this.units.get(unitId)?.dataSheets.values() ?? [])]
  }

  dataSheet(unitId: string, sheetId: string): DataSheetDef | null {
    return this.units.get(unitId)?.dataSheets.get(sheetId) ?? null
  }

  diagram(unitId: string): Map<string, DiagramPosition> {
    return new Map(this.units.get(unitId)?.diagram ?? [])
  }

  /** Date-table marks: table id → its date column. */
  dateTables(unitId: string): Map<string, string> {
    return new Map([...(this.units.get(unitId)?.dateTables.values() ?? [])].map((mark) => [mark.tableId, mark.column]))
  }

  model(unitId: string): ModelState {
    const unit = this.units.get(unitId)
    if (!unit) return emptyModel()
    return {
      relationships: [...unit.relationships.values()],
      measures: [...unit.measures.values()],
      calculatedColumns: [...unit.calculatedColumns.values()],
      diagram: Object.fromEntries(unit.diagram),
      dateTables: [...unit.dateTables.values()],
    }
  }

  payload(unitId: string, id: string): Payload | null {
    return this.units.get(unitId)?.payloads.get(id) ?? null
  }

  // ----------------------------------------------------------- persistence

  load(unitId: string, state: PersistedState): void {
    const unit = this.unit(unitId)
    unit.tables.clear()
    unit.pivots.clear()
    unit.payloads.clear()
    unit.relationships.clear()
    unit.measures.clear()
    unit.calculatedColumns.clear()
    unit.diagram.clear()
    unit.dateTables.clear()
    unit.dataSheets.clear()
    for (const sheet of state.dataSheets ?? []) unit.dataSheets.set(sheet.id, sheet)
    for (const rel of state.model.relationships) unit.relationships.set(rel.id, rel)
    for (const measure of state.model.measures) unit.measures.set(measure.id, measure)
    for (const column of state.model.calculatedColumns) unit.calculatedColumns.set(column.id, column)
    for (const [tableId, position] of Object.entries(state.model.diagram)) unit.diagram.set(tableId, position)
    for (const mark of state.model.dateTables ?? []) unit.dateTables.set(mark.tableId, mark)
    for (const table of state.tables) {
      unit.tables.set(table.id, tableOf(table))
      unit.payloads.set(table.id, { storage: table.storage, data: table.data, bytes: table.bytes })
    }
    for (const pivot of state.pivots) unit.pivots.set(pivot.id, pivot)
    this.emit({ type: 'load', unitId })
  }

  unload(unitId: string): void {
    if (!this.units.delete(unitId)) return
    this.emit({ type: 'unload', unitId })
  }

  state(unitId: string): PersistedState {
    const unit = this.units.get(unitId)
    if (!unit) return emptyState()
    const tables: PersistedTable[] = [...unit.tables.values()].map((table) => {
      const payload = unit.payloads.get(table.id)
      // Rows that are not embedded (or not exported yet) are saved as a reference.
      return payload?.storage === 'embedded' && payload.data
        ? { ...table, storage: 'embedded', data: payload.data, bytes: payload.bytes }
        : { ...table, storage: 'opfs', bytes: payload?.bytes }
    })
    return { version: STATE_VERSION, tables, pivots: [...unit.pivots.values()], model: this.model(unitId), dataSheets: [...unit.dataSheets.values()] }
  }

  serialize(unitId: string): string {
    const state = this.state(unitId)
    this.onSerialize?.(unitId, state.tables.filter((table) => table.storage === 'opfs').map((table) => table.id))
    return encodeState(state)
  }

  parse(text: string): PersistedState {
    return decodeState(text)
  }

  // -------------------------------------------------------------- changes

  /** Handler of the set-table mutation. `null` removes the definition (the rows stay until the workbook closes, for undo). */
  setTable({ unitId, id, table }: SetTableParams): boolean {
    const unit = this.unit(unitId)
    const before = unit.tables.get(id) ?? null
    if (table) unit.tables.set(id, table)
    else unit.tables.delete(id)
    this.emit({ type: 'table', unitId, id, before, after: table })
    return true
  }

  /** Handler of the set-pivot mutation. */
  setPivot({ unitId, id, pivot, follow }: SetPivotParams): boolean {
    const unit = this.unit(unitId)
    const before = unit.pivots.get(id) ?? null
    if (pivot) unit.pivots.set(id, pivot)
    else unit.pivots.delete(id)
    this.emit({ type: 'pivot', unitId, id, before, after: pivot, ...(follow ? { follow } : {}) })
    return true
  }

  /** The map that holds one model part. */
  modelMap(unitId: string, part: ModelPart): Map<string, unknown> {
    const unit = this.unit(unitId)
    const maps: Record<ModelPart, Map<string, unknown>> = {
      relationship: unit.relationships, measure: unit.measures, calculatedColumn: unit.calculatedColumns, diagram: unit.diagram, dateTable: unit.dateTables,
    }
    return maps[part]
  }

  /** Handler of the model mutations (see `MODEL_MUTATIONS`). */
  setModel(part: ModelPart, { unitId, id, value }: SetModelParams<unknown>): boolean {
    const map = this.modelMap(unitId, part)
    const before = map.get(id) ?? null
    if (value) map.set(id, value)
    else map.delete(id)
    this.emit({ type: 'model', unitId, part, id, before, after: value ?? null })
    return true
  }

  /** Handler of the set-data-sheet mutation. */
  setDataSheet({ unitId, id, value }: SetModelParams<DataSheetDef>): boolean {
    const unit = this.unit(unitId)
    const before = unit.dataSheets.get(id) ?? null
    if (value) unit.dataSheets.set(id, value)
    else unit.dataSheets.delete(id)
    this.emit({ type: 'dataSheet', unitId, id, before, after: value ?? null })
    return true
  }

  setPayload(unitId: string, id: string, payload: Payload | null): void {
    const unit = this.unit(unitId)
    if (payload) unit.payloads.set(id, payload)
    else unit.payloads.delete(id)
  }
}
