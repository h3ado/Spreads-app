/**
 * The data feature's state per workbook: table definitions, pivot definitions and
 * the saved bytes of each table. This is the model behind the workbook resource and
 * the two mutations; it is small, has no engine or UI imports, and is loaded eagerly
 * so a workbook with data tables can be opened and saved again even before (or
 * without) the database starting.
 */
import { decodeState, emptyState, encodeState, type PersistedState, tableOf } from './db/persist'
import type { DataTable, PersistedTable, StorageMode } from './model'
import type { PivotDef } from './pivot/model'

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
}

export type StoreEvent =
  | { type: 'load'; unitId: string }
  | { type: 'unload'; unitId: string }
  | { type: 'table'; unitId: string; id: string; before: DataTable | null; after: DataTable | null }
  | { type: 'pivot'; unitId: string; id: string; before: PivotDef | null; after: PivotDef | null }

export const SET_TABLE_MUTATION = 'data.mutation.set-table'
export const SET_PIVOT_MUTATION = 'data.mutation.set-pivot'

export interface SetTableParams {
  unitId: string
  id: string
  table: DataTable | null
}

export interface SetPivotParams {
  unitId: string
  id: string
  pivot: PivotDef | null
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
      unit = { tables: new Map(), pivots: new Map(), payloads: new Map() }
      this.units.set(unitId, unit)
    }
    return unit
  }

  isEmpty(unitId: string): boolean {
    const unit = this.units.get(unitId)
    return !unit || (unit.tables.size === 0 && unit.pivots.size === 0)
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

  payload(unitId: string, id: string): Payload | null {
    return this.units.get(unitId)?.payloads.get(id) ?? null
  }

  // ----------------------------------------------------------- persistence

  load(unitId: string, state: PersistedState): void {
    const unit = this.unit(unitId)
    unit.tables.clear()
    unit.pivots.clear()
    unit.payloads.clear()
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
    return { version: 1, tables, pivots: [...unit.pivots.values()] }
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
  setPivot({ unitId, id, pivot }: SetPivotParams): boolean {
    const unit = this.unit(unitId)
    const before = unit.pivots.get(id) ?? null
    if (pivot) unit.pivots.set(id, pivot)
    else unit.pivots.delete(id)
    this.emit({ type: 'pivot', unitId, id, before, after: pivot })
    return true
  }

  setPayload(unitId: string, id: string, payload: Payload | null): void {
    const unit = this.unit(unitId)
    if (payload) unit.payloads.set(id, payload)
    else unit.payloads.delete(id)
  }
}
