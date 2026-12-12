/**
 * What a workbook remembers for what-if analysis: its data tables and its
 * scenarios, per sheet. Plain JSON, saved inside the workbook snapshot. Also
 * here: keeping those cell references pointing at the same cells when rows,
 * columns or sheets are inserted, removed or moved. Pure functions.
 */
import type { DataTable } from './datatable'
import { type AxisChange, type InsertRemove, shiftIndex, shiftPoint } from '../util/ref-shift'
import type { CellRange, CellRef, CellValue } from './refs'

export const STATE_VERSION = 1

export interface ScenarioCell {
  row: number
  column: number
  value: CellValue
  /** Its row or column was deleted: the cell is shown as #REF! and the scenario cannot be shown or compared. */
  broken?: true
}

export interface Scenario {
  id: string
  name: string
  /** Changing cells, on the sheet the scenario belongs to. */
  cells: ScenarioCell[]
  comment: string
  /** Milliseconds since the epoch. */
  createdAt: number
  modifiedAt: number
}

export interface WhatIfState {
  version: number
  /** By sheet id. */
  tables: Record<string, DataTable[]>
  scenarios: Record<string, Scenario[]>
}

export const emptyState = (): WhatIfState => ({ version: STATE_VERSION, tables: {}, scenarios: {} })

export function isEmptyState(state: WhatIfState): boolean {
  return Object.values(state.tables).every((list) => !list.length) && Object.values(state.scenarios).every((list) => !list.length)
}

const isIndex = (value: unknown): value is number => Number.isInteger(value) && (value as number) >= 0
const isCellValue = (value: unknown): value is CellValue => value === null || ['number', 'string', 'boolean'].includes(typeof value)

function readCell(value: unknown): CellRef | undefined {
  const cell = value as Partial<CellRef> | null
  return cell && typeof cell.sheetId === 'string' && isIndex(cell.row) && isIndex(cell.column)
    ? { sheetId: cell.sheetId, row: cell.row, column: cell.column }
    : undefined
}

/** Reads saved state defensively: a hand-edited or newer file must not break the app, so anything malformed is dropped. */
export function readState(raw: unknown): WhatIfState {
  const state = emptyState()
  const source = raw as Partial<WhatIfState> | null
  if (!source || typeof source !== 'object') return state
  for (const [sheetId, list] of Object.entries(source.tables ?? {})) {
    if (!Array.isArray(list)) continue
    const tables: DataTable[] = []
    for (const item of list as Array<Partial<DataTable>>) {
      const range = item?.range
      if (!item || typeof item.id !== 'string' || !range) continue
      if (![range.startRow, range.endRow, range.startColumn, range.endColumn].every(isIndex)) continue
      if (range.endRow <= range.startRow || range.endColumn <= range.startColumn) continue
      const rowInput = readCell(item.rowInput)
      const columnInput = readCell(item.columnInput)
      if (!rowInput && !columnInput) continue
      tables.push({
        id: item.id,
        range: { startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn },
        ...(rowInput ? { rowInput } : {}),
        ...(columnInput ? { columnInput } : {}),
      })
    }
    if (tables.length) state.tables[sheetId] = tables
  }
  for (const [sheetId, list] of Object.entries(source.scenarios ?? {})) {
    if (!Array.isArray(list)) continue
    const scenarios: Scenario[] = []
    for (const item of list as Array<Partial<Scenario>>) {
      if (!item || typeof item.id !== 'string' || typeof item.name !== 'string' || !Array.isArray(item.cells)) continue
      const cells = item.cells.filter((cell) => cell && isIndex(cell.row) && isIndex(cell.column) && isCellValue(cell.value))
        .map(({ row, column, value, broken }) => ({ row, column, value, ...(broken === true ? { broken: true as const } : {}) }))
      scenarios.push({
        id: item.id,
        name: item.name,
        cells,
        comment: typeof item.comment === 'string' ? item.comment : '',
        createdAt: typeof item.createdAt === 'number' ? item.createdAt : 0,
        modifiedAt: typeof item.modifiedAt === 'number' ? item.modifiedAt : 0,
      })
    }
    if (scenarios.length) state.scenarios[sheetId] = scenarios
  }
  return state
}

// ---------------------------------------------------------------------------
// Following structural changes
// ---------------------------------------------------------------------------

export type StructureChange = AxisChange | { kind: 'remove-sheet'; sheetId: string }

export function shiftCell<T extends { row: number; column: number }>(cell: T, sheetId: string, change: StructureChange): T | null {
  if (change.sheetId !== sheetId) return cell
  if (change.kind === 'remove-sheet') return null
  const moved = shiftIndex(change.axis === 'row' ? cell.row : cell.column, change)
  if (moved === null) return null
  return change.axis === 'row' ? { ...cell, row: moved } : { ...cell, column: moved }
}

/**
 * A range follows its first and last surviving lines, so inserting inside it stretches it and
 * removing part of it shrinks it. Null when nothing of it is left.
 */
export function shiftRange(range: CellRange, sheetId: string, change: StructureChange): CellRange | null {
  if (change.sheetId !== sheetId) return range
  if (change.kind === 'remove-sheet') return null
  const [start, end] = change.axis === 'row' ? [range.startRow, range.endRow] : [range.startColumn, range.endColumn]
  let from: number
  let to: number
  if (change.kind === 'insert') {
    // Inserting exactly at the first line pushes the whole range along, as a formula reference would.
    from = change.at <= start ? start + change.count : start
    to = change.at <= end ? end + change.count : end
  } else if (change.kind === 'remove') {
    const last = change.at + change.count - 1
    if (change.at <= start && last >= end) return null
    from = shiftIndex(start, change) ?? change.at
    to = shiftIndex(end, change) ?? change.at - 1
    if (to < from) return null
  } else {
    const a = shiftIndex(start, change)!
    const b = shiftIndex(end, change)!
    // A range torn apart by a move keeps its extent rather than growing to cover unrelated cells.
    if (b - a !== end - start) return range
    from = a
    to = b
  }
  if (from === start && to === end) return range
  return change.axis === 'row' ? { ...range, startRow: from, endRow: to } : { ...range, startColumn: from, endColumn: to }
}

function shiftInput(input: CellRef | undefined, change: StructureChange): CellRef | null | undefined {
  return input && shiftCell(input, input.sheetId, change)
}

/**
 * Scenarios of one sheet after an insert or removal there (the change is applied through the
 * command interceptor, src/util/follow-structure.ts). A changing cell whose row or column is
 * removed stays in the list, marked broken (#REF!), so undo and the user can see what was lost.
 * Returns the same array when nothing moved.
 */
export function shiftScenarios(list: Scenario[], sheetId: string, change: InsertRemove): Scenario[] {
  if (change.sheetId !== sheetId) return list
  let changed = false
  const next = list.map((scenario) => {
    let moved = false
    const cells = scenario.cells.map((cell) => {
      if (cell.broken) return cell
      const shifted = shiftPoint(cell, sheetId, change)
      if (shifted === cell) return cell
      moved = true
      return shifted ?? { ...cell, broken: true as const }
    })
    if (!moved) return scenario
    changed = true
    return { ...scenario, cells }
  })
  return changed ? next : list
}

/** Whether a scenario lost a changing cell to a deleted row or column. */
export const scenarioBroken = (scenario: Scenario): boolean => scenario.cells.some((cell) => cell.broken)

/**
 * The state after a structural change. Returns the same object when nothing in it moved.
 * `scenarios: false` leaves scenarios alone (inserts and removals reach them through the
 * command interceptor instead).
 */
export function shiftState(state: WhatIfState, change: StructureChange, parts: { scenarios?: boolean } = {}): WhatIfState {
  let changed = false
  const tables: WhatIfState['tables'] = {}
  for (const [sheetId, list] of Object.entries(state.tables)) {
    if (change.kind === 'remove-sheet' && change.sheetId === sheetId) {
      changed = true
      continue
    }
    const next: DataTable[] = []
    for (const table of list) {
      const range = shiftRange(table.range, sheetId, change)
      const rowInput = shiftInput(table.rowInput, change)
      const columnInput = shiftInput(table.columnInput, change)
      // A table that lost an input cell, or shrank below one header plus one result line, cannot be calculated any more.
      if (!range || rowInput === null || columnInput === null || range.endRow <= range.startRow || range.endColumn <= range.startColumn) {
        changed = true
        continue
      }
      const same = range === table.range && rowInput === table.rowInput && columnInput === table.columnInput
        || JSON.stringify([range, rowInput, columnInput]) === JSON.stringify([table.range, table.rowInput, table.columnInput])
      if (same) {
        next.push(table)
        continue
      }
      changed = true
      next.push({ id: table.id, range, ...(rowInput ? { rowInput } : {}), ...(columnInput ? { columnInput } : {}) })
    }
    if (next.length) tables[sheetId] = next
  }

  const scenarios: WhatIfState['scenarios'] = {}
  for (const [sheetId, list] of Object.entries(state.scenarios)) {
    if (change.sheetId !== sheetId || parts.scenarios === false) {
      scenarios[sheetId] = list
      continue
    }
    changed = true
    if (change.kind === 'remove-sheet') continue
    scenarios[sheetId] = list.map((scenario) => ({
      ...scenario,
      cells: scenario.cells.flatMap((cell) => (cell.broken ? [cell] : shiftCell(cell, sheetId, change) ?? [])),
    }))
  }
  return changed ? { version: state.version, tables, scenarios } : state
}
