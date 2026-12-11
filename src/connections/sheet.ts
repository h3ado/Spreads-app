/**
 * Writing a connection's result into cells, as one undo step:
 *
 * - the header row (bold) and the rows, typed: numbers, booleans, dates as
 *   date-formatted serial numbers, text;
 * - the cells the previous refresh wrote and the new result does not cover are
 *   cleared, and nothing outside the two areas is touched;
 * - the sheet grows when the result needs more rows or columns;
 * - optionally the result is a Univer table (filter buttons, banding), replaced
 *   with the same id on each refresh;
 * - the connection's new status and area are part of the same step, so undo
 *   puts both the cells and the record of what was written back.
 *
 * `overlap` tells first whether the new area would cover cells that are not the
 * connection's own (the caller asks before overwriting them).
 */
import type { ICellData, IMutationInfo, Injector, IStyleData, Workbook } from '@univerjs/presets'
import { ICommandService, IUndoRedoService, IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import {
  SetRangeValuesMutation, SetRangeValuesUndoMutationFactory, SetWorksheetColumnCountMutation, SetWorksheetRowCountMutation,
  type ISetRangeValuesMutationParams,
} from '@univerjs/sheets'
import type { FetchedTable } from './client'
import { cellOf } from './convert'
import type { LoadedArea } from './model'

export const ADD_TABLE_MUTATION = 'sheet.mutation.add-table'
export const DELETE_TABLE_MUTATION = 'sheet.mutation.delete-table'

export interface Overlap {
  /** Non-empty cells in the new area that the connection did not write. */
  count: number
  /** A few of them, as A1 addresses. */
  sample: string[]
}

export function columnLetters(column: number): string {
  let out = ''
  for (let n = column + 1; n > 0; n = Math.floor((n - 1) / 26)) out = String.fromCharCode(65 + ((n - 1) % 26)) + out
  return out
}

export function areaOf(destination: { sheetId: string; row: number; column: number }, table: Pick<FetchedTable, 'columns' | 'rows'>): LoadedArea {
  return { sheetId: destination.sheetId, row: destination.row, column: destination.column, rows: table.rows.length + 1, columns: Math.max(1, table.columns.length) }
}

export function inArea(area: LoadedArea | null | undefined, sheetId: string, row: number, column: number): boolean {
  return !!area && area.sheetId === sheetId && row >= area.row && row < area.row + area.rows && column >= area.column && column < area.column + area.columns
}

export function areaLabel(area: LoadedArea): string {
  return `${columnLetters(area.column)}${area.row + 1}:${columnLetters(area.column + area.columns - 1)}${area.row + area.rows}`
}

const hasContent = (cell: ICellData | null | undefined | void) => !!cell && ((cell.v !== null && cell.v !== undefined && cell.v !== '') || !!cell.f || !!cell.si || !!cell.p)

function workbookOf(injector: Injector, unitId: string): Workbook | null {
  return injector.get(IUniverInstanceService).getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET) ?? null
}

/**
 * Cells with content inside `next` that are not in `previous` (the connection's
 * own last result). Those would be overwritten.
 */
export function findOverlap(injector: Injector, unitId: string, next: LoadedArea, previous: LoadedArea | null | undefined): Overlap {
  const sheet = workbookOf(injector, unitId)?.getSheetBySheetId(next.sheetId)
  const out: Overlap = { count: 0, sample: [] }
  if (!sheet) return out
  sheet.getCellMatrix().forValue((row, column, cell) => {
    if (!inArea(next, next.sheetId, row, column) || inArea(previous, next.sheetId, row, column) || !hasContent(cell)) return
    out.count++
    if (out.sample.length < 5) out.sample.push(`${columnLetters(column)}${row + 1}`)
  })
  return out
}

/** Other tables (not the connection's own) that the new area would cut into. */
function tablesIn(injector: Injector, unitId: string, area: LoadedArea, ownId: string | null | undefined): string[] {
  const manager = tableManager(injector)
  if (!manager) return []
  return manager.getTablesBySubunitId(unitId, area.sheetId)
    .filter((table) => table.getId() !== ownId)
    .filter((table) => {
      const r = table.getRange()
      return r.startRow < area.row + area.rows && r.endRow >= area.row && r.startColumn < area.column + area.columns && r.endColumn >= area.column
    })
    .map((table) => table.getDisplayName())
}

interface TableLike {
  getId(): string
  getDisplayName(): string
  getRange(): { startRow: number; endRow: number; startColumn: number; endColumn: number }
  getSubunitId(): string
  getTableConfig?(): unknown
  toJSON(): { name: string; range: { startRow: number; endRow: number; startColumn: number; endColumn: number }; options?: Record<string, unknown>; columns?: Array<{ displayName?: string }> }
}
interface TableManagerLike {
  getTable(unitId: string, tableId: string): TableLike | undefined
  getTablesBySubunitId(unitId: string, subUnitId: string): TableLike[]
  getUniqueTableName(unitId: string, base: string): string
}

let tableManagerToken: unknown = null
/** Univer's table model, when the table plugin is running (not in the headless test engine). */
export function tableManager(injector: Injector): TableManagerLike | null {
  if (!tableManagerToken) return null
  try {
    return injector.get(tableManagerToken as never) as TableManagerLike
  } catch {
    return null
  }
}
/** Given by the app's install step (keeps @univerjs/sheets-table out of this module's static imports). */
export function setTableManagerToken(token: unknown): void {
  tableManagerToken = token
}

/** A table name Univer accepts: letters, digits and _, starting with a letter. */
function tableNameFor(base: string): string {
  const clean = base.replace(/[^A-Za-z0-9_]+/g, '_').replace(/^[^A-Za-z]+/, '').replace(/_+$/, '').slice(0, 60)
  return clean || 'Connection'
}

/**
 * What is loaded into cells: a connection, or a query (src/query) using the same
 * writer. Only these fields are read.
 */
export interface SheetTarget {
  id: string
  name: string
  destination: { kind: 'sheet'; sheetId: string; row: number; column: number; table: boolean } | { kind: string }
  area?: LoadedArea | null
  tableId?: string | null
  /** Id for a new Univer table (default `conn-table-<id>`). */
  newTableId?: string
}

type SheetDestination = Extract<SheetTarget['destination'], { kind: 'sheet' }>
const sheetDestination = (target: SheetTarget): SheetDestination | null => (target.destination.kind === 'sheet' ? target.destination as SheetDestination : null)

export interface SheetWrite {
  /** The area the result now covers. */
  area: LoadedArea
  tableId: string | null
}

/**
 * Builds and applies the mutations that put `table` at the connection's sheet
 * destination, then records `status` on the connection, as one undo step.
 * `connectionMutation(area, tableId)` returns the connection mutations to bundle.
 */
export function writeToSheet(
  injector: Injector,
  unitId: string,
  connection: SheetTarget,
  table: FetchedTable,
  connectionMutation: (write: SheetWrite) => { redo: IMutationInfo; undo: IMutationInfo },
): SheetWrite {
  const destination = sheetDestination(connection)
  if (!destination) throw new Error('Not a sheet destination.')
  const workbook = workbookOf(injector, unitId)
  const sheet = workbook?.getSheetBySheetId(destination.sheetId)
  if (!workbook || !sheet) throw new Error('The destination sheet no longer exists. Edit the connection and pick a sheet.')
  const commands = injector.get(ICommandService)
  const styles = workbook.getStyles()
  const area = areaOf(destination, table)
  const previous = connection.area ?? null

  const redo: IMutationInfo[] = []
  const undo: IMutationInfo[] = []
  const add = (r: IMutationInfo, u: IMutationInfo) => {
    redo.push(r)
    undo.unshift(u)
  }

  // ---- grow the sheet
  const rowCount = sheet.getRowCount()
  const columnCount = sheet.getColumnCount()
  const needRows = area.row + area.rows
  const needColumns = area.column + area.columns
  if (needRows > rowCount) {
    add({ id: SetWorksheetRowCountMutation.id, params: { unitId, subUnitId: area.sheetId, rowCount: needRows + 100 } },
      { id: SetWorksheetRowCountMutation.id, params: { unitId, subUnitId: area.sheetId, rowCount } })
  }
  if (needColumns > columnCount) {
    add({ id: SetWorksheetColumnCountMutation.id, params: { unitId, subUnitId: area.sheetId, columnCount: needColumns + 5 } },
      { id: SetWorksheetColumnCountMutation.id, params: { unitId, subUnitId: area.sheetId, columnCount } })
  }

  // ---- the old table goes; a new one with the same id comes back after the cells are written
  const manager = tableManager(injector)
  const oldTable = manager && connection.tableId ? manager.getTable(unitId, connection.tableId) ?? null : null
  if (oldTable) {
    const json = oldTable.toJSON()
    add({ id: DELETE_TABLE_MUTATION, params: { unitId, subUnitId: oldTable.getSubunitId(), tableId: oldTable.getId() } },
      { id: ADD_TABLE_MUTATION, params: { unitId, subUnitId: oldTable.getSubunitId(), tableId: oldTable.getId(), name: json.name, range: json.range, options: json.options, header: json.columns?.map((c) => c.displayName ?? '') } })
  }

  // ---- the previous result on another sheet is cleared there
  if (previous && previous.sheetId !== area.sheetId && workbook.getSheetBySheetId(previous.sheetId)) {
    const cellValue: ISetRangeValuesMutationParams['cellValue'] = {}
    for (let r = previous.row; r < previous.row + previous.rows; r++) {
      const line: Record<number, ICellData | null> = (cellValue[r] = {})
      for (let c = previous.column; c < previous.column + previous.columns; c++) line[c] = null
    }
    const params: ISetRangeValuesMutationParams = { unitId, subUnitId: previous.sheetId, cellValue }
    add({ id: SetRangeValuesMutation.id, params }, { id: SetRangeValuesMutation.id, params: injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, params)) })
  }

  // ---- the cells: the new result, and the rest of the old area cleared
  const matrix = sheet.getCellMatrix()
  const cellValue: Record<number, Record<number, ICellData | null>> = {}
  const styleOf = (row: number, column: number): IStyleData | null => {
    const existing = matrix.getValue(row, column)
    return existing?.s ? styles.getStyleByCell(existing) ?? null : null
  }
  /** The cell's own formatting kept, with the number format the value needs (and bold for the header). */
  const style = (row: number, column: number, pattern: string | undefined, bold: boolean): IStyleData | null | undefined => {
    const existing = styleOf(row, column)
    if (!existing && !pattern && !bold) return undefined
    const next: IStyleData = { ...(existing ?? {}) }
    if (pattern) next.n = { pattern }
    else delete next.n
    if (bold) next.bl = 1
    return Object.keys(next).length ? next : null
  }
  const put = (row: number, column: number, cell: ICellData) => {
    (cellValue[row] ??= {})[column] = cell
  }
  table.columns.forEach((column, c) => {
    const r = area.row
    const s = style(r, area.column + c, undefined, true)
    put(r, area.column + c, { v: column.name, t: 1, f: null, si: null, p: null, ...(s !== undefined ? { s } : {}) })
  })
  const types = table.columns.map((column) => column.type)
  for (let i = 0; i < table.rows.length; i++) {
    const row = table.rows[i]
    const r = area.row + 1 + i
    for (let c = 0; c < types.length; c++) {
      const typed = cellOf(row[c] ?? null, types[c])
      const column = area.column + c
      if (!typed) {
        // Empty: clear what was there only inside the old result (the rest is empty already, or was checked).
        if (inArea(previous, area.sheetId, r, column) || matrix.getValue(r, column)) put(r, column, { v: null, t: null, f: null, si: null, p: null })
        continue
      }
      const s = typed.pattern || matrix.getValue(r, column)?.s ? style(r, column, typed.pattern, false) : undefined
      put(r, column, { v: typed.v, t: typed.t, f: null, si: null, p: null, ...(s !== undefined ? { s } : {}) })
    }
  }
  if (previous && previous.sheetId === area.sheetId) {
    for (let r = previous.row; r < previous.row + previous.rows; r++) {
      for (let c = previous.column; c < previous.column + previous.columns; c++) {
        if (!inArea(area, area.sheetId, r, c)) (cellValue[r] ??= {})[c] = null
      }
    }
  }
  const params: ISetRangeValuesMutationParams = { unitId, subUnitId: area.sheetId, cellValue: cellValue as ISetRangeValuesMutationParams['cellValue'], isOverrideStyle: true }
  add({ id: SetRangeValuesMutation.id, params }, { id: SetRangeValuesMutation.id, params: injector.invoke((accessor) => SetRangeValuesUndoMutationFactory(accessor, params)) })

  // ---- the table
  let tableId: string | null = null
  if (destination.table && manager && table.rows.length > 0 && commands.hasCommand(ADD_TABLE_MUTATION)) {
    tableId = oldTable?.getId() ?? connection.tableId ?? connection.newTableId ?? `conn-table-${connection.id}`
    const name = oldTable ? oldTable.getDisplayName() : manager.getUniqueTableName(unitId, tableNameFor(connection.name))
    const range = { startRow: area.row, endRow: area.row + area.rows - 1, startColumn: area.column, endColumn: area.column + area.columns - 1 }
    add({ id: ADD_TABLE_MUTATION, params: { unitId, subUnitId: area.sheetId, tableId, name, range, header: table.columns.map((c) => c.name), options: oldTable?.toJSON().options ?? { showAutoFilter: true } } },
      { id: DELETE_TABLE_MUTATION, params: { unitId, subUnitId: area.sheetId, tableId } })
  } else if (connection.tableId && !oldTable) tableId = null

  const write: SheetWrite = { area, tableId }
  const record = connectionMutation(write)
  add(record.redo, record.undo)

  for (const mutation of redo) {
    if (!commands.syncExecuteCommand(mutation.id, mutation.params)) throw new Error(`Could not write the result (${mutation.id}).`)
  }
  injector.get(IUndoRedoService).pushUndoRedo({ unitID: unitId, undoMutations: undo, redoMutations: redo })
  return write
}

/** Tables a result would cut into, as a message, or null. */
export function tableConflict(injector: Injector, unitId: string, area: LoadedArea, ownTableId: string | null | undefined): string | null {
  const names = tablesIn(injector, unitId, area, ownTableId)
  return names.length ? `The result would cut into the table ${names.map((n) => `"${n}"`).join(', ')}. Pick another place for it.` : null
}

export interface CheckedLoadOptions {
  /** A person asked for it: overwriting other cells is asked about instead of refused. */
  interactive?: boolean
  confirm(message: string): boolean
}

/**
 * The checks before writing a result into cells, then the write (one undo step):
 * a result may not cut into another table; overwriting cells that are not the
 * target's own is asked about (interactive) or refused (automatic refresh).
 * Shared by data connections and queries.
 *
 * @returns 'written', or 'declined' when the user chose not to overwrite
 * @throws with a message when it cannot be written
 */
export function loadIntoSheetChecked(
  injector: Injector,
  unitId: string,
  target: SheetTarget,
  table: FetchedTable,
  options: CheckedLoadOptions,
  record: (write: SheetWrite) => { redo: IMutationInfo; undo: IMutationInfo },
): 'written' | 'declined' {
  const destination = sheetDestination(target)
  if (!destination) throw new Error('Not a sheet destination.')
  const area = areaOf(destination, table)
  const clash = tableConflict(injector, unitId, area, target.tableId)
  if (clash) throw new Error(clash)
  const overlap = findOverlap(injector, unitId, area, target.area)
  if (overlap.count) {
    const where = `${overlap.sample.join(', ')}${overlap.count > overlap.sample.length ? '…' : ''}`
    if (!options.interactive) throw new Error(`The new result (${areaLabel(area)}) would overwrite ${overlap.count} cell${overlap.count === 1 ? '' : 's'} that are not part of it (${where}). Refresh it by hand to confirm.`)
    if (!options.confirm(`"${target.name}" now needs ${areaLabel(area)}, which would overwrite ${overlap.count} cell${overlap.count === 1 ? '' : 's'} that are not part of its data (${where}).\n\nOverwrite them?`)) return 'declined'
  }
  writeToSheet(injector, unitId, target, table, record)
  return 'written'
}
