import { type Rect, remapReferences } from '../shared/cells'
import { type RangeInput, resolveRange, type ToolContext } from '../shared/context'
import { type CellMatrix, fail, guessHeaders, readCells, readFormulas, readGrid, select, setCells, transaction, wholeCell } from '../shared/sheet'
import { dedupeMessage, removeDuplicates } from './logic'

export interface DedupeRequest {
  range?: RangeInput
  /** Columns that define a duplicate, relative to the range. Defaults to all of them. */
  columns?: number[]
  hasHeaders?: boolean
  caseSensitive?: boolean
  trim?: boolean
}

export interface DedupeOutcome {
  removed: number
  unique: number
  message: string
  range: Rect
}

/**
 * Removes duplicate rows from a range. The surviving rows move up inside the
 * range only (cells beside and below it stay where they are), carrying their
 * formats; references inside the range follow the rows they point at, and a
 * reference to a removed row becomes #REF!. Formulas are compared by their
 * calculated value because that is what the worksheet model stores as the value.
 */
export async function removeDuplicateRows(context: ToolContext, request: DedupeRequest = {}): Promise<DedupeOutcome> {
  const { target, rect } = resolveRange(context, request.range)
  const grid = readGrid(target.sheet, rect)
  const width = rect.endColumn - rect.startColumn + 1
  const hasHeaders = request.hasHeaders ?? guessHeaders(target, rect)
  const columns = request.columns ?? Array.from({ length: width }, (_, i) => i)
  if (!columns.length) fail('Choose at least one column to compare.')
  if (columns.some((column) => !Number.isInteger(column) || column < 0 || column >= width)) fail('A chosen column is outside the range.')

  const result = removeDuplicates(grid, { columns, hasHeaders, caseSensitive: request.caseSensitive, trim: request.trim })
  const outcome: DedupeOutcome = { removed: result.removed.length, unique: result.unique, message: dedupeMessage(result), range: rect }
  if (!result.removed.length) return outcome

  const cells = readCells(target.sheet, rect)
  const formulas = readFormulas(context.engine, target, rect)
  // Where each row of the range ends up (as sheet rows); removed rows are absent.
  const destination = new Map<number, number>()
  result.keep.forEach((source, i) => destination.set(rect.startRow + source, rect.startRow + i))
  const remap = (row: number, column: number) => {
    if (row < rect.startRow || row > rect.endRow || column < rect.startColumn || column > rect.endColumn) return undefined
    const to = destination.get(row)
    return to === undefined ? null : { row: to, column }
  }
  const matrix: CellMatrix = {}
  for (let i = 0; i < grid.length; i++) {
    const source = i < result.keep.length ? result.keep[i] : -1
    const line: Record<number, ReturnType<typeof wholeCell>> = {}
    for (let c = 0; c < width; c++) {
      const formula = source < 0 ? null : formulas[source][c]
      const rewritten = formula ? remapReferences(formula, remap) : null
      // A row that stays put is rewritten only where a formula of its own points at a row that moved.
      if (source === i && rewritten === formula) continue
      const cell = source < 0 ? null : wholeCell(cells[source][c])
      if (cell && rewritten) {
        cell.f = rewritten
        cell.si = null
      }
      line[rect.startColumn + c] = cell
    }
    if (Object.keys(line).length) matrix[rect.startRow + i] = line
  }
  await transaction(context.engine, target.unitId, () => setCells(context.engine, target, matrix, true))
  select(context.engine, target, { ...rect, endRow: rect.startRow + result.keep.length - 1 })
  return outcome
}
