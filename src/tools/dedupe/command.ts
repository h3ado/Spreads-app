import type { Rect } from '../shared/cells'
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
 * formats; relative references in their formulas are shifted by the distance
 * each row moved, as when cells are moved. Formulas are compared by their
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
  const engine = context.engine.univerAPI.getFormula()
  const matrix: CellMatrix = {}
  for (let i = 0; i < grid.length; i++) {
    const source = i < result.keep.length ? result.keep[i] : -1
    if (source === i) continue
    const line: Record<number, ReturnType<typeof wholeCell>> = {}
    for (let c = 0; c < width; c++) {
      const cell = source < 0 ? null : wholeCell(cells[source][c])
      const formula = source < 0 ? null : formulas[source][c]
      if (cell && formula) {
        cell.f = engine.moveFormulaRefOffset(formula, 0, i - source)
        cell.si = null
      }
      line[rect.startColumn + c] = cell
    }
    matrix[rect.startRow + i] = line
  }
  await transaction(context.engine, target.unitId, () => setCells(context.engine, target, matrix, true))
  select(context.engine, target, { ...rect, endRow: rect.startRow + result.keep.length - 1 })
  return outcome
}
