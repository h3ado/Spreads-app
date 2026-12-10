/**
 * Restyling cells as plain Univer mutations, so a feature can put the cell
 * changes and its own resource change into one undo step.
 */
import type { IStyleData, Workbook, Worksheet } from '@univerjs/presets'
import type { Mutation } from './store'

const SET_RANGE_VALUES_MUTATION = 'sheet.mutation.set-range-values'

export interface CellBox {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

/** Most cells one style change touches; whole-column selections are clipped to the used area first. */
export const MAX_STYLED_CELLS = 200_000

/** The range clipped to the sheet's used area (plus the range's own first row/column), for full-row/column selections. */
export function clipToUsed(sheet: Worksheet, range: CellBox): CellBox {
  const lastRow = Math.max(sheet.getLastRowWithContent?.() ?? 0, range.startRow)
  const lastColumn = Math.max(sheet.getLastColumnWithContent?.() ?? 0, range.startColumn)
  const bigRows = range.endRow - range.startRow > 5000
  const bigColumns = range.endColumn - range.startColumn > 200
  return {
    startRow: range.startRow,
    endRow: bigRows ? Math.min(range.endRow, lastRow) : range.endRow,
    startColumn: range.startColumn,
    endColumn: bigColumns ? Math.min(range.endColumn, lastColumn) : range.endColumn,
  }
}

export function styleOf(workbook: Workbook, sheet: Worksheet, row: number, column: number): IStyleData | null {
  const cell = sheet.getCellRaw(row, column)
  if (!cell?.s) return null
  return (workbook.getStyles().getStyleByCell(cell) as IStyleData | null | undefined) ?? null
}

/**
 * Mutations that give each cell `change(currentStyle)`; cells for which it
 * returns `undefined` are left alone. Null clears the formatting.
 */
export function restyleCells(
  workbook: Workbook,
  sheet: Worksheet,
  cells: Iterable<[number, number]>,
  change: (current: IStyleData | null, row: number, column: number) => IStyleData | null | undefined,
): { redo: Mutation[]; undo: Mutation[]; count: number } {
  const redoValue: Record<number, Record<number, { s: IStyleData | null }>> = {}
  const undoValue: Record<number, Record<number, { s: IStyleData | null }>> = {}
  let count = 0
  for (const [row, column] of cells) {
    const before = styleOf(workbook, sheet, row, column)
    const after = change(before, row, column)
    if (after === undefined || JSON.stringify(after) === JSON.stringify(before)) continue
    ;(redoValue[row] ??= {})[column] = { s: after }
    ;(undoValue[row] ??= {})[column] = { s: before }
    count++
  }
  if (!count) return { redo: [], undo: [], count }
  const base = { unitId: workbook.getUnitId(), subUnitId: sheet.getSheetId(), isOverrideStyle: true }
  return {
    redo: [{ id: SET_RANGE_VALUES_MUTATION, params: { ...base, cellValue: redoValue } }],
    undo: [{ id: SET_RANGE_VALUES_MUTATION, params: { ...base, cellValue: undoValue } }],
    count,
  }
}

/** Every cell of the boxes, row by row (duplicates removed), at most `limit`. */
export function* cellsOf(boxes: CellBox[], limit = MAX_STYLED_CELLS): Generator<[number, number]> {
  const seen = new Set<string>()
  let n = 0
  for (const box of boxes) {
    for (let row = box.startRow; row <= box.endRow; row++) {
      for (let column = box.startColumn; column <= box.endColumn; column++) {
        const key = `${row},${column}`
        if (seen.has(key)) continue
        seen.add(key)
        if (++n > limit) return
        yield [row, column]
      }
    }
  }
}

/** Every stored cell of a sheet. */
export function* storedCells(sheet: Worksheet): Generator<[number, number]> {
  const matrix = sheet.getCellMatrix()
  const rows: Array<[number, number]> = []
  matrix.forValue((row, column) => {
    rows.push([row, column])
  })
  yield* rows
}
