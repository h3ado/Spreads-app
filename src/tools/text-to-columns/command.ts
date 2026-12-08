import type { ICellData } from '@univerjs/presets'
import { isBlank, parseRect, type Raw, type Rect } from '../shared/cells'
import { type RangeInput, requireTarget, resolveRange, type ToolContext } from '../shared/context'
import { type CellMatrix, clampRect, fail, rawOf, selectionOf, select, setCells, type Target, transaction, valueCell } from '../shared/sheet'
import { type SplitOptions, textToColumns } from './logic'

export interface TextToColumnsRequest {
  /** One column of cells. Defaults to the selection, or the run of filled cells around the active cell. */
  range?: RangeInput
  options: SplitOptions
  /** Top-left cell of the result. Defaults to the first cell of the range, as in Excel. */
  destination?: string
  /** Proceed even though filled cells will be replaced. */
  overwrite?: boolean
}

export interface TextToColumnsOutcome {
  /** True when nothing was changed because filled cells are in the way and `overwrite` was not set. */
  needsConfirmation: boolean
  /** How many filled cells would be (or were) replaced, not counting the source cells themselves. */
  overwritten: number
  rows: number
  columns: number
  range: Rect
}

/** The column the tool works on when the user has only a cell selected: the filled cells above and below it. */
export function sourceColumn(context: ToolContext): { target: Target; rect: Rect } | null {
  const target = requireTarget(context)
  const selection = selectionOf(context.engine)
  if (!selection) return null
  if (selection.startRow !== selection.endRow) {
    const used = target.sheet.getCellMatrix().getDataRange()
    return { target, rect: { ...selection, endRow: Math.max(selection.startRow, Math.min(selection.endRow, used.endRow)), endColumn: selection.startColumn } }
  }
  const column = selection.startColumn
  const filled = (row: number) => !isBlank(rawOf(target.sheet.getCellRaw(row, column)))
  let start = selection.startRow
  let end = selection.startRow
  while (start > 0 && filled(start - 1)) start -= 1
  while (end < target.sheet.getRowCount() - 1 && filled(end + 1)) end += 1
  return { target, rect: { startRow: start, endRow: end, startColumn: column, endColumn: column } }
}

/** Empties a cell's content but leaves its formatting. */
const CLEARED: ICellData = { v: null, f: null, si: null, p: null }

export async function splitTextToColumns(context: ToolContext, request: TextToColumnsRequest): Promise<TextToColumnsOutcome> {
  const { target, rect } = request.range === undefined
    ? sourceColumn(context) ?? fail('Select the column of text to split.')
    : resolveRange(context, request.range, { expand: false })
  if (rect.startColumn !== rect.endColumn) fail('Text to Columns works on one column at a time. Select a single column.')

  let destination = { row: rect.startRow, column: rect.startColumn }
  if (request.destination) {
    const parsed = parseRect(request.destination) ?? fail(`"${request.destination}" is not a valid destination cell.`)
    if (parsed.sheet !== undefined && parsed.sheet.toLowerCase() !== target.sheet.getName().toLowerCase()) fail('The destination must be on the same sheet as the text.')
    destination = { row: parsed.startRow, column: parsed.startColumn }
  }

  const values: Raw[] = []
  for (let r = rect.startRow; r <= rect.endRow; r++) values.push(rawOf(target.sheet.getCellRaw(r, rect.startColumn)))
  const result = textToColumns(values, request.options)
  const block: Rect = {
    startRow: destination.row,
    endRow: destination.row + values.length - 1,
    startColumn: destination.column,
    endColumn: destination.column + Math.max(1, result.width) - 1,
  }
  if (!clampRect(target.sheet, block) || block.endRow >= target.sheet.getRowCount() || block.endColumn >= target.sheet.getColumnCount()) {
    fail('The result does not fit on the sheet from that destination.')
  }

  const isSource = (row: number, column: number) => column === rect.startColumn && row >= rect.startRow && row <= rect.endRow
  const matrix: CellMatrix = {}
  let overwritten = 0
  result.rows.forEach((cells, i) => {
    const row = destination.row + i
    const line: Record<number, ICellData | null> = {}
    cells.forEach((cell, j) => {
      const column = destination.column + j
      if (!isSource(row, column) && !isBlank(rawOf(target.sheet.getCellRaw(row, column)))) overwritten += 1
      line[column] = valueCell(cell.value, { text: cell.text, format: cell.format }) ?? CLEARED
    })
    // A source cell that received no field (all its fields were skipped, or the result starts elsewhere) keeps its text only when the result goes elsewhere.
    if (destination.row === rect.startRow && destination.column === rect.startColumn && !cells.length && !isBlank(values[i])) line[rect.startColumn] = CLEARED
    if (Object.keys(line).length) matrix[row] = line
  })

  const outcome: TextToColumnsOutcome = { needsConfirmation: false, overwritten, rows: values.length, columns: result.width, range: block }
  if (overwritten > 0 && !request.overwrite) return { ...outcome, needsConfirmation: true }
  await transaction(context.engine, target.unitId, () => setCells(context.engine, target, matrix))
  select(context.engine, target, block)
  return outcome
}
