import type { ICellData } from '@univerjs/presets'
import { columnName, expandRegion, isBlank, parseNumber, type Raw, type Rect, textOf } from '../shared/cells'
import { requireTarget, type ToolContext } from '../shared/context'
import { type CellMatrix, fail, rawOf, selectionOf, select, setCells, type Target, transaction, valueCell } from '../shared/sheet'
import { describeProgram, flashFill, type FlashFillResult } from './logic'

export interface FlashFillOutcome {
  /** False when no pattern explains the examples; nothing was changed. */
  filled: boolean
  count: number
  message: string
  range: Rect | null
}

/** At most this many columns beside the examples are offered to the synthesiser as sources. */
const MAX_SOURCES = 8

/**
 * Text of a source cell as the user sees it: a formatted number or date shows
 * its formatted text (so "1/5/2024" can be re-arranged), an unformatted number its full digits.
 */
function sourceText(target: Target, display: string | undefined, row: number, column: number): string {
  const cell = target.sheet.getCellRaw(row, column)
  const raw = rawOf(cell)
  if (typeof raw !== 'number') return textOf(raw)
  const pattern = target.workbook.getStyles().getStyleByCell(cell)?.n?.pattern
  return pattern && pattern !== 'General' && display ? display : String(raw)
}

/**
 * Fills the column of the active cell from the examples already typed in it,
 * using the other columns of the surrounding block as input.
 */
export async function flashFillColumn(context: ToolContext): Promise<FlashFillOutcome> {
  const target = requireTarget(context)
  const selection = selectionOf(context.engine) ?? fail('Select a cell in the column to fill.')
  const column = selection.startColumn
  const { sheet } = target
  const active = { startRow: selection.startRow, endRow: selection.startRow, startColumn: column, endColumn: column }
  const filled = (r: number, c: number) => !isBlank(rawOf(sheet.getCellRaw(r, c)))
  const region = expandRegion(filled, active, sheet.getRowCount(), sheet.getColumnCount())
  const none = (message: string): FlashFillOutcome => ({ filled: false, count: 0, message, range: null })

  let sourceColumns: number[] = []
  for (let c = region.startColumn; c <= region.endColumn; c++) if (c !== column) sourceColumns.push(c)
  if (!sourceColumns.length) return none('Flash Fill needs data next to the column you are filling.')
  // Nearest columns first: they are the likeliest inputs, and the list is capped.
  sourceColumns = sourceColumns.sort((a, b) => Math.abs(a - column) - Math.abs(b - column) || a - b).slice(0, MAX_SOURCES).sort((a, b) => a - b)

  const fSheet = context.engine.univerAPI.getActiveWorkbook()?.getSheetBySheetId(target.subUnitId)
  const height = region.endRow - region.startRow + 1
  const display = fSheet?.getRange(region.startRow, region.startColumn, height, region.endColumn - region.startColumn + 1).getDisplayValues() ?? []
  const sources: string[][] = []
  const examples: (string | null)[] = []
  const exampleValues: Raw[] = []
  for (let i = 0; i < height; i++) {
    const row = region.startRow + i
    sources.push(sourceColumns.map((c) => sourceText(target, display[i]?.[c - region.startColumn], row, c)))
    const example = rawOf(sheet.getCellRaw(row, column))
    exampleValues.push(example)
    examples.push(isBlank(example) ? null : textOf(example))
  }
  if (examples.every((example) => example === null)) return none('Type one or two examples of the result you want in this column, then run Flash Fill again.')

  let offset = 0
  let result: FlashFillResult | null = flashFill({ sources, examples })
  if (!result && examples[0] !== null && examples.filter((e) => e !== null).length > 1) {
    // The first row may be headings ("Name" above "First") rather than an example; try again without it.
    result = flashFill({ sources: sources.slice(1), examples: examples.slice(1) })
    offset = 1
  }
  if (!result) return none('Flash Fill found no pattern that explains your examples and fills every remaining row. Nothing was changed.')

  // Results are numbers only when every example the user typed was a number.
  const numeric = exampleValues.slice(offset).every((value) => isBlank(value) || typeof value === 'number')
  const matrix: CellMatrix = {}
  for (const index of result.filled) {
    const text = result.outputs[index]
    if (text === null) continue
    const number = numeric ? parseNumber(text) : null
    const cell: ICellData | null = number !== null ? valueCell(number) : valueCell(text)
    if (cell) matrix[region.startRow + offset + index] = { [column]: cell }
  }
  await transaction(context.engine, target.unitId, () => setCells(context.engine, target, matrix))
  const range: Rect = { startRow: region.startRow + offset, endRow: region.endRow, startColumn: column, endColumn: column }
  select(context.engine, target, range)
  const count = result.filled.length
  return { filled: true, count, message: `Flash Fill filled ${count} cell${count === 1 ? '' : 's'} using: ${describeProgram(result.program, sourceColumns.map((c) => `column ${columnName(c)}`))}.`, range }
}
