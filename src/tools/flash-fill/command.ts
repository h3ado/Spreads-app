import type { ICellData } from '@univerjs/presets'
import { columnName, expandRegion, isBlank, parseNumber, type Raw, type Rect, textOf } from '../shared/cells'
import { requireTarget, type ToolContext } from '../shared/context'
import { type CellMatrix, fail, rawOf, selectionOf, select, setCells, type Target, transaction, valueCell } from '../shared/sheet'
import { describeProgram, flashFillCandidates, type FlashFillResult } from './logic'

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

/** What Flash Fill would do in one column: the programs that fit, best first, ready to preview or apply. */
export interface FlashFillPlan {
  unitId: string
  subUnitId: string
  column: number
  /** Sheet row of `results[i].outputs[0]`. */
  firstRow: number
  lastRow: number
  results: FlashFillResult[]
  /** Results are written as numbers (every example typed was a number). */
  numeric: boolean
  /** Names of the source columns, for describing a program. */
  sourceNames: string[]
}

/** How many programs a plan offers at most. */
const ALTERNATIVES = 4

/**
 * Works out what Flash Fill would write in a column, from the examples already typed in it and the
 * other columns of the surrounding block. Changes nothing. Returns a message when there is no plan.
 * @param at the cell whose column is filled; the active cell when omitted
 */
export function planFlashFill(context: ToolContext, at?: { row: number; column: number }): FlashFillPlan | { message: string } {
  const target = requireTarget(context)
  const selection = at ? { startRow: at.row, endRow: at.row, startColumn: at.column, endColumn: at.column } : selectionOf(context.engine) ?? fail('Select a cell in the column to fill.')
  const column = selection.startColumn
  const { sheet } = target
  const active = { startRow: selection.startRow, endRow: selection.startRow, startColumn: column, endColumn: column }
  const filled = (r: number, c: number) => !isBlank(rawOf(sheet.getCellRaw(r, c)))
  const region = expandRegion(filled, active, sheet.getRowCount(), sheet.getColumnCount())

  let sourceColumns: number[] = []
  for (let c = region.startColumn; c <= region.endColumn; c++) if (c !== column) sourceColumns.push(c)
  if (!sourceColumns.length) return { message: 'Flash Fill needs data next to the column you are filling.' }
  // Nearest columns first: they are the likeliest inputs, and the list is capped.
  sourceColumns = sourceColumns.sort((a, b) => Math.abs(a - column) - Math.abs(b - column) || a - b).slice(0, MAX_SOURCES).sort((a, b) => a - b)

  const fSheet = context.engine.univerAPI.getWorkbook(target.unitId)?.getSheetBySheetId(target.subUnitId)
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
  if (examples.every((example) => example === null)) return { message: 'Type one or two examples of the result you want in this column, then run Flash Fill again.' }

  let offset = 0
  let results = flashFillCandidates({ sources, examples }, { alternatives: ALTERNATIVES })
  if (!results.length && examples[0] !== null && examples.filter((e) => e !== null).length > 1) {
    // The first row may be headings ("Name" above "First") rather than an example; try again without it.
    results = flashFillCandidates({ sources: sources.slice(1), examples: examples.slice(1) }, { alternatives: ALTERNATIVES })
    offset = 1
  }
  if (!results.length) return { message: 'Flash Fill found no pattern that explains your examples and fills every remaining row. Nothing was changed.' }
  return {
    unitId: target.unitId,
    subUnitId: target.subUnitId,
    column,
    firstRow: region.startRow + offset,
    lastRow: region.endRow,
    results,
    // Results are numbers only when every example the user typed was a number.
    numeric: exampleValues.slice(offset).every((value) => isBlank(value) || typeof value === 'number'),
    sourceNames: sourceColumns.map((c) => `column ${columnName(c)}`),
  }
}

/** The cells a plan's chosen program would write, by sheet row. */
export function planCells(plan: FlashFillPlan, choice = 0): Map<number, string> {
  const result = plan.results[choice] ?? plan.results[0]
  const cells = new Map<number, string>()
  for (const index of result.filled) {
    const text = result.outputs[index]
    if (text !== null) cells.set(plan.firstRow + index, text)
  }
  return cells
}

export function describePlan(plan: FlashFillPlan, choice = 0): string {
  return describeProgram((plan.results[choice] ?? plan.results[0]).program, plan.sourceNames)
}

/** Writes a plan's chosen program into its column as one undo step, and selects what was filled. */
export async function applyFlashFillPlan(context: ToolContext, plan: FlashFillPlan, choice = 0): Promise<FlashFillOutcome> {
  const workbook = context.engine.univerAPI.getWorkbook(plan.unitId)?.getWorkbook()
  const sheet = workbook?.getSheetBySheetId(plan.subUnitId)
  if (!workbook || !sheet) return { filled: false, count: 0, message: 'The sheet is no longer open.', range: null }
  const target: Target = { workbook, sheet, unitId: plan.unitId, subUnitId: plan.subUnitId }
  const matrix: CellMatrix = {}
  const cells = planCells(plan, choice)
  for (const [row, text] of cells) {
    const number = plan.numeric ? parseNumber(text) : null
    const cell: ICellData | null = number !== null ? valueCell(number) : valueCell(text)
    if (cell) matrix[row] = { [plan.column]: cell }
  }
  await transaction(context.engine, target.unitId, () => setCells(context.engine, target, matrix))
  const range: Rect = { startRow: plan.firstRow, endRow: plan.lastRow, startColumn: plan.column, endColumn: plan.column }
  select(context.engine, target, range)
  const count = cells.size
  return { filled: true, count, message: `Flash Fill filled ${count} cell${count === 1 ? '' : 's'} using: ${describePlan(plan, choice)}.`, range }
}

/**
 * Fills the column of the active cell from the examples already typed in it,
 * using the other columns of the surrounding block as input.
 */
export async function flashFillColumn(context: ToolContext): Promise<FlashFillOutcome> {
  const plan = planFlashFill(context)
  if ('message' in plan) return { filled: false, count: 0, message: plan.message, range: null }
  return applyFlashFillPlan(context, plan)
}
