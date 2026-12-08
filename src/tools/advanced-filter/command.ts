import type { ICellData } from '@univerjs/presets'
import { parseRect, type Rect } from '../shared/cells'
import { type RangeInput, requireTarget, resolveRange, type ToolContext } from '../shared/context'
import { type CellMatrix, fail, isRawHidden, rawOf, readCells, readFormulas, readGrid, select, setCells, setHidden, type Target, targetOf, transaction, wholeCell } from '../shared/sheet'
import { normalize, type Run } from '../outline/logic'
import { advancedFilter, compileCriteria, formulaConditions, outputColumns } from './logic'

export interface AdvancedFilterRequest {
  /** The list, headings included. Defaults to the data region around the selection. */
  list?: RangeInput
  /** Criteria range, headings included. Without one, every row passes (useful with `unique`). */
  criteria?: string
  /** Hide the rows that fail, or copy the rows that pass somewhere else. */
  action?: 'inPlace' | 'copy'
  /** Top-left cell of the copy. If its row already holds some of the list's headings, only those columns are copied. */
  copyTo?: string
  unique?: boolean
}

export interface AdvancedFilterOutcome {
  matched: number
  total: number
  message: string
}

function toSpans(rows: number[]): Array<[number, number]> {
  const spans: Array<[number, number]> = []
  for (const row of rows) {
    const last = spans[spans.length - 1]
    if (last && last[1] + 1 === row) last[1] = row
    else spans.push([row, row])
  }
  return spans
}

/**
 * Evaluates computed criteria. Such a formula is written for the first data
 * row; for every other row its relative references are shifted down by the
 * row's distance and the result is calculated by the formula engine without
 * touching the sheet.
 */
async function evaluateFormulas(
  context: ToolContext,
  target: Target,
  dataRows: number,
  formulas: Array<{ row: number; column: number; text: string }>,
): Promise<Map<string, boolean[]>> {
  const results = new Map<string, boolean[]>()
  if (!formulas.length || !dataRows) return results
  const engine = context.engine.univerAPI.getFormula()
  const batch: string[] = []
  for (const formula of formulas) {
    for (let d = 0; d < dataRows; d++) batch.push(d === 0 ? formula.text : engine.moveFormulaRefOffset(formula.text, 0, d))
  }
  const answer = await engine.executeFormulas({ [target.unitId]: { [target.subUnitId]: { 0: { 0: batch } } } }, 60000)
  const items = answer[target.unitId]?.[target.subUnitId]?.[0]?.[0] ?? []
  formulas.forEach((formula, f) => {
    const flags: boolean[] = []
    for (let d = 0; d < dataRows; d++) {
      let value = items[f * dataRows + d]?.value
      if (Array.isArray(value)) value = value[0]?.[0] ?? null
      // Like Excel: TRUE or any non-zero number passes; text, errors and blanks do not.
      flags.push(value === true || (typeof value === 'number' && value !== 0) || (typeof value === 'string' && value.toUpperCase() === 'TRUE'))
    }
    results.set(`${formula.row}:${formula.column}`, flags)
  })
  return results
}

/** Shows the rows a previous in-place advanced filter hid. Must run inside a transaction. */
function showFiltered(context: ToolContext, target: Target): number {
  const hidden = context.state.sheet(target.unitId, target.subUnitId).filterHidden ?? []
  // Only rows that are still hidden are shown; the user may have shown or deleted some since.
  const rows: number[] = []
  for (const [start, end] of hidden) for (let r = start; r <= end; r++) if (r < target.sheet.getRowCount() && isRawHidden(target.sheet, 'row', r)) rows.push(r)
  setHidden(context.engine, target, 'row', toSpans(rows), false)
  if (hidden.length) context.state.set(target, 'filterHidden', null)
  return rows.length
}

export async function runAdvancedFilter(context: ToolContext, request: AdvancedFilterRequest = {}): Promise<AdvancedFilterOutcome> {
  const { target, rect } = resolveRange(context, request.list)
  if (rect.endRow <= rect.startRow) fail('The list needs a heading row and at least one row of data.')
  const list = readGrid(target.sheet, rect)
  const dataRows = list.length - 1

  let compiled = null
  let formulaResults = new Map<string, boolean[]>()
  if (request.criteria?.trim()) {
    const parsed = parseRect(request.criteria) ?? fail(`"${request.criteria}" is not a valid criteria range.`)
    const criteriaTarget = parsed.sheet === undefined ? target : targetOf(context.engine, parsed.sheet) ?? fail(`There is no sheet named "${parsed.sheet}".`)
    const criteriaFormulas = readFormulas(context.engine, criteriaTarget, parsed)
    compiled = compileCriteria(readGrid(criteriaTarget.sheet, parsed), list[0], criteriaFormulas)
    if (compiled.errors.length) fail(compiled.errors[0])
    const needed = formulaConditions(compiled).map(({ row, column }) => ({ row, column, text: criteriaFormulas[row][column] as string }))
    formulaResults = await evaluateFormulas(context, target, dataRows, needed)
  }

  const action = request.action ?? 'inPlace'
  let columns: number[] | undefined
  let destination: { target: Target; row: number; column: number } | null = null
  if (action === 'copy') {
    const parsed = parseRect(request.copyTo ?? '') ?? fail('Enter the cell to copy the result to.')
    const destinationTarget = parsed.sheet === undefined ? target : targetOf(context.engine, parsed.sheet) ?? fail(`There is no sheet named "${parsed.sheet}".`)
    destination = { target: destinationTarget, row: parsed.startRow, column: parsed.startColumn }
    // Headings typed in the destination's first row choose and order the columns, as in Excel.
    const single = parsed.startColumn === parsed.endColumn && parsed.startRow === parsed.endRow
    const typed = single ? chosenRun(destinationTarget, parsed) : readGrid(destinationTarget.sheet, { ...parsed, endRow: parsed.startRow })[0]
    const chosen = outputColumns(list[0], typed)
    if (!Array.isArray(chosen)) fail(chosen.error)
    columns = chosen
  }

  const matches = advancedFilter(list, compiled, {
    unique: request.unique,
    uniqueColumns: columns,
    formulaResult: (dataRow, row, column) => formulaResults.get(`${row}:${column}`)?.[dataRow - 1] ?? false,
  })
  const outcome: AdvancedFilterOutcome = {
    matched: matches.length,
    total: dataRows,
    message: `${matches.length} of ${dataRows} record${dataRows === 1 ? '' : 's'} found.`,
  }

  if (destination && columns) {
    const output = destination
    const picked = columns
    const height = matches.length + 1
    if (output.row + height > output.target.sheet.getRowCount() || output.column + picked.length > output.target.sheet.getColumnCount()) fail('The result does not fit on the sheet from that cell.')
    const overlaps = output.target.subUnitId === target.subUnitId
      && output.row <= rect.endRow && output.row + height - 1 >= rect.startRow
      && output.column <= rect.endColumn && output.column + picked.length - 1 >= rect.startColumn
    if (overlaps) fail('The copy would overwrite the list itself. Choose a destination outside the list.')
    const cells = readCells(target.sheet, rect)
    const matrix: CellMatrix = {}
    ;[0, ...matches].forEach((source, i) => {
      const line: Record<number, ICellData | null> = {}
      picked.forEach((column, j) => {
        const cell = wholeCell(cells[source][column])
        // The copy holds values, not formulas: a formula moved elsewhere would point at the wrong cells.
        if (cell) (cell.f = null, cell.si = null)
        line[output.column + j] = cell
      })
      matrix[output.row + i] = line
    })
    await transaction(context.engine, output.target.unitId, () => setCells(context.engine, output.target, matrix, true))
    if (output.target.subUnitId === target.subUnitId) {
      select(context.engine, output.target, { startRow: output.row, endRow: output.row + height - 1, startColumn: output.column, endColumn: output.column + picked.length - 1 })
    }
    return outcome
  }

  const keep = new Set(matches)
  await transaction(context.engine, target.unitId, () => {
    showFiltered(context, target)
    const hide: number[] = []
    // Rows already hidden by hand or by an outline are left alone, so Clear will not reveal them.
    for (let r = 1; r < list.length; r++) if (!keep.has(r) && !isRawHidden(target.sheet, 'row', rect.startRow + r)) hide.push(rect.startRow + r)
    const spans = toSpans(hide)
    setHidden(context.engine, target, 'row', spans, true)
    const runs: Run[] = normalize(spans.map(([start, end]): Run => [start, end, 1]))
    if (runs.length) context.state.set(target, 'filterHidden', runs)
  })
  return outcome
}

/** Headings typed to the right of a single destination cell, up to the first empty cell. */
function chosenRun(target: Target, cell: Rect) {
  const headings = []
  for (let c = cell.startColumn; c < target.sheet.getColumnCount(); c++) {
    const value = rawOf(target.sheet.getCellRaw(cell.startRow, c))
    if (value === null) break
    headings.push(value)
  }
  return headings
}

/** "Clear": shows every row an in-place advanced filter hid on the active sheet. */
export async function clearAdvancedFilter(context: ToolContext): Promise<{ shown: number }> {
  const target = requireTarget(context)
  let shown = 0
  await transaction(context.engine, target.unitId, () => {
    shown = showFiltered(context, target)
  })
  return { shown }
}
