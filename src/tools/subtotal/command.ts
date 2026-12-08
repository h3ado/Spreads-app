import type { ICellData } from '@univerjs/presets'
import type { Rect } from '../shared/cells'
import { type RangeInput, resolveRange, type ToolContext } from '../shared/context'
import { type CellMatrix, fail, formulaCell, isRawHidden, readFormulas, readGrid, runCommand, select, setCells, setHidden, type Target, transaction, valueCell } from '../shared/sheet'
import { outlineOf, setRowLevels } from '../outline/command'
import { mapLevels, reconcile } from '../outline/logic'
import { isGrouped, planSubtotals, type SubtotalFunction, subtotalRows } from './logic'

export interface SubtotalRequest {
  /** The list, headings included. Defaults to the data region around the selection. */
  range?: RangeInput
  /** Column whose changes start a new group, relative to the range. */
  groupBy: number
  function: SubtotalFunction
  /** Columns to subtotal, relative to the range. */
  columns: number[]
  /** Remove the subtotals already in the list first (Excel's default). */
  replace?: boolean
  /** Stored with the sheet; nothing prints yet, so it has no visible effect. */
  pageBreaks?: boolean
  summaryBelow?: boolean
  /** Sort by the group column first when its equal values are not next to each other. */
  sortFirst?: boolean
}

export interface SubtotalOutcome {
  /** True when nothing was changed because the list is not sorted and `sortFirst` was not given. */
  needsSort: boolean
  groups: number
  range: Rect
}

const INSERT_ROW = 'sheet.command.insert-row'
const REMOVE_ROWS = 'sheet.command.remove-row-by-range'
const SORT_RANGE = 'sheet.command.sort-range'

function blocks(rows: number[]): Array<[number, number]> {
  const found: Array<[number, number]> = []
  for (const row of rows) {
    const last = found[found.length - 1]
    if (last && last[1] + 1 === row) last[1] = row
    else found.push([row, row])
  }
  return found
}

/**
 * Deletes the subtotal rows of a list and its row outline. Returns the list's
 * range afterwards. Must run inside a transaction.
 */
async function stripSubtotals(context: ToolContext, target: Target, rect: Rect): Promise<Rect> {
  const formulas = readFormulas(context.engine, target, rect)
  const rows = subtotalRows(formulas).map((r) => rect.startRow + r)
  // Collapsed groups are opened first: the rows they hide must not stay hidden once the outline is gone.
  const outline = outlineOf(context, target)
  const cleared = reconcile({ ...outline.rows, levels: mapLevels(outline.rows.levels, rect.startRow, rect.endRow, () => 0) }, (i) => isRawHidden(target.sheet, 'row', i))
  setHidden(context.engine, target, 'row', cleared.show, false)
  context.state.set(target, 'outline', { ...outline, rows: cleared.axis })
  // Bottom-up, so earlier deletions do not move the rows still to delete.
  for (const [start, end] of blocks(rows).reverse()) {
    await runCommand(context.engine, REMOVE_ROWS, {
      unitId: target.unitId,
      subUnitId: target.subUnitId,
      range: { startRow: start, endRow: end, startColumn: 0, endColumn: target.sheet.getColumnCount() - 1 },
    })
  }
  return { ...rect, endRow: rect.endRow - rows.length }
}

/**
 * Inserts a `=SUBTOTAL()` row at each change in the group column, a grand
 * total, and the matching outline. Whole sheet rows are inserted, as in Excel,
 * through Univer's own insert command so formulas elsewhere keep pointing at the right cells.
 */
export async function addSubtotals(context: ToolContext, request: SubtotalRequest): Promise<SubtotalOutcome> {
  const { target, rect } = resolveRange(context, request.range)
  const width = rect.endColumn - rect.startColumn + 1
  if (rect.endRow <= rect.startRow) fail('Subtotals need a list with a heading row and at least one row of data.')
  if (!Number.isInteger(request.groupBy) || request.groupBy < 0 || request.groupBy >= width) fail('Choose the column to group by.')
  const columns = [...new Set(request.columns)].filter((c) => Number.isInteger(c) && c >= 0 && c < width)
  if (!columns.length) fail('Choose at least one column to subtotal.')
  const replace = request.replace ?? true
  const below = request.summaryBelow ?? true

  // Whether the list is sorted is judged on its data rows alone, without any subtotal rows already there.
  const existing = new Set(replace ? subtotalRows(readFormulas(context.engine, target, rect)) : [])
  const dataOnly = readGrid(target.sheet, rect).filter((_, r) => !existing.has(r))
  if (!isGrouped(dataOnly, request.groupBy) && request.sortFirst === undefined) return { needsSort: true, groups: 0, range: rect }

  let result: SubtotalOutcome = { needsSort: false, groups: 0, range: rect }
  await transaction(context.engine, target.unitId, async () => {
    const list = replace ? await stripSubtotals(context, target, rect) : rect
    if (request.sortFirst && !isGrouped(readGrid(target.sheet, list), request.groupBy)) {
      await runCommand(context.engine, SORT_RANGE, {
        unitId: target.unitId,
        subUnitId: target.subUnitId,
        range: { ...list, startRow: list.startRow + 1 },
        orderRules: [{ colIndex: list.startColumn + request.groupBy, type: 'asc' }],
        hasTitle: false,
      })
    }
    const grid = readGrid(target.sheet, list)
    const plan = planSubtotals(grid, { groupBy: request.groupBy, function: request.function, columns, summaryBelow: below }, { row: list.startRow, column: list.startColumn })
    const lastColumn = target.sheet.getColumnCount() - 1
    for (const row of plan.rows) {
      const at = list.startRow + row.at
      await runCommand(context.engine, INSERT_ROW, {
        unitId: target.unitId,
        subUnitId: target.subUnitId,
        // Direction 2 is "down": the new row takes its formats from the row above it.
        direction: 2,
        range: { startRow: at, endRow: at, startColumn: 0, endColumn: lastColumn },
      })
    }
    const matrix: CellMatrix = {}
    for (const row of plan.rows) {
      const line: Record<number, ICellData | null> = {}
      // The label would hide a subtotal placed in the group column itself, so the formula wins there.
      if (!(request.groupBy in row.formulas)) line[list.startColumn + request.groupBy] = valueCell(row.label, { bold: true })
      for (const [column, formula] of Object.entries(row.formulas)) line[list.startColumn + Number(column)] = { ...formulaCell(formula), s: { bl: 1 } }
      matrix[list.startRow + row.at] = line
    }
    setCells(context.engine, target, matrix)
    const block: Rect = { ...list, endRow: list.startRow + plan.height - 1 }
    setRowLevels(context, target, block.startRow, block.endRow, plan.levels, below)
    context.state.set(target, 'pageBreaks', request.pageBreaks === true)
    result = { needsSort: false, groups: plan.groups, range: block }
  })
  select(context.engine, target, result.range)
  return result
}

/** "Remove All": deletes every subtotal row of the list and its outline, leaving the data as it was. */
export async function removeSubtotals(context: ToolContext, range?: RangeInput): Promise<{ removed: number; range: Rect }> {
  const { target, rect } = resolveRange(context, range)
  const count = subtotalRows(readFormulas(context.engine, target, rect)).length
  if (!count) fail('There are no subtotals in this list.')
  let after = rect
  await transaction(context.engine, target.unitId, async () => {
    after = await stripSubtotals(context, target, rect)
    context.state.set(target, 'pageBreaks', false)
  })
  select(context.engine, target, after)
  return { removed: count, range: after }
}
