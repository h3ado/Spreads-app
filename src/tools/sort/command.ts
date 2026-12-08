import type { ICellData } from '@univerjs/presets'
import { type Raw, type Rect, remapReferences } from '../shared/cells'
import { type RangeInput, requireTarget, resolveRange, type ToolContext } from '../shared/context'
import { type CellMatrix, fail, guessHeaders, rawOf, readCells, readFormulas, runCommand, select, setCells, type Target, transaction, wholeCell } from '../shared/sheet'
import { isIdentity, type SortLevel, sortOrder } from './logic'

export interface SortRequest {
  range?: RangeInput
  /** `rows` sorts top to bottom (the usual sort); `columns` sorts left to right by the values of a row. */
  orientation?: 'rows' | 'columns'
  /** Ignored when sorting left to right. */
  hasHeaders?: boolean
  /** `index` is the key column (or, left to right, the key row) relative to the range. */
  levels: SortLevel[]
  caseSensitive?: boolean
}

export interface SortOutcome {
  moved: number
  range: Rect
}

const REORDER_RANGE = 'sheet.command.reorder-range'

function colorsOf(target: Target, row: number, column: number): { fill: string | null; font: string | null } {
  const style = target.workbook.getStyles().getStyleByCell(target.sheet.getCellRaw(row, column))
  return { fill: style?.bg?.rgb ?? null, font: style?.cl?.rgb ?? null }
}

/**
 * Sorts by value, custom list, fill colour or font colour. Rows are moved with
 * Univer's own reorder command (the one its sort uses), so formats travel with
 * the cells; a left-to-right sort rewrites the block column by column, and
 * references inside the block follow the column they point at.
 */
export async function sortRange(context: ToolContext, request: SortRequest): Promise<SortOutcome> {
  const { target, rect } = resolveRange(context, request.range)
  if (!request.levels.length) fail('Add at least one sort level.')
  const byColumns = request.orientation === 'columns'
  const hasHeaders = !byColumns && (request.hasHeaders ?? guessHeaders(target, rect))
  const firstRow = rect.startRow + (hasHeaders ? 1 : 0)
  const width = rect.endColumn - rect.startColumn + 1
  const height = rect.endRow - firstRow + 1
  const keyLimit = byColumns ? rect.endRow - rect.startRow + 1 : width
  if (request.levels.some((level) => !Number.isInteger(level.index) || level.index < 0 || level.index >= keyLimit)) fail('A sort level refers to a row or column outside the range.')
  const records = byColumns ? width : height
  if (records < 2) return { moved: 0, range: rect }

  // Keys are read only for the columns (rows) that some level uses.
  const used = [...new Set(request.levels.map((level) => level.index))]
  const values: Raw[][] = []
  const fills: (string | null)[][] = []
  const fonts: (string | null)[][] = []
  for (let i = 0; i < records; i++) {
    const v: Raw[] = []
    const fill: (string | null)[] = []
    const font: (string | null)[] = []
    for (const key of used) {
      const row = byColumns ? rect.startRow + key : firstRow + i
      const column = byColumns ? rect.startColumn + i : rect.startColumn + key
      v[key] = rawOf(target.sheet.getCellRaw(row, column))
      const colors = colorsOf(target, row, column)
      fill[key] = colors.fill
      font[key] = colors.font
    }
    values.push(v)
    fills.push(fill)
    fonts.push(font)
  }
  const order = sortOrder({ values, fills, fonts }, request.levels, { caseSensitive: request.caseSensitive })
  if (isIdentity(order)) return { moved: 0, range: rect }
  const moved = order.filter((source, i) => source !== i).length

  if (!byColumns) {
    const map: Record<number, number> = {}
    order.forEach((source, i) => (map[firstRow + i] = firstRow + source))
    await transaction(context.engine, target.unitId, () => runCommand(context.engine, REORDER_RANGE, {
      unitId: target.unitId,
      subUnitId: target.subUnitId,
      range: { ...rect, startRow: firstRow },
      order: map,
    }))
  } else {
    const cells = readCells(target.sheet, rect)
    const formulas = readFormulas(context.engine, target, rect)
    // Where each column of the range ends up; references inside the range follow their column.
    const destination = new Map<number, number>()
    order.forEach((source, i) => destination.set(rect.startColumn + source, rect.startColumn + i))
    const remap = (row: number, column: number) => {
      if (row < rect.startRow || row > rect.endRow || column < rect.startColumn || column > rect.endColumn) return undefined
      return { row, column: destination.get(column) ?? column }
    }
    const matrix: CellMatrix = {}
    cells.forEach((line, r) => {
      const next: Record<number, ICellData | null> = {}
      order.forEach((source, i) => {
        const formula = formulas[r][source]
        const rewritten = formula ? remapReferences(formula, remap) : null
        if (source === i && rewritten === formula) return
        const cell = wholeCell(line[source])
        if (cell && rewritten) (cell.f = rewritten, cell.si = null)
        next[rect.startColumn + i] = cell
      })
      if (Object.keys(next).length) matrix[rect.startRow + r] = next
    })
    await transaction(context.engine, target.unitId, () => setCells(context.engine, target, matrix, true))
  }
  select(context.engine, target, rect)
  return { moved, range: rect }
}

/** Saves the user's custom sort lists in the workbook. */
export async function saveCustomLists(context: ToolContext, lists: string[][]): Promise<void> {
  const target = requireTarget(context)
  const clean = lists.map((list) => list.map((item) => item.trim()).filter((item) => item !== '')).filter((list) => list.length > 0)
  await transaction(context.engine, target.unitId, () => context.state.set(target, 'customLists', clean))
}
