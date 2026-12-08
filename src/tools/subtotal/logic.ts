/** Subtotals: where the summary rows go, what they contain and how the result is outlined. */
import { columnName, fold, type Grid, isBlank, type Raw, textOf } from '../shared/cells'
import type { Run } from '../outline/logic'

export type SubtotalFunction = 'sum' | 'count' | 'average' | 'max' | 'min' | 'product' | 'countNumbers' | 'stdDev' | 'var'

export const SUBTOTAL_FUNCTIONS: Array<{ id: SubtotalFunction; label: string; number: number; suffix: string }> = [
  { id: 'sum', label: 'Sum', number: 9, suffix: 'Total' },
  { id: 'count', label: 'Count', number: 3, suffix: 'Count' },
  { id: 'average', label: 'Average', number: 1, suffix: 'Average' },
  { id: 'max', label: 'Max', number: 4, suffix: 'Max' },
  { id: 'min', label: 'Min', number: 5, suffix: 'Min' },
  { id: 'product', label: 'Product', number: 6, suffix: 'Product' },
  { id: 'countNumbers', label: 'Count Numbers', number: 2, suffix: 'Count' },
  { id: 'stdDev', label: 'StdDev', number: 7, suffix: 'StdDev' },
  { id: 'var', label: 'Var', number: 10, suffix: 'Var' },
]

export interface SubtotalOptions {
  /** Column (relative to the block) whose changes start a new group. */
  groupBy: number
  function: SubtotalFunction
  /** Columns (relative to the block) that get a subtotal formula. */
  columns: number[]
  /** Summary rows below their data (Excel's default) or above. */
  summaryBelow?: boolean
}

export interface SubtotalRow {
  /** Row of the result block (0 is the header) where this summary row is inserted. */
  at: number
  label: string
  /** Formula per block column. */
  formulas: Record<number, string>
  grand: boolean
}

export interface SubtotalPlan {
  /** Summary rows in ascending `at` order; inserting them in this order yields the result block. */
  rows: SubtotalRow[]
  /** Outline levels of the result block, relative to its first row. */
  levels: Run[]
  /** Number of rows of the result block, including the header. */
  height: number
  groups: number
}

function keyOf(value: Raw | undefined): string {
  if (isBlank(value)) return ''
  return typeof value === 'string' ? `s${fold(value)}` : `v${String(value)}`
}

/**
 * Whether equal keys are next to each other. Subtotals only make sense on such
 * data; otherwise the same key gets several subtotals, so the dialog offers to sort first.
 */
export function isGrouped(grid: Grid, column: number, hasHeaders = true): boolean {
  const seen = new Set<string>()
  let previous: string | null = null
  for (let r = hasHeaders ? 1 : 0; r < grid.length; r++) {
    const key = keyOf(grid[r][column])
    if (key === previous) continue
    if (seen.has(key)) return false
    seen.add(key)
    previous = key
  }
  return true
}

/**
 * Plans the subtotal rows for a block whose first row is its header.
 *
 * @param origin sheet position of the block's first cell, used to write the formulas' references
 */
export function planSubtotals(grid: Grid, options: SubtotalOptions, origin: { row: number; column: number } = { row: 0, column: 0 }): SubtotalPlan {
  const fn = SUBTOTAL_FUNCTIONS.find((f) => f.id === options.function) ?? SUBTOTAL_FUNCTIONS[0]
  const below = options.summaryBelow ?? true
  const dataRows = grid.length - 1
  if (dataRows < 1) return { rows: [], levels: [], height: grid.length, groups: 0 }

  // Stretches of equal keys, as [first, last] rows of the original block.
  const stretches: Array<[number, number]> = []
  for (let r = 1; r < grid.length; r++) {
    const last = stretches[stretches.length - 1]
    if (last && keyOf(grid[r][options.groupBy]) === keyOf(grid[last[0]][options.groupBy])) last[1] = r
    else stretches.push([r, r])
  }

  const formula = (column: number, first: number, last: number) => {
    const name = columnName(origin.column + column)
    return `=SUBTOTAL(${fn.number},${name}${origin.row + first + 1}:${name}${origin.row + last + 1})`
  }
  const formulasFor = (first: number, last: number) => Object.fromEntries(options.columns.map((column) => [column, formula(column, first, last)]))

  const rows: SubtotalRow[] = []
  const levels: Run[] = []
  // Result rows: the header, then (grand total when above), then each group with its summary row.
  let cursor = below ? 1 : 2
  const firstDetail = cursor
  stretches.forEach(([first, last]) => {
    const size = last - first + 1
    const label = `${textOf(grid[first][options.groupBy])} ${fn.suffix}`.trim()
    if (below) {
      rows.push({ at: cursor + size, label, formulas: formulasFor(cursor, cursor + size - 1), grand: false })
      levels.push([cursor, cursor + size - 1, 2], [cursor + size, cursor + size, 1])
    } else {
      rows.push({ at: cursor, label, formulas: formulasFor(cursor + 1, cursor + size), grand: false })
      levels.push([cursor, cursor, 1], [cursor + 1, cursor + size, 2])
    }
    cursor += size + 1
  })
  const lastDetail = cursor - 1
  // SUBTOTAL skips other SUBTOTAL cells, so the grand total can span the group summaries.
  const grand: SubtotalRow = { at: below ? cursor : 1, label: `Grand ${fn.suffix}`, formulas: formulasFor(firstDetail, lastDetail), grand: true }
  if (below) rows.push(grand)
  else rows.unshift(grand)
  return { rows, levels, height: grid.length + stretches.length + 1, groups: stretches.length }
}

/** Rows of a block that hold a subtotal formula; "Remove All" and "Replace current subtotals" delete them. */
export function subtotalRows(formulas: (string | null)[][]): number[] {
  const rows: number[] = []
  formulas.forEach((line, r) => {
    if (line.some((formula) => typeof formula === 'string' && /^=\s*SUBTOTAL\s*\(/i.test(formula))) rows.push(r)
  })
  return rows
}
