/** Consolidate: combining several blocks by position or by row/column labels. */
import { fold, type Grid, isBlank, type Raw, textOf } from '../shared/cells'

export type ConsolidateFunction = 'sum' | 'count' | 'average' | 'max' | 'min' | 'product' | 'countNumbers' | 'stdDev' | 'var'

export const CONSOLIDATE_FUNCTIONS: Array<{ id: ConsolidateFunction; label: string; formula: string }> = [
  { id: 'sum', label: 'Sum', formula: 'SUM' },
  { id: 'count', label: 'Count', formula: 'COUNTA' },
  { id: 'average', label: 'Average', formula: 'AVERAGE' },
  { id: 'max', label: 'Max', formula: 'MAX' },
  { id: 'min', label: 'Min', formula: 'MIN' },
  { id: 'product', label: 'Product', formula: 'PRODUCT' },
  { id: 'countNumbers', label: 'Count Numbers', formula: 'COUNT' },
  { id: 'stdDev', label: 'StdDev', formula: 'STDEV' },
  { id: 'var', label: 'Var', formula: 'VAR' },
]

export interface ConsolidateOptions {
  function: ConsolidateFunction
  /** Match columns by the labels in each block's top row instead of by position. */
  topRow?: boolean
  /** Match rows by the labels in each block's left column instead of by position. */
  leftColumn?: boolean
}

/** A source cell that feeds one result cell. */
export interface Contribution {
  source: number
  row: number
  column: number
}

export interface ConsolidateResult {
  /** The result block, labels included. */
  grid: Grid
  /** For every result cell, the source cells behind it (empty for label cells). */
  contributions: Contribution[][][]
  /** How many leading rows / columns of `grid` are labels. */
  labelRows: number
  labelColumns: number
}

/** Aggregates values the way the matching worksheet function would: text is ignored except by Count. */
export function aggregate(fn: ConsolidateFunction, values: Raw[]): number | null {
  if (fn === 'count') {
    const count = values.filter((value) => !isBlank(value)).length
    return count || null
  }
  const numbers = values.filter((value): value is number => typeof value === 'number')
  const n = numbers.length
  if (!n) return null
  switch (fn) {
    case 'sum': return numbers.reduce((a, b) => a + b, 0)
    case 'countNumbers': return n
    case 'average': return numbers.reduce((a, b) => a + b, 0) / n
    case 'max': return numbers.reduce((a, b) => Math.max(a, b))
    case 'min': return numbers.reduce((a, b) => Math.min(a, b))
    case 'product': return numbers.reduce((a, b) => a * b, 1)
    default: {
      // Sample statistics need two points, like STDEV and VAR.
      if (n < 2) return null
      const mean = numbers.reduce((a, b) => a + b, 0) / n
      const variance = numbers.reduce((sum, x) => sum + (x - mean) ** 2, 0) / (n - 1)
      return fn === 'var' ? variance : Math.sqrt(variance)
    }
  }
}

class Labels {
  readonly list: Raw[] = []
  private readonly index = new Map<string, number>()

  /** Position of a label in the result, added at the end when new. Labels match without regard to case. */
  slot(label: Raw | undefined): number {
    const key = typeof label === 'string' ? `s${fold(label.trim())}` : `v${textOf(label)}`
    let at = this.index.get(key)
    if (at === undefined) {
      at = this.list.length
      this.index.set(key, at)
      this.list.push(label ?? null)
    }
    return at
  }
}

/**
 * Consolidates the blocks. By position, cell (r, c) of the result combines cell
 * (r, c) of every block. With labels, rows and/or columns are matched by label,
 * in order of first appearance, so blocks may list categories in different orders
 * or have categories the others lack.
 */
export function consolidate(sources: Grid[], options: ConsolidateOptions): ConsolidateResult {
  const top = options.topRow ?? false
  const left = options.leftColumn ?? false
  const rowLabels = new Labels()
  const columnLabels = new Labels()
  const cells = new Map<number, Contribution[]>()
  let rows = 0
  let columns = 0
  // Result coordinates never exceed this, so one number can key a cell.
  const STRIDE = 1 << 20

  sources.forEach((grid, source) => {
    const firstRow = top ? 1 : 0
    const firstColumn = left ? 1 : 0
    const width = grid.reduce((max, line) => Math.max(max, line.length), 0)
    const columnSlots: number[] = []
    for (let c = firstColumn; c < width; c++) columnSlots[c] = top ? columnLabels.slot(grid[0]?.[c]) : c - firstColumn
    for (let r = firstRow; r < grid.length; r++) {
      const rowSlot = left ? rowLabels.slot(grid[r][0]) : r - firstRow
      rows = Math.max(rows, rowSlot + 1)
      for (let c = firstColumn; c < width; c++) {
        columns = Math.max(columns, columnSlots[c] + 1)
        if (isBlank(grid[r][c])) continue
        const key = rowSlot * STRIDE + columnSlots[c]
        const list = cells.get(key)
        if (list) list.push({ source, row: r, column: c })
        else cells.set(key, [{ source, row: r, column: c }])
      }
    }
  })

  const labelRows = top ? 1 : 0
  const labelColumns = left ? 1 : 0
  const grid: Grid = []
  const contributions: Contribution[][][] = []
  for (let r = 0; r < rows + labelRows; r++) {
    const line: Raw[] = new Array(columns + labelColumns).fill(null)
    const from: Contribution[][] = line.map(() => [])
    if (r < labelRows) columnLabels.list.forEach((label, c) => (line[c + labelColumns] = label))
    else {
      if (left) line[0] = rowLabels.list[r - labelRows]
      for (let c = 0; c < columns; c++) {
        const list = cells.get((r - labelRows) * STRIDE + c)
        if (!list) continue
        from[c + labelColumns] = list
        line[c + labelColumns] = aggregate(options.function, list.map((cell) => sources[cell.source][cell.row][cell.column]))
      }
    }
    grid.push(line)
    contributions.push(from)
  }
  return { grid, contributions, labelRows, labelColumns }
}

export interface LinkedRow {
  kind: 'label' | 'detail' | 'summary'
  /** Row of the consolidated result this row belongs to. */
  resultRow: number
  /** For detail rows: the source block and its row. */
  source?: number
  sourceRow?: number
  /** Per column: source cells to reference (detail) or nothing; label cells are in `values`. */
  cells: Contribution[][]
  values: Raw[]
}

/**
 * Lays out "create links to source data": under every result row come one
 * detail row per contributing source row (cells that reference the source),
 * then the summary row that aggregates those detail cells. The caller writes
 * the formulas and groups the detail rows in an outline.
 */
export function linkedLayout(result: ConsolidateResult): LinkedRow[] {
  const rows: LinkedRow[] = []
  result.grid.forEach((line, r) => {
    const from = result.contributions[r]
    if (r < result.labelRows) {
      rows.push({ kind: 'label', resultRow: r, cells: line.map(() => []), values: line })
      return
    }
    // Detail rows in source order, one per (source, source row).
    const details = new Map<string, LinkedRow>()
    from.forEach((list, c) => {
      for (const cell of list) {
        const key = `${cell.source}:${cell.row}`
        let detail = details.get(key)
        if (!detail) {
          detail = { kind: 'detail', resultRow: r, source: cell.source, sourceRow: cell.row, cells: line.map(() => []), values: line.map(() => null) }
          details.set(key, detail)
        }
        detail.cells[c].push(cell)
      }
    })
    const ordered = [...details.values()].sort((a, b) => a.source! - b.source! || a.sourceRow! - b.sourceRow!)
    rows.push(...ordered)
    const labels = line.map((value, c) => (c < result.labelColumns ? value : null))
    rows.push({ kind: 'summary', resultRow: r, cells: line.map(() => []), values: labels })
  })
  return rows
}
