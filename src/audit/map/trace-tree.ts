/**
 * Trace This Number: everything that feeds one cell, as an indented tree.
 *
 * The root is the cell; under each formula come the ranges it reads (straight from
 * the reference graph, so names, tables and other sheets are resolved as the engine
 * resolves them). A one-cell reference is the cell itself; a bigger range gets its
 * own row, with its non-empty cells under it (formulas followed further, the number
 * listed capped per range). A cell already on the path above is a loop and is marked
 * and not followed; a cell already expanded elsewhere points at that row instead of
 * repeating its subtree. Depth and size are capped, with a note.
 *
 * Shares: when a formula is a plain chain of + (or SUM) or * (or PRODUCT) over its
 * references, each input's share of the result is worked out from the values
 * (`traceShares`, on the UI thread where the calculated values are). For a product a
 * factor's share is its share of the logarithm, so the shares still add up to 100%; a
 * product with factors on both sides of 1 (×0.6 and ×100) gets no shares.
 *
 * Pure: the graph and the cells are reached through `TraceSource`.
 */
import { type Node, parseFormula } from '../formula/parse'
import type { GraphCell, GraphRange, Precedent } from '../graph'

export interface TraceSource {
  /** What a cell reads, one level up (graph.precedents). */
  precedents(cell: GraphCell): Precedent[]
  /** Formula text, or null for a constant. */
  formula(cell: GraphCell): string | null
  /** Non-empty cells of a range in reading order, at most `limit`, and how many more there are. */
  cellsIn(range: GraphRange, limit: number): { cells: GraphCell[]; more: number }
  /** A label from the row and column headers, or null. */
  label(cell: GraphCell): string | null
}

export interface TraceRow {
  /** 0 for the traced cell. */
  level: number
  /** One cell (`endRow`/`endColumn` equal to row/column) or a range. */
  range: GraphRange
  kind: 'cell' | 'range'
  formula: string | null
  label: string | null
  /** Index of the row this one feeds, -1 for the root. */
  parent: number
  /** Loop back to a cell on the path above. */
  cycle?: boolean
  /** Already listed (with what feeds it) at this row. */
  repeatOf?: number
  /** Reached through OFFSET, INDIRECT or another reference worked out from values. */
  dynamic?: boolean
  /** Cells of a range not listed. */
  more?: number
  /** Not followed further because of the depth cap. */
  depthCut?: boolean
}

export interface TraceTree {
  rows: TraceRow[]
  /** What the caps cut. */
  truncated: { depth: boolean; rows: boolean; ranges: boolean }
  loops: number
}

export interface TraceOptions {
  maxDepth?: number
  maxRows?: number
  /** Cells listed under one range. */
  maxCellsPerRange?: number
}

export const TRACE_DEFAULTS = { maxDepth: 12, maxRows: 2000, maxCellsPerRange: 50 } as const

const keyOf = (cell: GraphCell) => `${cell.sheetId}!${cell.row},${cell.column}`
const one = (cell: GraphCell): GraphRange => ({ sheetId: cell.sheetId, startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column })
const isSingle = (range: GraphRange) => range.startRow === range.endRow && range.startColumn === range.endColumn

export function buildTraceTree(source: TraceSource, root: GraphCell, options: TraceOptions = {}): TraceTree {
  const maxDepth = options.maxDepth ?? TRACE_DEFAULTS.maxDepth
  const maxRows = options.maxRows ?? TRACE_DEFAULTS.maxRows
  const perRange = options.maxCellsPerRange ?? TRACE_DEFAULTS.maxCellsPerRange
  const rows: TraceRow[] = []
  const truncated = { depth: false, rows: false, ranges: false }
  const expanded = new Map<string, number>()
  const path = new Set<string>()
  let loops = 0

  const full = () => {
    if (rows.length < maxRows) return false
    truncated.rows = true
    return true
  }

  const visitCell = (cell: GraphCell, level: number, parent: number, dynamic: boolean): void => {
    if (full()) return
    const k = keyOf(cell)
    const row: TraceRow = { level, range: one(cell), kind: 'cell', formula: source.formula(cell), label: source.label(cell), parent, ...(dynamic ? { dynamic } : {}) }
    const index = rows.push(row) - 1
    if (path.has(k)) {
      row.cycle = true
      loops++
      return
    }
    const seen = expanded.get(k)
    if (seen !== undefined) {
      if (source.precedents(cell).length) row.repeatOf = seen
      return
    }
    expanded.set(k, index)
    const precedents = source.precedents(cell)
    if (!precedents.length) return
    if (level >= maxDepth) {
      row.depthCut = true
      truncated.depth = true
      return
    }
    path.add(k)
    for (const precedent of precedents) {
      if (full()) break
      const isDynamic = precedent.kind === 'dynamic'
      const range: GraphRange = { sheetId: precedent.sheetId, startRow: precedent.startRow, endRow: precedent.endRow, startColumn: precedent.startColumn, endColumn: precedent.endColumn }
      if (isSingle(range)) {
        visitCell({ sheetId: range.sheetId, row: range.startRow, column: range.startColumn }, level + 1, index, isDynamic)
        continue
      }
      const rangeRow: TraceRow = { level: level + 1, range, kind: 'range', formula: null, label: source.label({ sheetId: range.sheetId, row: range.startRow, column: range.startColumn }), parent: index, ...(isDynamic ? { dynamic: true } : {}) }
      const rangeIndex = rows.push(rangeRow) - 1
      if (level + 1 >= maxDepth) {
        rangeRow.depthCut = true
        truncated.depth = true
        continue
      }
      const { cells, more } = source.cellsIn(range, perRange)
      if (more > 0) {
        rangeRow.more = more
        truncated.ranges = true
      }
      for (const inner of cells) {
        if (full()) break
        visitCell(inner, level + 2, rangeIndex, false)
      }
    }
    path.delete(k)
  }

  visitCell(root, 0, -1, false)
  return { rows, truncated, loops }
}

// ---------------------------------------------------------------------------
// Shares
// ---------------------------------------------------------------------------

export type ChainKind = 'sum' | 'product'

const unwrap = (node: Node): Node => (node.kind === 'paren' ? unwrap(node.inner) : node)

/**
 * Whether a formula is a plain sum or product of references: `=A1+B1+C1`, `=SUM(A1:A9,C2)`,
 * `=A1*B1`, `=PRODUCT(B2:B4)`. Returns the kind and how many references it has, or null.
 */
export function chainKind(formula: string | null): { kind: ChainKind; references: number } | null {
  if (!formula) return null
  let tree: Node
  try {
    tree = unwrap(parseFormula(formula))
  } catch {
    return null
  }
  const leaves: Node[] = []
  const collect = (node: Node, op: '+' | '*'): boolean => {
    const n = unwrap(node)
    if (n.kind === 'binary' && n.op === op) return collect(n.left, op) && collect(n.right, op)
    if (n.kind === 'call' && n.name.toUpperCase() === (op === '+' ? 'SUM' : 'PRODUCT')) {
      return n.args.every((arg) => arg !== null && collect(arg, op))
    }
    if (n.kind === 'ref' || n.kind === 'name') {
      leaves.push(n)
      return true
    }
    return false
  }
  for (const op of ['+', '*'] as const) {
    leaves.length = 0
    const top = unwrap(tree)
    const isChain = (top.kind === 'binary' && top.op === op) || (top.kind === 'call' && top.name.toUpperCase() === (op === '+' ? 'SUM' : 'PRODUCT'))
    if (isChain && collect(top, op)) {
      // The same reference twice would count one input twice.
      const texts = leaves.map((leaf) => ('text' in leaf ? leaf.text.replace(/\$/g, '').toUpperCase() : ''))
      if (new Set(texts).size !== texts.length) return null
      return { kind: op === '+' ? 'sum' : 'product', references: leaves.length }
    }
  }
  return null
}

/**
 * Each row's share of the row it feeds, where that row's formula is a plain chain and every
 * input has a number. `valueOf(row)` is the number a row contributes: a cell's value, or the
 * sum (product) of a range's numbers for a sum (product). Null where no share applies.
 */
export function traceShares(rows: TraceRow[], valueOf: (index: number, kind: ChainKind) => number | null): Array<number | null> {
  const shares: Array<number | null> = rows.map(() => null)
  const children = new Map<number, number[]>()
  rows.forEach((row, i) => {
    if (row.parent >= 0) (children.get(row.parent) ?? children.set(row.parent, []).get(row.parent)!).push(i)
  })
  for (const [parent, list] of children) {
    const chain = chainKind(rows[parent].formula)
    // Every reference must be a row of its own (a name for several ranges is not).
    if (!chain || chain.references !== list.length || list.some((i) => rows[i].dynamic)) continue
    const total = valueOf(parent, chain.kind)
    if (total === null || !Number.isFinite(total)) continue
    const values = list.map((i) => valueOf(i, chain.kind))
    if (values.some((v) => v === null || !Number.isFinite(v))) continue
    if (chain.kind === 'sum') {
      if (total === 0) continue
      list.forEach((i, n) => (shares[i] = (values[n] as number) / total))
    } else {
      const logs = values.map((v) => Math.log(Math.abs(v as number)))
      const sum = logs.reduce((a, b) => a + b, 0)
      if (!Number.isFinite(sum) || Math.abs(sum) < 1e-12) continue
      // Factors on both sides of 1 pull the logarithm opposite ways: shares would fall outside 0–100%.
      if (!(logs.every((l) => l >= 0) || logs.every((l) => l <= 0))) continue
      list.forEach((i, n) => (shares[i] = logs[n] / sum))
    }
  }
  return shares
}
