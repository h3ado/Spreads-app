/**
 * The reference graph of one workbook: which ranges each formula reads, and
 * which formulas read a given cell, across sheets.
 *
 * This file only indexes and searches. What a formula reads is not worked out
 * here: the entries come from the formula engine's own dependency analysis
 * (see engine.ts), so relative and absolute references, whole rows and
 * columns, quoted sheet names, defined names, table references and LET/LAMBDA
 * parameters are resolved exactly as the engine resolves them when it
 * calculates.
 *
 * Three things the engine's list does not say directly are added here:
 *  - spills: a cell inside another formula's spill range is produced by that
 *    formula, so reading it means depending on the spilling formula;
 *  - dynamic references (OFFSET, INDIRECT…): the ranges they resolved to at the
 *    last calculation are kept apart from the static ones, and a formula whose
 *    dynamic reference resolved to nothing is marked "not traced";
 *  - levels: breadth-first walks in either direction that survive cycles.
 *
 * Pure data in, pure data out; no engine imports beyond Univer's R-tree.
 */
import { RTree } from '@univerjs/presets'

export interface GraphCell {
  sheetId: string
  row: number
  column: number
}

export interface GraphRange {
  sheetId: string
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

/**
 * `static`: written in the formula (directly, through a name or a table).
 * `dynamic`: what OFFSET/INDIRECT/INDEX… pointed at when the workbook was last calculated.
 * `spill`: the formula whose result spills into the cell.
 */
export type PrecedentKind = 'static' | 'dynamic' | 'spill'

export interface Precedent extends GraphRange {
  kind: PrecedentKind
}

export interface FormulaEntry extends GraphCell {
  /** Ranges the formula text refers to. */
  ranges: GraphRange[]
  /** Ranges its dynamic references resolved to at the last calculation. */
  dynamic?: GraphRange[]
  /** The formula has a dynamic reference that resolved to no range, so that edge cannot be drawn. */
  untraced?: boolean
}

export interface SpillEntry extends GraphCell {
  range: GraphRange
}

/** One arrow: `to` reads `from`. */
export interface TraceEdge {
  /** 1 for direct precedents or dependents of the starting cells. */
  level: number
  from: Precedent
  to: GraphCell
}

export interface TraceResult {
  edges: TraceEdge[]
  /** Formulas on the way whose dynamic references could not be resolved. */
  untraced: GraphCell[]
  /** The walk stopped early at `limit` edges. */
  truncated: boolean
}

const UNIT = 'u'

export const cellKey = (cell: GraphCell): string => `${cell.sheetId}!${cell.row},${cell.column}`
export const cellRange = ({ sheetId, row, column }: GraphCell): GraphRange => ({ sheetId, startRow: row, endRow: row, startColumn: column, endColumn: column })
export const contains = (range: GraphRange, cell: GraphCell): boolean =>
  range.sheetId === cell.sheetId && cell.row >= range.startRow && cell.row <= range.endRow && cell.column >= range.startColumn && cell.column <= range.endColumn
export const intersects = (a: GraphRange, b: GraphRange): boolean =>
  a.sheetId === b.sheetId && a.startRow <= b.endRow && b.startRow <= a.endRow && a.startColumn <= b.endColumn && b.startColumn <= a.endColumn
const sameRange = (a: GraphRange, b: GraphRange) =>
  a.sheetId === b.sheetId && a.startRow === b.startRow && a.endRow === b.endRow && a.startColumn === b.startColumn && a.endColumn === b.endColumn
const isSingle = (range: GraphRange) => range.startRow === range.endRow && range.startColumn === range.endColumn

const toUnit = (range: GraphRange) => ({
  unitId: UNIT,
  sheetId: range.sheetId,
  range: { startRow: range.startRow, endRow: range.endRow, startColumn: range.startColumn, endColumn: range.endColumn },
})

const byPosition = (a: GraphCell, b: GraphCell) => (a.sheetId === b.sheetId ? a.row - b.row || a.column - b.column : a.sheetId < b.sheetId ? -1 : 1)

export class ReferenceGraph {
  private readonly byCell = new Map<string, number>()
  /** Every range read by a formula, tagged with the formula's index. */
  private readonly readers = new RTree(false)
  /** Where the formulas are. */
  private readonly positions = new RTree(false)
  private readonly spillAreas = new RTree(false)
  private readonly spillByAnchor = new Map<string, SpillEntry>()

  constructor(readonly entries: FormulaEntry[], readonly spills: SpillEntry[] = []) {
    const reads: Array<ReturnType<typeof toUnit> & { id: number }> = []
    const places: Array<ReturnType<typeof toUnit> & { id: number }> = []
    entries.forEach((entry, id) => {
      this.byCell.set(cellKey(entry), id)
      places.push({ ...toUnit(cellRange(entry)), id })
      for (const range of entry.ranges) reads.push({ ...toUnit(range), id })
      for (const range of entry.dynamic ?? []) reads.push({ ...toUnit(range), id })
    })
    this.readers.bulkInsert(reads)
    this.positions.bulkInsert(places)
    const areas: typeof reads = []
    spills.forEach((spill, id) => {
      // A formula that returns one value "spills" over itself only; that is not a spill.
      if (isSingle(spill.range)) return
      this.spillByAnchor.set(cellKey(spill), spill)
      areas.push({ ...toUnit(spill.range), id })
    })
    this.spillAreas.bulkInsert(areas)
  }

  get formulaCount(): number {
    return this.entries.length
  }

  formulaAt(cell: GraphCell): FormulaEntry | undefined {
    const id = this.byCell.get(cellKey(cell))
    return id === undefined ? undefined : this.entries[id]
  }

  /** The spill a cell belongs to (its own, for the spilling formula). */
  spillOf(cell: GraphCell): SpillEntry | undefined {
    const own = this.spillByAnchor.get(cellKey(cell))
    if (own) return own
    for (const id of this.spillAreas.bulkSearch([toUnit(cellRange(cell))])) {
      const spill = this.spills[id as number]
      if (contains(spill.range, cell)) return spill
    }
    return undefined
  }

  /** Formula cells inside a range, in reading order. */
  formulasIn(range: GraphRange): GraphCell[] {
    const found: GraphCell[] = []
    for (const id of this.positions.bulkSearch([toUnit(range)])) {
      const { sheetId, row, column } = this.entries[id as number]
      found.push({ sheetId, row, column })
    }
    return found.sort(byPosition)
  }

  /** What a cell is calculated from, one level up. Empty for a constant. */
  precedents(cell: GraphCell): Precedent[] {
    const entry = this.formulaAt(cell)
    if (!entry) {
      const spill = this.spillOf(cell)
      return spill ? [{ ...cellRange(spill), kind: 'spill' }] : []
    }
    const out: Precedent[] = []
    const add = (range: GraphRange, kind: PrecedentKind) => {
      if (!out.some((existing) => sameRange(existing, range))) out.push({ ...range, kind })
    }
    for (const range of entry.ranges) add(range, 'static')
    for (const range of entry.dynamic ?? []) add(range, 'dynamic')
    return out
  }

  /** Whether the formula in a cell has dynamic references, and whether any could not be resolved. */
  dynamicInfo(cell: GraphCell): { dynamic: boolean; untraced: boolean } {
    const entry = this.formulaAt(cell)
    return { dynamic: !!entry && (!!entry.dynamic?.length || !!entry.untraced), untraced: !!entry?.untraced }
  }

  /** Formulas that read a cell, one level down, in reading order. */
  dependents(cell: GraphCell): GraphCell[] {
    // Everything a formula spills is its result, so readers of any spilled cell depend on it.
    const area = this.spillByAnchor.get(cellKey(cell))?.range ?? cellRange(cell)
    const found: GraphCell[] = []
    for (const id of this.readers.bulkSearch([toUnit(area)])) {
      const { sheetId, row, column } = this.entries[id as number]
      found.push({ sheetId, row, column })
    }
    return found.sort(byPosition)
  }

  /**
   * Precedents of `cells`, level by level. An edge's `from` is a range the formula `to` reads.
   * The next level starts from the formulas inside those ranges and the formulas spilling into them.
   */
  tracePrecedents(cells: GraphCell[], levels = Infinity, limit = 200_000): TraceResult {
    const edges: TraceEdge[] = []
    const untraced: GraphCell[] = []
    const seen = new Set(cells.map(cellKey))
    let frontier = cells
    let truncated = false
    for (let level = 1; level <= levels && frontier.length && !truncated; level++) {
      const next: GraphCell[] = []
      const queue = (cell: GraphCell) => {
        const key = cellKey(cell)
        if (seen.has(key)) return
        seen.add(key)
        next.push(cell)
      }
      for (const cell of frontier) {
        if (this.formulaAt(cell)?.untraced) untraced.push(cell)
        for (const from of this.precedents(cell)) {
          if (edges.length >= limit) {
            truncated = true
            break
          }
          edges.push({ level, from, to: cell })
          for (const formula of this.formulasIn(from)) queue(formula)
          for (const id of this.spillAreas.bulkSearch([toUnit(from)])) queue(cellOf(this.spills[id as number]))
        }
        if (truncated) break
      }
      frontier = next
    }
    return { edges, untraced, truncated }
  }

  /** Dependents of `cells`, level by level. An edge's `from` is the cell being read, `to` the formula reading it. */
  traceDependents(cells: GraphCell[], levels = Infinity, limit = 200_000): TraceResult {
    const edges: TraceEdge[] = []
    const seen = new Set(cells.map(cellKey))
    let frontier = cells
    let truncated = false
    for (let level = 1; level <= levels && frontier.length && !truncated; level++) {
      const next: GraphCell[] = []
      for (const cell of frontier) {
        const from: Precedent = { ...cellRange(cell), kind: 'static' }
        for (const to of this.dependents(cell)) {
          if (edges.length >= limit) {
            truncated = true
            break
          }
          const entry = this.formulaAt(to)
          // The arrow is dashed when the dependent only reaches this cell through a dynamic reference.
          const dynamic = !!entry && !entry.ranges.some((range) => intersects(range, from)) && !this.spillByAnchor.has(cellKey(cell))
          edges.push({ level, from: dynamic ? { ...from, kind: 'dynamic' } : from, to })
          const key = cellKey(to)
          if (!seen.has(key)) {
            seen.add(key)
            next.push(to)
          }
        }
        if (truncated) break
      }
      frontier = next
    }
    return { edges, untraced: [], truncated }
  }
}

const cellOf = ({ sheetId, row, column }: GraphCell): GraphCell => ({ sheetId, row, column })

/** Merges nothing, but drops exact repeats, keeping first-seen order. */
export function uniqueRanges<T extends GraphRange>(ranges: T[]): T[] {
  const seen = new Set<string>()
  return ranges.filter((range) => {
    const key = `${range.sheetId}!${range.startRow},${range.startColumn},${range.endRow},${range.endColumn}`
    if (seen.has(key)) return false
    seen.add(key)
    return true
  })
}
