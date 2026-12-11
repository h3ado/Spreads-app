/**
 * Cell-level merge of two concurrent `set-range-values` mutations.
 *
 * Univer's handler merges a new cell into the old one field by field: f, p, si,
 * custom, ref, xf, ft, fd overwrite; v (with its type t) overwrites; s merges
 * style keys (borders side by side) unless `isOverrideStyle`; a null cell deletes
 * it. The rule here is "last writer by server order wins per cell field": the
 * local mutation is ordered after the remote one, so the remote mutation, when
 * replayed after the local one, keeps only what the local one does not set.
 *
 * The formula engine (sheets-formula UpdateFormulaController) also acts on every
 * replica before such a mutation runs, unless it is style-only or comes from a
 * style command: a cell given a formula loses its value, type and shared-formula
 * id; any other cell given anything loses its formula. So a local cell in such a
 * mutation "sets" those fields too, and the remote cells replayed after it are
 * sent with a trigger that keeps the formula engine from clearing them again.
 */
import type { Mut } from './types'
import { clone, MUT } from './types'

type Cell = Record<string, unknown> | null
type Matrix = Record<string, Record<string, Cell>>

const OVERWRITE_FIELDS = ['f', 'p', 'si', 'custom', 'ref', 'xf', 'ft', 'fd'] as const
const ALL_FIELDS = [...OVERWRITE_FIELDS, 'v', 't', 's'] as const

/** Commands whose value mutations the formula engine leaves alone (shouldSkipFormulaUpdateForSetRangeValues). */
const FORMULA_SKIP_TRIGGERS = new Set(['sheet.command.set-style', 'sheet.command.set-border', 'sheet.command.clear-selection-format', 'sheet.command.set-range-custom-metadata'])
/** Trigger given to remote cells replayed after a local formula-engine-affected write. It marks formulas dirty but does not rewrite cells. */
export const NO_FORMULA_REWRITE_TRIGGER = 'sheet.command.set-range-custom-metadata'

const isFormulaString = (value: unknown) => typeof value === 'string' && value.length > 1 && value[0] === '='

function styleOnly(matrix: Matrix): boolean {
  let any = false
  for (const columns of Object.values(matrix)) {
    for (const cell of Object.values(columns ?? {})) {
      any = true
      if (!cell || Object.keys(cell).length !== 1 || !('s' in cell)) return false
    }
  }
  return any
}

/** Whether the formula engine rewrites this mutation's cells before it runs. */
export function formulaHooked(m: Mut): boolean {
  const cells = m.params.cellValue as Matrix | undefined
  if (!cells || FORMULA_SKIP_TRIGGERS.has(m.params.trigger)) return false
  return !styleOnly(cells)
}

/** The cell as it effectively writes, with the formula engine's rewrite folded in. */
function effective(cell: Cell, hooked: boolean): Cell {
  if (!cell || !hooked) return cell
  if (isFormulaString(cell.f)) return { si: null, v: null, t: null, ...cell }
  return { f: null, si: null, ...cell }
}

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)

/** Style keys a style object sets, with border sides as `bd.<side>`. */
function styleKeys(style: Record<string, unknown>): string[] {
  const keys: string[] = []
  for (const [key, value] of Object.entries(style)) {
    if (key === 'bd' && isObject(value)) for (const side of Object.keys(value)) keys.push(`bd.${side}`)
    else keys.push(key)
  }
  return keys
}

function withoutStyleKeys(style: Record<string, unknown>, remove: Set<string>): Record<string, unknown> | null {
  const out: Record<string, unknown> = {}
  for (const [key, value] of Object.entries(style)) {
    if (key === 'bd' && isObject(value)) {
      const sides: Record<string, unknown> = {}
      for (const [side, border] of Object.entries(value)) if (!remove.has(`bd.${side}`) && !remove.has('bd')) sides[side] = border
      if (Object.keys(sides).length) out.bd = sides
    } else if (!remove.has(key)) out[key] = value
  }
  return Object.keys(out).length ? out : null
}

/** Style `b` merged onto `a` the way Univer's mergeStyle does (key by key, borders side by side; null deletes a key). */
export function mergeStyleObjects(a: Record<string, unknown> | null, b: Record<string, unknown>): Record<string, unknown> {
  const out: Record<string, unknown> = clone(a ?? {})
  for (const [key, value] of Object.entries(b)) {
    if (key === 'bd' && isObject(value)) {
      const sides = isObject(out.bd) ? { ...out.bd } : {}
      for (const [side, border] of Object.entries(value)) {
        if (border === null) delete sides[side]
        else sides[side] = clone(border)
      }
      out.bd = sides
    } else if (value === null) delete out[key]
    else out[key] = clone(value)
  }
  return out
}

interface CellOutcome {
  /** The remote cell to replay after the local mutation, or undefined to drop it. */
  cell: Cell | undefined
  /** Whether that cell's style must replace (not merge into) the current style. */
  override: boolean
}

/**
 * What remains of remote cell `r` once local cell `l` (applied first on this
 * replica, but later in server order) has been taken into account.
 */
function remoteCellAfter(l: Cell, r: Cell, lOverride: boolean, rOverride: boolean): CellOutcome {
  // The local mutation deleted the cell: whatever the remote one wrote is gone in server order too.
  if (l === null) return { cell: undefined, override: false }
  if (r === null) {
    // Server order: the remote delete, then the local fields. Replay: clear every field the local one did not set.
    const out: Record<string, unknown> = {}
    for (const field of ALL_FIELDS) {
      if (field === 's' || field === 't') continue
      if (l[field] === undefined && !(field === 'v' && l.t !== undefined)) out[field] = null
    }
    if (l.s === undefined || l.s === null) return { cell: { ...out, s: null }, override: false }
    if (lOverride) return { cell: out, override: false }
    // The local style was merged onto nothing in server order: the result is exactly the local style.
    return { cell: { ...out, s: isObject(l.s) ? clone(l.s) : l.s }, override: true }
  }
  const out: Record<string, unknown> = {}
  for (const field of OVERWRITE_FIELDS) if (r[field] !== undefined && l[field] === undefined) out[field] = r[field]
  const localSetsValue = l.v !== undefined || l.t !== undefined
  if (!localSetsValue) {
    if (r.v !== undefined) out.v = r.v
    if (r.t !== undefined) out.t = r.t
  }
  let override = false
  if (r.s !== undefined) {
    if (l.s === undefined) {
      out.s = r.s
      override = rOverride
    } else if (l.s === null || lOverride) {
      // The local style replaces whatever the remote one set.
    } else if (r.s === null) {
      // Server order: remote clears the style, local merges onto nothing.
      out.s = isObject(l.s) ? clone(l.s) : l.s
      override = true
    } else if (isObject(r.s) && isObject(l.s)) {
      if (rOverride) {
        out.s = mergeStyleObjects(r.s, l.s)
        override = true
      } else {
        const rest = withoutStyleKeys(r.s, new Set(styleKeys(l.s)))
        if (rest) out.s = rest
      }
    }
    // A style given as an id string is resolved before it is sent (src/collab/normalize.ts).
  }
  return { cell: Object.keys(out).length ? out : undefined, override }
}

/**
 * Transforms remote `r` against local `l`, both `set-range-values` on the same
 * sheet. The local mutation is unchanged (it wins); the remote one may split in
 * two when some cells need style replacement and others style merging.
 */
export function transformSetValues(l: Mut, r: Mut): [Mut[], Mut[]] {
  const lCells = (l.params.cellValue ?? {}) as Matrix
  const rCells = (r.params.cellValue ?? {}) as Matrix
  const lOverride = !!l.params.isOverrideStyle
  const rOverride = !!r.params.isOverrideStyle
  const lHooked = formulaHooked(l)
  // Four groups: style merge or replace, and cells the formula engine may or may not rewrite.
  const groups: Record<string, Matrix> = {}
  const put = (override: boolean, quiet: boolean, row: string, column: string, cell: Cell) => {
    ;((groups[`${override ? 'replace' : 'merge'}:${quiet ? 'quiet' : 'normal'}`] ??= {})[row] ??= {})[column] = cell
  }
  let touched = false
  for (const [row, columns] of Object.entries(rCells)) {
    for (const [column, cell] of Object.entries(columns ?? {})) {
      const local = lCells[row]?.[column]
      if (local === undefined) {
        put(rOverride, false, row, column, cell)
        continue
      }
      touched = true
      const outcome = remoteCellAfter(effective(local, lHooked), cell, lOverride, rOverride)
      if (outcome.cell === undefined) continue
      // After a local write the formula engine already handled, a remote leftover must not trigger it again.
      put(outcome.override, lHooked, row, column, outcome.cell)
    }
  }
  if (!touched) return [[l], [r]]
  const out: Mut[] = []
  const base = { ...r.params }
  delete base.cellValue
  delete base.isOverrideStyle
  delete base.sourceFormulaData
  for (const [key, cellValue] of Object.entries(groups)) {
    const [style, mode] = key.split(':')
    const params: Record<string, unknown> = { ...base, cellValue }
    if (style === 'replace') params.isOverrideStyle = true
    const quiet = mode === 'quiet' && !styleOnly(cellValue)
    if (quiet) params.trigger = NO_FORMULA_REWRITE_TRIGGER
    out.push({ id: MUT.setValues, params, ...(quiet ? { meta: { quiet: true } } : {}) })
  }
  return [[l], out]
}

/** Cells (row -> columns) a mutation writes as whole-cell replacements: move-range. */
export function replacedCells(m: Mut, sheet: string): Matrix | null {
  if (m.id !== MUT.moveRange) return null
  const out: Matrix = {}
  for (const side of [m.params.from, m.params.to]) {
    if (!side || side.subUnitId !== sheet) continue
    for (const [row, columns] of Object.entries((side.value ?? {}) as Matrix)) for (const column of Object.keys(columns ?? {})) (out[row] ??= {})[column] = null
  }
  return out
}

export function matrixOverlaps(a: Matrix, b: Matrix): boolean {
  for (const [row, columns] of Object.entries(a)) {
    const other = b[row]
    if (!other) continue
    for (const column of Object.keys(columns ?? {})) if (column in other) return true
  }
  return false
}

/** `m`'s cell matrix without the cells in `remove`. */
export function withoutCells(m: Mut, remove: Matrix): Mut | null {
  const cells = (m.params.cellValue ?? {}) as Matrix
  const out: Matrix = {}
  let any = false
  for (const [row, columns] of Object.entries(cells)) {
    for (const [column, cell] of Object.entries(columns ?? {})) {
      if (remove[row] && column in remove[row]) continue
      ;(out[row] ??= {})[column] = cell
      any = true
    }
  }
  return any ? { ...m, params: { ...m.params, cellValue: out } } : null
}
