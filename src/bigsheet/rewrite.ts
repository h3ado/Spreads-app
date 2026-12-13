/**
 * Formulas that read a data sheet, made into calls the database answers.
 *
 * A data sheet's cells are not in the grid (Univer would hold every one in
 * memory), so the engine must never read them as cells. Before the engine parses
 * a formula (src/functions/rewrite.ts, on both threads), every supported function
 * whose ranges are on one data sheet becomes one `__BIGSHEET` call that runs the
 * same aggregate as SQL:
 *
 *   =SUMIFS(BigData!D:D, BigData!B:B, "West", BigData!C:C, F2)
 *   -> =__BIGSHEET("SUMIFS","BigData","D:D;B:B;C:C","West",F2)
 *
 * The criteria, lookup values and options stay ordinary expressions for the engine
 * to evaluate (so `F2` is still a dependency). Any other reference to a data sheet
 * becomes `__BIGSHEET("RANGE", …)`, which returns the cells themselves (up to a
 * cap). Like Excel's whole-column references, these see every row of the table:
 * the sheet's sort and filters do not change them.
 *
 * The cell keeps the formula as typed; only the engine sees this text. Pure.
 */
import { type Node, parseFormula, parseRef } from '../audit/formula/parse'
import { columnLetters } from './model'
import { hasDataSheets, isDataSheetName } from './registry'

export const BIGSHEET_FUNCTION = '__BIGSHEET'

interface Shape {
  /** Argument positions that are ranges on the data sheet; `rest` = every argument. */
  ranges: (count: number) => number[]
  min: number
  max: number
}

const ALL: Shape = { ranges: (n) => Array.from({ length: n }, (_, i) => i), min: 1, max: 255 }
const IF_SHAPE: Shape = { ranges: (n) => (n >= 3 ? [0, 2] : [0]), min: 2, max: 3 }
/** SUMIFS-like: target, then (range, criterion) pairs. */
const IFS_TARGET: Shape = { ranges: (n) => [0, ...Array.from({ length: Math.floor((n - 1) / 2) }, (_, i) => 1 + 2 * i)], min: 3, max: 255 }
const IFS_COUNT: Shape = { ranges: (n) => Array.from({ length: Math.floor(n / 2) }, (_, i) => 2 * i), min: 2, max: 254 }

/** Functions answered in the database, by the positions of their range arguments. */
export const SUPPORTED: Record<string, Shape> = {
  SUM: ALL,
  COUNT: ALL,
  COUNTA: ALL,
  AVERAGE: ALL,
  MIN: ALL,
  MAX: ALL,
  SUMIF: IF_SHAPE,
  AVERAGEIF: IF_SHAPE,
  COUNTIF: { ranges: () => [0], min: 2, max: 2 },
  SUMIFS: IFS_TARGET,
  AVERAGEIFS: IFS_TARGET,
  MAXIFS: IFS_TARGET,
  MINIFS: IFS_TARGET,
  COUNTIFS: IFS_COUNT,
  XLOOKUP: { ranges: () => [1, 2], min: 3, max: 6 },
  VLOOKUP: { ranges: () => [1], min: 3, max: 4 },
  MATCH: { ranges: () => [1], min: 2, max: 3 },
}

const MAYBE = /!/

/** The data sheet a reference node points at, with its range in canonical A1 form; null otherwise. */
function dataRef(node: Node | null | undefined): { sheet: string; range: string } | null {
  if (!node || node.kind !== 'ref') return null
  const ref = parseRef(node.text)
  if (!ref?.sheet || !isDataSheetName(ref.sheet)) return null
  const a = columnLetters(ref.startColumn)
  const b = columnLetters(ref.endColumn)
  const range = ref.wholeColumns
    ? `${a}:${b}`
    : ref.startRow === ref.endRow && ref.startColumn === ref.endColumn ? `${a}${ref.startRow + 1}` : `${a}${ref.startRow + 1}:${b}${ref.endRow + 1}`
  return { sheet: ref.sheet, range }
}

const quote = (text: string) => `"${text.replace(/"/g, '""')}"`

/** `__BIGSHEET(op, sheet, ranges, values…)`; `values` holds each value argument's text ('' for an empty one). */
function call(op: string, sheet: string, ranges: string[], values: string[]): string {
  return `${BIGSHEET_FUNCTION}(${[quote(op), quote(sheet), quote(ranges.join(';')), ...values].join(',')})`
}

/** Rewrites the data sheet references in a formula. Text without any comes back unchanged. */
export function rewriteDataSheetReferences(formula: string): string {
  if (typeof formula !== 'string' || !hasDataSheets() || !MAYBE.test(formula)) return formula
  let root: Node
  try {
    root = parseFormula(formula)
  } catch {
    return formula
  }
  let changed = false

  const children = (node: Node): Node[] => {
    switch (node.kind) {
      case 'call': return node.args.filter((arg): arg is Node => arg !== null)
      case 'invoke': return [node.callee, ...node.args.filter((arg): arg is Node => arg !== null)]
      case 'unary': case 'postfix': return [node.operand]
      case 'binary': return [node.left, node.right]
      case 'paren': return [node.inner]
      default: return []
    }
  }

  /** The node's text with its children rewritten. */
  const generic = (node: Node): string => {
    let out = ''
    let at = node.start
    for (const child of children(node)) {
      out += formula.slice(at, child.start) + emit(child)
      at = child.end
    }
    return out + formula.slice(at, node.end)
  }

  const special = (node: Extract<Node, { kind: 'call' }>): string | null => {
    const name = node.name.toUpperCase()
    const shape = SUPPORTED[name]
    if (!shape || node.args.length < shape.min || node.args.length > shape.max) return null
    const positions = shape.ranges(node.args.length)
    const refs = positions.map((i) => dataRef(node.args[i]))
    if (refs.some((ref) => !ref)) {
      // SUM adds its arguments, so each data sheet range in it can be summed on its own.
      if (name !== 'SUM' || !refs.some((ref) => ref)) return null
      let out = ''
      let at = node.start
      for (const arg of node.args) {
        if (!arg) continue
        const ref = dataRef(arg)
        out += formula.slice(at, arg.start) + (ref ? call('SUM', ref.sheet, [ref.range], []) : emit(arg))
        at = arg.end
      }
      return out + formula.slice(at, node.end)
    }
    const sheet = refs[0]!.sheet
    if (refs.some((ref) => ref!.sheet.toLowerCase() !== sheet.toLowerCase())) return null
    const isRange = new Set(positions)
    const values: string[] = []
    node.args.forEach((arg, i) => {
      if (!isRange.has(i)) values.push(arg ? emit(arg) : '')
    })
    // Trailing empty arguments carry nothing.
    while (values.length && values[values.length - 1] === '') values.pop()
    return call(name, sheet, refs.map((ref) => ref!.range), values)
  }

  const emit = (node: Node): string => {
    if (node.kind === 'ref') {
      const ref = dataRef(node)
      if (!ref) return formula.slice(node.start, node.end)
      changed = true
      return call('RANGE', ref.sheet, [ref.range], [])
    }
    if (node.kind === 'call') {
      const text = special(node)
      if (text !== null) {
        changed = true
        return text
      }
    }
    return generic(node)
  }

  const body = emit(root)
  if (!changed) return formula
  return formula.slice(0, root.start) + body + formula.slice(root.end)
}
