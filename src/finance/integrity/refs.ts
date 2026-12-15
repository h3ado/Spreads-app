/**
 * Formula helpers for the integrity rules: parse once (cached), the references a
 * formula reads resolved to sheet ids, and a formula moved by rows/columns (the quick
 * fixes write a neighbour's formula filled into another cell). Pure.
 */
import { columnLabel, type Node, parseFormula, type ParsedRef, parseRef, quoteSheet, tokenize } from '../../audit/formula/parse'

export interface Area {
  sheetId: string
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

const trees = new Map<string, Node | null>()

/** The formula's tree, or null when it does not parse. Cached by text (cleared when large). */
export function treeOf(formula: string): Node | null {
  let tree = trees.get(formula)
  if (tree === undefined) {
    try {
      tree = parseFormula(formula)
    } catch {
      tree = null
    }
    if (trees.size > 20_000) trees.clear()
    trees.set(formula, tree)
  }
  return tree
}

export type SheetIds = (name: string | undefined) => string | null

/** A reference node's area, with whole rows/columns clipped to the sheet's used size. */
export function areaOf(text: string, sheetIdOf: SheetIds, limits?: (sheetId: string) => { lastRow: number; lastColumn: number } | null): Area | null {
  const ref = parseRef(text)
  if (!ref) return null
  const sheetId = sheetIdOf(ref.sheet)
  if (!sheetId) return null
  const limit = limits?.(sheetId)
  return {
    sheetId,
    startRow: ref.wholeColumns ? 0 : ref.startRow,
    endRow: ref.wholeColumns ? Math.max(0, limit?.lastRow ?? 0) : ref.endRow,
    startColumn: ref.wholeRows ? 0 : ref.startColumn,
    endColumn: ref.wholeRows ? Math.max(0, limit?.lastColumn ?? 0) : ref.endColumn,
  }
}

/** Every reference a formula reads (ref nodes; names and tables are left out). */
export function areasOf(formula: string, sheetIdOf: SheetIds, limits?: (sheetId: string) => { lastRow: number; lastColumn: number } | null): Area[] {
  const out: Area[] = []
  for (const token of tokenize(formula)) {
    if (token.kind !== 'ref') continue
    const area = areaOf(token.text, sheetIdOf, limits)
    if (area) out.push(area)
  }
  return out
}

/** Names a formula uses (upper case). */
export function namesIn(formula: string): string[] {
  return tokenize(formula).filter((t) => t.kind === 'name').map((t) => t.text.replace(/^.*!/, '').toUpperCase())
}

/** The operands a formula adds or subtracts: `=A1+B1-SUM(C1:C3)` → A1, B1, C1:C3 (with their sign). Null when it does anything else. */
export function additiveTerms(node: Node): Array<{ node: Node; sign: 1 | -1 }> | null {
  const out: Array<{ node: Node; sign: 1 | -1 }> = []
  const visit = (n: Node, sign: 1 | -1): boolean => {
    switch (n.kind) {
      case 'ref':
        out.push({ node: n, sign })
        return true
      case 'number':
        return true
      case 'paren':
        return visit(n.inner, sign)
      case 'unary':
        return n.op === '-' ? visit(n.operand, (-sign) as 1 | -1) : n.op === '+' ? visit(n.operand, sign) : false
      case 'binary':
        if (n.op === '+') return visit(n.left, sign) && visit(n.right, sign)
        if (n.op === '-') return visit(n.left, sign) && visit(n.right, (-sign) as 1 | -1)
        return false
      case 'call':
        if (n.name.toUpperCase() !== 'SUM') return false
        return n.args.every((arg) => !arg || visit(arg, sign))
      default:
        return false
    }
  }
  return visit(node, 1) ? out : null
}

/** `$B$5`-style text for a cell. */
export function cellText(row: number, column: number, absolute = false): string {
  return absolute ? `$${columnLabel(column)}$${row + 1}` : `${columnLabel(column)}${row + 1}`
}

export function areaText(area: Omit<Area, 'sheetId'>, sheetName?: string): string {
  const a = cellText(area.startRow, area.startColumn)
  const b = cellText(area.endRow, area.endColumn)
  return `${sheetName ? `${quoteSheet(sheetName)}!` : ''}${a === b ? a : `${a}:${b}`}`
}

function writeRef(ref: ParsedRef, prefix: string, dRow: number, dColumn: number): string | null {
  const a = ref.absolute
  const startRow = a.startRow ? ref.startRow : ref.startRow + dRow
  const endRow = a.endRow ? ref.endRow : ref.endRow + dRow
  const startColumn = a.startColumn ? ref.startColumn : ref.startColumn + dColumn
  const endColumn = a.endColumn ? ref.endColumn : ref.endColumn + dColumn
  if (startRow < 0 || startColumn < 0 || endRow < 0 || endColumn < 0) return null
  const cell = (row: number, column: number, rowAbs: boolean, columnAbs: boolean) => `${columnAbs ? '$' : ''}${columnLabel(column)}${rowAbs ? '$' : ''}${row + 1}`
  if (ref.wholeColumns) return `${prefix}${a.startColumn ? '$' : ''}${columnLabel(startColumn)}:${a.endColumn ? '$' : ''}${columnLabel(endColumn)}`
  if (ref.wholeRows) return `${prefix}${a.startRow ? '$' : ''}${startRow + 1}:${a.endRow ? '$' : ''}${endRow + 1}`
  const first = cell(startRow, startColumn, a.startRow, a.startColumn)
  const single = ref.startRow === ref.endRow && ref.startColumn === ref.endColumn && a.startRow === a.endRow && a.startColumn === a.endColumn
  return single ? `${prefix}${first}` : `${prefix}${first}:${cell(endRow, endColumn, a.endRow, a.endColumn)}`
}

const SHEET_PREFIX = /^((?:\[[^\]]+\])?(?:'(?:[^']|'')+'|[A-Za-z0-9_.¡-￿]+)!)/

/** A formula as if copied `dRow` rows down and `dColumn` columns right; null when a reference falls off the sheet. */
export function shiftFormula(formula: string, dRow: number, dColumn: number): string | null {
  let out = ''
  let last = 0
  for (const token of tokenize(formula)) {
    if (token.kind !== 'ref') continue
    const ref = parseRef(token.text)
    if (!ref) continue
    // Univer may write `Sheet1!A1:Sheet1!B2`; keep the first prefix.
    const prefix = SHEET_PREFIX.exec(token.text)?.[1] ?? ''
    const moved = writeRef(ref, prefix, dRow, dColumn)
    if (moved === null) return null
    out += formula.slice(last, token.start) + moved
    last = token.end
  }
  return out + formula.slice(last)
}
