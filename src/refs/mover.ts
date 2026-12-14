/**
 * The reference mover: one place that knows how a stored reference changes when the
 * workbook's structure changes, the way Excel moves the references in formulas.
 *
 * Given a structural change (rows or columns inserted, removed or moved; cells moved;
 * cells inserted or deleted with a shift, worked out by Univer; a sheet renamed or
 * deleted; a table or a table column renamed) it rewrites
 *
 *  - one reference or a list of them (`Sheet1!A1:B3`, `'Q1 Plan'!$C$3`, `A:C`, `3:5`,
 *    `Table1[Sales]`, a defined name), and
 *  - a whole formula or inline expression (`=SUM(Sheet1!B2:B9)*A2.Price`),
 *
 * keeping string literals, defined names, function names and references to other
 * workbooks as typed. A reference whose cells are all deleted becomes `#REF!` (with its
 * sheet, `Sheet2!#REF!`, as Excel writes it); a reference to a deleted sheet becomes
 * `#REF!`. Linked-data dot syntax (`A2.Price`, `A2:A5.[52 week high]`) moves its cell part.
 *
 * Built on src/util/ref-shift.ts (the index and span arithmetic every feature shares)
 * and the formula tokenizer of src/audit/formula/parse.ts; structured references go
 * through src/tables/structured-refs.ts. Pure: no engine, no DOM. The Univer glue that
 * turns commands into changes and features into mutations is src/refs/follow.ts.
 */
import { tokenize, type Token } from '../audit/formula/parse'
import { columnIndex, columnName } from '../io/a1'
import { renameColumnInFormula, renameTableInFormula } from '../tables/structured-refs'
import { type AxisChange, REF_ERROR, type SheetName, shiftIndex, shiftSpan } from '../util/ref-shift'

export { REF_ERROR }
export type { SheetName }

/** A block of cells (zero-based, inclusive). */
export interface Area {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

/** Last row / column index a whole-column / whole-row reference reaches. */
export const MAX_ROW = 1_048_575
export const MAX_COLUMN = 16_383

export type RefChange =
  /** Rows or columns inserted, removed, or moved (`to` counted before the move). */
  | AxisChange
  /** Cells cut from `from` and pasted at `to` (same size) on one sheet. */
  | { kind: 'move-range'; sheetId: string; from: Area; to: Area }
  /**
   * Any other change that moves cells on one sheet (insert cells shifting down/right, delete
   * cells shifting up/left, reorder): `map` says where a block of cells goes (null: deleted).
   * The Univer glue fills it with Univer's own reference-range rules.
   */
  | { kind: 'cells'; sheetId: string; map: (area: Area) => Area | null }
  | { kind: 'rename-sheet'; sheetId: string; oldName: string; newName: string }
  | { kind: 'remove-sheet'; sheetId: string; name: string }
  | { kind: 'rename-table'; oldName: string; newName: string }
  | { kind: 'rename-column'; table: string; oldName: string; newName: string }

/** How names in reference text are read: the workbook's sheets, and the sheet unqualified references mean. */
export interface MoverContext {
  /** Sheet that references without a sheet name belong to (null: they never move). */
  homeSheetId: string | null
  sheets: readonly SheetName[]
}

/** A sheet name as written before `!` (quoted unless it is a plain word that cannot be read as a cell). */
export function quoteSheet(name: string): string {
  return /^[A-Za-z_À-￿][A-Za-z0-9_.À-￿]*$/.test(name) && !/^[A-Za-z]{1,3}[0-9]+$/.test(name) && !/^(?:R\d*C\d*|[RC])$/i.test(name)
    ? name
    : `'${name.replace(/'/g, "''")}'`
}

// ------------------------------------------------------------------ areas

/** Which whole lines a reference covers: `A:C` covers every row, `3:5` every column. */
export type Whole = 'rows' | 'columns' | null

/**
 * Where a block of cells on `sheetId` goes; `undefined` when the change leaves it alone,
 * null when it is deleted. `whole` marks whole-column (`columns`) or whole-row (`rows`) references.
 */
export function moveArea(area: Area, sheetId: string, change: RefChange, whole: Whole = null): Area | null | undefined {
  if (!('sheetId' in change) || change.sheetId !== sheetId) return undefined
  switch (change.kind) {
    case 'insert':
    case 'remove':
    case 'move': {
      // A whole-column reference covers every row: inserting rows does not move it (Excel).
      if ((whole === 'columns' && change.axis === 'row') || (whole === 'rows' && change.axis === 'column')) return undefined
      const [startKey, endKey] = change.axis === 'row' ? ['startRow', 'endRow'] as const : ['startColumn', 'endColumn'] as const
      const start = area[startKey]
      const end = area[endKey]
      let span: [number, number] | null
      if (change.kind === 'move') {
        const a = shiftIndex(start, change)!
        const b = shiftIndex(end, change)!
        span = a <= b ? [a, b] : [start, end]
      } else if (start === end) {
        const moved = shiftIndex(start, change)
        span = moved === null ? null : [moved, moved]
      } else span = shiftSpan(start, end, change)
      if (!span) return null
      return span[0] === start && span[1] === end ? undefined : { ...area, [startKey]: span[0], [endKey]: span[1] }
    }
    case 'move-range': {
      if (whole) return undefined
      const { from, to } = change
      if (contains(from, area)) {
        const rows = to.startRow - from.startRow
        const columns = to.startColumn - from.startColumn
        if (!rows && !columns) return undefined
        return { startRow: area.startRow + rows, endRow: area.endRow + rows, startColumn: area.startColumn + columns, endColumn: area.endColumn + columns }
      }
      // Cells pasted over the referenced ones: the reference is lost, as in Excel.
      if (contains(to, area)) return null
      return undefined
    }
    case 'cells': {
      if (whole) return undefined
      const next = change.map({ ...area })
      if (!next) return null
      return sameArea(next, area) ? undefined : next
    }
    default:
      return undefined
  }
}

const contains = (outer: Area, inner: Area) =>
  inner.startRow >= outer.startRow && inner.endRow <= outer.endRow && inner.startColumn >= outer.startColumn && inner.endColumn <= outer.endColumn

const sameArea = (a: Area, b: Area) => a.startRow === b.startRow && a.endRow === b.endRow && a.startColumn === b.startColumn && a.endColumn === b.endColumn

/** Where one cell goes; `undefined` when it stays, null when it was deleted. */
export function moveCell(cell: { row: number; column: number }, sheetId: string, change: RefChange): { row: number; column: number } | null | undefined {
  const moved = moveArea({ startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column }, sheetId, change)
  if (moved === undefined || moved === null) return moved
  return { row: moved.startRow, column: moved.startColumn }
}

// ------------------------------------------------------------------ one reference

type Part =
  | { type: 'cell'; colAbs: string; column: number; rowAbs: string; row: number }
  | { type: 'col'; abs: string; column: number }
  | { type: 'row'; abs: string; row: number }

interface ParsedRef {
  /** The sheet part with its `!` as written ('' when none). */
  prefix: string
  sheetName: string | null
  parts: [Part] | [Part, Part]
  /** Univer writes `Sheet1!A1:Sheet1!B2`: the second part's own prefix ('' when none). */
  secondPrefix: string
}

/** Splits `'My sheet'!A1` into its sheet part (with `!`) and the rest; external references give null. */
function splitPrefix(text: string): { prefix: string; name: string | null; rest: string } | null {
  if (text.startsWith("'")) {
    let i = 1
    while (i < text.length) {
      if (text[i] === "'" && text[i + 1] === "'") i += 2
      else if (text[i] === "'") break
      else i++
    }
    if (text[i + 1] !== '!') return null
    const name = text.slice(1, i).replace(/''/g, "'")
    if (name.includes('[')) return null
    return { prefix: text.slice(0, i + 2), name, rest: text.slice(i + 2) }
  }
  const bang = text.indexOf('!')
  if (bang < 0) return { prefix: '', name: null, rest: text }
  const name = text.slice(0, bang)
  if (!name || name.includes('[') || name.includes(':')) return null
  return { prefix: text.slice(0, bang + 1), name, rest: text.slice(bang + 1) }
}

const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7})$/
const COL = /^(\$?)([A-Za-z]{1,3})$/
const ROW = /^(\$?)([0-9]{1,7})$/

function parsePart(text: string): Part | null {
  let m = CELL.exec(text)
  if (m) {
    const row = Number(m[4]) - 1
    const column = columnIndex(m[2])
    return row >= 0 && column <= MAX_COLUMN ? { type: 'cell', colAbs: m[1], column, rowAbs: m[3], row } : null
  }
  if ((m = COL.exec(text))) {
    const column = columnIndex(m[2])
    return column <= MAX_COLUMN ? { type: 'col', abs: m[1], column } : null
  }
  if ((m = ROW.exec(text))) return Number(m[2]) >= 1 ? { type: 'row', abs: m[1], row: Number(m[2]) - 1 } : null
  return null
}

/** A reference as text (`Sheet1!$B$4:C5`, `'My sheet'!A:A`, `3:5`), or null when it is not one this module moves. */
export function parseReference(text: string): ParsedRef | null {
  const head = splitPrefix(text)
  if (!head) return null
  const colon = head.rest.indexOf(':')
  if (colon < 0) {
    const part = parsePart(head.rest)
    return part && part.type === 'cell' ? { prefix: head.prefix, sheetName: head.name, parts: [part], secondPrefix: '' } : null
  }
  const first = parsePart(head.rest.slice(0, colon))
  const tail = splitPrefix(head.rest.slice(colon + 1))
  if (!first || !tail) return null
  if (tail.name !== null && (head.name === null || tail.name.toLowerCase() !== head.name.toLowerCase())) return null
  const second = parsePart(tail.rest)
  if (!second || second.type !== first.type) return null
  return { prefix: head.prefix, sheetName: head.name, parts: [first, second], secondPrefix: tail.prefix }
}

function writePart(part: Part): string {
  if (part.type === 'cell') return `${part.colAbs}${columnName(part.column)}${part.rowAbs}${part.row + 1}`
  if (part.type === 'col') return `${part.abs}${columnName(part.column)}`
  return `${part.abs}${part.row + 1}`
}

function writeReference(ref: ParsedRef): string {
  return ref.prefix + writePart(ref.parts[0]) + (ref.parts[1] ? `:${ref.secondPrefix}${writePart(ref.parts[1])}` : '')
}

function areaOf(ref: ParsedRef): { area: Area; whole: Whole } {
  const [a, b = a] = ref.parts
  if (a.type === 'col' && b.type === 'col') {
    return { area: { startRow: 0, endRow: MAX_ROW, startColumn: Math.min(a.column, b.column), endColumn: Math.max(a.column, b.column) }, whole: 'columns' }
  }
  if (a.type === 'row' && b.type === 'row') {
    return { area: { startRow: Math.min(a.row, b.row), endRow: Math.max(a.row, b.row), startColumn: 0, endColumn: MAX_COLUMN }, whole: 'rows' }
  }
  const x = a as Extract<Part, { type: 'cell' }>
  const y = b as Extract<Part, { type: 'cell' }>
  return {
    area: { startRow: Math.min(x.row, y.row), endRow: Math.max(x.row, y.row), startColumn: Math.min(x.column, y.column), endColumn: Math.max(x.column, y.column) },
    whole: null,
  }
}

/** The reference with its parts set to `area`, each end keeping its own `$` marks and side. */
function withArea(ref: ParsedRef, area: Area): ParsedRef {
  const parts = ref.parts.map((part) => ({ ...part })) as ParsedRef['parts']
  const [a, b] = parts
  if (!b) {
    const cell = a as Extract<Part, { type: 'cell' }>
    if (area.startRow === area.endRow && area.startColumn === area.endColumn) return { ...ref, parts: [{ ...cell, row: area.startRow, column: area.startColumn }] }
    // A single cell that grew into a block (cells inserted into it never do this; Univer's rules might).
    return { ...ref, parts: [{ ...cell, row: area.startRow, column: area.startColumn }, { ...cell, row: area.endRow, column: area.endColumn }] }
  }
  const set = (first: Part, second: Part, key: 'row' | 'column', start: number, end: number) => {
    if (!(key in first) || !(key in second)) return
    const p = first as unknown as Record<string, number>
    const q = second as unknown as Record<string, number>
    if (p[key] <= q[key]) {
      p[key] = start
      q[key] = end
    } else {
      p[key] = end
      q[key] = start
    }
  }
  set(a, b, 'row', area.startRow, area.endRow)
  set(a, b, 'column', area.startColumn, area.endColumn)
  return { ...ref, parts: [a, b] }
}

function sheetIdOf(ref: ParsedRef, ctx: MoverContext): string | null {
  if (ref.sheetName === null) return ctx.homeSheetId
  const lower = ref.sheetName.toLowerCase()
  return ctx.sheets.find((sheet) => sheet.name.toLowerCase() === lower)?.id ?? null
}

/** One parsed reference after a change: its new text, or null when the change leaves it alone. */
function moveParsed(ref: ParsedRef, change: RefChange, ctx: MoverContext): string | null {
  switch (change.kind) {
    case 'rename-sheet': {
      if (ref.sheetName === null || ref.sheetName.toLowerCase() !== change.oldName.toLowerCase()) return null
      if (sheetIdOf(ref, ctx) !== null && sheetIdOf(ref, ctx) !== change.sheetId) return null
      const prefix = `${quoteSheet(change.newName)}!`
      return writeReference({ ...ref, prefix, secondPrefix: ref.secondPrefix ? prefix : '' })
    }
    case 'remove-sheet':
      return ref.sheetName !== null && sheetIdOf(ref, ctx) === change.sheetId ? REF_ERROR : null
    case 'rename-table':
    case 'rename-column':
      return null
    default: {
      const sheetId = sheetIdOf(ref, ctx)
      if (sheetId === null) return null
      const { area, whole } = areaOf(ref)
      const moved = moveArea(area, sheetId, change, whole)
      if (moved === undefined) return null
      if (moved === null) return `${ref.prefix}${REF_ERROR}`
      return writeReference(withArea(ref, moved))
    }
  }
}

// ------------------------------------------------------------------ formulas

/** `A2.Price`, `Sheet1!A2.[52 week high]`: the cell part and the field part of linked-data dot syntax. */
const DOT = /^((?:'(?:[^']|'')+'!|[^'![\]:]+!)?\$?[A-Za-z]{1,3}\$?[0-9]{1,7})(\.[A-Za-z_[\\¡-￿].*)$/s

interface Site {
  start: number
  end: number
  /** The reference text to move. */
  ref: string
  /** Kept after the moved reference (a dot-syntax field). */
  suffix: string
}

/** Where the references in a formula are (string literals, names and external references skipped). */
function referenceSites(tokens: Token[]): Site[] {
  const sites: Site[] = []
  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i]
    if (token.kind === 'ref') {
      // `A2:A5.Price`: the tokenizer gives `A2`, `:` and the name `A5.Price`.
      const colon = tokens[i + 1]
      const next = tokens[i + 2]
      if (colon?.kind === 'op' && colon.text === ':' && next && (next.kind === 'name' || next.kind === 'table') && CELL_ONLY.test(token.text.replace(/^.*!/, ''))) {
        const dot = DOT.exec(next.text)
        if (dot && !dot[1].includes('!')) {
          sites.push({ start: token.start, end: next.end, ref: `${token.text}:${dot[1]}`, suffix: dot[2] })
          i += 2
          continue
        }
      }
      sites.push({ start: token.start, end: token.end, ref: token.text, suffix: '' })
    } else if (token.kind === 'name' || token.kind === 'table') {
      const dot = DOT.exec(token.text)
      if (dot) sites.push({ start: token.start, end: token.end, ref: dot[1], suffix: dot[2] })
    }
  }
  return sites
}

const CELL_ONLY = /^\$?[A-Za-z]{1,3}\$?[0-9]{1,7}$/

/**
 * A formula or expression (with or without its `=`), or a list of references, after a change.
 * Returns the same string when nothing in it moves.
 */
export function moveFormula(formula: string, change: RefChange, ctx: MoverContext): string {
  if (typeof formula !== 'string' || !formula) return formula
  if (change.kind === 'rename-table') return renameTableInFormula(formula, change.oldName, change.newName)
  if (change.kind === 'rename-column') return renameColumnInFormula(formula, { tables: [] }, change.table, change.oldName, change.newName)
  if (change.kind === 'rename-sheet' || change.kind === 'remove-sheet') {
    const name = change.kind === 'rename-sheet' ? change.oldName : change.name
    if (!name.includes("'") && !formula.toLowerCase().includes(name.toLowerCase())) return formula
  }
  const tokens = tokenize(formula)
  let out = ''
  let at = 0
  let changed = false
  for (const site of referenceSites(tokens)) {
    const parsed = parseReference(site.ref)
    if (!parsed) continue
    const next = moveParsed(parsed, change, ctx)
    if (next === null || next === site.ref) continue
    out += formula.slice(at, site.start) + next + site.suffix
    at = site.end
    changed = true
  }
  return changed ? out + formula.slice(at) : formula
}

/** A formula after several changes in turn. */
export function moveFormulaAll(formula: string, changes: readonly RefChange[], ctx: MoverContext): string {
  let text = formula
  for (const change of changes) text = moveFormula(text, change, ctx)
  return text
}

/** Every sheet-qualified reference whose sheet `rename` gives a new name for (by its current name). */
export function renameSheetsInFormula(formula: string, rename: (name: string) => string | null): string {
  if (typeof formula !== 'string' || !formula.includes('!')) return formula
  let out = ''
  let at = 0
  let changed = false
  for (const site of referenceSites(tokenize(formula))) {
    const parsed = parseReference(site.ref)
    if (!parsed || parsed.sheetName === null) continue
    const name = rename(parsed.sheetName)
    if (name === null || name === parsed.sheetName) continue
    const prefix = `${quoteSheet(name)}!`
    out += formula.slice(at, site.start) + writeReference({ ...parsed, prefix, secondPrefix: parsed.secondPrefix ? prefix : '' }) + site.suffix
    at = site.end
    changed = true
  }
  return changed ? out + formula.slice(at) : formula
}

/** Whether reference or formula text holds a reference lost to a deletion. */
export const hasRefError = (text: string | null | undefined): boolean => !!text && text.toUpperCase().includes(REF_ERROR)
