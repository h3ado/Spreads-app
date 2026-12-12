/**
 * Keeping stored references on the same cells when rows and columns are inserted,
 * removed or moved, the way Excel's formula references behave. Shared by pivots
 * (src/data/pivot/shift.ts), what-if state (src/whatif/state.ts), the Monte Carlo
 * set-up (src/risk), Solver models (src/analysis) and scenarios. Pure.
 *
 * Rules: inserting before a reference pushes it along; inserting inside a range
 * grows it; removing part of a range shrinks it; removing a referenced single
 * cell (or all of a range) leaves the reference invalid (`#REF!`). Other sheets
 * are never affected.
 */
import { columnIndex, columnName } from '../io/a1'

export type AxisChange =
  | { kind: 'insert' | 'remove'; axis: 'row' | 'column'; sheetId: string; at: number; count: number }
  /** `count` rows or columns starting at `at` are moved to sit before position `to` (as counted before the move). */
  | { kind: 'move'; axis: 'row' | 'column'; sheetId: string; at: number; count: number; to: number }

/** An insert or a removal (what pivots and the reference rewrites handle). */
export type InsertRemove = Extract<AxisChange, { kind: 'insert' | 'remove' }>

/** Univer's structural mutations, by id. */
export const STRUCTURE_MUTATIONS: Record<string, Pick<InsertRemove, 'kind' | 'axis'>> = {
  'sheet.mutation.insert-row': { kind: 'insert', axis: 'row' },
  'sheet.mutation.insert-col': { kind: 'insert', axis: 'column' },
  'sheet.mutation.remove-rows': { kind: 'remove', axis: 'row' },
  'sheet.mutation.remove-col': { kind: 'remove', axis: 'column' },
}

export const REF_ERROR = '#REF!'

/** Where position `index` ends up; null when it was removed. */
export function shiftIndex(index: number, change: AxisChange): number | null {
  const { at, count } = change
  if (change.kind !== 'move') {
    if (change.kind === 'insert') return index >= at ? index + count : index
    return index < at ? index : index < at + count ? null : index - count
  }
  const destination = change.to > at ? change.to - count : change.to
  if (index >= at && index < at + count) return index - at + destination
  let next = index
  if (index >= at + count) next -= count
  if (next >= destination) next += count
  return next
}

/**
 * A span [start, end] after an insert or removal: inserting at or before its start
 * pushes it, inside it grows it; removing shrinks it. Null when all of it is removed.
 */
export function shiftSpan(start: number, end: number, change: InsertRemove): [number, number] | null {
  if (change.kind === 'insert') {
    if (change.at <= start) return [start + change.count, end + change.count]
    if (change.at <= end) return [start, end + change.count]
    return [start, end]
  }
  const last = change.at + change.count - 1
  const removedInside = Math.max(0, Math.min(end, last) - Math.max(start, change.at) + 1)
  if (removedInside === end - start + 1) return null
  const before = Math.max(0, Math.min(start - 1, last) - change.at + 1)
  return [start - before, end - before - removedInside]
}

export interface CellPoint {
  row: number
  column: number
}

export interface Span {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

/** A single cell after an insert or removal; null when its row or column was removed (Excel's #REF!). */
export function shiftPoint<T extends CellPoint>(cell: T, cellSheetId: string, change: InsertRemove): T | null {
  if (cellSheetId !== change.sheetId) return cell
  const key = change.axis === 'row' ? 'row' : 'column'
  const moved = shiftIndex(cell[key], change)
  if (moved === null) return null
  return moved === cell[key] ? cell : { ...cell, [key]: moved }
}

/** A range after an insert or removal; null when all of it was removed. A single cell is treated as `shiftPoint` does. */
export function shiftArea<T extends Span>(range: T, rangeSheetId: string, change: InsertRemove): T | null {
  if (rangeSheetId !== change.sheetId) return range
  const [startKey, endKey] = change.axis === 'row' ? ['startRow', 'endRow'] as const : ['startColumn', 'endColumn'] as const
  const span = shiftSpan(range[startKey], range[endKey], change)
  if (!span) return null
  return span[0] === range[startKey] && span[1] === range[endKey] ? range : { ...range, [startKey]: span[0], [endKey]: span[1] }
}

// ------------------------------------------------------------- reference text

export interface SheetName {
  id: string
  name: string
}

/** Where unqualified references in a text live, and the workbook's sheets by name. */
export interface RefTextContext {
  homeSheetId: string
  sheets: SheetName[]
}

const CELL = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$/

interface ParsedRef {
  /** The sheet part as typed, with its `!` (empty when none). */
  prefix: string
  sheetName: string | null
  parts: Array<{ colAbs: string; column: number; rowAbs: string; row: number }>
}

/** `Sheet1!$B$4:C5`, `'My sheet'!A1`, `B4`; null when it is not a plain A1 reference. */
function parseOne(text: string): ParsedRef | null {
  const trimmed = text.trim()
  const bang = trimmed.lastIndexOf('!')
  let prefix = ''
  let sheetName: string | null = null
  let rest = trimmed
  if (bang >= 0) {
    prefix = trimmed.slice(0, bang + 1)
    let name = trimmed.slice(0, bang).trim()
    if (name.startsWith("'") && name.endsWith("'") && name.length >= 2) name = name.slice(1, -1).replace(/''/g, "'")
    sheetName = name
    rest = trimmed.slice(bang + 1)
  }
  const pieces = rest.split(':')
  if (pieces.length > 2) return null
  const parts: ParsedRef['parts'] = []
  for (const piece of pieces) {
    const m = CELL.exec(piece.trim())
    if (!m) return null
    parts.push({ colAbs: m[1], column: columnIndex(m[2]), rowAbs: m[3], row: Number(m[4]) - 1 })
  }
  return { prefix, sheetName, parts }
}

function writeOne(ref: ParsedRef): string {
  return ref.prefix + ref.parts.map((p) => `${p.colAbs}${columnName(p.column)}${p.rowAbs}${p.row + 1}`).join(':')
}

/** Splits `A1:B2,C3` at commas outside quoted sheet names. */
export function splitRefList(text: string): string[] {
  const parts: string[] = []
  let current = ''
  let quoted = false
  for (const ch of text) {
    if (ch === "'") quoted = !quoted
    if (ch === ',' && !quoted) {
      parts.push(current)
      current = ''
    } else current += ch
  }
  parts.push(current)
  return parts
}

function sheetIdOf(ref: ParsedRef, context: RefTextContext): string | null {
  if (ref.sheetName === null) return context.homeSheetId
  const lower = ref.sheetName.toLowerCase()
  return context.sheets.find((sheet) => sheet.name.toLowerCase() === lower)?.id ?? null
}

/**
 * One reference (cell or range) after an insert or removal. Text that is not a reference
 * (a number, `#REF!` already) is returned as typed. A removed cell or range becomes `#REF!`
 * (with its sheet part, as Excel writes `Sheet2!#REF!`).
 */
export function shiftRefTextOne(text: string, change: InsertRemove, context: RefTextContext): string {
  const ref = parseOne(text)
  if (!ref || sheetIdOf(ref, context) !== change.sheetId) return text
  const lead = /^\s*/.exec(text)![0]
  const tail = /\s*$/.exec(text)![0]
  const key = change.axis === 'row' ? 'row' : 'column'
  if (ref.parts.length === 1) {
    const moved = shiftIndex(ref.parts[0][key], change)
    if (moved === null) return `${lead}${ref.prefix}${REF_ERROR}${tail}`
    if (moved === ref.parts[0][key]) return text
    ref.parts[0][key] = moved
    return lead + writeOne(ref) + tail
  }
  const [a, b] = ref.parts
  const start = Math.min(a[key], b[key])
  const end = Math.max(a[key], b[key])
  const span = shiftSpan(start, end, change)
  if (!span) return `${lead}${ref.prefix}${REF_ERROR}${tail}`
  if (span[0] === start && span[1] === end) return text
  const [first, second] = a[key] <= b[key] ? [a, b] : [b, a]
  first[key] = span[0]
  second[key] = span[1]
  return lead + writeOne(ref) + tail
}

/** A comma-separated list of references after an insert or removal (see `shiftRefTextOne`). */
export function shiftRefText(text: string, change: InsertRemove, context: RefTextContext): string {
  if (!text) return text
  const parts = splitRefList(text)
  const next = parts.map((part) => shiftRefTextOne(part, change, context))
  return next.every((part, i) => part === parts[i]) ? text : next.join(',')
}

/** Quotes a sheet name for a reference unless it is a plain word. */
export function sheetRefName(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`
}

/** Renames the sheet part of every reference in a comma-separated list that names `oldName`. */
export function renameSheetInRefText(text: string, oldName: string, newName: string): string {
  if (!text || !text.includes('!')) return text
  const lower = oldName.toLowerCase()
  const parts = splitRefList(text)
  const next = parts.map((part) => {
    const bang = part.lastIndexOf('!')
    if (bang < 0) return part
    const lead = /^\s*/.exec(part)![0]
    let name = part.slice(0, bang).trim()
    if (name.startsWith("'") && name.endsWith("'") && name.length >= 2) name = name.slice(1, -1).replace(/''/g, "'")
    if (name.toLowerCase() !== lower) return part
    return `${lead}${sheetRefName(newName)}${part.slice(bang)}`
  })
  return next.every((part, i) => part === parts[i]) ? text : next.join(',')
}

/** Every reference in a list naming `sheetName` becomes `#REF!` (the sheet was deleted). */
export function dropSheetInRefText(text: string, sheetName: string): string {
  if (!text || !text.includes('!')) return text
  const lower = sheetName.toLowerCase()
  const parts = splitRefList(text)
  const next = parts.map((part) => {
    const ref = parseOne(part)
    if (!ref || ref.sheetName === null || ref.sheetName.toLowerCase() !== lower) return part
    return REF_ERROR
  })
  return next.every((part, i) => part === parts[i]) ? text : next.join(',')
}

/** Whether reference text holds an invalid reference. */
export const hasRefError = (text: string | null | undefined): boolean => !!text && text.toUpperCase().includes(REF_ERROR)
