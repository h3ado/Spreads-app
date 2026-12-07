/**
 * Range arithmetic for chart sources: how a source range moves when rows and
 * columns are inserted, deleted or dragged elsewhere, and reading and writing
 * `Sheet!A1:C9` references in the editor. Pure functions.
 */
import { parseRange, rangeName } from '../io/a1'
import type { CellRange } from './model'

export function rangesIntersect(a: CellRange, b: CellRange): boolean {
  return a.startRow <= b.endRow && b.startRow <= a.endRow && a.startColumn <= b.endColumn && b.startColumn <= a.endColumn
}

export function sameRange(a: CellRange, b: CellRange): boolean {
  return a.startRow === b.startRow && a.endRow === b.endRow && a.startColumn === b.startColumn && a.endColumn === b.endColumn
}

type Span = [start: number, end: number]

/** Inserting inside a span stretches it; inserting at or before its start pushes it along. */
function insertInto([start, end]: Span, at: number, count: number): Span {
  if (at <= start) return [start + count, end + count]
  if (at <= end) return [start, end + count]
  return [start, end]
}

/** Removes `count` positions from `at`. `null` when the whole span is deleted. */
function removeFrom([start, end]: Span, at: number, count: number): Span | null {
  const last = at + count - 1
  if (last < start) return [start - count, end - count]
  if (at > end) return [start, end]
  if (at <= start && last >= end) return null
  const removedInside = Math.min(end, last) - Math.max(start, at) + 1
  const nextStart = at < start ? at : start
  return [nextStart, nextStart + (end - start + 1 - removedInside) - 1]
}

/**
 * Moves `count` positions starting at `from` so they land before position `to`
 * (both given in the layout before the move, as Univer reports them). A span
 * follows the move only when it lies entirely inside the moved block; otherwise
 * it shifts to make room, like a formula reference does.
 */
function moveWithin([start, end]: Span, from: number, count: number, to: number): Span {
  const fromEnd = from + count - 1
  const destination = to > from ? to - count : to
  if (start >= from && end <= fromEnd) return [start - from + destination, end - from + destination]
  const position = (index: number): number => {
    if (index >= from && index <= fromEnd) return index - from + destination
    let next = index
    if (index > fromEnd) next -= count
    if (next >= destination) next += count
    return next
  }
  // A span that only partly overlaps the moved block keeps its outer cells.
  const a = position(start >= from && start <= fromEnd ? fromEnd + 1 : start)
  const b = position(end >= from && end <= fromEnd ? from - 1 : end)
  return a <= b ? [a, b] : [start, end]
}

const rowsOf = (range: CellRange): Span => [range.startRow, range.endRow]
const columnsOf = (range: CellRange): Span => [range.startColumn, range.endColumn]
const withRows = (range: CellRange, span: Span | null): CellRange | null =>
  span && { ...range, startRow: span[0], endRow: span[1] }
const withColumns = (range: CellRange, span: Span | null): CellRange | null =>
  span && { ...range, startColumn: span[0], endColumn: span[1] }

export const insertRows = (range: CellRange, at: number, count: number): CellRange =>
  withRows(range, insertInto(rowsOf(range), at, count)) as CellRange
export const insertColumns = (range: CellRange, at: number, count: number): CellRange =>
  withColumns(range, insertInto(columnsOf(range), at, count)) as CellRange
/** `null` when every row of the range was deleted. */
export const removeRows = (range: CellRange, at: number, count: number): CellRange | null =>
  withRows(range, removeFrom(rowsOf(range), at, count))
export const removeColumns = (range: CellRange, at: number, count: number): CellRange | null =>
  withColumns(range, removeFrom(columnsOf(range), at, count))
export const moveRows = (range: CellRange, from: number, count: number, to: number): CellRange =>
  withRows(range, moveWithin(rowsOf(range), from, count, to)) as CellRange
export const moveColumns = (range: CellRange, from: number, count: number, to: number): CellRange =>
  withColumns(range, moveWithin(columnsOf(range), from, count, to)) as CellRange

export interface SourceRef {
  /** Sheet name when the reference names one, otherwise `null` (the chart's own sheet). */
  sheet: string | null
  range: CellRange
}

/** Parses `A1:C9`, `Sheet2!A1:C9` or `'Q1 data'!$A$1:$C$9`. `null` when it is not a range. */
export function parseSourceRef(text: string): SourceRef | null {
  const trimmed = text.trim().replace(/^=/, '')
  const bang = trimmed.lastIndexOf('!')
  let sheet: string | null = null
  let address = trimmed
  if (bang >= 0) {
    sheet = trimmed.slice(0, bang).trim()
    address = trimmed.slice(bang + 1)
    if (/^'.*'$/.test(sheet)) sheet = sheet.slice(1, -1).replace(/''/g, "'")
    if (!sheet) return null
  }
  if (!/^\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?$/.test(address.trim())) return null
  const range = parseRange(address)
  // Row numbers start at 1; "A0" is not a cell.
  return range && range.startRow >= 0 ? { sheet, range } : null
}

export function formatSourceRef(sheet: string | null, range: CellRange): string {
  const address = rangeName(range)
  if (sheet === null) return address
  return `${/^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`}!${address}`
}
