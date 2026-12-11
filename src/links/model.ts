/**
 * The link cache: for each workbook this one refers to, the values of the
 * cells it refers to, kept in the `SHEET_LINKS_PLUGIN` resource so formulas
 * calculate without the other file (as Excel does with a closed workbook).
 *
 * { version: 1, books: [{ id, file, target?, status, updatedAt?, sheets: [{ name, cells: { A1: value } }], names? }] }
 *
 * A value is a number, text, boolean, an error (`{ e: '#N/A' }`) or null.
 * Pure: no engine, no DOM.
 */
import { columnName, parseCell, parseRange } from '../io/a1'
import { fileKey } from './refs'

export const LINKS_RESOURCE = 'SHEET_LINKS_PLUGIN'

export type CachedValue = number | string | boolean | { e: string } | null

export type LinkStatus =
  /** Values read from the file this workbook was imported from (Excel's cache). */
  | 'cached'
  /** Values refreshed from the linked workbook by Update Values. */
  | 'updated'
  /** No values yet: a reference was typed, or the linked file lacked the sheet. */
  | 'missing'

export interface LinkSheet {
  name: string
  /** Cached values by A1 address. */
  cells: Record<string, CachedValue>
}

export interface LinkName {
  name: string
  /** As Excel writes it: `=Sheet1!$A$1`. */
  refersTo: string
  /** Sheet name for a sheet-scoped name. */
  sheet?: string
}

export interface LinkBook {
  id: string
  /** File name (no folder): what formulas show between the brackets. */
  file: string
  /** Where Excel's relationship points (a relative path or a file:/// URL), kept for export. */
  target?: string
  status: LinkStatus
  /** When Update Values last read the file (ms since 1970). */
  updatedAt?: number
  sheets: LinkSheet[]
  names?: LinkName[]
}

export interface LinksState {
  version: 1
  books: LinkBook[]
}

export const emptyLinks = (): LinksState => ({ version: 1, books: [] })

export function readLinks(value: unknown): LinksState {
  const raw = value as Partial<LinksState> | null
  if (!raw || !Array.isArray(raw.books)) return emptyLinks()
  const books: LinkBook[] = []
  for (const book of raw.books) {
    if (!book || typeof book.file !== 'string' || !book.file) continue
    books.push({
      id: typeof book.id === 'string' && book.id ? book.id : `link-${books.length + 1}`,
      file: book.file,
      ...(typeof book.target === 'string' ? { target: book.target } : {}),
      status: book.status === 'updated' || book.status === 'missing' ? book.status : 'cached',
      ...(typeof book.updatedAt === 'number' ? { updatedAt: book.updatedAt } : {}),
      sheets: Array.isArray(book.sheets) ? book.sheets.filter((s) => s && typeof s.name === 'string').map((s) => ({ name: s.name, cells: s.cells && typeof s.cells === 'object' ? s.cells : {} })) : [],
      ...(Array.isArray(book.names) ? { names: book.names.filter((n) => n && typeof n.name === 'string') } : {}),
    })
  }
  return { version: 1, books }
}

export function findBook(state: LinksState, file: string): LinkBook | undefined {
  const key = fileKey(file)
  return state.books.find((book) => fileKey(book.file) === key)
}

/** A plain range from `A1`, `A1:B3`, `A:B` (to `maxRow`) or `1:2` (to `maxColumn`). */
export function rangeOf(ref: string, maxRow = 1_048_575, maxColumn = 16_383): { startRow: number; endRow: number; startColumn: number; endColumn: number } | null {
  const text = ref.replace(/\$/g, '')
  const cell = parseRange(text)
  if (cell) return cell
  const columns = /^([A-Za-z]{1,3}):([A-Za-z]{1,3})$/.exec(text)
  if (columns) {
    const a = parseCell(`${columns[1]}1`)!.column
    const b = parseCell(`${columns[2]}1`)!.column
    return { startRow: 0, endRow: maxRow, startColumn: Math.min(a, b), endColumn: Math.max(a, b) }
  }
  const rows = /^(\d+):(\d+)$/.exec(text)
  if (rows) {
    const a = Number(rows[1]) - 1
    const b = Number(rows[2]) - 1
    return { startRow: Math.min(a, b), endRow: Math.max(a, b), startColumn: 0, endColumn: maxColumn }
  }
  return null
}

/** The address of every cell in a range, row by row (callers keep ranges small). */
export function* addresses(range: { startRow: number; endRow: number; startColumn: number; endColumn: number }): Generator<string> {
  for (let r = range.startRow; r <= range.endRow; r++) for (let c = range.startColumn; c <= range.endColumn; c++) yield `${columnName(c)}${r + 1}`
}

/** A defined name in the linked book, resolved to sheet + reference. */
export function resolveName(book: LinkBook, name: string, sheet = ''): { sheet: string; ref: string } | null {
  const key = name.toLowerCase()
  const found = (book.names ?? []).find((n) => n.name.toLowerCase() === key && (n.sheet ?? '').toLowerCase() === sheet.toLowerCase())
    ?? (book.names ?? []).find((n) => n.name.toLowerCase() === key && !n.sheet)
  if (!found) return null
  const text = found.refersTo.replace(/^=/, '')
  const m = /^(?:'((?:[^']|'')+)'|([^'!]+))!(.+)$/.exec(text)
  return m ? { sheet: (m[1] ?? m[2]).replace(/''/g, "'"), ref: m[3].replace(/\$/g, '') } : null
}
