/**
 * Data sheets: sheet tabs whose rows live in a DuckDB data table instead of in
 * Univer cells, so a sheet can hold millions of rows. Pure shapes and helpers,
 * shared by the eager entry, the lazy runtime, the formula functions and tests.
 *
 * A data sheet looks like a CSV opened in Excel: row 1 holds the field names
 * (frozen), row 2 is the table's first row in storage order, and column A is the
 * table's first column (calculated columns follow the table's own). Formulas on
 * normal sheets read it with the same addresses (`BigData!C:C`, `BigData!C2:C9`).
 */
import type { Filter } from '../data/model'

export interface SortKey {
  column: string
  descending: boolean
}

/** What the user arranged on a data sheet. Saved, and changed by undoable mutations. */
export interface DataSheetView {
  sort: SortKey[]
  filters: Filter[]
  search: string
  /** Column widths in pixels, by field name. */
  widths: Record<string, number>
}

export interface DataSheetDef {
  /** The Univer sheet id of the tab. */
  id: string
  /** The data table holding the rows. */
  tableId: string
  view: DataSheetView
}

export const EMPTY_VIEW: DataSheetView = { sort: [], filters: [], search: '', widths: {} }

/** Excel's row limit: a data sheet's rows beyond it are not written to .xlsx. */
export const EXCEL_MAX_ROWS = 1_048_576
/** Default for "open as a data sheet": files with more rows than this are not put into cells. */
export const DEFAULT_THRESHOLD = 200_000
/** Most rows "Extract to sheet" writes into cells. */
export const EXTRACT_MAX_ROWS = 200_000
/** Most cells "Copy selection" puts on the clipboard. */
export const COPY_MAX_CELLS = 1_000_000
/** Most cells a plain reference to a data sheet (not inside a supported aggregate) may return. */
export const RANGE_MAX_CELLS = 100_000
export const DEFAULT_WIDTH = 110
export const MIN_WIDTH = 32

const THRESHOLD_KEY = 'spreadsheet-app.bigsheet.threshold'

/** Rows above which an opened file becomes a data sheet (localStorage `spreadsheet-app.bigsheet.threshold`). */
export function dataSheetThreshold(): number {
  try {
    const stored = Number(globalThis.localStorage?.getItem(THRESHOLD_KEY))
    return Number.isFinite(stored) && stored > 0 ? Math.floor(stored) : DEFAULT_THRESHOLD
  } catch {
    return DEFAULT_THRESHOLD
  }
}

export function setDataSheetThreshold(rows: number | null): void {
  try {
    if (rows === null) globalThis.localStorage?.removeItem(THRESHOLD_KEY)
    else globalThis.localStorage?.setItem(THRESHOLD_KEY, String(Math.max(1, Math.floor(rows))))
  } catch {
    // Storage blocked: the default stays.
  }
}

/** Column letters for a zero-based index (A, B, … Z, AA …). */
export function columnLetters(index: number): string {
  let out = ''
  for (let n = index + 1; n > 0; n = Math.floor((n - 1) / 26)) out = String.fromCharCode(65 + ((n - 1) % 26)) + out
  return out
}

/** Zero-based index of column letters, or -1. */
export function columnIndexOf(letters: string): number {
  if (!/^[A-Za-z]{1,3}$/.test(letters)) return -1
  let n = 0
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64)
  return n - 1
}

const isObject = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)

/** Reads a saved view, keeping only what makes sense. */
export function migrateView(raw: unknown): DataSheetView {
  if (!isObject(raw)) return { ...EMPTY_VIEW, sort: [], filters: [], widths: {} }
  const sort = (Array.isArray(raw.sort) ? raw.sort : [])
    .filter((key): key is SortKey => isObject(key) && typeof key.column === 'string')
    .map((key) => ({ column: key.column, descending: key.descending === true }))
  const filters = (Array.isArray(raw.filters) ? raw.filters : [])
    .filter((filter): filter is Filter => isObject(filter) && typeof filter.column === 'string' && typeof filter.op === 'string')
  const widths: Record<string, number> = {}
  if (isObject(raw.widths)) {
    for (const [name, width] of Object.entries(raw.widths)) if (typeof width === 'number' && Number.isFinite(width) && width >= MIN_WIDTH) widths[name] = Math.round(width)
  }
  return { sort, filters, search: typeof raw.search === 'string' ? raw.search : '', widths }
}

/** Reads a saved data sheet; null for anything unusable. */
export function migrateDataSheet(raw: unknown): DataSheetDef | null {
  if (!isObject(raw) || typeof raw.id !== 'string' || !raw.id || typeof raw.tableId !== 'string' || !raw.tableId) return null
  return { id: raw.id, tableId: raw.tableId, view: migrateView(raw.view) }
}

export function isPlainView(view: Pick<DataSheetView, 'sort' | 'filters' | 'search'>): boolean {
  return view.sort.length === 0 && view.filters.length === 0 && !view.search.trim()
}
