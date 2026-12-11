/**
 * Slicers over sheet data (Univer tables and ranges): what each cell's item is,
 * the items a column offers, which rows a selection keeps, and the filter each
 * kind of target receives. Pure: cells in, keys and filters out.
 *
 * A cell's key follows the data feature's keys for the same value (src/data/db/filters.ts
 * `keyExpression`), so one slicer means the same thing to a pivot, a data table, a
 * Univer table and a chart: numbers stay numbers, text stays text, dates become
 * `YYYY-MM-DD` (or `2024`, `2024-Q1`, `2024-03`, `2024-W09` when grouped).
 */
import type { CellScalar, Filter, Grouping } from '../data/model'
import { epochMsFromSerial, isoDate } from '../data/model'
import { periodEnd, periodOf, periodStart, periodsBetween, type SlicerSpec, type TimelineUnit } from '../data/pivot/slicers'

/** One cell of a slicer column, as read from the sheet. */
export interface ColumnCell {
  /** Raw value; `null` for an empty cell. Dates are serial numbers. */
  value: CellScalar
  /** A number shown with a date format. */
  date: boolean
  /** The text Univer's own filters compare (`extractPureTextFromCell`): raw, unformatted. */
  text: string
  /** What the cell shows (formatted), used for item labels and Excel filter values. */
  label: string
}

/** Empty cells in a Univer table's manual filter (sheets-table's TABLE_FILTER_EMPTY_VALUE). */
export const TABLE_EMPTY_TOKEN = '__UNIVER_TABLE_FILTER_EMPTY__'

const isBlank = (cell: ColumnCell) => cell.value === null || cell.value === ''

/** ISO week (`2024-W09`) of a `YYYY-MM-DD` date. */
export function isoWeek(iso: string): string {
  const date = new Date(`${iso.slice(0, 10)}T00:00:00Z`)
  const day = date.getUTCDay() || 7
  // The Thursday of this week decides the ISO year.
  date.setUTCDate(date.getUTCDate() + 4 - day)
  const yearStart = Date.UTC(date.getUTCFullYear(), 0, 1)
  const week = Math.ceil(((date.getTime() - yearStart) / 86_400_000 + 1) / 7)
  return `${date.getUTCFullYear()}-W${String(week).padStart(2, '0')}`
}

/** `YYYY-MM-DD` of a date cell, or null. */
export function cellIsoDate(cell: ColumnCell): string | null {
  if (!cell.date || typeof cell.value !== 'number' || !Number.isFinite(cell.value)) return null
  return isoDate(epochMsFromSerial(Math.floor(cell.value + 1e-9)))
}

/** The item a cell belongs to. */
export function cellKey(cell: ColumnCell, group?: Grouping): CellScalar {
  if (isBlank(cell)) return null
  const iso = cellIsoDate(cell)
  if (iso) {
    if (group?.kind === 'date') {
      switch (group.by) {
        case 'year': return Number(iso.slice(0, 4))
        case 'quarter': return `${iso.slice(0, 4)}-Q${Math.floor((Number(iso.slice(5, 7)) - 1) / 3) + 1}`
        case 'month': return iso.slice(0, 7)
        case 'week': return isoWeek(iso)
        case 'day': return iso
      }
    }
    return iso
  }
  if (group?.kind === 'bin' && typeof cell.value === 'number' && group.size > 0) return Math.floor(cell.value / group.size) * group.size
  if (typeof cell.value === 'string') return cell.value
  return cell.value
}

/** A stable identity for a key (1 and "1" are different items). */
export function keyId(key: CellScalar): string {
  return key === null ? 'n:' : `${typeof key}:${String(key)}`
}

export interface ColumnItem {
  key: CellScalar
  label: string
  count: number
  /** Rows with this item survive the other slicers on the same data (Excel greys out items that do not). */
  hasData: boolean
}

/** Excel's built-in custom lists, which slicers sort by: month and weekday names come in calendar order. */
const CUSTOM_LISTS = [
  ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'],
  ['january', 'february', 'march', 'april', 'may', 'june', 'july', 'august', 'september', 'october', 'november', 'december'],
  ['sun', 'mon', 'tue', 'wed', 'thu', 'fri', 'sat'],
  ['sunday', 'monday', 'tuesday', 'wednesday', 'thursday', 'friday', 'saturday'],
]

function customOrder(a: string, b: string): number | null {
  const x = a.trim().toLowerCase()
  const y = b.trim().toLowerCase()
  for (const list of CUSTOM_LISTS) {
    const i = list.indexOf(x)
    const j = list.indexOf(y)
    if (i >= 0 && j >= 0) return i - j
  }
  return null
}

function compareKeys(a: CellScalar, b: CellScalar): number {
  const rank = (k: CellScalar) => (k === null ? 3 : typeof k === 'number' ? 0 : typeof k === 'string' ? 1 : 2)
  const ra = rank(a)
  const rb = rank(b)
  if (ra !== rb) return ra - rb
  if (typeof a === 'number' && typeof b === 'number') return a - b
  if (typeof a === 'string' && typeof b === 'string') return customOrder(a, b) ?? a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' })
  return Number(a) - Number(b)
}

function binLabel(value: number, size: number): string {
  const trim = (n: number) => String(Number(n.toPrecision(12)))
  return `${trim(value)} – ${trim(value + size)}`
}

/**
 * The distinct items of a column with their row counts, sorted as Excel sorts a
 * slicer (numbers, then text, then TRUE/FALSE, blank last). `visible[i]` says
 * whether row i survives the other slicers on the same data.
 */
export function columnItems(cells: readonly ColumnCell[], group?: Grouping, visible?: readonly boolean[], sort: 'asc' | 'desc' = 'asc'): ColumnItem[] {
  const items = new Map<string, ColumnItem>()
  cells.forEach((cell, i) => {
    const key = cellKey(cell, group)
    const id = keyId(key)
    let item = items.get(id)
    if (!item) {
      const label = key === null ? '(blank)'
        : group?.kind === 'bin' && typeof key === 'number' ? binLabel(key, group.size)
          : cellIsoDate(cell) ? String(key)
            : cell.label || String(key)
      item = { key, label, count: 0, hasData: false }
      items.set(id, item)
    }
    item.count += 1
    if (!visible || visible[i]) item.hasData = true
  })
  const out = [...items.values()].sort((a, b) => compareKeys(a.key, b.key))
  if (sort === 'desc') {
    const blanks = out.filter((item) => item.key === null)
    return [...out.filter((item) => item.key !== null).reverse(), ...blanks]
  }
  return out
}

/** Timeline periods covering every date in a column. */
export function columnPeriods(cells: readonly ColumnCell[], unit: TimelineUnit): string[] {
  let min: string | null = null
  let max: string | null = null
  for (const cell of cells) {
    const iso = cellIsoDate(cell)
    if (!iso) continue
    if (min === null || iso < min) min = iso
    if (max === null || iso > max) max = iso
  }
  return min && max ? periodsBetween(min, max, unit) : []
}

/** Periods of a timeline that hold at least one date among the given cells. */
export function periodsWithData(cells: readonly ColumnCell[], unit: TimelineUnit, visible?: readonly boolean[]): Set<string> {
  const out = new Set<string>()
  cells.forEach((cell, i) => {
    if (visible && !visible[i]) return
    const iso = cellIsoDate(cell)
    if (iso) out.add(periodOf(iso, unit))
  })
  return out
}

/** Whether a slicer filters at all. */
export function isFiltering(spec: Pick<SlicerSpec, 'kind' | 'selected' | 'from' | 'to'>): boolean {
  return spec.kind === 'timeline' ? !!(spec.from || spec.to) : spec.selected !== null
}

/** Which cells a slicer keeps, or null when it keeps everything. */
export function cellMatcher(spec: Pick<SlicerSpec, 'kind' | 'selected' | 'group' | 'unit' | 'from' | 'to'>): ((cell: ColumnCell) => boolean) | null {
  if (spec.kind === 'timeline') {
    const unit = spec.unit ?? 'month'
    const from = spec.from ? periodStart(spec.from, unit) : null
    const to = spec.to ? periodEnd(spec.to, unit) : null
    if (!from && !to) return null
    return (cell) => {
      const iso = cellIsoDate(cell)
      return !!iso && (!from || iso >= from) && (!to || iso <= to)
    }
  }
  if (spec.selected === null) return null
  const keep = new Set(spec.selected.map(keyId))
  return (cell) => keep.has(keyId(cellKey(cell, spec.group)))
}

/** Rows (positions in `cells`) a slicer keeps. */
export function keptRows(cells: readonly ColumnCell[], matcher: ((cell: ColumnCell) => boolean) | null): boolean[] {
  return cells.map((cell) => (matcher ? matcher(cell) : true))
}

/** Unique values in first-seen order. */
function unique(values: Iterable<string>): string[] {
  return [...new Set(values)]
}

/**
 * A Univer table's column filter for a selection: a manual filter listing the
 * text of every kept cell (sheets-table compares `String(cell value)`), or
 * `undefined` to clear the column's filter.
 */
export function tableColumnFilter(cells: readonly ColumnCell[], matcher: ((cell: ColumnCell) => boolean) | null): { filterType: 'manual'; values: string[] } | undefined {
  if (!matcher) return undefined
  return { filterType: 'manual', values: unique(cells.filter(matcher).map((cell) => (isBlank(cell) ? TABLE_EMPTY_TOKEN : cell.text))) }
}

/**
 * Criteria for one column of a sheet's AutoFilter (sheets-filter's `IFilterColumn`):
 * the kept cells' texts, with `blank` when empty cells are kept; null clears it.
 */
export function autoFilterColumn(colId: number, cells: readonly ColumnCell[], matcher: ((cell: ColumnCell) => boolean) | null): { colId: number; filters: { blank?: true; filters: string[] } } | null {
  if (!matcher) return null
  const kept = cells.filter(matcher)
  const blank = kept.some(isBlank)
  return { colId, filters: { ...(blank ? { blank: true as const } : {}), filters: unique(kept.filter((cell) => !isBlank(cell)).map((cell) => cell.text)) } }
}

/** The filter a slicer puts on a data table (DuckDB) or a pivot: the data feature's own filter shape. */
export function dataFilter(spec: SlicerSpec): Filter | null {
  if (spec.kind === 'timeline') {
    const unit = spec.unit ?? 'month'
    const from = spec.from ? periodStart(spec.from, unit) : null
    const to = spec.to ? periodEnd(spec.to, unit) : null
    if (!from && !to) return null
    return { column: spec.column, op: 'dateRange', from, to }
  }
  if (spec.selected === null) return null
  return { column: spec.column, op: 'in', values: spec.selected, group: spec.group }
}

/** Header text to column name: what a slicer column is matched by (trimmed, case-insensitive). */
export function sameColumn(a: string, b: string): boolean {
  return a.trim().toLowerCase() === b.trim().toLowerCase()
}

/** The position of a column name among headers, or -1. */
export function findColumn(headers: readonly string[], column: string): number {
  return headers.findIndex((header) => sameColumn(header, column))
}

/** A new list selection after clicking an item: plain click picks one (again: all), Ctrl/Cmd toggles. */
export function clickItem(selected: CellScalar[] | null, all: readonly CellScalar[], key: CellScalar, additive: boolean): CellScalar[] | null {
  const id = keyId(key)
  if (!additive) return selected && selected.length === 1 && keyId(selected[0]) === id ? null : [key]
  const next = new Set((selected ?? all).map(keyId))
  if (next.has(id)) next.delete(id)
  else next.add(id)
  if (next.size === all.length && all.every((k) => next.has(keyId(k)))) return null
  return all.filter((k) => next.has(keyId(k)))
}

/** A new timeline span after clicking a period: plain click picks one (again: all), shift extends from the anchor. */
export function clickPeriod(spec: Pick<SlicerSpec, 'from' | 'to'>, periods: readonly string[], key: string, anchor: string | null, extend: boolean): { from: string | null; to: string | null } {
  if (extend && anchor && periods.includes(anchor) && periods.includes(key)) {
    const a = periods.indexOf(anchor)
    const b = periods.indexOf(key)
    return { from: periods[Math.min(a, b)], to: periods[Math.max(a, b)] }
  }
  return spec.from === key && spec.to === key ? { from: null, to: null } : { from: key, to: key }
}

/** Items whose label contains the search text (case-insensitive). */
export function searchItems<T extends { label: string }>(items: readonly T[], search: string): T[] {
  const needle = search.trim().toLowerCase()
  return needle ? items.filter((item) => item.label.toLowerCase().includes(needle)) : [...items]
}
