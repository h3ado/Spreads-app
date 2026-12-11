/**
 * Slicers: what one is, and how its selection becomes filters on the pivots it is
 * bound to. Pure. A slicer is stored as the `data` of a floating drawing on a sheet,
 * so it is saved, undone and moved by the same machinery as a chart.
 */
import type { CellScalar, Filter, Grouping } from '../model'

export const SLICER_COMPONENT_KEY = 'sheet-data-slicer'

export type TimelineUnit = 'month' | 'quarter' | 'year'

/** A sheet area a slicer reads from or filters (`src/dashboard`). */
export interface SlicerArea {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

/**
 * Where a slicer's items come from when it is not bound to pivots (src/dashboard):
 * a Univer table, a sheet range (with or without an AutoFilter), or a data table.
 */
export type SlicerSource =
  | { kind: 'table'; tableId: string }
  | { kind: 'range'; sheetId: string; range: SlicerArea }
  | { kind: 'dataTable'; tableId: string }

/**
 * What else a slicer filters, besides `pivotIds` (src/dashboard): Univer tables
 * (their column filter), sheet AutoFilters (criteria on that column), charts (the
 * rows they plot) and data tables (the rows the viewer shows). Matched by column name.
 */
export type SlicerTarget =
  | { kind: 'table'; tableId: string }
  | { kind: 'range'; sheetId: string }
  | { kind: 'chart'; chartId: string }
  | { kind: 'dataTable'; tableId: string }

export type SlicerStyle = 'blue' | 'green' | 'orange' | 'purple' | 'gray'

/** How a slicer looks (src/dashboard). All optional; old slicers have none. */
export interface SlicerLook {
  style?: SlicerStyle
  /** Items per row. */
  columns?: number
  /** Item button height in pixels. */
  itemHeight?: number
  /** Hide items that have no data once the other slicers have filtered. */
  hideEmpty?: boolean
  sort?: 'asc' | 'desc'
  showHeader?: boolean
}

export interface SlicerSpec {
  id: string
  /** Pivots this slicer filters. */
  pivotIds: string[]
  column: string
  kind: 'list' | 'timeline'
  /** List slicer: how the field is bucketed into items. */
  group?: Grouping
  /** List slicer: the chosen items; null means everything (no filter). */
  selected: CellScalar[] | null
  /** Timeline: the unit shown and the chosen span of periods (inclusive), e.g. `2024-03`..`2024-08`. */
  unit?: TimelineUnit
  from?: string | null
  to?: string | null
  title?: string
  /** Not pivot-bound: where the items come from (src/dashboard). Absent on pivot slicers. */
  source?: SlicerSource
  /** Further things filtered (src/dashboard). */
  targets?: SlicerTarget[]
  look?: SlicerLook
}

const pad = (n: number) => String(n).padStart(2, '0')

/** Splits a period key (`2024`, `2024-Q2`, `2024-03`) into year and index within the year (0-based). */
function parsePeriod(key: string, unit: TimelineUnit): { year: number; index: number } | null {
  const match = unit === 'year' ? /^(\d{4})$/.exec(key) : unit === 'quarter' ? /^(\d{4})-Q([1-4])$/.exec(key) : /^(\d{4})-(0[1-9]|1[0-2])$/.exec(key)
  if (!match) return null
  return { year: Number(match[1]), index: unit === 'year' ? 0 : Number(match[2]) - 1 }
}

function periodKey(year: number, index: number, unit: TimelineUnit): string {
  if (unit === 'year') return String(year).padStart(4, '0')
  if (unit === 'quarter') return `${String(year).padStart(4, '0')}-Q${index + 1}`
  return `${String(year).padStart(4, '0')}-${pad(index + 1)}`
}

const perYear = (unit: TimelineUnit) => (unit === 'year' ? 1 : unit === 'quarter' ? 4 : 12)

/** First day of a period, as `YYYY-MM-DD`. */
export function periodStart(key: string, unit: TimelineUnit): string | null {
  const period = parsePeriod(key, unit)
  if (!period) return null
  const month = unit === 'year' ? 1 : unit === 'quarter' ? period.index * 3 + 1 : period.index + 1
  return `${String(period.year).padStart(4, '0')}-${pad(month)}-01`
}

/** Last day of a period, as `YYYY-MM-DD`. */
export function periodEnd(key: string, unit: TimelineUnit): string | null {
  const period = parsePeriod(key, unit)
  if (!period) return null
  const month = unit === 'year' ? 12 : unit === 'quarter' ? period.index * 3 + 3 : period.index + 1
  // Day 0 of the next month is the last day of this one.
  const last = new Date(Date.UTC(period.year, month, 0)).getUTCDate()
  return `${String(period.year).padStart(4, '0')}-${pad(month)}-${pad(last)}`
}

/** The period a date (`YYYY-MM-DD…`) falls in. */
export function periodOf(isoDate: string, unit: TimelineUnit): string {
  const year = Number(isoDate.slice(0, 4))
  const month = Number(isoDate.slice(5, 7))
  return periodKey(year, unit === 'year' ? 0 : unit === 'quarter' ? Math.floor((month - 1) / 3) : month - 1, unit)
}

/** Every period from the one containing `minDate` to the one containing `maxDate`, capped so a typo year cannot freeze the UI. */
export function periodsBetween(minDate: string, maxDate: string, unit: TimelineUnit, cap = 2400): string[] {
  const first = parsePeriod(periodOf(minDate, unit), unit)
  const last = parsePeriod(periodOf(maxDate, unit), unit)
  if (!first || !last) return []
  const n = perYear(unit)
  const out: string[] = []
  for (let at = first.year * n + first.index, end = last.year * n + last.index; at <= end && out.length < cap; at++) {
    out.push(periodKey(Math.floor(at / n), at % n, unit))
  }
  return out
}

/** The filter one slicer contributes, or null when it selects everything. */
export function slicerFilter(slicer: SlicerSpec): Filter | null {
  if (slicer.kind === 'timeline') {
    const unit = slicer.unit ?? 'month'
    const from = slicer.from ? periodStart(slicer.from, unit) : null
    const to = slicer.to ? periodEnd(slicer.to, unit) : null
    if (!from && !to) return null
    return { column: slicer.column, op: 'dateRange', from, to }
  }
  if (slicer.selected === null) return null
  return { column: slicer.column, op: 'in', values: slicer.selected, group: slicer.group }
}

/** Every filter the given slicers put on one pivot. Slicers combine with AND, like a pivot's own filters. */
export function slicerFilters(slicers: readonly SlicerSpec[], pivotId: string): Filter[] {
  const out: Filter[] = []
  for (const slicer of slicers) {
    if (!slicer.pivotIds.includes(pivotId)) continue
    const filter = slicerFilter(slicer)
    if (filter) out.push(filter)
  }
  return out
}

export function migrateSlicer(raw: unknown): SlicerSpec | null {
  const slicer = raw as Partial<SlicerSpec> | null
  if (!slicer || typeof slicer !== 'object' || typeof slicer.column !== 'string') return null
  return {
    id: typeof slicer.id === 'string' ? slicer.id : '',
    pivotIds: Array.isArray(slicer.pivotIds) ? slicer.pivotIds.filter((id) => typeof id === 'string') : [],
    column: slicer.column,
    kind: slicer.kind === 'timeline' ? 'timeline' : 'list',
    group: slicer.group,
    selected: Array.isArray(slicer.selected) ? slicer.selected : null,
    unit: slicer.unit === 'quarter' || slicer.unit === 'year' ? slicer.unit : 'month',
    from: typeof slicer.from === 'string' ? slicer.from : null,
    to: typeof slicer.to === 'string' ? slicer.to : null,
    title: typeof slicer.title === 'string' ? slicer.title : undefined,
    // Dashboard extensions: only present when stored, so an old slicer reads back exactly as before.
    ...(migrateSource(slicer.source) ? { source: migrateSource(slicer.source)! } : {}),
    ...(Array.isArray(slicer.targets) ? { targets: slicer.targets.map(migrateTarget).filter((t): t is SlicerTarget => t !== null) } : {}),
    ...(slicer.look && typeof slicer.look === 'object' ? { look: migrateLook(slicer.look) } : {}),
  }
}

const isArea = (value: unknown): value is SlicerArea => {
  const a = value as SlicerArea | null
  return !!a && typeof a === 'object' && [a.startRow, a.endRow, a.startColumn, a.endColumn].every((n) => Number.isInteger(n) && n >= 0) && a.startRow <= a.endRow && a.startColumn <= a.endColumn
}

function migrateSource(raw: unknown): SlicerSource | null {
  const source = raw as Record<string, unknown> | null
  if (!source || typeof source !== 'object') return null
  if ((source.kind === 'table' || source.kind === 'dataTable') && typeof source.tableId === 'string') return { kind: source.kind, tableId: source.tableId }
  if (source.kind === 'range' && typeof source.sheetId === 'string' && isArea(source.range)) {
    const { startRow, endRow, startColumn, endColumn } = source.range
    return { kind: 'range', sheetId: source.sheetId, range: { startRow, endRow, startColumn, endColumn } }
  }
  return null
}

function migrateTarget(raw: unknown): SlicerTarget | null {
  const target = raw as Record<string, unknown> | null
  if (!target || typeof target !== 'object') return null
  if ((target.kind === 'table' || target.kind === 'dataTable') && typeof target.tableId === 'string') return { kind: target.kind, tableId: target.tableId }
  if (target.kind === 'range' && typeof target.sheetId === 'string') return { kind: 'range', sheetId: target.sheetId }
  if (target.kind === 'chart' && typeof target.chartId === 'string') return { kind: 'chart', chartId: target.chartId }
  return null
}

const STYLES: SlicerStyle[] = ['blue', 'green', 'orange', 'purple', 'gray']

function migrateLook(raw: object): SlicerLook {
  const look = raw as Record<string, unknown>
  const out: SlicerLook = {}
  if (STYLES.includes(look.style as SlicerStyle)) out.style = look.style as SlicerStyle
  if (Number.isInteger(look.columns) && (look.columns as number) >= 1 && (look.columns as number) <= 6) out.columns = look.columns as number
  if (typeof look.itemHeight === 'number' && look.itemHeight >= 16 && look.itemHeight <= 64) out.itemHeight = look.itemHeight
  if (typeof look.hideEmpty === 'boolean') out.hideEmpty = look.hideEmpty
  if (look.sort === 'asc' || look.sort === 'desc') out.sort = look.sort
  if (typeof look.showHeader === 'boolean') out.showHeader = look.showHeader
  return out
}
