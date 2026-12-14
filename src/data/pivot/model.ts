/**
 * What a pivot table is: its source, its fields and its options. Plain JSON, saved
 * in the workbook file. No engine imports.
 */
import type { Column, Filter, Grouping } from '../model'

export type Aggregate = 'sum' | 'count' | 'countDistinct' | 'average' | 'min' | 'max' | 'median' | 'stdDev' | 'variance' | 'product'

export type ShowAs = 'none' | 'pctGrand' | 'pctRow' | 'pctColumn' | 'running' | 'difference' | 'rank'

export const AGGREGATES: Aggregate[] = ['sum', 'count', 'countDistinct', 'average', 'min', 'max', 'median', 'stdDev', 'variance', 'product']

export const AGGREGATE_LABELS: Record<Aggregate, string> = {
  sum: 'Sum',
  count: 'Count',
  countDistinct: 'Count distinct',
  average: 'Average',
  min: 'Min',
  max: 'Max',
  median: 'Median',
  stdDev: 'Std dev',
  variance: 'Variance',
  product: 'Product',
}

export const SHOW_AS: ShowAs[] = ['none', 'pctGrand', 'pctRow', 'pctColumn', 'running', 'difference', 'rank']

export const SHOW_AS_LABELS: Record<ShowAs, string> = {
  none: 'No calculation',
  pctGrand: '% of grand total',
  pctRow: '% of row total',
  pctColumn: '% of column total',
  running: 'Running total',
  difference: 'Difference from previous',
  rank: 'Rank (largest = 1)',
}

/** A field on the Rows or Columns shelf. */
export interface AxisField {
  column: string
  group?: Grouping
  /** Sort by the field's own labels (default) or by a value field's total for each item. */
  sortBy?: { value: number }
  descending?: boolean
  /** Show a subtotal for each item of this field (only matters when another field follows it). */
  subtotal?: boolean
  /** Keep only the items with the largest (or smallest) total of a value field. */
  top?: { count: number; value: number; bottom?: boolean }
}

export interface ValueField {
  column: string
  aggregate: Aggregate
  showAs?: ShowAs
  /** Number format pattern, e.g. `#,##0.00`. */
  format?: string
  /** Header text; defaults to e.g. "Sum of amount", or the measure's name. */
  label?: string
  /**
   * Id of a data-model measure (src/data/model/types.ts). `column` then holds the
   * measure's name (kept in step when it is renamed) and `aggregate` is ignored.
   */
  measure?: string
  /**
   * Set when `column` names one of the pivot's calculated fields (`PivotDef.calculatedFields`).
   * The formula is computed on the sums of the fields it names, so `aggregate` is ignored.
   */
  calculated?: boolean
}

/**
 * A calculated field (Excel's PivotTable Analyze › Fields, Items & Sets › Calculated Field):
 * a formula over other fields, computed on the SUM of each named field for every cell of
 * the pivot (not row by row). `formula` is stored without the leading `=`. See calc.ts.
 */
export interface CalculatedField {
  name: string
  formula: string
}

/**
 * A calculated item: a new item of a row or column field, computed from the values of
 * that field's other items (`North + South`). See calc.ts and sql.ts.
 */
export interface CalculatedItem {
  /** The field it belongs to (a source column). */
  field: string
  name: string
  formula: string
}

export interface CellRange {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

export type PivotSource =
  | { kind: 'table'; tableId: string }
  /** Cells on a sheet; the first row holds the column names. */
  | {
    kind: 'range'
    sheetId: string
    range: CellRange
    /**
     * Id of the sheet table (Insert › Table) the range is, when the pivot was made from
     * one: the range then follows the table as it grows or shrinks, like Excel's
     * table-sourced pivots. A plain range only follows inserted and deleted rows.
     */
    table?: string
    /** Every row or column of the range was deleted (Excel's "Reference isn't valid"). */
    deleted?: boolean
  }

export interface PivotOptions {
  layout: 'compact' | 'tabular'
  /** Tabular layout: write an outer item's label on every row instead of only the first. */
  repeatLabels: boolean
  /** Grand total row at the bottom. */
  totalRow: boolean
  /** Grand total column at the right (only when there are column fields). */
  totalColumn: boolean
  /** Text written where a combination has no data; empty leaves the cell blank. */
  emptyText: string
}

export interface PivotDef {
  id: string
  name: string
  source: PivotSource
  rows: AxisField[]
  columns: AxisField[]
  values: ValueField[]
  filters: Filter[]
  options: PivotOptions
  /** Top-left cell of the output. */
  anchor: { sheetId: string; row: number; column: number }
  /** Size of what was last written at the anchor, so it can be cleared before the next write. */
  footprint: { rows: number; columns: number } | null
  /** Offsets, inside the footprint, of the part a chart should plot (no grand totals). */
  chartArea?: CellRange | null
  /** Charts inserted from this pivot; their source range follows the pivot's size. */
  chartIds?: string[]
  /**
   * Redraw by itself when a data table it reads gets new rows (a query or connection
   * refresh, a re-import). Undefined means on.
   */
  refreshOnChange?: boolean
  calculatedFields?: CalculatedField[]
  calculatedItems?: CalculatedItem[]
}

export const DEFAULT_OPTIONS: PivotOptions = { layout: 'compact', repeatLabels: false, totalRow: true, totalColumn: true, emptyText: '' }

/** Generated value columns are capped so a field with thousands of items cannot flood a sheet. */
export const MAX_PIVOT_COLUMNS = 500
/** Grouped result rows a pivot will read before giving up. */
export const MAX_PIVOT_GROUPS = 200_000

/** Excel's "Refresh when data changes": on unless turned off, for every kind of source. */
export function refreshesOnChange(def: Pick<PivotDef, 'refreshOnChange'>): boolean {
  return def.refreshOnChange !== false
}

/** Aggregates a pivot with calculated items can use (Excel refuses averages, deviations and variances). */
export const CALCULATED_ITEM_AGGREGATES: ReadonlySet<Aggregate> = new Set<Aggregate>(['sum', 'count', 'min', 'max', 'product'])

/** Excel's message when calculated items meet a summary function they cannot work with. */
export const CALCULATED_ITEM_AGGREGATE_MESSAGE = 'Calculated Items do not work with custom subtotals for data fields that use the following functions: Average, StdDev, StdDevp, Var, or Varp. (Count distinct and Median are refused too.)'

/** Shown with calculated items: like Excel, totals include them, so data can be counted twice. */
export const CALCULATED_ITEM_TOTALS_WARNING = 'Subtotals and grand totals include calculated items, so the same data may be counted more than once (for example North + South next to North and South). Excel totals them the same way.'

export function valueLabel(value: ValueField): string {
  if (value.measure) return value.label?.trim() || value.column
  return value.label?.trim() || `${AGGREGATE_LABELS[value.aggregate]} of ${value.column}`
}

/** Aggregates that make sense for a column. Text and dates can only be counted. */
export function aggregatesFor(column: Column | undefined): Aggregate[] {
  if (!column || column.kind === 'number' || column.kind === 'boolean') return AGGREGATES
  return ['count', 'countDistinct']
}

export function defaultAggregate(column: Column | undefined): Aggregate {
  return column?.kind === 'number' ? 'sum' : 'count'
}

/** The grouping a field gets when it is first dropped on Rows or Columns. */
export function defaultGrouping(column: Column | undefined): Grouping | undefined {
  return column?.kind === 'date' || column?.kind === 'datetime' ? { kind: 'date', by: 'month' } : undefined
}

function isRange(value: unknown): value is CellRange {
  const range = value as CellRange
  return !!range && [range.startRow, range.endRow, range.startColumn, range.endColumn].every((n) => Number.isInteger(n) && n >= 0)
}

/**
 * Accepts whatever a file contains and returns a usable definition, or null. Unknown
 * aggregates and malformed fields are dropped instead of failing the whole workbook.
 */
export function migratePivot(raw: unknown): PivotDef | null {
  const def = raw as Partial<PivotDef> | null
  if (!def || typeof def !== 'object' || typeof def.id !== 'string' || !def.source || !def.anchor) return null
  const source = def.source as PivotSource
  if (source.kind === 'table') {
    if (typeof source.tableId !== 'string') return null
  } else if (source.kind === 'range') {
    if (typeof source.sheetId !== 'string' || !isRange(source.range)) return null
  } else return null
  if (source.kind === 'range' && source.table !== undefined && typeof source.table !== 'string') return null
  if (source.kind === 'range' && source.deleted !== undefined && source.deleted !== true) return null
  const { anchor } = def
  if (typeof anchor.sheetId !== 'string' || !Number.isInteger(anchor.row) || !Number.isInteger(anchor.column)) return null

  const axis = (fields: unknown): AxisField[] => (Array.isArray(fields) ? fields : [])
    .filter((field): field is AxisField => !!field && typeof (field as AxisField).column === 'string')
    .map((field) => ({ ...field }))
  const values = (Array.isArray(def.values) ? def.values : [])
    .filter((value): value is ValueField => !!value && typeof value.column === 'string' && AGGREGATES.includes(value.aggregate))
    .map((value) => {
      const out: ValueField = { ...value, showAs: value.showAs && SHOW_AS.includes(value.showAs) ? value.showAs : 'none' }
      if (typeof out.measure !== 'string' || !out.measure) delete out.measure
      if (out.calculated !== true) delete out.calculated
      return out
    })
  const text = (value: unknown): value is string => typeof value === 'string' && value.length > 0 && value.length <= 4096
  const calculatedFields = (Array.isArray(def.calculatedFields) ? def.calculatedFields : [])
    .filter((field): field is CalculatedField => !!field && text(field.name) && text(field.formula))
    .map((field) => ({ name: field.name, formula: field.formula }))
  const calculatedItems = (Array.isArray(def.calculatedItems) ? def.calculatedItems : [])
    .filter((item): item is CalculatedItem => !!item && text(item.field) && text(item.name) && text(item.formula))
    .map((item) => ({ field: item.field, name: item.name, formula: item.formula }))
  const footprint = def.footprint && Number.isInteger(def.footprint.rows) && Number.isInteger(def.footprint.columns) ? def.footprint : null

  return {
    id: def.id,
    name: typeof def.name === 'string' && def.name ? def.name : 'PivotTable',
    source,
    rows: axis(def.rows),
    columns: axis(def.columns),
    values,
    filters: Array.isArray(def.filters) ? def.filters.filter((filter) => !!filter && typeof filter.column === 'string') : [],
    options: { ...DEFAULT_OPTIONS, ...(def.options ?? {}) },
    anchor: { sheetId: anchor.sheetId, row: anchor.row, column: anchor.column },
    footprint,
    chartArea: isRange(def.chartArea) ? def.chartArea : null,
    chartIds: Array.isArray(def.chartIds) ? def.chartIds.filter((id) => typeof id === 'string') : [],
    ...(def.refreshOnChange === false ? { refreshOnChange: false } : {}),
    ...(calculatedFields.length ? { calculatedFields } : {}),
    ...(calculatedItems.length ? { calculatedItems } : {}),
  }
}
