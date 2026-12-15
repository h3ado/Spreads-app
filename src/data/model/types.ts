/**
 * The data model (Power Pivot-style): relationships between data tables, measures
 * and calculated columns, and where each table sits in the diagram. Plain JSON,
 * saved in the workbook's `SHEET_DATA_PLUGIN` resource next to tables and pivots.
 * Pure: no engine or UI imports.
 */
import type { Column } from '../model'

/** Only many-to-one (and its special case one-to-one) are supported, as in Excel's data model. */
export type Cardinality = 'many-to-one' | 'one-to-one'

/** Which way filters flow. Pivots always filter from the "one" side to the "many" side. */
export type CrossFilter = 'single' | 'both'

/**
 * `fromTable[fromColumn]` (the "many" side, usually a fact table) refers to
 * `toTable[toColumn]` (the "one" side, a lookup table whose column should be unique).
 */
export interface Relationship {
  id: string
  fromTable: string
  fromColumn: string
  toTable: string
  toColumn: string
  cardinality: Cardinality
  active: boolean
  crossFilter: CrossFilter
}

/** A named calculation over aggregates, e.g. `Margin = SUM(Profit) / SUM(Revenue)`. */
export interface Measure {
  id: string
  /** The table the measure belongs to; bare column names in its expression are this table's. */
  tableId: string
  name: string
  expression: string
  /** Number format pattern, e.g. `0.0%`. */
  format?: string
  /**
   * `dax`: the DAX-like language of `dax/` (filter context, CALCULATE, time intelligence).
   * Absent: the older aggregate language of `measures.ts`, kept for workbooks saved before
   * DAX measures existed (computed over the pivot's joined rows; editing one converts it).
   */
  language?: 'dax'
}

/** A row-level expression added to a table as a column (a DuckDB view over the table's rows). */
export interface CalculatedColumn {
  id: string
  tableId: string
  name: string
  expression: string
  /** DuckDB type of the result (`DOUBLE`, `VARCHAR`, `BOOLEAN`, `DATE`, `TIMESTAMP`), decided when it was compiled. */
  type: string
}

export interface DiagramPosition {
  x: number
  y: number
}

/** A table marked as a date table (for time intelligence), and its date column. */
export interface DateTableMark {
  tableId: string
  column: string
}

export interface ModelState {
  relationships: Relationship[]
  measures: Measure[]
  calculatedColumns: CalculatedColumn[]
  /** Box position of each table in the diagram view, by table id. */
  diagram: Record<string, DiagramPosition>
  dateTables: DateTableMark[]
}

export function emptyModel(): ModelState {
  return { relationships: [], measures: [], calculatedColumns: [], diagram: {}, dateTables: [] }
}

export function migrateDateTable(raw: unknown): DateTableMark | null {
  const d = raw as Partial<DateTableMark> | null
  if (!d || typeof d !== 'object' || !isText(d.tableId) || !isText(d.column)) return null
  return { tableId: d.tableId, column: d.column }
}

const isText = (value: unknown): value is string => typeof value === 'string' && value.length > 0

export function migrateRelationship(raw: unknown): Relationship | null {
  const r = raw as Partial<Relationship> | null
  if (!r || typeof r !== 'object' || !isText(r.id)) return null
  if (!isText(r.fromTable) || !isText(r.fromColumn) || !isText(r.toTable) || !isText(r.toColumn)) return null
  return {
    id: r.id,
    fromTable: r.fromTable,
    fromColumn: r.fromColumn,
    toTable: r.toTable,
    toColumn: r.toColumn,
    cardinality: r.cardinality === 'one-to-one' ? 'one-to-one' : 'many-to-one',
    active: r.active !== false,
    crossFilter: r.crossFilter === 'both' ? 'both' : 'single',
  }
}

export function migrateMeasure(raw: unknown): Measure | null {
  const m = raw as Partial<Measure> | null
  if (!m || typeof m !== 'object' || !isText(m.id) || !isText(m.tableId) || !isText(m.name) || typeof m.expression !== 'string') return null
  return { id: m.id, tableId: m.tableId, name: m.name, expression: m.expression, ...(isText(m.format) ? { format: m.format } : {}), ...(m.language === 'dax' ? { language: 'dax' as const } : {}) }
}

export function migrateCalculatedColumn(raw: unknown): CalculatedColumn | null {
  const c = raw as Partial<CalculatedColumn> | null
  if (!c || typeof c !== 'object' || !isText(c.id) || !isText(c.tableId) || !isText(c.name) || typeof c.expression !== 'string') return null
  return { id: c.id, tableId: c.tableId, name: c.name, expression: c.expression, type: isText(c.type) ? c.type : 'VARCHAR' }
}

export function migratePosition(raw: unknown): DiagramPosition | null {
  const p = raw as Partial<DiagramPosition> | null
  if (!p || typeof p !== 'object' || !Number.isFinite(p.x) || !Number.isFinite(p.y)) return null
  return { x: Math.round(p.x as number), y: Math.round(p.y as number) }
}

/** Reads the model part of a saved state, tolerating anything (a damaged entry is skipped). */
export function migrateModel(raw: Partial<Record<keyof ModelState, unknown>> | null | undefined): ModelState {
  const list = <T>(value: unknown, migrate: (item: unknown) => T | null): T[] => (Array.isArray(value) ? value : []).map(migrate).filter((item): item is T => item !== null)
  const diagram: Record<string, DiagramPosition> = {}
  if (raw?.diagram && typeof raw.diagram === 'object') {
    for (const [tableId, value] of Object.entries(raw.diagram as Record<string, unknown>)) {
      const position = migratePosition(value)
      if (position) diagram[tableId] = position
    }
  }
  return {
    relationships: list(raw?.relationships, migrateRelationship),
    measures: list(raw?.measures, migrateMeasure),
    calculatedColumns: list(raw?.calculatedColumns, migrateCalculatedColumn),
    diagram,
    dateTables: list(raw?.dateTables, migrateDateTable),
  }
}

/** A table as the model sees it: its stored columns plus its calculated columns. */
export interface ModelTable {
  id: string
  name: string
  columns: Column[]
}

/** `Products[Category]`: how a field of a related table is named in a pivot. A `]` in the column is written `]]`. */
export function qualifiedName(table: string, column: string): string {
  return `${table}[${column.replace(/]/g, ']]')}]`
}

/** The parts of a qualified field name, or null when the name is not one. */
export function splitQualified(name: string): { table: string; column: string } | null {
  const open = name.indexOf('[')
  if (open <= 0 || !name.endsWith(']')) return null
  const inner = name.slice(open + 1, -1)
  // Every `]` inside must be doubled.
  if (!inner || inner.replace(/]]/g, '').includes(']')) return null
  return { table: name.slice(0, open), column: inner.replace(/]]/g, ']') }
}

/** Why a measure or calculated column name cannot be used, or null. */
export function modelNameProblem(name: string, taken: Iterable<string>, what: string): string | null {
  const trimmed = name.trim()
  if (!trimmed) return `A ${what} needs a name.`
  if (trimmed.length > 100) return `A ${what} name can have at most 100 characters.`
  if (/[\0[\]]/.test(trimmed)) return `A ${what} name cannot contain [ or ].`
  if ([...taken].some((other) => other.toLowerCase() === trimmed.toLowerCase())) return `The name "${trimmed}" is already used.`
  return null
}
