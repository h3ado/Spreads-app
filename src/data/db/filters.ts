/**
 * Filters and grouping as SQL. Shared by the table viewer, pivots and slicers, so a
 * slicer's selection, a pivot's own filter and a drill-down all mean the same thing.
 * Pure: columns in, `Sql` fragments out.
 */
import type { CellScalar, Column, ColumnKind, Filter, Grouping } from '../model'
import { and, ident, or, type Sql, sql, values } from './sql'

/** What kind of value a grouped key is, which decides how it sorts and prints. */
export type KeyKind = 'number' | 'text' | 'boolean'

export interface KeyExpression {
  expr: Sql
  kind: KeyKind
}

/**
 * The expression a field is grouped by. Every key is normalised to a number, a
 * string or a boolean so results need no type-specific handling:
 * dates become sortable text (`2024`, `2024-Q1`, `2024-03`, `2024-W09`, `2024-03-05`).
 */
export function keyExpression(column: Column, group: Grouping | undefined, relation?: Sql): KeyExpression {
  const col = relation ? sql`${relation}.${ident(column.name)}` : ident(column.name)
  const kind: ColumnKind = column.kind

  if (group?.kind === 'bin') {
    if (kind !== 'number') throw new Error(`"${column.name}" is not a number, so it cannot be grouped into bins.`)
    if (!(group.size > 0) || !Number.isFinite(group.size)) throw new Error('A bin size must be a positive number.')
    return { expr: sql`floor(CAST(${col} AS DOUBLE) / ${group.size}) * ${group.size}`, kind: 'number' }
  }
  if (group?.kind === 'date') {
    if (kind !== 'date' && kind !== 'datetime') throw new Error(`"${column.name}" is not a date, so it cannot be grouped by ${group.by}.`)
    switch (group.by) {
      case 'year':
        return { expr: sql`CAST(year(${col}) AS DOUBLE)`, kind: 'number' }
      case 'quarter':
        return { expr: sql`strftime(${col}, '%Y') || '-Q' || CAST(quarter(${col}) AS VARCHAR)`, kind: 'text' }
      case 'month':
        return { expr: sql`strftime(${col}, '%Y-%m')`, kind: 'text' }
      case 'week':
        // ISO week of the ISO year, so the last days of December land in the right week.
        return { expr: sql`strftime(${col}, '%G-W%V')`, kind: 'text' }
      case 'day':
        return { expr: sql`strftime(${col}, '%Y-%m-%d')`, kind: 'text' }
    }
  }
  switch (kind) {
    case 'number':
      return { expr: sql`CAST(${col} AS DOUBLE)`, kind: 'number' }
    case 'boolean':
      return { expr: col, kind: 'boolean' }
    case 'date':
      return { expr: sql`strftime(${col}, '%Y-%m-%d')`, kind: 'text' }
    case 'datetime':
      return { expr: sql`strftime(${col}, '%Y-%m-%d %H:%M:%S')`, kind: 'text' }
    default:
      return { expr: sql`CAST(${col} AS VARCHAR)`, kind: 'text' }
  }
}

/** The label shown for a key. Bins print as a range; an empty key prints as "(blank)". */
export function keyLabel(value: CellScalar, group: Grouping | undefined): string {
  if (value === null) return '(blank)'
  if (group?.kind === 'bin' && typeof value === 'number') {
    return `${trimNumber(value)} – ${trimNumber(value + group.size)}`
  }
  if (typeof value === 'number') return trimNumber(value)
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  return value
}

function trimNumber(value: number): string {
  // Binning by 0.1 would otherwise print 0.30000000000000004.
  return String(Number(value.toPrecision(12)))
}

function escapeLike(text: string): string {
  return text.replace(/[\\%_]/g, (ch) => `\\${ch}`)
}

function find(columns: readonly Column[], name: string): Column {
  const column = columns.find((candidate) => candidate.name === name)
  if (!column) throw new Error(`There is no column named "${name}".`)
  return column
}

/** One filter as a boolean expression over `relation` (or over bare column names). */
export function filterSql(filter: Filter, columns: readonly Column[], relation?: Sql): Sql {
  const column = find(columns, filter.column)
  const col = relation ? sql`${relation}.${ident(column.name)}` : ident(column.name)

  switch (filter.op) {
    case 'in':
    case 'notIn': {
      const { expr } = keyExpression(column, filter.group, relation)
      const present = filter.values.filter((value) => value !== null)
      const wantsNull = filter.values.some((value) => value === null)
      const parts: Sql[] = []
      if (present.length) parts.push(sql`${expr} IN (${values(present)})`)
      if (wantsNull) parts.push(sql`${expr} IS NULL`)
      const matches = or(parts)
      // NOT IN must keep empty values unless "(blank)" itself was excluded.
      return filter.op === 'in' ? matches : sql`NOT coalesce((${matches}), FALSE)`
    }
    case 'text': {
      const text = sql`CAST(${col} AS VARCHAR)`
      const needle = filter.text
      if (filter.match === 'equals') {
        return filter.caseSensitive ? sql`${text} = ${needle}` : sql`lower(${text}) = lower(${needle})`
      }
      const pattern = filter.match === 'startsWith'
        ? `${escapeLike(needle)}%`
        : filter.match === 'endsWith' ? `%${escapeLike(needle)}` : `%${escapeLike(needle)}%`
      const like = filter.caseSensitive ? sql`${text} LIKE ${pattern} ESCAPE '\\'` : sql`${text} ILIKE ${pattern} ESCAPE '\\'`
      return filter.match === 'notContains' ? sql`NOT coalesce(${like}, FALSE)` : like
    }
    case 'range': {
      const parts: Sql[] = []
      const number = sql`TRY_CAST(${col} AS DOUBLE)`
      if (typeof filter.min === 'number') parts.push(sql`${number} >= ${filter.min}`)
      if (typeof filter.max === 'number') parts.push(sql`${number} <= ${filter.max}`)
      return and(parts)
    }
    case 'dateRange': {
      const parts: Sql[] = []
      const date = sql`CAST(${col} AS DATE)`
      if (filter.from) parts.push(sql`${date} >= CAST(${isoDay(filter.from)} AS DATE)`)
      if (filter.to) parts.push(sql`${date} <= CAST(${isoDay(filter.to)} AS DATE)`)
      return and(parts)
    }
    case 'empty':
      return filter.empty ? sql`${col} IS NULL` : sql`${col} IS NOT NULL`
  }
}

function isoDay(text: string): string {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(text)) throw new Error(`"${text}" is not a date in the form YYYY-MM-DD.`)
  return text
}

/** All filters combined with AND; `TRUE` when there are none. */
export function whereSql(filters: readonly Filter[], columns: readonly Column[], relation?: Sql): Sql {
  return and(filters.map((filter) => filterSql(filter, columns, relation)))
}

/** A free-text search across every column, as the viewer's search box does. */
export function searchSql(text: string, columns: readonly Column[], relation?: Sql): Sql {
  const pattern = `%${escapeLike(text)}%`
  return or(columns.map((column) => {
    const col = relation ? sql`${relation}.${ident(column.name)}` : ident(column.name)
    return sql`CAST(${col} AS VARCHAR) ILIKE ${pattern} ESCAPE '\\'`
  }))
}

/** Filters that are still meaningful for a schema; the rest (e.g. a column that was renamed away) are dropped. */
export function validFilters(filters: readonly Filter[], columns: readonly Column[]): Filter[] {
  const names = new Set(columns.map((column) => column.name))
  return filters.filter((filter) => names.has(filter.column))
}
