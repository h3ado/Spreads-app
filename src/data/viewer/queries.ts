/**
 * The statements behind the table viewer. Pure.
 *
 * A viewer never asks for more than a screenful of rows. Unsorted and unfiltered,
 * a page is a range of row ids, which the database fetches directly. For any other
 * view, the matching row ids are written once, in display order, to a small index
 * table (one integer per row); a page is then a range of that index joined back to
 * the data. Either way the cost of a page does not grow with its position, so
 * dragging the scrollbar to row 4,900,000 is as quick as showing row 1.
 */
import { searchSql, whereSql } from '../db/filters'
import { and, ident, int, join, type Sql, sql } from '../db/sql'
import type { Column, Filter } from '../model'

export interface ViewSpec {
  sort: { column: string; descending: boolean } | null
  filters: Filter[]
  search: string
}

export const EMPTY_VIEW: ViewSpec = { sort: null, filters: [], search: '' }

/** True when the view shows every row in storage order, so no index is needed. */
export function isPlain(spec: ViewSpec, baseFilters: readonly Filter[] = []): boolean {
  return !spec.sort && spec.filters.length === 0 && !spec.search.trim() && baseFilters.length === 0
}

export function viewWhere(spec: ViewSpec, columns: readonly Column[], baseFilters: readonly Filter[] = []): Sql {
  const parts = [whereSql([...baseFilters, ...spec.filters], columns, sql`s`)]
  if (spec.search.trim()) parts.push(searchSql(spec.search.trim(), columns, sql`s`))
  return and(parts)
}

/** Creates the index table: row ids of the rows in view, in display order. */
export function indexSql(index: Sql, relation: Sql, columns: readonly Column[], spec: ViewSpec, baseFilters: readonly Filter[] = []): Sql {
  const order = spec.sort
    ? sql`${sortKey(columns, spec.sort.column)} ${spec.sort.descending ? sql`DESC` : sql`ASC`} NULLS LAST, s.rowid`
    : sql`s.rowid`
  return sql`CREATE OR REPLACE TEMP TABLE ${index} AS SELECT s.rowid AS rid FROM ${relation} AS s WHERE ${viewWhere(spec, columns, baseFilters)} ORDER BY ${order}`
}

function sortKey(columns: readonly Column[], name: string): Sql {
  const column = columns.find((candidate) => candidate.name === name)
  if (!column) throw new Error(`There is no column named "${name}".`)
  return sql`s.${ident(column.name)}`
}

/** Columns as the viewer reads them: nested and exotic types arrive as text. */
export function projection(columns: readonly Column[]): Sql {
  return join(columns.map((column) => (column.kind === 'other'
    ? sql`CAST(s.${ident(column.name)} AS VARCHAR) AS ${ident(column.name)}`
    : sql`s.${ident(column.name)}`)))
}

/** One page of rows. `index` is null for a plain view. */
export function pageSql(relation: Sql, columns: readonly Column[], index: Sql | null, offset: number, limit: number): Sql {
  const from = int(offset)
  const to = int(offset + limit)
  if (!index) return sql`SELECT ${projection(columns)} FROM ${relation} AS s WHERE s.rowid >= ${from} AND s.rowid < ${to} ORDER BY s.rowid`
  return sql`SELECT ${projection(columns)} FROM ${index} AS v JOIN ${relation} AS s ON s.rowid = v.rid WHERE v.rowid >= ${from} AND v.rowid < ${to} ORDER BY v.rowid`
}

/** Every row in view, in display order, for an export or a copy to a sheet. */
export function allRowsSql(relation: Sql, columns: readonly Column[], index: Sql | null, limit?: number): Sql {
  const cap = limit === undefined ? sql`` : sql` LIMIT ${int(limit)}`
  if (!index) return sql`SELECT ${projection(columns)} FROM ${relation} AS s${cap}`
  return sql`SELECT ${projection(columns)} FROM ${index} AS v JOIN ${relation} AS s ON s.rowid = v.rid ORDER BY v.rowid${cap}`
}

export interface ColumnStats {
  count: number
  distinct: number
  nulls: number
  min: string | null
  max: string | null
  mean: number | null
}

/**
 * Count, distinct, nulls, min, max and mean of one column over the rows in view.
 * With an index table for exactly this view, the rows are taken from it instead of
 * evaluating the filters and the search a second time.
 */
export function statsSql(relation: Sql, columns: readonly Column[], name: string, spec: ViewSpec, baseFilters: readonly Filter[] = [], index: Sql | null = null): Sql {
  const column = columns.find((candidate) => candidate.name === name)
  if (!column) throw new Error(`There is no column named "${name}".`)
  const col = sql`s.${ident(column.name)}`
  const mean = column.kind === 'number' ? sql`CAST(avg(${col}) AS DOUBLE)` : sql`CAST(NULL AS DOUBLE)`
  // Min and max of nested types have no useful order; they are left out.
  const extreme = (fn: Sql) => (column.kind === 'other' ? sql`CAST(NULL AS VARCHAR)` : sql`CAST(${fn}(${col}) AS VARCHAR)`)
  return sql`SELECT CAST(count(${col}) AS DOUBLE) AS n, CAST(count(DISTINCT ${col}) AS DOUBLE) AS d, CAST(count(*) - count(${col}) AS DOUBLE) AS nulls, ${extreme(sql`min`)} AS lo, ${extreme(sql`max`)} AS hi, ${mean} AS mean FROM ${index ? sql`${index} AS v JOIN ${relation} AS s ON s.rowid = v.rid` : sql`${relation} AS s WHERE ${viewWhere(spec, columns, baseFilters)}`}`
}

export function readStats(row: ReadonlyArray<string | number | boolean | null>): ColumnStats {
  return {
    count: Number(row[0] ?? 0),
    distinct: Number(row[1] ?? 0),
    nulls: Number(row[2] ?? 0),
    min: row[3] === null ? null : String(row[3]),
    max: row[4] === null ? null : String(row[4]),
    mean: typeof row[5] === 'number' ? row[5] : null,
  }
}

/**
 * The distinct values of a column with their row counts, for a pick list. One more
 * than `limit` is asked for, so the caller can tell "too many to list" apart.
 */
export function distinctSql(relation: Sql, columns: readonly Column[], name: string, limit: number): Sql {
  const column = columns.find((candidate) => candidate.name === name)
  if (!column) throw new Error(`There is no column named "${name}".`)
  const value = column.kind === 'number' || column.kind === 'boolean' ? sql`s.${ident(column.name)}` : sql`CAST(s.${ident(column.name)} AS VARCHAR)`
  return sql`SELECT ${value} AS v, CAST(count(*) AS DOUBLE) AS n FROM ${relation} AS s GROUP BY 1 ORDER BY 1 NULLS LAST LIMIT ${int(limit + 1)}`
}
