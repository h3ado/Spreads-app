/**
 * The statements behind a data sheet. Pure: columns and view in, `Sql` out.
 *
 * Rows are fetched by key, never by scanning to an offset: a plain view's page is a
 * range of the table's row ids (`rowid >= a AND rowid < b`), which DuckDB answers
 * without reading the rows before it; a sorted, filtered or searched view first
 * writes the matching row ids once, in display order, to an index table (one integer
 * per row), and a page is then a range of that index's own row ids joined back to
 * the data. Either way the cost of a page does not grow with its position.
 * `offsetPageSql` is the LIMIT/OFFSET equivalent, kept as the reference the tests
 * compare the keyset pages against.
 */
import { keyExpression, searchSql, whereSql } from '../data/db/filters'
import { and, ident, int, join, type Sql, sql } from '../data/db/sql'
import type { Column } from '../data/model'
import { cellKind, cellValue } from './criteria'
import type { DataSheetView, SortKey } from './model'

/** Where a data sheet's rows come from. */
export interface SheetSource {
  /** The physical table (row ids 0…n-1 in storage order). */
  table: Sql
  /** The table's own columns. */
  base: Column[]
  /** Calculated columns as `expr AS name`, each able to use the ones before it. */
  calc: Sql[]
  calcColumns: Column[]
}

export const RID = '__rid'
const rid = ident(RID)

export function allColumns(source: SheetSource): Column[] {
  return [...source.base, ...source.calcColumns]
}

const calcList = (source: SheetSource): Sql => (source.calc.length ? sql`, ${join(source.calc)}` : sql``)

/** Every row with its row id (`__rid`) and the calculated columns, as a subquery. */
export function rowsRelation(source: SheetSource): Sql {
  return sql`(SELECT rowid AS ${rid}, *${calcList(source)} FROM ${source.table})`
}

/** Columns as a page reads them: nested and exotic types arrive as text. */
function projection(source: SheetSource, alias: Sql): Sql {
  const base = source.base.map((column) => (column.kind === 'other'
    ? sql`CAST(${alias}.${ident(column.name)} AS VARCHAR) AS ${ident(column.name)}`
    : sql`${alias}.${ident(column.name)}`))
  return join([...base, ...source.calc])
}

function find(columns: readonly Column[], name: string): Column {
  const column = columns.find((candidate) => candidate.name === name)
  if (!column) throw new Error(`There is no column named "${name}".`)
  return column
}

/** ORDER BY terms: text sorts without regard to case (ties by exact text), empty cells last either way, then storage order. */
export function orderSql(columns: readonly Column[], sort: readonly SortKey[]): Sql {
  const terms: Sql[] = []
  for (const key of sort) {
    const column = find(columns, key.column)
    const dir = key.descending ? sql`DESC` : sql`ASC`
    const col = ident(column.name)
    if (cellKind(column) === 'text' && column.kind !== 'other') terms.push(sql`lower(CAST(${col} AS VARCHAR)) ${dir} NULLS LAST`)
    terms.push(column.kind === 'other' ? sql`CAST(${col} AS VARCHAR) ${dir} NULLS LAST` : sql`${col} ${dir} NULLS LAST`)
  }
  terms.push(rid)
  return join(terms)
}

/** The rows a view shows, as a WHERE condition over `rowsRelation`. */
export function viewWhere(source: SheetSource, view: Pick<DataSheetView, 'filters' | 'search'>): Sql {
  const columns = allColumns(source)
  const parts = [whereSql(view.filters, columns)]
  if (view.search.trim()) parts.push(searchSql(view.search.trim(), columns))
  return and(parts)
}

/** Writes the index table: the row ids in view, in display order. */
export function indexSql(index: Sql, source: SheetSource, view: Pick<DataSheetView, 'sort' | 'filters' | 'search'>): Sql {
  return sql`CREATE OR REPLACE TEMP TABLE ${index} AS SELECT ${rid} FROM ${rowsRelation(source)} AS s WHERE ${viewWhere(source, view)} ORDER BY ${orderSql(allColumns(source), view.sort)}`
}

/**
 * The rows in view, in display order, copied with every column (`__rid` first). Its
 * own row ids are display positions, so a page anywhere is a direct range read, and
 * it doubles as the index (it has `__rid`).
 */
export function sortedCopySql(target: Sql, source: SheetSource, view: Pick<DataSheetView, 'sort' | 'filters' | 'search'>): Sql {
  const names = join(allColumns(source).map((column) => (column.kind === 'other' ? sql`CAST(s.${ident(column.name)} AS VARCHAR) AS ${ident(column.name)}` : sql`s.${ident(column.name)}`)))
  return sql`CREATE OR REPLACE TEMP TABLE ${target} AS SELECT s.${rid}, ${names} FROM ${rowsRelation(source)} AS s WHERE ${viewWhere(source, view)} ORDER BY ${orderSql(allColumns(source), view.sort)}`
}

/** The same copy made from an existing index table (in the background, after the index gave the first rows). */
export function copyFromIndexSql(target: Sql, index: Sql, source: SheetSource): Sql {
  return sql`CREATE OR REPLACE TEMP TABLE ${target} AS SELECT v.${rid}, ${projection(source, sql`t`)} FROM ${index} AS v JOIN ${source.table} AS t ON t.rowid = v.${rid} ORDER BY v.rowid`
}

/** A page of a sorted copy. */
export function copyPageSql(copy: Sql, offset: number, limit: number): Sql {
  return sql`SELECT * FROM ${copy} WHERE rowid >= ${int(offset)} AND rowid < ${int(offset + limit)} ORDER BY rowid`
}

export function countSql(relation: Sql): Sql {
  return sql`SELECT CAST(count(*) AS DOUBLE) FROM ${relation}`
}

/** One page of rows by key. `index` is null for a plain view. */
export function pageSql(source: SheetSource, index: Sql | null, offset: number, limit: number): Sql {
  const from = int(offset)
  const to = int(offset + limit)
  if (!index) {
    return sql`SELECT t.rowid AS ${rid}, ${projection(source, sql`t`)} FROM ${source.table} AS t WHERE t.rowid >= ${from} AND t.rowid < ${to} ORDER BY t.rowid`
  }
  return sql`SELECT p.${rid}, ${projection(source, sql`t`)} FROM (SELECT rowid AS __pos, ${rid} FROM ${index} WHERE rowid >= ${from} AND rowid < ${to}) AS p JOIN ${source.table} AS t ON t.rowid = p.${rid} ORDER BY p.__pos`
}

/** The same page by LIMIT/OFFSET over the whole view (the reference for tests; slow deep in a big table). */
export function offsetPageSql(source: SheetSource, view: Pick<DataSheetView, 'sort' | 'filters' | 'search'>, offset: number, limit: number): Sql {
  const names = join(allColumns(source).map((column) => (column.kind === 'other' ? sql`CAST(${ident(column.name)} AS VARCHAR) AS ${ident(column.name)}` : ident(column.name))))
  return sql`SELECT ${rid}, ${names} FROM ${rowsRelation(source)} AS s WHERE ${viewWhere(source, view)} ORDER BY ${orderSql(allColumns(source), view.sort)} LIMIT ${int(limit)} OFFSET ${int(offset)}`
}

/** Rows `start`…`start+count-1` of the view (display positions, zero-based), with every column, in order. */
export function viewRowsSql(source: SheetSource, index: Sql | null, start: number, count: number, columns?: readonly string[]): Sql {
  const names = columns ?? allColumns(source).map((column) => column.name)
  const wanted = join(names.map((name) => {
    const column = find(allColumns(source), name)
    return column.kind === 'other' ? sql`CAST(s.${ident(column.name)} AS VARCHAR) AS ${ident(column.name)}` : sql`s.${ident(column.name)}`
  }))
  const window = (expr: Sql) => sql`${expr} >= ${int(start)} AND ${expr} < ${int(start + count)}`
  if (!index) return sql`SELECT ${wanted} FROM ${rowsRelation(source)} AS s WHERE ${window(sql`s.${rid}`)} ORDER BY s.${rid}`
  return sql`SELECT ${wanted} FROM (SELECT rowid AS __pos, ${rid} FROM ${index} WHERE ${window(sql`rowid`)}) AS p JOIN ${rowsRelation(source)} AS s USING (${rid}) ORDER BY p.__pos`
}

/** Row ids of display positions (to turn a selection into storage rows). */
export function ridsSql(index: Sql, start: number, count: number): Sql {
  return sql`SELECT ${rid} FROM ${index} WHERE rowid >= ${int(start)} AND rowid < ${int(start + count)} ORDER BY rowid`
}

export interface SelectionStats {
  /** Non-empty cells. */
  count: number
  /** Numeric cells (numbers and dates). */
  numbers: number
  sum: number
  min: number | null
  max: number | null
}

/**
 * Sum, count, min and max of the selected cells (display rows `start`…`end`
 * inclusive, the given columns), computed by the database: the selection can be
 * millions of rows that are not in memory.
 */
export function selectionStatsSql(source: SheetSource, index: Sql | null, start: number, end: number, names: readonly string[]): Sql {
  const columns = names.map((name) => find(allColumns(source), name))
  const parts: Sql[] = []
  for (const column of columns) {
    const v = cellValue(column)
    const numeric = cellKind(column) === 'number'
    parts.push(sql`CAST(count(${ident(column.name)}) AS DOUBLE)`)
    parts.push(numeric ? sql`CAST(count(${v}) AS DOUBLE)` : sql`CAST(0 AS DOUBLE)`)
    parts.push(numeric ? sql`CAST(sum(${v}) AS DOUBLE)` : sql`CAST(NULL AS DOUBLE)`)
    parts.push(numeric ? sql`CAST(min(${v}) AS DOUBLE)` : sql`CAST(NULL AS DOUBLE)`)
    parts.push(numeric ? sql`CAST(max(${v}) AS DOUBLE)` : sql`CAST(NULL AS DOUBLE)`)
  }
  const list = parts.length ? join(parts) : sql`0`
  if (!index) return sql`SELECT ${list} FROM ${rowsRelation(source)} AS s WHERE ${rid} >= ${int(start)} AND ${rid} <= ${int(end)}`
  return sql`SELECT ${list} FROM (SELECT ${rid} FROM ${index} WHERE rowid >= ${int(start)} AND rowid <= ${int(end)}) AS p JOIN ${rowsRelation(source)} AS s USING (${rid})`
}

/** Combines the per-column numbers `selectionStatsSql` returns. */
export function readSelectionStats(row: ReadonlyArray<string | number | boolean | null>): SelectionStats {
  const out: SelectionStats = { count: 0, numbers: 0, sum: 0, min: null, max: null }
  for (let i = 0; i + 4 < row.length; i += 5) {
    out.count += Number(row[i] ?? 0)
    out.numbers += Number(row[i + 1] ?? 0)
    out.sum += typeof row[i + 2] === 'number' ? (row[i + 2] as number) : 0
    const lo = row[i + 3]
    const hi = row[i + 4]
    if (typeof lo === 'number') out.min = out.min === null ? lo : Math.min(out.min, lo)
    if (typeof hi === 'number') out.max = out.max === null ? hi : Math.max(out.max, hi)
  }
  return out
}

/**
 * The distinct values of a column for a filter's pick list, with row counts. Values
 * are the same keys a filter compares (dates as `YYYY-MM-DD`), so a picked value
 * always matches. One more than `limit` is asked for, so "too many to list" shows.
 */
export function distinctSql(source: SheetSource, name: string, limit: number, find_ = ''): Sql {
  const column = find(allColumns(source), name)
  const { expr } = keyExpression(column, undefined)
  const where = find_.trim() ? sql`WHERE CAST(${expr} AS VARCHAR) ILIKE ${`%${find_.trim().replace(/[\\%_]/g, (ch) => `\\${ch}`)}%`} ESCAPE '\\'` : sql``
  return sql`SELECT ${expr} AS v, CAST(count(*) AS DOUBLE) AS n FROM ${rowsRelation(source)} AS s ${where} GROUP BY 1 ORDER BY 1 NULLS LAST LIMIT ${int(limit + 1)}`
}

export type SummaryAggregate = 'sum' | 'avg' | 'count' | 'countDistinct' | 'min' | 'max'

export interface SummarySpec {
  groups: string[]
  values: Array<{ column: string; aggregate: SummaryAggregate }>
}

export const AGGREGATE_LABELS: Record<SummaryAggregate, string> = {
  sum: 'Sum', avg: 'Average', count: 'Count', countDistinct: 'Distinct count', min: 'Min', max: 'Max',
}

/** Group-by summary over the rows in view (filters and search apply), ordered by the groups. */
export function summarySql(source: SheetSource, view: Pick<DataSheetView, 'filters' | 'search'>, spec: SummarySpec, limit: number): Sql {
  const columns = allColumns(source)
  const groups = spec.groups.map((name) => ident(find(columns, name).name))
  const values = spec.values.map(({ column: name, aggregate }) => {
    const column = find(columns, name)
    const col = ident(column.name)
    const numeric = column.kind === 'number' ? sql`CAST(${col} AS DOUBLE)` : cellValue(column)
    switch (aggregate) {
      case 'sum': return sql`CAST(sum(${numeric}) AS DOUBLE)`
      case 'avg': return sql`CAST(avg(${numeric}) AS DOUBLE)`
      case 'count': return sql`CAST(count(${col}) AS DOUBLE)`
      case 'countDistinct': return sql`CAST(count(DISTINCT ${col}) AS DOUBLE)`
      case 'min': return column.kind === 'text' || column.kind === 'other' ? sql`min(CAST(${col} AS VARCHAR))` : sql`min(${col})`
      case 'max': return column.kind === 'text' || column.kind === 'other' ? sql`max(CAST(${col} AS VARCHAR))` : sql`max(${col})`
    }
  })
  const select = join([...groups, ...values.length ? values : [sql`CAST(count(*) AS DOUBLE)`]])
  const groupBy = groups.length ? sql` GROUP BY ${join(groups.map((_, i) => int(i + 1)))} ORDER BY ${join(groups.map((_, i) => sql`${int(i + 1)} NULLS LAST`))}` : sql``
  return sql`SELECT ${select} FROM ${rowsRelation(source)} AS s WHERE ${viewWhere(source, view)}${groupBy} LIMIT ${int(limit + 1)}`
}
