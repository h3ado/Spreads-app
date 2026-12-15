/**
 * Pivots whose values include DAX measures. Pure.
 *
 * The cells (row/column item combinations at every subtotal level) come from the
 * ordinary pivot query (`pivotSql`) run without the DAX measures, which also
 * computes every other value field. Each DAX measure is then evaluated once per
 * cell as a correlated subquery, in the cell's filter context: its row and column
 * items plus the pivot's filters and slicers. One SELECT per grouping set (so a
 * cell's context only tests the items it has, with plain equalities the database
 * can join on), glued with UNION ALL. Result columns are exactly `pivotSql`'s:
 * r0.., c0.., g, a0.. — the layout code does not know the difference.
 */
import { ident, int, join, type Sql, sql } from '../../db/sql'
import type { Column, Filter } from '../../model'
import type { AxisField, PivotDef, ValueField } from '../../pivot/model'
import { type MeasureCompiler, type PivotQuery, pivotSql } from '../../pivot/sql'
import type { Measure } from '../types'
import { type DaxCompiler, filterPred, keyPred, type Pred } from './compile'
import { DaxError } from './parser'

export interface DaxPivotInput {
  def: Pick<PivotDef, 'rows' | 'columns' | 'values' | 'filters' | 'calculatedFields' | 'calculatedItems'>
  /** The pivot relation's columns and the relation (as for `pivotSql`). */
  columns: readonly Column[]
  relation: Sql
  extraFilters: readonly Filter[]
  /** Compiles the older (non-DAX) measures, which are computed with the cells. */
  legacy?: MeasureCompiler
  compiler: DaxCompiler
  /** The DAX measure a value field shows, or null for any other value. */
  daxMeasure(value: ValueField): Measure | null
  /** The model table and column of a pivot field name (`Region[Name]`, or a base table column). */
  locate(field: string): { tableId: string; column: string } | null
}

/** The filter context of a pivot's filters and slicers. */
export function filterContext(filters: readonly Filter[], locate: DaxPivotInput['locate']): Pred[] {
  const out: Pred[] = []
  for (const filter of filters) {
    const at = locate(filter.column)
    if (at) out.push(filterPred(at.tableId, at.column, filter))
  }
  return out
}

/** The GROUPING() bitmask of a grouping set that keeps the first `r` row keys and `c` column keys. */
export function groupingOf(r: number, c: number, rowCount: number, columnCount: number): number {
  const total = rowCount + columnCount
  let g = 0
  for (let i = 0; i < total; i++) {
    const kept = i < rowCount ? i < r : i - rowCount < c
    if (!kept) g |= 1 << (total - 1 - i)
  }
  return g
}

/** The statement that computes one DAX value field (`index` among the pivot's values) for every cell. */
export interface DaxMeasureQuery {
  index: number
  query: Sql
}

/**
 * The pivot's statements: `query` gives every cell with the values that are not DAX
 * measures (NULL in the DAX columns); each of `measures` gives one DAX measure per cell
 * (keys, g, v). `mergeMeasureRows` puts them together.
 */
export function daxPivotSql(input: DaxPivotInput): PivotQuery & { measures: DaxMeasureQuery[] } {
  const { def, compiler } = input
  const dax = def.values.map((value) => input.daxMeasure(value))
  if ((def.calculatedItems ?? []).length) throw new Error('Calculated items cannot be used with data-model measures.')
  const remap = new Map<number, number>()
  def.values.forEach((_, i) => {
    if (!dax[i]) remap.set(i, remap.size)
  })
  const fix = (field: AxisField): AxisField => {
    const next = { ...field }
    if (next.top) {
      if (dax[next.top.value]) throw new Error(`Top ${next.top.count} by a DAX measure is not supported yet; sort by it instead.`)
      next.top = { ...next.top, value: remap.get(next.top.value)! }
    }
    // Sorting is done by the layout on the final columns, not by the query.
    delete next.sortBy
    return next
  }
  const stripped = {
    ...def,
    rows: def.rows.map(fix),
    columns: def.columns.map(fix),
    values: def.values.filter((_, i) => !dax[i]),
  }
  const inner = pivotSql(stripped, input.columns, input.relation, input.extraFilters, input.legacy)

  const cells = ident('cells')
  const rowAlias = (i: number) => ident(`r${i}`)
  const columnAlias = (i: number) => ident(`c${i}`)
  const context = filterContext([...def.filters, ...input.extraFilters], input.locate)
  const axisPred = (field: AxisField, alias: Sql): Pred | null => {
    const at = input.locate(field.column)
    return at ? keyPred(at.tableId, at.column, field.group, sql`${cells}.${alias}`) : null
  }

  const keys = [...def.rows.map((_, i) => rowAlias(i)), ...def.columns.map((_, i) => columnAlias(i))]
  // With no item fields and no other values, `pivotSql` would list every source row; one cell is wanted.
  const cellsQuery = keys.length === 0 && stripped.values.length === 0 ? sql`SELECT 0 AS g` : inner.query
  const keyColumns = [...keys.map((key) => sql`${cells}.${key}`), sql`${cells}.g`]

  // The cells with every value that is not a DAX measure (those are NULL here).
  const main = sql`SELECT ${join([...keyColumns, ...def.values.map((_, i) => (dax[i] ? sql`CAST(NULL AS DOUBLE) AS ${ident(`a${i}`)}` : sql`${cells}.${ident(`a${remap.get(i)}`)} AS ${ident(`a${i}`)}`))])} FROM ${cells}`
  // Each DAX measure on its own statement: one subquery per cell in every grouping set at once
  // would hold many large joins in memory together.
  const measures: DaxMeasureQuery[] = []
  def.values.forEach((_, i) => {
    const measure = dax[i]
    if (!measure) return
    const selects: Sql[] = []
    for (let r = def.rows.length; r >= 0; r--) {
      for (let c = def.columns.length; c >= 0; c--) {
        const preds = [
          ...context,
          ...def.rows.slice(0, r).map((field, k) => axisPred(field, rowAlias(k))),
          ...def.columns.slice(0, c).map((field, k) => axisPred(field, columnAlias(k))),
        ].filter((pred): pred is Pred => pred !== null)
        let value: Sql
        try {
          value = compiler.measureSql(measure, preds)
        } catch (error) {
          if (error instanceof DaxError) throw new DaxError(`Measure "${measure.name}": ${error.message}`, error.at, error.end)
          throw error
        }
        const g = groupingOf(r, c, def.rows.length, def.columns.length)
        selects.push(sql`SELECT ${join([...keyColumns, sql`${value} AS "v"`])} FROM ${cells} WHERE ${cells}.g = ${int(g)}`)
      }
    }
    measures.push({ index: i, query: sql`WITH ${cells} AS MATERIALIZED (${cellsQuery}) ${join(selects, sql` UNION ALL `)}` })
  })
  return { query: sql`WITH ${cells} AS MATERIALIZED (${cellsQuery}) ${main}`, shape: { ...inner.shape, values: def.values.length }, measures }
}

/**
 * Puts each DAX measure's values (rows of keys, g, v) into the main result's rows
 * (keys, g, a0..), matching on the keys and g. Returns the main rows, filled in.
 */
export function mergeMeasureRows<T extends unknown[]>(main: T[], keyCount: number, results: ReadonlyArray<{ index: number; rows: readonly unknown[][] }>): T[] {
  const at = new Map<string, T>()
  for (const row of main) at.set(JSON.stringify(row.slice(0, keyCount + 1)), row)
  for (const { index, rows } of results) {
    for (const row of rows) {
      const target = at.get(JSON.stringify(row.slice(0, keyCount + 1)))
      if (target) target[keyCount + 1 + index] = row[keyCount + 1]
    }
  }
  return main
}
