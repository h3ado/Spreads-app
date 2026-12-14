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

export function daxPivotSql(input: DaxPivotInput): PivotQuery {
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
  const selects: Sql[] = []
  for (let r = def.rows.length; r >= 0; r--) {
    for (let c = def.columns.length; c >= 0; c--) {
      const preds = [
        ...context,
        ...def.rows.slice(0, r).map((field, i) => axisPred(field, rowAlias(i))),
        ...def.columns.slice(0, c).map((field, i) => axisPred(field, columnAlias(i))),
      ].filter((pred): pred is Pred => pred !== null)
      const values = def.values.map((_, i) => {
        const measure = dax[i]
        if (!measure) return sql`${cells}.${ident(`a${remap.get(i)}`)} AS ${ident(`a${i}`)}`
        let value: Sql
        try {
          value = compiler.measureSql(measure, preds)
        } catch (error) {
          if (error instanceof DaxError) throw new DaxError(`Measure "${measure.name}": ${error.message}`, error.at, error.end)
          throw error
        }
        return sql`${value} AS ${ident(`a${i}`)}`
      })
      const g = groupingOf(r, c, def.rows.length, def.columns.length)
      const columns = [...keys.map((key) => sql`${cells}.${key}`), sql`${cells}.g`, ...values]
      selects.push(sql`SELECT ${join(columns)} FROM ${cells} WHERE ${cells}.g = ${int(g)}`)
    }
  }
  // With no item fields and no other values, `pivotSql` would list every source row; one cell is wanted.
  const cellsQuery = keys.length === 0 && stripped.values.length === 0 ? sql`SELECT 0 AS g` : inner.query
  const query = sql`WITH ${cells} AS MATERIALIZED (${cellsQuery}) ${join(selects, sql` UNION ALL `)}`
  return { query, shape: { ...inner.shape, values: def.values.length } }
}
