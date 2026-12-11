/**
 * (pivot definition, schema) -> SQL. Pure.
 *
 * One statement computes every number the pivot shows: the detail cells and every
 * level of subtotal and grand total, with GROUPING SETS over the prefixes of the row
 * fields crossed with the prefixes of the column fields. The database therefore
 * computes each total from the source rows, which is the only correct way for
 * aggregates that do not add up (median, distinct count, average, std dev).
 *
 * Result columns, in order: r0..rN (row keys), c0..cM (column keys), g (which keys
 * are rolled up, see `levelsOf`), a0..aK (one per value field). Column pivoting is
 * done afterwards in `layout.ts`, so the number of SQL columns never depends on data.
 */
import { keyExpression, type KeyKind, whereSql } from '../db/filters'
import { ident, int, join, type Sql, sql } from '../db/sql'
import type { Column, Filter } from '../model'
import type { CompiledMeasure } from '../model/measures'
import { type Aggregate, type AxisField, MAX_PIVOT_GROUPS, type PivotDef, type ValueField } from './model'

export interface PivotShape {
  rowKinds: KeyKind[]
  columnKinds: KeyKind[]
  values: number
}

export interface PivotQuery {
  query: Sql
  shape: PivotShape
}

function find(columns: readonly Column[], name: string, role: string): Column {
  const column = columns.find((candidate) => candidate.name === name)
  if (!column) throw new Error(`The ${role} field "${name}" is not in the source any more.`)
  return column
}

/** The aggregate over an input expression. Always DOUBLE, so results need no type handling. */
export function aggregateSql(aggregate: Aggregate, input: Sql): Sql {
  switch (aggregate) {
    case 'sum':
      return sql`CAST(sum(${input}) AS DOUBLE)`
    case 'count':
      return sql`CAST(count(${input}) AS DOUBLE)`
    case 'countDistinct':
      return sql`CAST(count(DISTINCT ${input}) AS DOUBLE)`
    case 'average':
      return sql`CAST(avg(${input}) AS DOUBLE)`
    case 'min':
      return sql`CAST(min(${input}) AS DOUBLE)`
    case 'max':
      return sql`CAST(max(${input}) AS DOUBLE)`
    case 'median':
      return sql`CAST(median(${input}) AS DOUBLE)`
    case 'stdDev':
      return sql`CAST(stddev_samp(${input}) AS DOUBLE)`
    case 'variance':
      return sql`CAST(var_samp(${input}) AS DOUBLE)`
    case 'product':
      return sql`CAST(product(${input}) AS DOUBLE)`
  }
}

/** What a value field aggregates: the column as a number, or the raw column when it is only counted. */
function valueInput(value: ValueField, columns: readonly Column[]): Sql {
  const column = find(columns, value.column, 'value')
  const col = sql`s.${ident(column.name)}`
  if (value.aggregate === 'count' || value.aggregate === 'countDistinct') return col
  return column.kind === 'number' || column.kind === 'boolean' ? sql`CAST(${col} AS DOUBLE)` : sql`TRY_CAST(${col} AS DOUBLE)`
}

const rowAlias = (i: number) => ident(`r${i}`)
const columnAlias = (i: number) => ident(`c${i}`)
const valueAlias = (i: number) => ident(`v${i}`)

/** Compiles a value field that is a measure (`value.measure` set). */
export type MeasureCompiler = (value: ValueField) => CompiledMeasure

/**
 * Builds the pivot query over `relation` (a quoted table or view name, or a subquery).
 * `extraFilters` are added to the pivot's own (slicers, drill-down).
 *
 * A value field that is a measure contributes one input column per aggregate term
 * (`v{i}_{k}`); the grouping query aggregates them (`m{i}_{k}`) and an outer query
 * combines them into `a{i}`. Without measures the statement is exactly the
 * single-level one it always was.
 */
export function pivotSql(def: Pick<PivotDef, 'rows' | 'columns' | 'values' | 'filters'>, columns: readonly Column[], relation: Sql, extraFilters: readonly Filter[] = [], measures?: MeasureCompiler): PivotQuery {
  const source = sql`s`
  const rowKeys = def.rows.map((field) => keyExpression(find(columns, field.column, 'row'), field.group, source))
  const columnKeys = def.columns.map((field) => keyExpression(find(columns, field.column, 'column'), field.group, source))

  const compiled: Array<CompiledMeasure | null> = def.values.map((value) => {
    if (!value.measure) return null
    if (!measures) throw new Error(`"${value.column}" is a measure, and this pivot's source has no data model.`)
    return measures(value)
  })
  const termAlias = (i: number, k: number) => ident(`v${i}_${k}`)
  const aggregatedAlias = (i: number, k: number) => `m${i}_${k}`

  const projections: Sql[] = [
    ...rowKeys.map((key, i) => sql`${key.expr} AS ${rowAlias(i)}`),
    ...columnKeys.map((key, i) => sql`${key.expr} AS ${columnAlias(i)}`),
    ...def.values.flatMap((value, i) => {
      const measure = compiled[i]
      if (measure) return measure.terms.map((term, k) => sql`${term.input} AS ${termAlias(i, k)}`)
      return [sql`${valueInput(value, columns)} AS ${valueAlias(i)}`]
    }),
  ]
  // A pivot with no fields at all still needs a valid statement.
  if (projections.length === 0) projections.push(sql`1 AS ${ident('one')}`)

  const where = whereSql([...def.filters, ...extraFilters], columns, source)
  const ctes: Sql[] = [sql`base AS (SELECT ${join(projections)} FROM ${relation} AS s WHERE ${where})`]

  /** The aggregated columns of a measure, named for an outer query to combine. */
  const measureTerms = (i: number) => compiled[i]!.terms.map((term, k) => sql`${aggregateSql(term.aggregate, termAlias(i, k))} AS ${ident(aggregatedAlias(i, k))}`)
  const measureValue = (i: number) => compiled[i]!.combine(compiled[i]!.terms.map((_, k) => aggregatedAlias(i, k)))

  // Top N: the items of a field with the largest totals of a value, decided over everything
  // that passed the filters. Totals then cover only the kept items, as in Excel.
  const keep: Sql[] = []
  const top = (field: AxisField, alias: Sql, name: string) => {
    if (!field.top) return
    const value = def.values[field.top.value]
    if (!value) throw new Error(`Top ${field.top.count} of "${field.column}" refers to a value field that was removed.`)
    const cte = ident(name)
    const order = field.top.bottom ? sql`ASC` : sql`DESC`
    const limit = int(Math.max(1, Math.floor(field.top.count)))
    if (compiled[field.top.value]) {
      const i = field.top.value
      ctes.push(sql`${cte} AS (SELECT k FROM (SELECT ${alias} AS k, ${join(measureTerms(i))} FROM base GROUP BY ${alias}) AS t ORDER BY ${measureValue(i)} ${order} NULLS LAST, k LIMIT ${limit})`)
    } else {
      const measure = aggregateSql(value.aggregate, valueAlias(field.top.value))
      ctes.push(sql`${cte} AS (SELECT ${alias} AS k FROM base GROUP BY ${alias} ORDER BY ${measure} ${order} NULLS LAST, ${alias} LIMIT ${limit})`)
    }
    keep.push(sql`EXISTS (SELECT 1 FROM ${cte} AS t WHERE t.k IS NOT DISTINCT FROM base.${alias})`)
  }
  def.rows.forEach((field, i) => top(field, rowAlias(i), `top_r${i}`))
  def.columns.forEach((field, i) => top(field, columnAlias(i), `top_c${i}`))

  const rowAliases = def.rows.map((_, i) => rowAlias(i))
  const columnAliases = def.columns.map((_, i) => columnAlias(i))
  const keys = [...rowAliases, ...columnAliases]

  const select: Sql[] = [
    ...keys,
    keys.length ? sql`CAST(GROUPING(${join(keys)}) AS INTEGER) AS g` : sql`0 AS g`,
    ...def.values.flatMap((value, i) => (compiled[i] ? measureTerms(i) : [sql`${aggregateSql(value.aggregate, valueAlias(i))} AS ${ident(`a${i}`)}`])),
  ]

  let grouping = sql``
  if (keys.length) {
    const sets: Sql[] = []
    for (let r = rowAliases.length; r >= 0; r--) {
      for (let c = columnAliases.length; c >= 0; c--) {
        sets.push(sql`(${join([...rowAliases.slice(0, r), ...columnAliases.slice(0, c)])})`)
      }
    }
    grouping = sql` GROUP BY GROUPING SETS (${join(sets)})`
  }
  const filter = keep.length ? sql` WHERE ${join(keep, sql` AND `)}` : sql``
  let query: Sql
  if (compiled.some((measure) => measure)) {
    // Measures are combined from their aggregated terms one level up; the columns keep the usual order.
    const outer: Sql[] = [
      ...keys,
      sql`g`,
      ...def.values.map((_, i) => (compiled[i] ? sql`${measureValue(i)} AS ${ident(`a${i}`)}` : ident(`a${i}`))),
    ]
    query = sql`WITH ${join(ctes)} SELECT ${join(outer)} FROM (SELECT ${join(select)} FROM base${filter}${grouping}) AS q LIMIT ${int(MAX_PIVOT_GROUPS + 1)}`
  } else {
    query = sql`WITH ${join(ctes)} SELECT ${join(select)} FROM base${filter}${grouping} LIMIT ${int(MAX_PIVOT_GROUPS + 1)}`
  }

  return {
    query,
    shape: { rowKinds: rowKeys.map((key) => key.kind), columnKinds: columnKeys.map((key) => key.kind), values: def.values.length },
  }
}

/**
 * Splits the `g` bitmask into how many row keys and how many column keys a result row
 * is grouped by. GROUPING() sets a bit for every key that is rolled up, with the first
 * argument in the highest bit; the sets are prefixes, so counting the clear bits is enough.
 */
export function levelsOf(g: number, rowCount: number, columnCount: number): { rowLevel: number; columnLevel: number } {
  const total = rowCount + columnCount
  let rowLevel = 0
  let columnLevel = 0
  for (let i = 0; i < total; i++) {
    const rolledUp = (g >> (total - 1 - i)) & 1
    if (rolledUp) continue
    if (i < rowCount) rowLevel++
    else columnLevel++
  }
  return { rowLevel, columnLevel }
}

/**
 * The distinct items of one field, for a slicer or a filter pick list: each key with
 * how many source rows it has.
 */
export function itemsSql(column: Column, group: AxisField['group'], relation: Sql, limit: number, filters: readonly Filter[] = [], columns: readonly Column[] = [column]): Sql {
  const key = keyExpression(column, group, sql`s`)
  return sql`SELECT ${key.expr} AS k, CAST(count(*) AS DOUBLE) AS n FROM ${relation} AS s WHERE ${whereSql(filters, columns, sql`s`)} GROUP BY 1 ORDER BY 1 NULLS LAST LIMIT ${int(limit)}`
}
