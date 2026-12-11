import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { inline } from '../../../src/data/db/sql'
import type { Filter } from '../../../src/data/model'
import { ModelError, PivotModel } from '../../../src/data/model/joins'
import { compileMeasure } from '../../../src/data/model/measures'
import type { Measure } from '../../../src/data/model/types'
import { layoutPivot } from '../../../src/data/pivot/layout'
import { type AxisField, DEFAULT_OPTIONS, type PivotDef, type ValueField } from '../../../src/data/pivot/model'
import { pivotSql } from '../../../src/data/pivot/sql'
import { openTestDb, type TestDb } from '../helpers'
import { RELATIONSHIPS, SECOND_ROUTE, STAR_FIXTURE, TABLES } from './star'

let db: TestDb
beforeAll(async () => {
  db = await openTestDb()
  db.script(STAR_FIXTURE)
})
afterAll(() => db.close())

type Shape = Pick<PivotDef, 'rows' | 'columns' | 'values' | 'filters' | 'options'>
const shape = (parts: Partial<Shape>): Shape => ({ rows: [], columns: [], values: [], filters: [], ...parts, options: { ...DEFAULT_OPTIONS, ...parts.options } })

const MEASURES: Measure[] = [
  { id: 'm1', tableId: 'sales', name: 'Margin', expression: 'SUM([Profit]) / SUM([Revenue])', format: '0.0%' },
  { id: 'm2', tableId: 'products', name: 'Avg price', expression: 'AVERAGE(Price)' },
  { id: 'm3', tableId: 'sales', name: 'Distinct customers', expression: 'DISTINCTCOUNT(CustomerId)' },
  { id: 'm4', tableId: 'sales', name: 'Margin points', expression: 'ROUND([Margin] * 100, 1)' },
  { id: 'm5', tableId: 'sales', name: 'Rows', expression: 'COUNTROWS()' },
  { id: 'm6', tableId: 'sales', name: 'Fruit revenue', expression: 'SUM(IF(Categories[Category] = "Fruit", [Revenue], 0))' },
]

/** Runs a pivot over Sales through the model, the way `PivotManager.compute` does. */
function run(def: Shape, options: { extra?: Filter[]; relationships?: typeof RELATIONSHIPS; measures?: Measure[] } = {}) {
  const model = new PivotModel('sales', TABLES, options.relationships ?? RELATIONSHIPS)
  const measures = options.measures ?? MEASURES
  const compile = (value: ValueField) => compileMeasure(measures.find((m) => m.id === value.measure)!, { measures, resolve: (home, ref) => model.resolve(home, ref) })
  const used = new Set<string>([...def.rows, ...def.columns, ...def.filters, ...(options.extra ?? [])].map((f) => f.column))
  for (const value of def.values) {
    if (value.measure) compile(value).fields.forEach((field) => used.add(field))
    else used.add(value.column)
  }
  const { relation, columns } = model.relation(used)
  const { query } = pivotSql(def, columns, relation, options.extra ?? [], compile)
  const grid = layoutPivot(def, db.run(query).rows)
  return { query, values: grid.cells.map((row) => row.map((cell) => (typeof cell.v === 'number' ? Math.round(cell.v * 1e6) / 1e6 : cell.v))) }
}

const sum = (column: string): ValueField => ({ column, aggregate: 'sum' })
const measure = (id: string): ValueField => ({ column: MEASURES.find((m) => m.id === id)!.name, aggregate: 'sum', measure: id })
const row = (column: string, more: Partial<AxisField> = {}): AxisField => ({ column, ...more })

describe('join SQL', () => {
  it('uses the base table itself when no related field is used', () => {
    const model = new PivotModel('sales', TABLES, RELATIONSHIPS)
    const { relation, columns } = model.relation(['Revenue', 'CustomerId'])
    expect(relation.text).toBe('"sales"')
    expect(columns).toBe(TABLES[0].columns)
  })

  it('joins one hop for a field of a lookup table', () => {
    const { relation, columns } = new PivotModel('sales', TABLES, RELATIONSHIPS).relation(['Customers[Region]', 'Revenue'])
    expect(relation.text).toBe('(SELECT b.*, "j1"."Region" AS "Customers[Region]" FROM "sales" AS b LEFT JOIN "customers" AS "j1" ON b."CustomerId" = "j1"."CustomerId")')
    expect(columns.map((c) => c.name)).toContain('Customers[Region]')
  })

  it('joins two hops along the path, sharing the first join', () => {
    const { relation } = new PivotModel('sales', TABLES, RELATIONSHIPS).relation(['Categories[Category]', 'Products[Product]'])
    expect(relation.text).toBe(
      '(SELECT b.*, "j2"."Category" AS "Categories[Category]", "j1"."Product" AS "Products[Product]" FROM "sales" AS b'
      + ' LEFT JOIN "products" AS "j1" ON b."ProductId" = "j1"."ProductId" LEFT JOIN "categories" AS "j2" ON "j1"."CategoryId" = "j2"."CategoryId")',
    )
  })

  it('refuses a table reached in two ways, with a clear message', () => {
    const model = new PivotModel('sales', TABLES, [...RELATIONSHIPS, SECOND_ROUTE])
    expect(() => model.relation(['Products[Product]'])).toThrow(ModelError)
    expect(() => model.relation(['Categories[Category]'])).toThrow(/Categories can be reached from Sales in 2 ways .*Make all but one of those relationships inactive/)
    // Fields of unambiguous tables still work.
    expect(model.relation(['Customers[Region]']).relation.text).toContain('LEFT JOIN "customers"')
    expect(model.groups().find((group) => group.table.id === 'products')?.problem).toMatch(/2 ways/)
  })

  it('refuses tables that cannot be reached', () => {
    const model = new PivotModel('products', TABLES, RELATIONSHIPS)
    expect(() => model.resolve('products', { table: 'Sales', column: 'Revenue' })).toThrow(/Sales is not related to Products/)
  })
})

describe('multi-table pivots in DuckDB', () => {
  it('sums fact rows by a field two hops away (unmatched rows are blank)', () => {
    const { values } = run(shape({ rows: [row('Categories[Category]')], values: [sum('Revenue')] }))
    expect(values).toEqual([
      ['Categories[Category]', 'Sum of Revenue'],
      ['Fruit', 140],
      ['Veg', 8],
      ['(blank)', 5],
      ['Grand Total', 153],
    ])
  })

  it('crosses two dimensions (categories by region)', () => {
    const { values } = run(shape({ rows: [row('Categories[Category]')], columns: [row('Customers[Region]')], values: [sum('Revenue')] }))
    expect(values.slice(-5)).toEqual([
      ['Categories[Category]', 'East', 'West', 'Grand Total'],
      ['Fruit', 50, 90, 140],
      ['Veg', null, 8, 8],
      ['(blank)', 5, null, 5],
      ['Grand Total', 55, 98, 153],
    ])
  })

  it('filters by a related field (and slicer-style extra filters)', () => {
    const { values } = run(shape({ rows: [row('Customers[Region]')], values: [sum('Revenue')], filters: [{ column: 'Categories[Category]', op: 'in', values: ['Fruit'] }] }))
    expect(values).toEqual([['Customers[Region]', 'Sum of Revenue'], ['East', 50], ['West', 90], ['Grand Total', 140]])
    const sliced = run(shape({ rows: [row('Customers[Region]')], values: [sum('Revenue')] }), { extra: [{ column: 'Products[Product]', op: 'in', values: ['Pear'] }] })
    expect(sliced.values).toEqual([['Customers[Region]', 'Sum of Revenue'], ['East', 30], ['West', 60], ['Grand Total', 90]])
  })

  it('computes measures per cell, totals from the source rows', () => {
    const { values, query } = run(shape({ rows: [row('Categories[Category]')], values: [measure('m1'), measure('m3'), measure('m5')] }))
    expect(values).toEqual([
      ['Categories[Category]', 'Margin', 'Distinct customers', 'Rows'],
      ['Fruit', Math.round((39 / 140) * 1e6) / 1e6, 3, 4],
      ['Veg', 0.25, 1, 1],
      ['(blank)', 0.2, 1, 1],
      ['Grand Total', Math.round((42 / 153) * 1e6) / 1e6, 3, 6],
    ])
    // Terms are aggregated in the grouping query and combined one level up.
    expect(query.text).toMatch(/AS "m0_0".*AS "m0_1"/)
    expect(query.text).toMatch(/FROM \(SELECT .* FROM base GROUP BY GROUPING SETS/)
  })

  it('evaluates a measure of a lookup table over the fact rows, and measures that use measures', () => {
    const { values } = run(shape({ rows: [row('Customers[Region]')], values: [measure('m2'), measure('m4')] }))
    expect(values).toEqual([
      ['Customers[Region]', 'Avg price', 'Margin points'],
      ['East', 1.5, Math.round(16 / 55 * 1000) / 10],
      ['West', Math.round((3.5 / 3) * 1e6) / 1e6, Math.round(26 / 98 * 1000) / 10],
      ['Grand Total', 1.3, Math.round(42 / 153 * 1000) / 10],
    ])
  })

  it('reads related columns inside a measure', () => {
    const { values } = run(shape({ rows: [row('Customers[Region]')], values: [measure('m6'), sum('Revenue')] }))
    expect(values).toEqual([['Customers[Region]', 'Fruit revenue', 'Sum of Revenue'], ['East', 50, 55], ['West', 90, 98], ['Grand Total', 140, 153]])
  })

  it('keeps the top items by a measure', () => {
    const { values } = run(shape({ rows: [row('Products[Product]', { top: { count: 1, value: 0 } })], values: [measure('m1')] }))
    // Margin by product: Apple 11/50, Pear 28/90, Carrot 2/8 -> Pear is the top one.
    expect(values).toEqual([['Products[Product]', 'Margin'], ['Pear', Math.round((28 / 90) * 1e6) / 1e6], ['Grand Total', Math.round((28 / 90) * 1e6) / 1e6]])
  })

  it('shows a pivot only over the base table exactly as before (same relation, same SQL)', () => {
    const def = shape({ rows: [row('CustomerId')], values: [sum('Revenue')] })
    const plain = pivotSql(def, TABLES[0].columns, TABLES[0].relation)
    const throughModel = run(def)
    expect(inline(throughModel.query)).toBe(inline(plain.query))
  })
})
