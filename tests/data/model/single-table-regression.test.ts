import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { layoutPivot } from '../../../src/data/pivot/layout'
import { type AxisField, DEFAULT_OPTIONS, type PivotDef, type ValueField } from '../../../src/data/pivot/model'
import { pivotSql } from '../../../src/data/pivot/sql'
import { openTestDb, SALES, SALES_COLUMNS, SALES_FIXTURE, type TestDb } from '../helpers'

/**
 * Single-table pivots must keep producing exactly what they produced before the data
 * model (relationships, measures) existed: the same SQL text, parameters and cells.
 * The snapshots were recorded with the code before the data model was added.
 */
let db: TestDb
beforeAll(async () => {
  db = await openTestDb()
  db.script(SALES_FIXTURE)
})
afterAll(() => db.close())

type Shape = Pick<PivotDef, 'rows' | 'columns' | 'values' | 'filters' | 'options'>
const sum = (column: string, more: Partial<ValueField> = {}): ValueField => ({ column, aggregate: 'sum', ...more })
const shape = (parts: Partial<Shape>): Shape => ({ rows: [], columns: [], values: [], filters: [], ...parts, options: { ...DEFAULT_OPTIONS, ...parts.options } })

const CASES: Record<string, Shape> = {
  rowsAndValues: shape({ rows: [{ column: 'region' }], values: [sum('amount'), { column: 'qty', aggregate: 'average' }] }),
  rowsColumnsMonth: shape({ rows: [{ column: 'region', subtotal: true }, { column: 'product' } as AxisField], columns: [{ column: 'day', group: { kind: 'date', by: 'year' } }], values: [sum('amount', { showAs: 'pctGrand', format: '0.0%' })] }),
  topAndFilter: shape({ rows: [{ column: 'product', top: { count: 1, value: 0 } }], values: [sum('amount'), { column: 'region', aggregate: 'countDistinct' }], filters: [{ column: 'region', op: 'in', values: ['West'] }] }),
  tabularBins: shape({ rows: [{ column: 'price', group: { kind: 'bin', size: 15 } }, { column: 'region' }], values: [{ column: 'qty', aggregate: 'median' }], options: { ...DEFAULT_OPTIONS, layout: 'tabular', repeatLabels: true } }),
  empty: shape({}),
}

describe('single-table pivots are unchanged by the data model', () => {
  for (const [name, def] of Object.entries(CASES)) {
    it(name, () => {
      const { query } = pivotSql(def, SALES_COLUMNS, SALES, [{ column: 'qty', op: 'range', min: 1 }])
      const grid = layoutPivot(def, db.run(query).rows)
      expect({ text: query.text, params: query.params, cells: grid.cells }).toMatchSnapshot()
    })
  }
})
