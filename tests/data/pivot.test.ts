import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { int, sql } from '../../src/data/db/sql'
import type { CellScalar, Filter } from '../../src/data/model'
import { drillFilters, type GridCell, layoutPivot, type PivotGrid } from '../../src/data/pivot/layout'
import {
  AGGREGATES, type Aggregate, type AxisField, DEFAULT_OPTIONS, MAX_PIVOT_COLUMNS, migratePivot, type PivotDef, type PivotOptions,
  type ShowAs, type ValueField,
} from '../../src/data/pivot/model'
import { aggregateSql, itemsSql, levelsOf, pivotSql } from '../../src/data/pivot/sql'
import { whereSql } from '../../src/data/db/filters'
import { openTestDb, SALES, SALES_COLUMNS, SALES_FIXTURE, type TestDb } from './helpers'

let db: TestDb

beforeAll(async () => {
  db = await openTestDb()
  db.script(SALES_FIXTURE)
})

afterAll(() => db.close())

type Shape = Pick<PivotDef, 'rows' | 'columns' | 'values' | 'filters' | 'options'>

function shape(parts: { rows?: AxisField[]; columns?: AxisField[]; values?: ValueField[]; filters?: Filter[]; options?: Partial<PivotOptions> }): Shape {
  return {
    rows: parts.rows ?? [],
    columns: parts.columns ?? [],
    values: parts.values ?? [],
    filters: parts.filters ?? [],
    options: { ...DEFAULT_OPTIONS, ...parts.options },
  }
}

function run(def: Shape, extra: Filter[] = []): PivotGrid {
  const { query } = pivotSql(def, SALES_COLUMNS, SALES, extra)
  return layoutPivot(def, db.run(query).rows)
}

/** The grid as plain values, numbers rounded so hand-computed expectations compare exactly. */
function values(grid: PivotGrid): Array<Array<string | number | null>> {
  return grid.cells.map((row) => row.map((cell) => (typeof cell.v === 'number' ? Math.round(cell.v * 1e6) / 1e6 : cell.v)))
}

const sum = (column: string, more: Partial<ValueField> = {}): ValueField => ({ column, aggregate: 'sum', ...more })

describe('pivot sql', () => {
  it('quotes field names and binds values', () => {
    const { query } = pivotSql(
      shape({ rows: [{ column: 'region' }], values: [sum('amount')], filters: [{ column: 'product', op: 'in', values: ["x'; DROP TABLE sales; --"] }] }),
      SALES_COLUMNS,
      SALES,
    )
    expect(query.text).toContain('s."region"')
    expect(query.text).not.toContain('DROP')
    expect(query.params).toContain("x'; DROP TABLE sales; --")
  })

  it('refuses fields that are not in the source', () => {
    expect(() => pivotSql(shape({ rows: [{ column: 'gone' }] }), SALES_COLUMNS, SALES)).toThrow(/row field "gone"/)
    expect(() => pivotSql(shape({ values: [sum('gone')] }), SALES_COLUMNS, SALES)).toThrow(/value field "gone"/)
  })

  it('works with hostile column names', () => {
    const name = 'a"b; DROP TABLE sales; --'
    db.script('CREATE TABLE hostile AS SELECT region AS x, amount FROM sales')
    db.run(sql`ALTER TABLE hostile RENAME COLUMN x TO ${sql`"a""b; DROP TABLE sales; --"`}`)
    const columns = [{ name, type: 'VARCHAR', kind: 'text' as const }, SALES_COLUMNS[5]]
    const def = shape({ rows: [{ column: name }], values: [sum('amount')] })
    const grid = layoutPivot(def, db.run(pivotSql(def, columns, sql`hostile`).query).rows)
    expect(values(grid)).toEqual([[name, 'Sum of amount'], ['East', 80], ['West', 240], ['Grand Total', 320]])
    expect(db.run(sql`SELECT count(*) FROM ${SALES}`).rows[0][0]).toBe(8)
  })

  it('decodes grouping levels', () => {
    // GROUPING(r0, r1, c0): 0b000 = all present, 0b011 = only r0, 0b111 = grand total.
    expect(levelsOf(0b000, 2, 1)).toEqual({ rowLevel: 2, columnLevel: 1 })
    expect(levelsOf(0b001, 2, 1)).toEqual({ rowLevel: 2, columnLevel: 0 })
    expect(levelsOf(0b011, 2, 1)).toEqual({ rowLevel: 1, columnLevel: 0 })
    expect(levelsOf(0b110, 2, 1)).toEqual({ rowLevel: 0, columnLevel: 1 })
    expect(levelsOf(0b111, 2, 1)).toEqual({ rowLevel: 0, columnLevel: 0 })
  })

  // Hand-computed from the fixture: East amounts 20,20,30,10; West 40,100,40,60.
  const expected: Record<Aggregate, [east: number, west: number, all: number]> = {
    sum: [80, 240, 320],
    count: [4, 4, 8],
    countDistinct: [3, 3, 6],
    average: [20, 60, 40],
    min: [10, 40, 10],
    max: [30, 100, 100],
    median: [20, 50, 35],
    stdDev: [Math.sqrt(200 / 3), Math.sqrt(800), Math.sqrt((20 ** 2 * 2 + 10 ** 2 + 0 + 60 ** 2 + 0 + 30 ** 2 + 20 ** 2) / 7)],
    variance: [200 / 3, 800, (400 + 400 + 100 + 0 + 3600 + 0 + 900 + 400) / 7],
    product: [120000, 9600000, 120000 * 9600000],
  }

  it.each(AGGREGATES)('computes %s by region with a grand total', (aggregate) => {
    const grid = run(shape({ rows: [{ column: 'region' }], values: [{ column: 'amount', aggregate }] }))
    const [east, west, all] = expected[aggregate]
    expect(grid.cells[1][1].v).toBeCloseTo(east, 6)
    expect(grid.cells[2][1].v).toBeCloseTo(west, 6)
    expect(grid.cells[3][1].v).toBeCloseTo(all, 2)
  })

  it('counts text columns', () => {
    const grid = run(shape({ rows: [{ column: 'region' }], values: [{ column: 'product', aggregate: 'count' }, { column: 'product', aggregate: 'countDistinct' }] }))
    expect(values(grid).slice(1)).toEqual([['East', 4, 2], ['West', 4, 2], ['Grand Total', 8, 2]])
  })

  it('every aggregate is a DOUBLE', () => {
    for (const aggregate of AGGREGATES) expect(aggregateSql(aggregate, sql`x`).text).toMatch(/^CAST\(.* AS DOUBLE\)$/)
  })

  it('applies filters and extra (slicer) filters', () => {
    const def = shape({ rows: [{ column: 'region' }], values: [sum('amount')], filters: [{ column: 'product', op: 'in', values: ['Apple'] }] })
    expect(values(run(def)).slice(1)).toEqual([['East', 60], ['West', 100], ['Grand Total', 160]])
    expect(values(run(def, [{ column: 'day', op: 'dateRange', from: '2024-02-01', to: '2024-12-31' }])).slice(1))
      .toEqual([['East', 40], ['West', 40], ['Grand Total', 80]])
  })

  it('keeps the top N items and totals only those', () => {
    const def = shape({ rows: [{ column: 'day', group: { kind: 'date', by: 'month' }, top: { count: 2, value: 0 } }], values: [sum('amount')] })
    // Months: Jan 40, Feb 70, Mar 100, Apr 50, Jan 2025 60 -> top two are Mar and Feb.
    expect(values(run(def)).slice(1)).toEqual([['2024-02', 70], ['2024-03', 100], ['Grand Total', 170]])
    const bottom = shape({ rows: [{ column: 'day', group: { kind: 'date', by: 'month' }, top: { count: 1, value: 0, bottom: true } }], values: [sum('amount')] })
    expect(values(run(bottom)).slice(1)).toEqual([['2024-01', 40], ['Grand Total', 40]])
    expect(() => pivotSql(shape({ rows: [{ column: 'region', top: { count: 1, value: 3 } }], values: [sum('amount')] }), SALES_COLUMNS, SALES)).toThrow(/removed/)
  })

  it('lists the items of a field for a slicer', () => {
    const items = db.run(itemsSql(SALES_COLUMNS[1], undefined, SALES, 100)).rows
    expect(items).toEqual([['East', 4], ['West', 4]])
    const months = db.run(itemsSql(SALES_COLUMNS[0], { kind: 'date', by: 'quarter' }, SALES, 2)).rows
    expect(months).toEqual([['2024-Q1', 5], ['2024-Q2', 2]])
  })
})

describe('pivot layout', () => {
  it('lays out rows x columns with grand totals', () => {
    const grid = run(shape({ rows: [{ column: 'region' }], columns: [{ column: 'product' }], values: [sum('amount')] }))
    expect(values(grid)).toEqual([
      ['region', 'Apple', 'Pear', 'Grand Total'],
      ['East', 60, 20, 80],
      ['West', 100, 140, 240],
      ['Grand Total', 160, 160, 320],
    ])
    expect(grid.headerRows).toBe(1)
    expect(grid.headerColumns).toBe(1)
    expect(grid.chartArea).toEqual({ startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 })
    expect(grid.cells[1][1].role).toBe('value')
    expect(grid.cells[1][3].role).toBe('total')
    expect(grid.cells[3][1].role).toBe('total')
    expect(grid.cells[0][1].role).toBe('columnHeader')
  })

  it('turns grand totals off', () => {
    const grid = run(shape({ rows: [{ column: 'region' }], columns: [{ column: 'product' }], values: [sum('amount')], options: { totalRow: false, totalColumn: false } }))
    expect(values(grid)).toEqual([['region', 'Apple', 'Pear'], ['East', 60, 20], ['West', 100, 140]])
  })

  it('compact layout indents nested rows and shows subtotals on the group row', () => {
    const def = shape({ rows: [{ column: 'region', subtotal: true }, { column: 'product' }], values: [sum('amount'), sum('qty')] })
    const grid = run(def)
    expect(values(grid)).toEqual([
      ['region / product', 'Sum of amount', 'Sum of qty'],
      ['East', 80, 7],
      ['Apple', 60, 6],
      ['Pear', 20, 1],
      ['West', 240, 17],
      ['Apple', 100, 10],
      ['Pear', 140, 7],
      ['Grand Total', 320, 24],
    ])
    expect(grid.cells[1][0].indent).toBeUndefined()
    expect(grid.cells[2][0].indent).toBe(1)
    expect(grid.cells[1][1].role).toBe('subtotal')
    // Without subtotals the group row has labels only.
    const plain = run({ ...def, rows: [{ column: 'region' }, { column: 'product' }] })
    expect(values(plain)[1]).toEqual(['East', null, null])
  })

  it('tabular layout uses one column per field, with optional repeated labels and subtotal rows', () => {
    const def = shape({ rows: [{ column: 'region', subtotal: true }, { column: 'product' }], values: [sum('amount')], options: { layout: 'tabular' } })
    expect(values(run(def))).toEqual([
      ['region', 'product', 'Sum of amount'],
      ['East', 'Apple', 60],
      [null, 'Pear', 20],
      ['East Total', null, 80],
      ['West', 'Apple', 100],
      [null, 'Pear', 140],
      ['West Total', null, 240],
      ['Grand Total', null, 320],
    ])
    const repeated = run({ ...def, rows: [{ column: 'region' }, { column: 'product' }], options: { ...def.options, repeatLabels: true } })
    expect(values(repeated)).toEqual([
      ['region', 'product', 'Sum of amount'],
      ['East', 'Apple', 60],
      ['East', 'Pear', 20],
      ['West', 'Apple', 100],
      ['West', 'Pear', 140],
      ['Grand Total', null, 320],
    ])
  })

  it('writes two header rows for several values under a column field', () => {
    const grid = run(shape({ rows: [{ column: 'region' }], columns: [{ column: 'product' }], values: [sum('amount'), { column: 'qty', aggregate: 'average' }] }))
    expect(values(grid)).toEqual([
      ['product', 'Apple', null, 'Pear', null, 'Grand Total', null],
      ['region', 'Sum of amount', 'Average of qty', 'Sum of amount', 'Average of qty', 'Sum of amount', 'Average of qty'],
      ['East', 60, 2, 20, 1, 80, 1.75],
      ['West', 100, 5, 140, 3.5, 240, 4.25],
      ['Grand Total', 160, 3.2, 160, 2.666667, 320, 3],
    ])
    expect(grid.headerRows).toBe(2)
  })

  it('nests column fields with column subtotals', () => {
    const grid = run(shape({
      rows: [{ column: 'product' }],
      columns: [{ column: 'day', group: { kind: 'date', by: 'year' }, subtotal: true }, { column: 'region' }],
      values: [sum('amount')],
    }))
    expect(values(grid)).toEqual([
      ['day / region', '2024', null, '2024 Total', '2025', '2025 Total', 'Grand Total'],
      ['product', 'East', 'West', null, 'West', null, null],
      ['Apple', 60, 40, 100, 60, 60, 160],
      ['Pear', 20, 140, 160, null, null, 160],
      ['Grand Total', 80, 180, 260, 60, 60, 320],
    ])
  })

  it('writes the empty-cell text where a combination has no data', () => {
    const grid = run(shape({
      rows: [{ column: 'product' }],
      columns: [{ column: 'day', group: { kind: 'date', by: 'year' } }],
      values: [sum('amount')],
      options: { emptyText: '-' },
    }))
    expect(values(grid)).toEqual([
      ['product', '2024', '2025', 'Grand Total'],
      ['Apple', 100, 60, 160],
      ['Pear', 160, '-', 160],
      ['Grand Total', 260, 60, 320],
    ])
  })

  it('handles no row fields, no column fields and no values', () => {
    expect(values(run(shape({ values: [sum('amount'), sum('qty')] })))).toEqual([[null, 'Sum of amount', 'Sum of qty'], ['Total', 320, 24]])
    expect(values(run(shape({ columns: [{ column: 'region' }], values: [sum('amount')] })))).toEqual([[null, 'East', 'West', 'Grand Total'], ['Total', 80, 240, 320]])
    expect(values(run(shape({ rows: [{ column: 'region' }] })))).toEqual([['region'], ['East'], ['West'], ['Grand Total']])
    expect(values(run(shape({})))).toEqual([[null]])
  })

  it('sorts by label and by value, either way', () => {
    const labels = (rows: AxisField[]) => values(run(shape({ rows, values: [sum('amount'), sum('qty')], options: { totalRow: false } }))).slice(1).map((row) => row[0])
    expect(labels([{ column: 'region', descending: true }])).toEqual(['West', 'East'])
    const month: AxisField = { column: 'day', group: { kind: 'date', by: 'month' } }
    // Amounts: Jan 40, Feb 70, Mar 100, Apr 50, Jan 2025 60.
    expect(labels([{ ...month, sortBy: { value: 0 } }])).toEqual(['2024-01', '2024-04', '2025-01', '2024-02', '2024-03'])
    expect(labels([{ ...month, sortBy: { value: 0 }, descending: true }])).toEqual(['2024-03', '2024-02', '2025-01', '2024-04', '2024-01'])
    // Quantities: Jan 3, Feb 7, Mar 5, Apr 3, Jan 2025 6 -> ties fall back to the label.
    expect(labels([{ ...month, sortBy: { value: 1 } }])).toEqual(['2024-01', '2024-04', '2024-03', '2025-01', '2024-02'])
  })

  it('sorts numeric keys as numbers and puts blanks last', () => {
    db.script("CREATE TABLE nums AS SELECT * FROM (VALUES (10, 1), (9, 1), (100, 1), (NULL, 1)) t(n, x)")
    const columns = [{ name: 'n', type: 'INTEGER', kind: 'number' as const }, { name: 'x', type: 'INTEGER', kind: 'number' as const }]
    const def = shape({ rows: [{ column: 'n' }], values: [sum('x')], options: { totalRow: false } })
    const grid = layoutPivot(def, db.run(pivotSql(def, columns, sql`nums`).query).rows)
    expect(values(grid).slice(1).map((row) => row[0])).toEqual(['9', '10', '100', '(blank)'])
    const down = { ...def, rows: [{ column: 'n', descending: true }] }
    expect(values(layoutPivot(down, db.run(pivotSql(down, columns, sql`nums`).query).rows)).slice(1).map((row) => row[0])).toEqual(['100', '10', '9', '(blank)'])
  })

  it('labels bins as ranges', () => {
    const grid = run(shape({ rows: [{ column: 'amount', group: { kind: 'bin', size: 50 } }], values: [{ column: 'amount', aggregate: 'count' }] }))
    expect(values(grid)).toEqual([['amount', 'Count of amount'], ['0 – 50', 6], ['50 – 100', 1], ['100 – 150', 1], ['Grand Total', 8]])
    expect(grid.cells[1][1].format).toBe('0')
  })

  describe('show values as', () => {
    const body = (showAs: ShowAs, more: Partial<Parameters<typeof shape>[0]> = {}) => values(run(shape({
      rows: [{ column: 'region' }],
      columns: [{ column: 'product' }],
      values: [sum('amount', { showAs })],
      ...more,
    })))

    it('% of grand total', () => {
      expect(body('pctGrand')).toEqual([
        ['region', 'Apple', 'Pear', 'Grand Total'],
        ['East', 0.1875, 0.0625, 0.25],
        ['West', 0.3125, 0.4375, 0.75],
        ['Grand Total', 0.5, 0.5, 1],
      ])
    })

    it('% of row total', () => {
      expect(body('pctRow')).toEqual([
        ['region', 'Apple', 'Pear', 'Grand Total'],
        ['East', 0.75, 0.25, 1],
        ['West', 0.416667, 0.583333, 1],
        ['Grand Total', 0.5, 0.5, 1],
      ])
    })

    it('% of column total', () => {
      expect(body('pctColumn')).toEqual([
        ['region', 'Apple', 'Pear', 'Grand Total'],
        ['East', 0.375, 0.125, 0.25],
        ['West', 0.625, 0.875, 0.75],
        ['Grand Total', 1, 1, 1],
      ])
    })

    const months = { rows: [{ column: 'day', group: { kind: 'date' as const, by: 'month' as const } }], columns: [] }

    it('running total down the rows', () => {
      expect(body('running', months)).toEqual([
        ['day', 'Sum of amount'],
        ['2024-01', 40], ['2024-02', 110], ['2024-03', 210], ['2024-04', 260], ['2025-01', 320],
        ['Grand Total', null],
      ])
    })

    it('difference from the previous item', () => {
      expect(body('difference', months)).toEqual([
        ['day', 'Sum of amount'],
        ['2024-01', null], ['2024-02', 30], ['2024-03', 30], ['2024-04', -50], ['2025-01', 10],
        ['Grand Total', null],
      ])
    })

    it('rank, largest first', () => {
      expect(body('rank', months)).toEqual([
        ['day', 'Sum of amount'],
        ['2024-01', 5], ['2024-02', 2], ['2024-03', 1], ['2024-04', 4], ['2025-01', 3],
        ['Grand Total', null],
      ])
    })

    it('runs within each parent group', () => {
      const grid = run(shape({ rows: [{ column: 'region', subtotal: true }, { column: 'product' }], values: [sum('amount', { showAs: 'running' })] }))
      expect(values(grid).slice(1)).toEqual([
        ['East', 80], ['Apple', 60], ['Pear', 80],
        ['West', 320], ['Apple', 100], ['Pear', 240],
        ['Grand Total', null],
      ])
    })

    it('runs along the columns when there are no row fields', () => {
      const grid = run(shape({ columns: [{ column: 'region' }], values: [sum('amount', { showAs: 'running' })], options: { totalColumn: false } }))
      expect(values(grid)).toEqual([[null, 'East', 'West'], ['Total', 80, 320]])
    })

    it('formats percentages and keeps a chosen format', () => {
      const grid = run(shape({ rows: [{ column: 'region' }], values: [sum('amount', { showAs: 'pctGrand' }), sum('amount', { format: '#,##0.00' }), sum('qty')] }))
      expect(grid.cells[1][1].format).toBe('0.00%')
      expect(grid.cells[1][2].format).toBe('#,##0.00')
      expect(grid.cells[1][3].format).toBeUndefined()
    })
  })

  it('caps generated columns and says so', () => {
    db.run(sql`CREATE TABLE wide AS SELECT i AS k, 1 AS x FROM range(${int(MAX_PIVOT_COLUMNS + 100)}) r(i)`)
    const columns = [{ name: 'k', type: 'BIGINT', kind: 'number' as const }, { name: 'x', type: 'INTEGER', kind: 'number' as const }]
    const def = shape({ columns: [{ column: 'k' }], values: [sum('x')] })
    const grid = layoutPivot(def, db.run(pivotSql(def, columns, sql`wide`).query).rows)
    expect(grid.columns).toBe(1 + MAX_PIVOT_COLUMNS)
    expect(grid.messages[0]).toMatch(/only the first 499 are shown/)
    // The grand total column is kept and still totals everything.
    expect(grid.cells[0][grid.columns - 1].v).toBe('Grand Total')
    expect(grid.cells[1][grid.columns - 1].v).toBe(MAX_PIVOT_COLUMNS + 100)
    const two = shape({ columns: [{ column: 'k' }], values: [sum('x'), sum('x')] })
    expect(layoutPivot(two, db.run(pivotSql(two, columns, sql`wide`).query).rows).columns).toBe(1 + MAX_PIVOT_COLUMNS)
  })

  it('points each value cell at its source rows for drill-down', () => {
    const def = shape({ rows: [{ column: 'region' }], columns: [{ column: 'day', group: { kind: 'date', by: 'year' } }], values: [sum('amount')] })
    const grid = run(def)
    const cell = grid.cells[2][1] as GridCell
    expect(cell.ref).toEqual({ rowPath: ['West'], columnPath: [2024], value: 0 })
    const filters = drillFilters(def, cell.ref!)
    const rows = db.run(sql`SELECT sum(amount) FROM ${SALES} AS s WHERE ${whereSql(filters, SALES_COLUMNS, sql`s`)}`).rows
    expect(rows[0][0]).toBe(cell.v)
    // A grand total cell drills to everything.
    expect(drillFilters(def, grid.cells[3][3].ref!)).toEqual([])
  })

  it('matches the definition after a round trip through JSON', () => {
    const def: PivotDef = {
      id: 'p1',
      name: 'Sales',
      source: { kind: 'table', tableId: 't1' },
      ...shape({ rows: [{ column: 'region', subtotal: true }], values: [sum('amount', { showAs: 'pctGrand' })] }),
      anchor: { sheetId: 's', row: 2, column: 1 },
      footprint: { rows: 4, columns: 2 },
      chartArea: null,
      chartIds: [],
    }
    expect(migratePivot(JSON.parse(JSON.stringify(def)))).toEqual(def)
    expect(migratePivot({ id: 'x' })).toBeNull()
    expect(migratePivot({ ...def, source: { kind: 'range', sheetId: 's', range: { startRow: 0, endRow: -1, startColumn: 0, endColumn: 1 } } })).toBeNull()
    const odd = migratePivot({ ...def, values: [{ column: 'a', aggregate: 'nope' }, { column: 'a', aggregate: 'sum', showAs: 'weird' }] })
    expect(odd?.values).toEqual([{ column: 'a', aggregate: 'sum', showAs: 'none' }])
  })
})

/** Guards against a silent change in how result rows are read. */
describe('result shape', () => {
  it('is row keys, column keys, g, values', () => {
    const def = shape({ rows: [{ column: 'region' }], columns: [{ column: 'product' }], values: [sum('amount')] })
    const result = db.run(pivotSql(def, SALES_COLUMNS, SALES).query)
    expect(result.columns.map((c) => c.name)).toEqual(['r0', 'c0', 'g', 'a0'])
    const total = result.rows.find((row: CellScalar[]) => row[2] === 3)
    expect(total).toEqual([null, null, 3, 320])
  })
})
