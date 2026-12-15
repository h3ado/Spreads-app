import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import type { Filter } from '../../src/data/model'
import { DaxCompiler } from '../../src/data/model/dax/compile'
import { daxPivotSql, groupingOf, mergeMeasureRows } from '../../src/data/model/dax/pivot'
import { compileMeasure } from '../../src/data/model/measures'
import type { Measure } from '../../src/data/model/types'
import { layoutPivot } from '../../src/data/pivot/layout'
import { type AxisField, DEFAULT_OPTIONS, type PivotDef, type ValueField } from '../../src/data/pivot/model'
import { openTestDb, type TestDb } from './helpers'
import { DAX_TABLES, daxModel, loadDaxFixture, measure, SALES_ROWS, sum } from './dax-fixture'

let db: TestDb
beforeAll(async () => {
  db = await openTestDb()
  loadDaxFixture(db)
})
afterAll(() => db.close())

const TOTAL = measure('Total Sales', 'SUM(Sales[Amount])')
const LY = measure('Sales LY', "CALCULATE([Total Sales], SAMEPERIODLASTYEAR('Date'[Date]))")
const YTD = measure('Sales YTD', "TOTALYTD([Total Sales], 'Date'[Date])")
const GROWTH = measure('Growth %', 'DIVIDE([Total Sales] - [Sales LY], [Sales LY])')
const WEST = measure('Sales West', 'CALCULATE([Total Sales], Region[Name] = "West")')
const LEGACY: Measure = { id: 'legacy', tableId: 'sales', name: 'Legacy units', expression: 'SUM([Units])' }
const MEASURES = [TOTAL, LY, YTD, GROWTH, WEST, LEGACY]

type Shape = Pick<PivotDef, 'rows' | 'columns' | 'values' | 'filters' | 'options'>
const shape = (parts: Partial<Shape>): Shape => ({ rows: [], columns: [], values: [], filters: [], ...parts, options: { ...DEFAULT_OPTIONS, ...parts.options } })
const value = (m: Measure): ValueField => ({ column: m.name, aggregate: 'sum', measure: m.id })
const row = (column: string, more: Partial<AxisField> = {}): AxisField => ({ column, ...more })

/** Runs a pivot over Sales the way `PivotManager.compute` does for DAX measures. */
function run(def: Shape, extra: Filter[] = []) {
  const compiler = new DaxCompiler(daxModel(MEASURES))
  const model = compiler.pivotModel('sales')
  const used = new Set<string>([...def.rows, ...def.columns, ...def.filters, ...extra].map((f) => f.column))
  for (const v of def.values) if (!v.measure) used.add(v.column)
  const { relation, columns } = model.relation(used)
  const { query, measures } = daxPivotSql({
    def,
    columns,
    relation,
    extraFilters: extra,
    compiler,
    legacy: (v) => compileMeasure(MEASURES.find((m) => m.id === v.measure)!, { measures: MEASURES, resolve: (home, ref) => model.resolve(home, ref) }),
    daxMeasure: (v) => MEASURES.find((m) => m.id === v.measure && m.language === 'dax') ?? null,
    locate: (field) => {
      const at = model.locate(field)
      return at ? { tableId: at.table.id, column: at.column.name } : null
    },
  })
  const rows = mergeMeasureRows(db.run(query).rows, def.rows.length + def.columns.length, measures.map((m) => ({ index: m.index, rows: db.run(m.query).rows })))
  const grid = layoutPivot(def, rows)
  return grid.cells.map((line) => line.map((cell) => (typeof cell.v === 'number' ? Math.round(cell.v * 1e6) / 1e6 : cell.v)))
}

const byLabel = (cells: unknown[][]) => Object.fromEntries(cells.filter((line) => typeof line[0] === 'string').map((line) => [line[0], line.slice(1)]))
const yearOf = (year: number) => sum(SALES_ROWS.filter((r) => r.year === year))
const round = (n: number) => Math.round(n * 1e6) / 1e6

describe('pivots with DAX measures', () => {
  it('grouping masks match GROUPING()', () => {
    expect(groupingOf(1, 1, 1, 1)).toBe(0)
    expect(groupingOf(1, 0, 1, 1)).toBe(1)
    expect(groupingOf(0, 1, 1, 1)).toBe(2)
    expect(groupingOf(0, 0, 1, 1)).toBe(3)
    expect(groupingOf(0, 0, 0, 0)).toBe(0)
  })

  it('by Year: total, last year, YTD and growth', () => {
    const cells = run(shape({ rows: [row('Date[Year]')], values: [value(TOTAL), value(LY), value(YTD), value(GROWTH)] }))
    const rows = byLabel(cells)
    expect(rows['2023']).toEqual([yearOf(2023), null, yearOf(2023), null])
    expect(rows['2024']).toEqual([yearOf(2024), yearOf(2023), yearOf(2024), round((yearOf(2024) - yearOf(2023)) / yearOf(2023))])
    // Grand total: every date visible, so last year is the years shifted (only 2023 → 2024 overlaps the data).
    expect(rows['Grand Total'][0]).toBe(sum(SALES_ROWS))
    expect(rows['Grand Total'][1]).toBe(yearOf(2023))
    expect(rows['Grand Total'][2]).toBe(yearOf(2024))
  })

  it('Region × Year, with an ordinary value and an older measure alongside', () => {
    const cells = run(shape({ rows: [row('Region[Name]')], columns: [row('Date[Year]')], values: [value(TOTAL)] }))
    const rows = byLabel(cells)
    const cell = (regionId: number, year: number) => sum(SALES_ROWS.filter((r) => r.regionId === regionId && r.year === year))
    expect(rows.East).toEqual([cell(1, 2023), cell(1, 2024), cell(1, 2023) + cell(1, 2024)])
    expect(rows.West).toEqual([cell(2, 2023), cell(2, 2024), cell(2, 2023) + cell(2, 2024)])
    expect(rows['Grand Total']).toEqual([yearOf(2023), yearOf(2024), sum(SALES_ROWS)])

    const mixed = byLabel(run(shape({ rows: [row('Region[Name]')], values: [{ column: 'Amount', aggregate: 'sum' }, value(WEST), value(LEGACY)] })))
    const east = SALES_ROWS.filter((r) => r.regionId === 1)
    const west = SALES_ROWS.filter((r) => r.regionId === 2)
    expect(mixed.East).toEqual([sum(east), sum(west), sum(east, (r) => r.units)])
    expect(mixed['Grand Total']).toEqual([sum(SALES_ROWS), sum(west), sum(SALES_ROWS, (r) => r.units)])
  })

  it('a slicer and a pivot filter narrow the measures', () => {
    const slicer: Filter = { column: 'Region[Name]', op: 'in', values: ['West'] }
    const rows = byLabel(run(shape({ rows: [row('Date[Year]')], values: [value(TOTAL), value(LY)] }), [slicer]))
    const west = (year: number) => sum(SALES_ROWS.filter((r) => r.regionId === 2 && r.year === year))
    expect(rows['2024']).toEqual([west(2024), west(2023)])
    const filtered = byLabel(run(shape({ rows: [row('Date[Year]')], values: [value(TOTAL)], filters: [{ column: 'Date[Month]', op: 'in', values: [1, 2] }] })))
    expect(filtered['2024']).toEqual([sum(SALES_ROWS.filter((r) => r.year === 2024 && r.month <= 2))])
  })

  it('a date grouped by year on rows works with time intelligence', () => {
    const rows = byLabel(run(shape({ rows: [row('Date[Date]', { group: { kind: 'date', by: 'year' } })], values: [value(TOTAL), value(LY)] })))
    expect(rows['2024']).toEqual([yearOf(2024), yearOf(2023)])
  })

  it('no fields: one cell with the measure over everything', () => {
    const cells = run(shape({ values: [value(TOTAL)] }))
    expect(cells.flat()).toContain(sum(SALES_ROWS))
  })

  it('refuses Top N by a DAX measure and calculated items', () => {
    expect(() => run(shape({ rows: [row('Region[Name]', { top: { count: 1, value: 0 } })], values: [value(TOTAL)] }))).toThrow(/Top 1 by a DAX measure/)
  })

  it('tables in the fixture', () => {
    expect(DAX_TABLES.map((t) => t.name)).toEqual(['Sales', 'Region', 'Product', 'Date'])
  })
})
