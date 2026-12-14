import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { ident, sql } from '../../src/data/db/sql'
import type { Column } from '../../src/data/model'
import {
  CalcError, calcSql, calculatedFieldNameProblem, calculatedFieldProblem, calculatedItemProblem, compileCalculatedField, formulaName, parseCalc, refsOf,
} from '../../src/data/pivot/calc'
import { DIV0, layoutPivot, type PivotGrid } from '../../src/data/pivot/layout'
import {
  CALCULATED_ITEM_AGGREGATE_MESSAGE, type CalculatedField, type CalculatedItem, DEFAULT_OPTIONS, migratePivot, type PivotDef, type ValueField,
} from '../../src/data/pivot/model'
import { pivotSql } from '../../src/data/pivot/sql'
import { openTestDb, type TestDb } from './helpers'

let db: TestDb

const FIN = sql`fin`
const FIN_COLUMNS: Column[] = [
  { name: 'Region', type: 'VARCHAR', kind: 'text' },
  { name: 'Product', type: 'VARCHAR', kind: 'text' },
  { name: 'Units', type: 'DOUBLE', kind: 'number' },
  { name: 'Revenue', type: 'DOUBLE', kind: 'number' },
  { name: 'Cost', type: 'DOUBLE', kind: 'number' },
  { name: 'Unit Price', type: 'DOUBLE', kind: 'number' },
]

beforeAll(async () => {
  db = await openTestDb()
  // Region totals: North revenue 150 cost 80 units 2; South 120 / 80 / 3; East 40 / 45 / 1. All: 310 / 205 / 6.
  db.script(`
    CREATE TABLE fin ("Region" VARCHAR, "Product" VARCHAR, "Units" DOUBLE, "Revenue" DOUBLE, "Cost" DOUBLE, "Unit Price" DOUBLE);
    INSERT INTO fin VALUES
      ('North', 'A', 2, 100, 60, 50),
      ('North', 'B', 0, 50, 20, 0),
      ('South', 'A', 3, 120, 70, 40),
      ('South', 'B', 0, 0, 10, 0),
      ('East', 'A', 1, 40, 45, 40);
  `)
})

afterAll(() => db.close())

type Shape = Pick<PivotDef, 'rows' | 'columns' | 'values' | 'filters' | 'options' | 'calculatedFields' | 'calculatedItems'>

function shape(parts: Partial<Shape>): Shape {
  return { rows: [], columns: [], values: [], filters: [], options: { ...DEFAULT_OPTIONS }, ...parts }
}

function run(def: Shape): PivotGrid {
  return layoutPivot(def, db.run(pivotSql(def, FIN_COLUMNS, FIN).query).rows)
}

function values(grid: PivotGrid): Array<Array<string | number | null>> {
  return grid.cells.map((row) => row.map((cell) => (typeof cell.v === 'number' ? Math.round(cell.v * 1e6) / 1e6 : cell.v)))
}

/** Evaluates a constant formula in DuckDB. */
function evaluate(formula: string): number | null {
  const tree = parseCalc(formula, (name) => {
    throw new CalcError(`"${name}" is not a field of this PivotTable.`)
  })
  const value = db.run(sql`SELECT ${calcSql(tree, () => sql`0`)} AS v`).rows[0][0]
  return typeof value === 'number' ? value : null
}

const calc = (column: string, more: Partial<ValueField> = {}): ValueField => ({ column, aggregate: 'sum', calculated: true, ...more })
const sum = (column: string): ValueField => ({ column, aggregate: 'sum' })

const MARGIN: CalculatedField = { name: 'Margin', formula: '=Revenue - Cost' }
const PER_UNIT: CalculatedField = { name: 'Per unit', formula: '=IF(Units>0, Revenue/Units, 0)' }

describe('calculated field parser', () => {
  it('follows Excel precedence', () => {
    expect(evaluate('=2+3*4')).toBe(14)
    expect(evaluate('=(2+3)*4')).toBe(20)
    expect(evaluate('=-2^2')).toBe(4)
    expect(evaluate('=2^3^2')).toBe(64)
    expect(evaluate('=10-4-3')).toBe(3)
    expect(evaluate('=12/3/2')).toBe(2)
    expect(evaluate('=50%*10')).toBe(5)
    expect(evaluate('=1+1=2')).toBe(1)
    expect(evaluate('=3>4')).toBe(0)
    expect(evaluate('=2<>2')).toBe(0)
    expect(evaluate('=1.5e2+.5')).toBe(150.5)
  })

  it('has IF, AND, OR, NOT, ROUND, ABS, MIN and MAX', () => {
    expect(evaluate('=IF(1>2, 10, 20)')).toBe(20)
    expect(evaluate('=IF(0, 10)')).toBe(0)
    expect(evaluate('=AND(1, 2>1)')).toBe(1)
    expect(evaluate('=OR(0, FALSE)')).toBe(0)
    expect(evaluate('=NOT(0)')).toBe(1)
    expect(evaluate('=ROUND(2.345, 2)')).toBe(2.35)
    expect(evaluate('=ROUND(-2.5, 0)')).toBe(-3)
    expect(evaluate('=ROUND(1234, -2)')).toBe(1200)
    expect(evaluate('=ABS(-7)')).toBe(7)
    expect(evaluate('=MIN(4, 2)')).toBe(2)
    expect(evaluate('=max(4, 2, 9)')).toBe(9)
    expect(evaluate('=TRUE+TRUE')).toBe(2)
  })

  it('turns a division by zero into an error that flows through', () => {
    expect(Number.isNaN(evaluate('=1/0') as number)).toBe(true)
    expect(Number.isNaN(evaluate('=1/0+5') as number)).toBe(true)
    expect(Number.isNaN(evaluate('=MAX(1/0, 5)') as number)).toBe(true)
    expect(Number.isNaN(evaluate('=IF(1/0, 1, 2)') as number)).toBe(true)
    expect(Number.isNaN(evaluate('=0^0') as number)).toBe(true)
    // IF picks a branch without evaluating the other, as in Excel.
    expect(evaluate('=IF(0>0, 1/0, 3)')).toBe(3)
  })

  it('refuses everything outside the language', () => {
    const reject = (formula: string, message: RegExp) => expect(() => parseCalc(formula, (n) => n)).toThrow(message)
    reject('="text"', /Text is not allowed/)
    reject('=A1&B1', /Joining text/)
    reject('=Sheet1!A1', /not allowed here/)
    reject('=SUM(Revenue)', /SUM is not a function you can use/)
    reject('=SLEEP(1)', /not a function/)
    reject('=Revenue; DROP TABLE fin', /";" is not allowed/)
    reject('=Revenue)', /Unexpected "\)"/)
    reject('=(Revenue', /Expected "\)"/)
    reject('=Revenue +', /ends too early/)
    reject('=', /Type a formula/)
    reject("='unclosed", /closing quote/)
    reject('=IF(1)', /IF takes 2 to 3 arguments/)
    reject('=ROUND(Revenue, Units)', /whole number of digits/)
    reject('=' + '('.repeat(200) + '1' + ')'.repeat(200), /nested too deeply/)
    reject('=' + '1+'.repeat(1500) + '1', /longer than/)
  })

  it('reads quoted names and lists references', () => {
    const tree = parseCalc("='Unit Price' * Units + 'it''s'", (name) => name)
    expect(refsOf(tree)).toEqual(['Unit Price', 'Units', "it's"])
    expect(formulaName('Unit Price')).toBe("'Unit Price'")
    expect(formulaName('Revenue')).toBe('Revenue')
    expect(formulaName('A1')).toBe("'A1'")
  })
})

describe('calculated field names and checks', () => {
  it('refuses names that clash and unknown fields', () => {
    expect(calculatedFieldNameProblem('revenue', FIN_COLUMNS, [])).toMatch(/already exists/)
    expect(calculatedFieldNameProblem('Margin', FIN_COLUMNS, [MARGIN])).toMatch(/already exists/)
    expect(calculatedFieldNameProblem('IF', FIN_COLUMNS, [])).toMatch(/reserved/)
    expect(calculatedFieldNameProblem(' ', FIN_COLUMNS, [])).toMatch(/name/)
    expect(calculatedFieldProblem({ name: 'Bad', formula: '=Revenue - Profit' }, FIN_COLUMNS, [])).toMatch(/"Profit" is not a field/)
    expect(calculatedFieldProblem({ name: 'Loop', formula: '=Loop + 1' }, FIN_COLUMNS, [])).toMatch(/refers to itself/)
    expect(calculatedFieldProblem(MARGIN, FIN_COLUMNS, [])).toBeNull()
  })

  it('never puts typed text into the statement', () => {
    const hostile: CalculatedField = { name: 'H', formula: "='x\"; DROP TABLE fin; --' + 1" }
    expect(calculatedFieldProblem(hostile, FIN_COLUMNS, [])).toMatch(/is not a field/)
    // A hostile but real column name is quoted as an identifier.
    const name = 'a"b; DROP TABLE fin; --'
    db.run(sql`CREATE TABLE hostile AS SELECT "Region", "Revenue" AS ${ident(name)} FROM fin`)
    const columns: Column[] = [FIN_COLUMNS[0], { name, type: 'DOUBLE', kind: 'number' }]
    const def = shape({ rows: [{ column: 'Region' }], values: [calc('Twice')], calculatedFields: [{ name: 'Twice', formula: `='${name.replace(/'/g, "''")}' * 2` }] })
    const { query } = pivotSql(def, columns, sql`hostile`)
    expect(query.text).toContain('s."a""b; DROP TABLE fin; --"')
    const grid = layoutPivot(def, db.run(query).rows)
    expect(values(grid).at(-1)).toEqual(['Grand Total', 620])
    expect(db.run(sql`SELECT count(*) FROM fin`).rows[0][0]).toBe(5)
  })

  it('compiles to one SUM per field used, through other calculated fields', () => {
    const fields: CalculatedField[] = [MARGIN, { name: 'Margin %', formula: '=Margin / Revenue' }]
    const compiled = compileCalculatedField('margin %', fields, FIN_COLUMNS)
    expect(compiled.fields).toEqual(['Revenue', 'Cost'])
    expect(compiled.terms.map((term) => term.aggregate)).toEqual(['sum', 'sum'])
    expect(() => compileCalculatedField('Gone', fields, FIN_COLUMNS)).toThrow(/deleted/)
  })
})

describe('calculated fields in a pivot', () => {
  it('computes on the sums of each cell, totals included', () => {
    const grid = run(shape({ rows: [{ column: 'Region' }], values: [sum('Revenue'), calc('Margin'), calc('Per unit')], calculatedFields: [MARGIN, PER_UNIT] }))
    expect(values(grid)).toEqual([
      ['Region', 'Sum of Revenue', 'Sum of Margin', 'Sum of Per unit'],
      ['East', 40, -5, 40],
      ['North', 150, 70, 75],
      ['South', 120, 40, 40],
      // 310 / 6, not the sum of the rows' per-unit values.
      ['Grand Total', 310, 105, 51.666667],
    ])
  })

  it('shows #DIV/0! where the formula divides by zero', () => {
    const grid = run(shape({ rows: [{ column: 'Product' }], values: [calc('Per unit raw')], calculatedFields: [{ name: 'Per unit raw', formula: '=Revenue/Units' }] }))
    expect(values(grid)).toEqual([
      ['Product', 'Sum of Per unit raw'],
      ['A', 260 / 6],
      ['B', DIV0],
      ['Grand Total', 310 / 6],
    ].map((row) => row.map((v) => (typeof v === 'number' ? Math.round(v * 1e6) / 1e6 : v))))
  })

  it('works with column fields, Top N and sorting by the calculated value', () => {
    const grid = run(shape({
      rows: [{ column: 'Region', sortBy: { value: 0 }, descending: true, top: { count: 2, value: 0 } }],
      columns: [{ column: 'Product' }],
      values: [calc('Margin')],
      calculatedFields: [MARGIN],
    }))
    // Top 2 by margin keeps North (70) and South (40), largest first.
    expect(values(grid).map((row) => row[0])).toEqual(['Region', 'North', 'South', 'Grand Total'])
    expect(values(grid)[1].slice(1)).toEqual([40, 30, 70])
    expect(values(grid).at(-1)!.slice(1)).toEqual([90, 20, 110])
  })

  it('reports an unknown field when the pivot is drawn', () => {
    expect(() => pivotSql(shape({ values: [calc('Margin')], calculatedFields: [{ name: 'Margin', formula: '=Revenue - Profit' }] }), FIN_COLUMNS, FIN)).toThrow(/Calculated field "Margin": "Profit" is not a field/)
  })
})

describe('calculated items', () => {
  const NS: CalculatedItem = { field: 'Region', name: 'N+S', formula: '=North + South' }

  it('adds a row computed from other items; totals include it, as in Excel', () => {
    const grid = run(shape({ rows: [{ column: 'Region' }], values: [sum('Revenue')], calculatedItems: [NS] }))
    expect(values(grid)).toEqual([
      ['Region', 'Sum of Revenue'],
      ['East', 40],
      ['North', 150],
      ['South', 120],
      ['N+S', 270],
      ['Grand Total', 580],
    ])
  })

  it('is computed per combination of the other fields, and on sums for calculated fields', () => {
    const grid = run(shape({
      rows: [{ column: 'Region' }],
      columns: [{ column: 'Product' }],
      values: [calc('Margin')],
      calculatedFields: [MARGIN],
      calculatedItems: [NS],
    }))
    const table = values(grid)
    expect(table[0]).toEqual(['Region', 'A', 'B', 'Grand Total'])
    expect(table.slice(1)).toEqual([
      ['East', -5, null, -5],
      ['North', 40, 30, 70],
      ['South', 50, -10, 40],
      ['N+S', 90, 20, 110],
      ['Grand Total', 175, 40, 215],
    ])
  })

  it('works as a column item, with subtotals, earlier items and division by zero', () => {
    const items: CalculatedItem[] = [
      { field: 'Product', name: 'A-B', formula: '=A - B' },
      { field: 'Product', name: 'Twice', formula: "='A-B' * 2" },
      { field: 'Product', name: 'Ratio', formula: '=A / B' },
    ]
    const grid = run(shape({ rows: [{ column: 'Region' }], columns: [{ column: 'Product' }], values: [sum('Units')], calculatedItems: items }))
    const table = values(grid)
    expect(table[0]).toEqual(['Region', 'A', 'B', 'A-B', 'Twice', 'Ratio', 'Grand Total'])
    const north = table.find((row) => row[0] === 'North')!
    expect(north).toEqual(['North', 2, 0, 2, 4, DIV0, DIV0])
    const east = table.find((row) => row[0] === 'East')!
    // East has no B row: a missing item counts as 0.
    expect(east.slice(0, 5)).toEqual(['East', 1, null, 1, 2])
  })

  it('refuses averages, grouped fields and measures with Excel\'s message', () => {
    expect(() => pivotSql(shape({ rows: [{ column: 'Region' }], values: [{ column: 'Revenue', aggregate: 'average' }], calculatedItems: [NS] }), FIN_COLUMNS, FIN)).toThrow(CALCULATED_ITEM_AGGREGATE_MESSAGE)
    expect(() => pivotSql(shape({ rows: [{ column: 'Region' }], values: [{ column: 'Revenue', aggregate: 'countDistinct' }], calculatedItems: [NS] }), FIN_COLUMNS, FIN)).toThrow(/Calculated Items do not work/)
    expect(() => pivotSql(shape({ rows: [{ column: 'Units', group: { kind: 'bin', size: 2 } }], values: [sum('Revenue')], calculatedItems: [{ field: 'Units', name: 'X', formula: '=1' }] }), FIN_COLUMNS, FIN)).toThrow(/grouped field/)
    // A calculated item of a field that is not on Rows or Columns changes nothing.
    expect(values(run(shape({ rows: [{ column: 'Product' }], values: [{ column: 'Revenue', aggregate: 'average' }], calculatedItems: [NS] }))).at(-1)).toEqual(['Grand Total', 62])
  })

  it('binds item names, never splices them', () => {
    const hostile: CalculatedItem = { field: 'Region', name: "x'); DROP TABLE fin; --", formula: "='North''; DROP TABLE fin; --'" }
    const { query } = pivotSql(shape({ rows: [{ column: 'Region' }], values: [sum('Revenue')], calculatedItems: [hostile] }), FIN_COLUMNS, FIN)
    expect(query.text).not.toContain('DROP')
    db.run(query)
    expect(db.run(sql`SELECT count(*) FROM fin`).rows[0][0]).toBe(5)
  })

  it('checks names and references against the field\'s items', () => {
    expect(calculatedItemProblem(NS, [], ['North', 'South', 'East'])).toBeNull()
    expect(calculatedItemProblem({ ...NS, name: 'north' }, [], ['North', 'South'])).toMatch(/already exists/)
    expect(calculatedItemProblem({ ...NS, formula: '=North + West' }, [], ['North', 'South'])).toMatch(/"West" is not an item/)
    expect(calculatedItemProblem({ ...NS, formula: "='N+S' + 1" }, [], ['North'])).toMatch(/itself/)
    expect(calculatedItemProblem({ ...NS, formula: '=SUM(North)' }, [])).toMatch(/not a function/)
  })
})

describe('saved definitions', () => {
  it('keep calculated fields and items and drop malformed ones', () => {
    const def = migratePivot({
      id: 'p', name: 'P', source: { kind: 'range', sheetId: 's', range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 2 }, table: 'tbl' },
      anchor: { sheetId: 's', row: 0, column: 5 }, footprint: null, rows: [], columns: [],
      values: [{ column: 'Margin', aggregate: 'sum', calculated: true }, { column: 'Revenue', aggregate: 'sum', calculated: 'yes' }],
      calculatedFields: [MARGIN, { name: '', formula: '=1' }, null],
      calculatedItems: [{ field: 'Region', name: 'N+S', formula: '=North+South' }, { field: 'Region', name: 'X' }],
    })!
    expect(def.calculatedFields).toEqual([MARGIN])
    expect(def.calculatedItems).toEqual([{ field: 'Region', name: 'N+S', formula: '=North+South' }])
    expect(def.values.map((value) => value.calculated)).toEqual([true, undefined])
    expect(def.source).toMatchObject({ table: 'tbl' })
  })
})
