import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { ident, inline, join, sql } from '../../../src/data/db/sql'
import { PivotModel } from '../../../src/data/model/joins'
import { compileMeasure, type MeasureContext, measureProblem } from '../../../src/data/model/measures'
import type { Measure } from '../../../src/data/model/types'
import { compileExpression, parse } from '../../../src/query/expr'
import { renameTableIn } from '../../../src/data/model/manager'
import { openTestDb, type TestDb } from '../helpers'
import { RELATIONSHIPS, STAR_FIXTURE, TABLES } from './star'

let db: TestDb
beforeAll(async () => {
  db = await openTestDb()
  db.script(STAR_FIXTURE)
})
afterAll(() => db.close())

const model = new PivotModel('sales', TABLES, RELATIONSHIPS)
const measure = (expression: string, more: Partial<Measure> = {}): Measure => ({ id: 'm', tableId: 'sales', name: 'M', expression, ...more })
const context = (others: Measure[] = []): MeasureContext => ({ measures: others, resolve: (home, ref) => model.resolve(home, ref) })
const problem = (expression: string, others: Measure[] = []) => measureProblem(measure(expression), context(others))

/** A measure evaluated over all Sales rows (joined as needed), as one number. */
function total(expression: string, others: Measure[] = []): number | null {
  const compiled = compileMeasure(measure(expression), context(others))
  const { relation } = model.relation(compiled.fields)
  const terms = compiled.terms.map((term, k) => sql`${term.aggregate === 'count' || term.aggregate === 'countDistinct' ? sql`count(${term.aggregate === 'countDistinct' ? sql`DISTINCT ` : sql``}${term.input})` : term.aggregate === 'average' ? sql`avg(${term.input})` : sql`sum(${term.input})`} AS ${ident(`t${k}`)}`)
  const statement = sql`SELECT ${compiled.combine(compiled.terms.map((_, k) => `t${k}`))} FROM (SELECT ${join(terms)} FROM ${relation} AS s) AS q`
  return db.run(statement).rows[0][0] as number | null
}

describe('measure language', () => {
  it('parses Table[Column] only when written together', () => {
    expect(parse('SUM(Products[Price])')).toEqual({ k: 'call', name: 'SUM', args: [{ k: 'col', name: 'Price', table: 'Products' }] })
    expect(() => parse('SUM(Products [Price])')).toThrow()
  })

  it('keeps Table[Column] out of row-level custom columns', () => {
    const result = compileExpression('Products[Price] * 2', TABLES[1].columns)
    expect(result.ok).toBe(false)
  })

  it('computes aggregates, ratios, DIVIDE and COUNTROWS', () => {
    expect(total('SUM([Revenue])')).toBe(153)
    expect(total('SUM(Profit) / SUM(Revenue)')).toBeCloseTo(42 / 153, 10)
    expect(total('DIVIDE(SUM([Profit]), SUM([Revenue]) - 153, -1)')).toBe(-1)
    expect(total('COUNTROWS()')).toBe(6)
    expect(total('DISTINCTCOUNT([CustomerId])')).toBe(3)
    expect(total('AVERAGE(Products[Price])')).toBeCloseTo(1.3, 10)
    expect(total('SUM([Qty] * Products[Price])')).toBeCloseTo(2 + 2 + 2 + 3 + 4, 10)
    expect(total('MAX(SUM([Revenue]), 1000)')).toBe(1000)
  })

  it('resolves other measures and the dotted Table.Column form', () => {
    const margin = measure('SUM(Profit) / SUM(Revenue)', { id: 'margin', name: 'Margin' })
    expect(total('[Margin] * 100', [margin])).toBeCloseTo(4200 / 153, 10)
    expect(total('SUM(Products.Price)')).toBeCloseTo(6.5, 10)
  })

  it('explains mistakes', () => {
    expect(problem('[Revenue]')).toMatch(/\[Revenue\] is not a measure.*SUM\(\[Revenue\]\)/)
    expect(problem('1 + 2')).toMatch(/at least one aggregate/)
    expect(problem('SUM(SUM([Revenue]))')).toMatch(/cannot be used inside another aggregate/)
    expect(problem('SUM([Nope])')).toMatch(/"Sales" has no column "Nope"/)
    expect(problem('SUM(Nowhere[Price])')).toMatch(/no table named "Nowhere"/)
    expect(problem('SUM(')).toMatch(/ends too early/)
    expect(problem('SUM([Revenue]) +')).toMatch(/ends too early/)
    expect(problem('Products[Price]')).toMatch(/is a column; put it inside an aggregate/)
    expect(problem('DIVIDE(SUM([Revenue]))')).toMatch(/DIVIDE\(\) takes 2 or 3 arguments/)
    const a = measure('[B] + SUM(Revenue)', { id: 'a', name: 'A' })
    const b = measure('[A] * 2', { id: 'b', name: 'B' })
    expect(measureProblem(a, context([a, b]))).toMatch(/refers to itself \(A → B → A\)/)
  })

  it('refuses measures of tables the pivot cannot reach', () => {
    const fromProducts = new PivotModel('products', TABLES, RELATIONSHIPS)
    const result = measureProblem(measure('SUM(Revenue)'), { measures: [], resolve: (home, ref) => fromProducts.resolve(home, ref) })
    expect(result).toMatch(/Sales is not related to Products/)
  })
})

describe('measure safety', () => {
  const attempts = [
    'SUM([Revenue]); DROP TABLE sales; --',
    'SUM([Revenue]) -- comment',
    "SUM([Revenue]) + 'x'",
    'read_csv("/etc/passwd")',
    'SUM(read_csv("/etc/passwd"))',
    'SUM([Revenue]) UNION SELECT 1',
    'SUM([Rev"enue])',
    'SUM(sales"."Revenue)',
    'COUNTROWS(sales; DROP TABLE sales)',
    'SUM([Revenue]) /* x */',
  ]
  for (const attempt of attempts) {
    it(`refuses ${attempt}`, () => {
      expect(problem(attempt)).not.toBeNull()
    })
  }

  it('binds text as a parameter and quotes names', () => {
    const compiled = compileMeasure(measure('SUM(IF(Customers[Region] = "x\'); DROP TABLE sales; --", [Revenue], 0))'), context())
    const text = compiled.terms.map((term) => term.input.text).join(' ') + compiled.combine(['t0']).text
    expect(text).not.toContain('DROP')
    expect(compiled.terms[0].input.params).toContain("x'); DROP TABLE sales; --")
    expect(compiled.terms[0].input.text).toContain('"Customers[Region]"')
    // And it runs: the table is still there.
    expect(total('SUM(IF(Customers[Region] = "x\'); DROP TABLE sales; --", [Revenue], 0))')).toBe(0)
    expect(db.run(sql`SELECT count(*) FROM sales`).rows[0][0]).toBe(6)
  })

  it('cannot reach database functions by name', () => {
    expect(problem('SUM(current_setting("access_mode"))')).toMatch(/Unknown function/)
    expect(inline(compileMeasure(measure('ROUND(SUM([Revenue]), 2)'), context()).combine(['t0']))).not.toMatch(/current_setting/)
  })
})

describe('renaming a table in measures', () => {
  it('rewrites only Table[Column] references', () => {
    expect(renameTableIn('SUM(Products[Price]) + SUM([Products]) + SUM(Products)', 'Products', 'Items')).toBe('SUM(Items[Price]) + SUM([Products]) + SUM(Products)')
    expect(renameTableIn('SUM(products[Price])', 'Products', 'Items')).toBe('SUM(Items[Price])')
    expect(renameTableIn('SUM(', 'Products', 'Items')).toBe('SUM(')
  })
})

describe('calculated columns', () => {
  it('materialise as a view (values written as literals, since a view cannot hold parameters)', () => {
    const compiled = compileExpression('if [Revenue] >= 30 then "big\'s" else "small"', TABLES[0].columns)
    if (!compiled.ok) throw new Error(compiled.error)
    expect(compiled.type).toBe('text')
    db.script(inline(sql`CREATE OR REPLACE VIEW v_sales AS SELECT *, ${compiled.sql} AS ${ident('Size')} FROM sales`))
    expect(db.run(sql`SELECT "Size", CAST(count(*) AS INTEGER) FROM v_sales GROUP BY 1 ORDER BY 1`).rows).toEqual([["big's", 3], ['small', 3]])
  })
})
