import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { inline, sql } from '../../src/data/db/sql'
import { DaxCompiler, daxProblem, measureDependencies, valuesPred } from '../../src/data/model/dax/compile'
import { DaxError } from '../../src/data/model/dax/parser'
import { openTestDb, type TestDb } from './helpers'
import { daxModel, evaluate, loadDaxFixture, measure, PRODUCTS, SALES_ROWS, sum } from './dax-fixture'

let db: TestDb
beforeAll(async () => {
  db = await openTestDb()
  loadDaxFixture(db)
})
afterAll(() => db.close())

const TOTAL = measure('Total Sales', 'SUM(Sales[Amount])')
const UNITS = measure('Total Units', 'SUM(Sales[Units])')
const BASE = [TOTAL, UNITS]
const regionName = (id: number) => ['', 'East', 'West', 'North'][id]
const priceOf = (id: number) => PRODUCTS.find((p) => p.id === id)!.price

const run = (name: string, extra: ReturnType<typeof measure>[] = [], preds: Parameters<typeof evaluate>[3] = []) => evaluate(db, [...BASE, ...extra], name, preds)

describe('aggregates over the whole model', () => {
  it('SUM, AVERAGE, MIN, MAX, COUNT, COUNTROWS, DISTINCTCOUNT', () => {
    expect(run('Total Sales')).toBe(sum(SALES_ROWS))
    expect(run('A', [measure('A', 'AVERAGE(Sales[Amount])')])).toBeCloseTo(sum(SALES_ROWS) / SALES_ROWS.length, 9)
    expect(run('Mn', [measure('Mn', 'MIN(Sales[Amount])')])).toBe(7)
    expect(run('Mx', [measure('Mx', 'MAX(Sales[Amount])')])).toBe(1162)
    expect(run('C', [measure('C', 'COUNT(Sales[Amount])')])).toBe(SALES_ROWS.length)
    expect(run('R', [measure('R', 'COUNTROWS(Sales)')])).toBe(SALES_ROWS.length)
    expect(run('D', [measure('D', 'DISTINCTCOUNT(Sales[ProductId])')])).toBe(3)
    // A lookup table is counted on its own, not through the fact rows.
    expect(run('Regions', [measure('Regions', 'COUNTROWS(Region)', 'region')])).toBe(3)
    expect(run('Dates', [measure('Dates', "COUNTROWS('Date')", 'date')])).toBe(731)
  })

  it('measure references and DIVIDE', () => {
    const avg = measure('Avg Price', 'DIVIDE([Total Sales], SUM(Sales[Units]))')
    expect(run('Avg Price', [avg])).toBeCloseTo(sum(SALES_ROWS) / sum(SALES_ROWS, (r) => r.units), 9)
    expect(run('Z', [measure('Z', 'DIVIDE([Total Sales], 0)')])).toBeNull()
    expect(run('Z2', [measure('Z2', 'DIVIDE([Total Sales], 0, -1)')])).toBe(-1)
    expect(run('Z3', [measure('Z3', 'DIVIDE([Total Sales], BLANK())')])).toBeNull()
    expect(run('Z4', [measure('Z4', '[Total Sales] / 0')])).toBeNull()
  })

  it('arithmetic, IF, SWITCH, blanks', () => {
    expect(run('P', [measure('P', '1 + 2 * 3 ^ 2 - -4')])).toBe(23)
    expect(run('Neg', [measure('Neg', '-2 ^ 2')])).toBe(-4)
    expect(run('B1', [measure('B1', 'BLANK() + 5')])).toBe(5)
    expect(run('B2', [measure('B2', 'BLANK() * 5')])).toBeNull()
    expect(run('B3', [measure('B3', 'IF(BLANK() = 0, 1, 2)')])).toBe(1)
    expect(run('B4', [measure('B4', 'IF(ISBLANK(BLANK()), 1, 2)')])).toBe(1)
    expect(run('B5', [measure('B5', 'IF([Total Sales] > 1, 10)')])).toBe(10)
    expect(run('B6', [measure('B6', 'IF([Total Sales] < 1, 10)')])).toBeNull()
    expect(run('S', [measure('S', 'SWITCH(TRUE(), [Total Sales] < 0, 1, [Total Sales] > 100, 2, 3)')])).toBe(2)
    expect(run('S2', [measure('S2', 'SWITCH(2, 1, 10, 2, 20, 30)')])).toBe(20)
    expect(run('S3', [measure('S3', 'SWITCH("b", "A", 10, "B", 20)')])).toBe(20)
    expect(run('L', [measure('L', 'IF(1 = 1 && NOT (2 < 1) || FALSE(), 1, 0)')])).toBe(1)
    expect(run('L2', [measure('L2', 'IF(AND(TRUE, OR(FALSE, TRUE)), 1, 0)')])).toBe(1)
  })
})

describe('CALCULATE and filter context', () => {
  const west = sum(SALES_ROWS.filter((r) => r.regionId === 2))
  const east = sum(SALES_ROWS.filter((r) => r.regionId === 1))

  it('a boolean column filter, across a relationship and case-insensitively', () => {
    expect(run('W', [measure('W', 'CALCULATE([Total Sales], Region[Name] = "West")')])).toBe(west)
    expect(run('W2', [measure('W2', 'CALCULATE([Total Sales], Region[Name] = "west")')])).toBe(west)
    expect(run('W3', [measure('W3', 'CALCULATE([Total Sales], Region[Name] = "West" || Region[Name] = "East")')])).toBe(west + east)
    expect(run('N', [measure('N', 'CALCULATE([Total Sales], Region[Name] = "North")')])).toBeNull()
  })

  it('replaces the context filter on the same column, keeps others', () => {
    const w = measure('W', 'CALCULATE([Total Sales], Region[Name] = "West")')
    expect(run('W', [w], [valuesPred('region', 'Name', ['East'])])).toBe(west)
    const fruit = PRODUCTS.filter((p) => p.category === 'Fruit').map((p) => p.id)
    expect(run('W', [w], [valuesPred('product', 'Category', ['Fruit'])])).toBe(sum(SALES_ROWS.filter((r) => r.regionId === 2 && fruit.includes(r.productId))))
    const keep = measure('K', 'CALCULATE([Total Sales], KEEPFILTERS(Region[Name] = "West"))')
    expect(run('K', [keep], [valuesPred('region', 'Name', ['East'])])).toBeNull()
  })

  it('ALL and REMOVEFILTERS', () => {
    const all = measure('All', 'CALCULATE([Total Sales], ALL(Region))')
    expect(run('All', [all], [valuesPred('region', 'Name', ['East'])])).toBe(sum(SALES_ROWS))
    const col = measure('AllCol', 'CALCULATE([Total Sales], REMOVEFILTERS(Region[Name]))')
    expect(run('AllCol', [col], [valuesPred('region', 'Name', ['East'])])).toBe(sum(SALES_ROWS))
    // ALL(Sales) removes filters on Sales and the tables it reaches (its expanded table).
    const fact = measure('AllSales', 'CALCULATE([Total Sales], ALL(Sales))')
    expect(run('AllSales', [fact], [valuesPred('region', 'Name', ['East'])])).toBe(sum(SALES_ROWS))
    const share = measure('Share', 'DIVIDE([Total Sales], CALCULATE([Total Sales], ALL(Region)))')
    expect(run('Share', [share], [valuesPred('region', 'Name', ['East'])])).toBeCloseTo(east / sum(SALES_ROWS), 9)
    const except = measure('Except', 'CALCULATE([Total Sales], ALLEXCEPT(Sales, Region[Name]))')
    expect(run('Except', [except], [valuesPred('region', 'Name', ['East']), valuesPred('product', 'Category', ['Veg'])])).toBe(east)
  })

  it('FILTER inside CALCULATE and in iterators', () => {
    const big = measure('Big', 'CALCULATE([Total Sales], FILTER(Sales, Sales[Amount] > 1000))')
    expect(run('Big', [big])).toBe(sum(SALES_ROWS.filter((r) => r.amount > 1000)))
    const count = measure('BigCount', 'COUNTROWS(FILTER(Sales, Sales[Amount] > 1000 && RELATED(Region[Name]) = "West"))')
    expect(run('BigCount', [count])).toBe(SALES_ROWS.filter((r) => r.amount > 1000 && r.regionId === 2).length)
    const allFilter = measure('AF', 'CALCULATE([Total Sales], FILTER(ALL(Region), Region[Name] <> "East"))')
    expect(run('AF', [allFilter], [valuesPred('region', 'Name', ['East'])])).toBe(west)
  })

  it('SUMX with RELATED across a many-to-one relationship', () => {
    const value = measure('Value', 'SUMX(Sales, Sales[Units] * RELATED(Product[Price]))')
    expect(run('Value', [value])).toBeCloseTo(sum(SALES_ROWS, (r) => r.units * priceOf(r.productId)), 9)
    const avgx = measure('AvgX', 'AVERAGEX(Sales, Sales[Units] * 2)')
    expect(run('AvgX', [avgx])).toBeCloseTo(2 * sum(SALES_ROWS, (r) => r.units) / SALES_ROWS.length, 9)
    // In a context: West only.
    expect(run('Value', [value], [valuesPred('region', 'Name', ['West'])])).toBeCloseTo(sum(SALES_ROWS.filter((r) => r.regionId === 2), (r) => r.units * priceOf(r.productId)), 9)
  })

  it('context transition: a measure inside SUMX over VALUES', () => {
    // Largest region total: MAXX over the regions of the Total Sales of each.
    const best = measure('Best', 'MAXX(VALUES(Region[Name]), [Total Sales])')
    expect(run('Best', [best])).toBe(Math.max(west, east))
    const perRegion = measure('PerRegion', 'SUMX(Region, [Total Sales])', 'region')
    expect(run('PerRegion', [perRegion])).toBe(west + east)
    const count = measure('Regions with sales', 'COUNTROWS(FILTER(Region, [Total Sales] > 0))', 'region')
    expect(run('Regions with sales', [count])).toBe(2)
  })

  it('a filter on a fact table does not narrow a lookup table (single direction)', () => {
    const regions = measure('Regions', 'COUNTROWS(Region)', 'region')
    expect(run('Regions', [regions], [valuesPred('sales', 'ProductId', [10])])).toBe(3)
  })
})

describe('time intelligence over the date table', () => {
  const ytd = measure('Sales YTD', "TOTALYTD([Total Sales], 'Date'[Date])")
  const ly = measure('Sales LY', "CALCULATE([Total Sales], SAMEPERIODLASTYEAR('Date'[Date]))")
  const growth = measure('Growth %', 'DIVIDE([Total Sales] - [Sales LY], [Sales LY])')
  const prevMonth = measure('Prev Month', "CALCULATE([Total Sales], DATEADD('Date'[Date], -1, MONTH))")
  const pm = measure('PM', "CALCULATE([Total Sales], PREVIOUSMONTH('Date'[Date]))")
  const py = measure('PY', "CALCULATE([Total Sales], PREVIOUSYEAR('Date'[Date]))")
  const qtd = measure('QTD', "TOTALQTD([Total Sales], 'Date'[Date])")
  const all = [ytd, ly, growth, prevMonth, pm, py, qtd]
  const at = (year: number, month?: number) => [valuesPred('date', 'Year', [year]), ...(month ? [valuesPred('date', 'Month', [month])] : [])]
  const rows = (f: (r: (typeof SALES_ROWS)[number]) => boolean) => sum(SALES_ROWS.filter(f))

  it('year to date', () => {
    expect(run('Sales YTD', all, at(2024, 3))).toBe(rows((r) => r.year === 2024 && r.month <= 3))
    expect(run('Sales YTD', all, at(2023))).toBe(rows((r) => r.year === 2023))
    expect(run('QTD', all, at(2024, 5))).toBe(rows((r) => r.year === 2024 && (r.month === 4 || r.month === 5)))
  })

  it('same period last year and growth', () => {
    expect(run('Sales LY', all, at(2024))).toBe(rows((r) => r.year === 2023))
    expect(run('Sales LY', all, at(2024, 2))).toBe(rows((r) => r.year === 2023 && r.month === 2))
    expect(run('Sales LY', all, at(2023))).toBeNull()
    const now = rows((r) => r.year === 2024)
    const before = rows((r) => r.year === 2023)
    expect(run('Growth %', all, at(2024))).toBeCloseTo((now - before) / before, 9)
    expect(run('Growth %', all, at(2023))).toBeNull()
  })

  it('DATEADD by a month, PREVIOUSMONTH, PREVIOUSYEAR', () => {
    expect(run('Prev Month', all, at(2024, 3))).toBe(rows((r) => r.year === 2024 && r.month === 2))
    // Whole January 2024 shifted back is the whole of December 2023.
    expect(run('Prev Month', all, at(2024, 1))).toBe(rows((r) => r.year === 2023 && r.month === 12))
    expect(run('PM', all, at(2024, 3))).toBe(rows((r) => r.year === 2024 && r.month === 2))
    expect(run('PY', all, at(2024, 6))).toBe(rows((r) => r.year === 2023))
  })

  it('time intelligence keeps the other filters', () => {
    const west = [...at(2024), valuesPred('region', 'Name', ['West'])]
    expect(run('Sales LY', all, west)).toBe(rows((r) => r.year === 2023 && r.regionId === 2))
  })

  it('needs a marked date table', () => {
    const model = daxModel([...BASE, ytd], {})
    expect(() => new DaxCompiler(model).measureSql(ytd)).toThrow(/mark "Date" as a date table/)
  })
})

describe('errors', () => {
  const problem = (expression: string, others = BASE) => daxProblem(daxModel([...others, measure('X', expression)]), { ...measure('X', expression), id: others.length ? 'x' : 'x' })

  it('unknown names, with positions', () => {
    const p = problem('SUM(Sales[Amont])')
    expect(p?.message).toMatch(/"Sales" has no column "Amont"/)
    expect(p?.at).toBe(4)
    expect(p?.end).toBe(16)
    expect(problem('SUM(Sale[Amount])')?.message).toMatch(/no table named "Sale"/)
    expect(problem('[Nope] + 1')?.message).toMatch(/no measure named \[Nope\]/)
    expect(problem('FOO(1)')?.message).toMatch(/FOO is not a function/)
    expect(problem('Sales[Amount] + 1')?.message).toMatch(/single value for Sales\[Amount\] cannot be determined/)
    expect(problem('CALCULATE([Total Sales], Region[Name] = "x" && Product[Category] = "y")')?.message).toMatch(/one table only/)
    expect(problem('FILTER(Sales, TRUE)')?.message).toMatch(/gives a table/)
    expect(problem('"text"')?.message).toMatch(/must return a number/)
  })

  it('circular references', () => {
    const a = { ...measure('A', '[B] + 1'), id: 'a' }
    const b = { ...measure('B', '[A] * 2'), id: 'b' }
    const result = daxProblem(daxModel([a, b]), a)
    expect(result?.message).toMatch(/Circular reference: A → B → A/)
    expect(result?.at).toBe(0)
    const self = { ...measure('S', 'CALCULATE([S], ALL(Sales))'), id: 's' }
    expect(daxProblem(daxModel([self]), self)?.message).toMatch(/Circular reference: S → S/)
    expect(measureDependencies([a, b]).get('a')).toEqual(new Set(['b', 'a']))
  })

  it('a nested measure error names the measure', () => {
    const broken = measure('Broken', 'SUM(Sales[Nope])')
    expect(problem('[Broken] * 2', [...BASE, broken])?.message).toMatch(/In \[Broken\]: "Sales" has no column "Nope"/)
  })
})

describe('injection', () => {
  it('strings are bound, names are quoted identifiers', () => {
    const evil = measure('Evil', 'CALCULATE([Total Sales], Region[Name] = "x\'); DROP TABLE dx_sales; --")')
    const expr = new DaxCompiler(daxModel([...BASE, evil])).measureSql(evil)
    expect(expr.text).not.toMatch(/DROP TABLE/)
    expect(expr.params).toContain("x'); DROP TABLE dx_sales; --")
    expect(db.run(sql`SELECT ${expr}`).rows[0][0]).toBeNull()
    expect(run('Total Sales')).toBe(sum(SALES_ROWS))
  })

  it('a name that is not in the model is refused, never written into SQL', () => {
    const bad = measure('Bad', 'SUM(\'x"; DROP TABLE dx_sales; --\'[Amount])')
    expect(() => new DaxCompiler(daxModel([...BASE, bad])).measureSql(bad)).toThrow(DaxError)
    const bracket = measure('Bracket', 'SUM(Sales[Amount"]]) ; DROP TABLE dx_sales])')
    expect(() => new DaxCompiler(daxModel([...BASE, bracket])).measureSql(bracket)).toThrow(/has no column/)
    expect(inline(new DaxCompiler(daxModel(BASE)).measureSql(TOTAL))).not.toMatch(/;/)
  })
})
