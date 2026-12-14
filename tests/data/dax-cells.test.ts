import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { sql } from '../../src/data/db/sql'
import { columnFilterPreds, DaxCompiler } from '../../src/data/model/dax/compile'
import { parseColumnText, parseCubeMember } from '../../src/functions/measure'
import { resetSql, setSqlHost, type SqlFunctionRequest, type SqlFunctionResponse } from '../../src/functions/sql'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { openTestDb, type TestDb } from './helpers'
import { DAX_TABLES, daxModel, loadDaxFixture, measure, SALES_ROWS, sum } from './dax-fixture'

describe('MEASURE() and CUBEVALUE() arguments', () => {
  it('column text', () => {
    expect(parseColumnText('Region[Name]')).toEqual({ table: 'Region', column: 'Name' })
    expect(parseColumnText("'Date'[Year]")).toEqual({ table: 'Date', column: 'Year' })
    expect(parseColumnText("'O''Brien Sales'[a]]b]")).toEqual({ table: "O'Brien Sales", column: 'a]b' })
    expect(parseColumnText('Region')).toBeNull()
    expect(parseColumnText('[Name]')).toBeNull()
  })

  it('cube members', () => {
    expect(parseCubeMember('[Measures].[Total Sales]')).toEqual({ kind: 'measure', name: 'Total Sales' })
    expect(parseCubeMember('[Region].[Name].&[West]')).toEqual({ kind: 'member', table: 'Region', column: 'Name', value: 'West' })
    expect(parseCubeMember('[Date].[Year].[2024]')).toEqual({ kind: 'member', table: 'Date', column: 'Year', value: '2024' })
    expect(parseCubeMember('[Region].[Name].&[a]]b]')).toEqual({ kind: 'member', table: 'Region', column: 'Name', value: 'a]b' })
    expect(parseCubeMember('Region.Name')).toBeNull()
    expect(parseCubeMember('[Region].[Name].&[West')).toBeNull()
    expect(parseCubeMember('[Measures].[A].[B].[C]')).toBeNull()
  })
})

describe('MEASURE() and CUBEVALUE() in the formula engine', () => {
  let db: TestDb
  let engine: HeadlessEngine
  const TOTAL = measure('Total Sales', 'SUM(Sales[Amount])')
  const LY = measure('Sales LY', "CALCULATE([Total Sales], SAMEPERIODLASTYEAR('Date'[Date]))")
  const MEASURES = [TOTAL, LY]
  const requests: SqlFunctionRequest[] = []

  beforeAll(async () => {
    db = await openTestDb()
    loadDaxFixture(db)
    // The host the data feature registers on the UI thread, reduced to the measure path.
    setSqlHost(async (request): Promise<SqlFunctionResponse> => {
      requests.push(request)
      if (!request.measure) return { ok: false, error: 'value', message: 'no SQL here' }
      const target = MEASURES.find((m) => m.name.toLowerCase() === request.measure!.name.toLowerCase())
      if (!target) return { ok: false, error: 'na', message: 'no such measure' }
      try {
        const expression = new DaxCompiler(daxModel(MEASURES)).measureSql(target, columnFilterPreds(DAX_TABLES, request.measure.filters))
        const value = db.run(sql`SELECT ${expression}`).rows[0][0]
        return { ok: true, rows: [[value === null ? null : Number(value)]] }
      } catch (error) {
        return { ok: false, error: 'value', message: String(error) }
      }
    })
    engine = createHeadlessEngine()
    await engine.set({ A1: 'West', A2: 2024, A3: 'East' })
  })

  afterAll(() => {
    engine.dispose()
    resetSql()
    db.close()
  })

  const west2024 = sum(SALES_ROWS.filter((r) => r.regionId === 2 && r.year === 2024))

  it('MEASURE with and without filters, values from cells and ranges', async () => {
    const [all, west, fromCells, both, ly, unknown, odd] = await engine.evaluateAll([
      '=MEASURE("Total Sales")',
      '=MEASURE("Total Sales", "Region[Name]", "West", "\'Date\'[Year]", 2024)',
      '=MEASURE("total sales", "Region[Name]", A1, "Date[Year]", A2)',
      '=MEASURE("Total Sales", "Region[Name]", A1:A3)',
      '=MEASURE("Sales LY", "Date[Year]", 2024)',
      '=MEASURE("Nope")',
      '=MEASURE("Total Sales", "Region[Name]")',
    ])
    expect(all).toBe(sum(SALES_ROWS))
    expect(west).toBe(west2024)
    expect(fromCells).toBe(west2024)
    expect(both).toBe(sum(SALES_ROWS.filter((r) => r.regionId === 1 || r.regionId === 2)))
    expect(ly).toBe(sum(SALES_ROWS.filter((r) => r.year === 2023)))
    expect(unknown).toBe('#N/A')
    expect(odd).toBe('#VALUE!')
  })

  it('CUBEVALUE with members', async () => {
    const [value, twoRegions, other, noMeasure, blank] = await engine.evaluateAll([
      '=CUBEVALUE("ThisWorkbookDataModel", "[Measures].[Total Sales]", "[Region].[Name].&[West]", "[Date].[Year].&[2024]")',
      '=CUBEVALUE("ThisWorkbookDataModel", "[Measures].[Total Sales]", "[Region].[Name].&[West]", "[Region].[Name].&[East]")',
      '=CUBEVALUE("OtherCube", "[Measures].[Total Sales]")',
      '=CUBEVALUE("ThisWorkbookDataModel", "[Region].[Name].&[West]")',
      '=CUBEVALUE("ThisWorkbookDataModel", "[Measures].[Total Sales]", "[Region].[Name].&[North]")',
    ])
    expect(value).toBe(west2024)
    expect(twoRegions).toBe(sum(SALES_ROWS.filter((r) => r.regionId !== 3)))
    expect(other).toBe('#NAME?')
    expect(noMeasure).toBe('#N/A')
    expect(blank === null || blank === '' || blank === 0).toBe(true)
    // Measures travel by name with their filters; the query text stays empty.
    expect(requests.every((request) => request.query === '')).toBe(true)
  })
})
