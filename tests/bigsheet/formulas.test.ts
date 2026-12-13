import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { FormulaAnswerer, type FormulaTable } from '../../src/bigsheet/answer'
import { resetBigsheet, setBigsheetHost } from '../../src/bigsheet/function'
import { setRegistry } from '../../src/bigsheet/registry'
import { rewriteDataSheetReferences } from '../../src/bigsheet/rewrite'
import { ident, sql } from '../../src/data/db/sql'
import type { Column } from '../../src/data/model'
import { rewriteForEngine } from '../../src/functions/rewrite'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { openTestDb, type TestDb } from '../data/helpers'

/**
 * Formulas over a data sheet must give what the same formulas give over the same
 * cells on a normal sheet (row 1 = field names). The data sheet's rows are in DuckDB;
 * the normal sheet holds a copy in cells, and the real engine calculates both.
 */

const COLUMNS: Column[] = [
  { name: 'region', type: 'VARCHAR', kind: 'text' },
  { name: 'product', type: 'VARCHAR', kind: 'text' },
  { name: 'qty', type: 'INTEGER', kind: 'number' },
  { name: 'amount', type: 'DOUBLE', kind: 'number' },
  { name: 'day', type: 'DATE', kind: 'date' },
  { name: 'code', type: 'VARCHAR', kind: 'text' },
]

const ROWS: Array<[string | null, string, number | null, number, string, string]> = [
  ['East', 'Apple', 2, 20, '2024-01-05', 'a1'],
  ['East', 'Pear', 1, 20.5, '2024-01-20', 'b2'],
  ['east', 'Apple', 3, 30, '2024-02-10', '15'],
  ['West', 'Apple', 4, 40, '2024-02-11', 'c4'],
  ['West', 'Pear', 5, 100, '2024-03-01', 'd5'],
  ['West', 'Pear', null, 40, '2024-04-15', 'e6'],
  [null, 'Apple', 1, 10, '2024-04-16', 'f7'],
  ['North', 'Fig', 6, -60, '2025-01-02', 'g8'],
]

const serial = (iso: string) => Date.UTC(Number(iso.slice(0, 4)), Number(iso.slice(5, 7)) - 1, Number(iso.slice(8, 10))) / 86_400_000 + 25569

let db: TestDb
let engine: HeadlessEngine
let answerer: FormulaAnswerer
let table: FormulaTable

beforeAll(async () => {
  db = await openTestDb()
  db.script(`CREATE TABLE big (region VARCHAR, product VARCHAR, qty INTEGER, amount DOUBLE, day DATE, code VARCHAR)`)
  for (const row of ROWS) db.run(sql`INSERT INTO big VALUES (${row[0]}, ${row[1]}, ${row[2]}, ${row[3]}, CAST(${row[4]} AS DATE), ${row[5]})`)
  table = { source: { table: ident('big'), base: COLUMNS, calc: [], calcColumns: [] }, rowCount: ROWS.length, key: 'v1' }
  answerer = new FormulaAnswerer(async (statement) => db.run(statement))

  const cellData: Record<number, Record<number, { v: string | number }>> = { 0: Object.fromEntries(COLUMNS.map((c, i) => [i, { v: c.name }])) }
  ROWS.forEach((row, r) => {
    const line: Record<number, { v: string | number }> = {}
    row.forEach((value, c) => {
      if (value === null) return
      line[c] = { v: c === 4 ? serial(value as string) : value }
    })
    cellData[r + 1] = line
  })
  engine = createHeadlessEngine({
    workbook: {
      id: 'parity',
      sheetOrder: ['s1', 'normal', 'big'],
      sheets: {
        s1: { id: 's1', name: 'Sheet1', rowCount: 3000, columnCount: 60 },
        normal: { id: 'normal', name: 'Normal', rowCount: 100, columnCount: 20, cellData: cellData as never },
        big: { id: 'big', name: 'BigData', rowCount: 10, columnCount: 10 },
      },
    },
  })
  setRegistry([{ unitId: 'parity', sheetId: 'big', name: 'BigData', version: 'v1' }])
  setBigsheetHost((request) => answerer.answer(request, table))
})

afterAll(() => {
  engine.dispose()
  resetBigsheet()
  setRegistry([])
  db.close()
})

describe('rewrite', () => {
  it('turns supported functions over one data sheet into one call, values kept as expressions', () => {
    expect(rewriteDataSheetReferences('=SUM(BigData!D:D)')).toBe('=__BIGSHEET("SUM","BigData","D:D")')
    expect(rewriteDataSheetReferences('=SUMIFS(BigData!D:D,BigData!A:A,"West",BigData!C:C,F2)')).toBe('=__BIGSHEET("SUMIFS","BigData","D:D;A:A;C:C","West",F2)')
    expect(rewriteDataSheetReferences("=XLOOKUP(A2,'BigData'!F:F,BigData!A:B,\"none\")")).toBe('=__BIGSHEET("XLOOKUP","BigData","F:F;A:B",A2,"none")')
    expect(rewriteDataSheetReferences('=XLOOKUP(A2,BigData!F:F,BigData!A:A,,0,-1)')).toBe('=__BIGSHEET("XLOOKUP","BigData","F:F;A:A",A2,,0,-1)')
    expect(rewriteDataSheetReferences('=SUM(BigData!$D$2:$D$9)*2')).toBe('=__BIGSHEET("SUM","BigData","D2:D9")*2')
  })

  it('splits SUM over mixed arguments and reads other references as cells', () => {
    expect(rewriteDataSheetReferences('=SUM(BigData!D:D,A1)')).toBe('=SUM(__BIGSHEET("SUM","BigData","D:D"),A1)')
    expect(rewriteDataSheetReferences('=BigData!C5+1')).toBe('=__BIGSHEET("RANGE","BigData","C5")+1')
    expect(rewriteDataSheetReferences('=XLOOKUP(BigData!F2,BigData!F:F,BigData!A:A)')).toBe('=__BIGSHEET("XLOOKUP","BigData","F:F;A:A",__BIGSHEET("RANGE","BigData","F2"))')
  })

  it('leaves formulas without data sheets, strings and other sheets alone', () => {
    for (const formula of ['=SUM(Normal!D:D)', '="BigData!D:D"', '=1+2']) {
      expect(rewriteDataSheetReferences(formula)).toBe(formula)
    }
    // Ranges mixed with another sheet's are read as cells (capped), so small tables still work.
    expect(rewriteDataSheetReferences('=SUMIFS(Normal!D:D,BigData!A:A,"x")')).toBe('=SUMIFS(Normal!D:D,__BIGSHEET("RANGE","BigData","A:A"),"x")')
    expect(rewriteForEngine('=SUM(BigData!D:D)')).toBe('=__BIGSHEET("SUM","BigData","D:D")')
  })
})

describe('results match the same formulas over cells', () => {
  const pairs: string[] = [
    'SUM(#!D:D)', 'SUM(#!C:D)', 'COUNT(#!C:C)', 'COUNTA(#!A:A)', 'COUNTA(#!A:F)', 'AVERAGE(#!D:D)', 'MIN(#!D:D)', 'MAX(#!E:E)',
    'SUM(#!D2:D4)', 'SUM(#!D3:D5)+SUM(#!D:D)', 'COUNT(#!E:E)',
    'SUMIFS(#!D:D,#!A:A,"West")', 'SUMIFS(#!D:D,#!A:A,"east")', 'SUMIFS(#!D:D,#!A:A,"West",#!B:B,"Pear")',
    'COUNTIFS(#!A:A,"West")', 'COUNTIFS(#!A1:A9,"<>West")', 'COUNTIFS(#!A1:A9,"")', 'COUNTIFS(#!A:A,"<>")', 'COUNTIFS(#!A1:A9,"=")',
    'COUNTIFS(#!B:B,"P*")', 'COUNTIFS(#!B:B,"?ear")', 'COUNTIFS(#!C:C,">2")', 'COUNTIFS(#!C:C,"<=2")', 'COUNTIFS(#!D:D,20)',
    'COUNTIFS(#!A:A,"region")', 'COUNTIFS(#!A:A,"r*")', 'COUNTIFS(#!E:E,">="&DATE(2024,3,1))', 'COUNTIFS(#!F:F,15)',
    'SUMIF(#!A:A,"West",#!D:D)', 'SUMIF(#!D:D,">25")', 'COUNTIF(#!B:B,"Apple")', 'AVERAGEIF(#!A:A,"West",#!D:D)',
    'AVERAGEIFS(#!D:D,#!B:B,"Apple")', 'MAXIFS(#!D:D,#!A:A,"West")', 'MINIFS(#!D:D,#!B:B,"Apple")', 'MAXIFS(#!D:D,#!A:A,"Nowhere")',
    'SUMIFS(#!D2:D5,#!A2:A5,"East")',
    'XLOOKUP("d5",#!F:F,#!D:D)', 'XLOOKUP("D5",#!F:F,#!A:A)', 'XLOOKUP("zz",#!F:F,#!D:D,"none")', 'XLOOKUP("Pear",#!B:B,#!D:D,,0,-1)',
    'XLOOKUP("amount",#!D:D,#!F:F)', 'XLOOKUP(20,#!D:D,#!F:F)', 'XLOOKUP("P*",#!B:B,#!F:F,,2)',
    'VLOOKUP("West",#!A:D,4,FALSE)', 'VLOOKUP("Fig",#!B:F,5,FALSE)', 'MATCH("c4",#!F:F,0)', 'MATCH("c4",#!F2:F9,0)',
    '#!D3', '#!A8', '#!B1', 'SUM(#!D5:D6)',
  ]

  it.each(pairs)('%s', async (template) => {
    const [normal, big] = await engine.evaluateAll([`=${template.replace(/#/g, 'Normal')}`, `=${template.replace(/#/g, 'BigData')}`])
    expect(big).toEqual(normal)
  })

  it('errors where the cells give errors', async () => {
    const [normal, big] = await engine.evaluateAll(['=XLOOKUP("zz",Normal!F:F,Normal!D:D)', '=XLOOKUP("zz",BigData!F:F,BigData!D:D)'])
    expect(big).toBe(normal)
    const [avg] = await engine.evaluateAll(['=AVERAGEIFS(BigData!D:D,BigData!A:A,"Nowhere")'])
    expect(avg).toBe('#DIV/0!')
  })

  it('a whole column ends at the last row of the table (blank cells below it are not counted)', async () => {
    const [blanks, others] = await engine.evaluateAll(['=COUNTIFS(BigData!A:A,"")', '=COUNTIFS(BigData!A:A,"<>West")'])
    expect(blanks).toBe(1)
    expect(others).toBe(6)
  })

  it('a criterion from a cell is a dependency: changing it recalculates', async () => {
    await engine.set({ H1: 'West', H2: '=SUMIFS(BigData!D:D,BigData!A:A,H1)' })
    expect(engine.get('H2')).toBe(180)
    await engine.set({ H1: 'East' })
    expect(engine.get('H2')).toBe(70.5)
  })

  it('a family of equality formulas is answered from one grouped query', async () => {
    const before = answerer.queries
    const regions = ['East', 'West', 'North', 'South', 'east']
    const values = await engine.evaluateAll(regions.map((region) => `=SUMIFS(BigData!C:C,BigData!A:A,"${region}",BigData!B:B,"Apple")`))
    expect(values).toEqual([5, 4, 0, 0, 5])
    // The first asks on its own, the second builds the family, the rest are answered from it.
    expect(answerer.queries - before).toBe(2)
  })
})

describe('recalculation when the table changes', () => {
  it('a new version of the data is asked for again', async () => {
    await engine.set({ J1: '=SUM(BigData!C:C)' })
    expect(engine.get('J1')).toBe(22)
    db.run(sql`UPDATE big SET qty = 100 WHERE code = 'a1'`)
    table = { ...table, key: 'v2' }
    setRegistry([{ unitId: 'parity', sheetId: 'big', name: 'BigData', version: 'v2' }])
    engine.univerAPI.getFormula().executeCalculation()
    await engine.univerAPI.getFormula().onCalculationResultApplied()
    expect(engine.get('J1')).toBe(120)
  })
})
