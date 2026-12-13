import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { setTableLayout } from '../../src/tables/layout'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

/**
 * Structured references through the real formula engine (headless, as in tests/parity):
 * the table layout is set the way the UI thread sets it, and formulas are typed as users type them.
 *
 * Sheet1: Sales table A1:D5 (Region, Qty, Price, Total) with a totals row 6; Other sheet holds a second table.
 */
describe('structured references in the engine', () => {
  let engine: HeadlessEngine

  const layout = (salesEnd = 4) => setTableLayout({
    tables: [
      { unitId: 'parity', sheetId: 's1', id: 't1', name: 'Sales', sheetName: 'Sheet1', range: { startRow: 0, endRow: salesEnd, startColumn: 0, endColumn: 3 }, columns: ['Region', 'Qty', 'Price', 'Total'], hasHeader: true, totalsRowCount: 1 },
      { unitId: 'parity', sheetId: 's2', id: 't2', name: 'Rates', sheetName: 'Other Sheet', range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 }, columns: ['Code', 'Unit Rate'], hasHeader: true, totalsRowCount: 0 },
    ],
    sheets: { parity: { s1: 'Sheet1', s2: 'Other Sheet' } },
  })

  beforeAll(async () => {
    layout()
    engine = createHeadlessEngine({
      workbook: {
        id: 'parity',
        sheetOrder: ['s1', 's2'],
        sheets: {
          s1: { id: 's1', name: 'Sheet1', rowCount: 3000, columnCount: 60 },
          s2: { id: 's2', name: 'Other Sheet', rowCount: 100, columnCount: 20, cellData: { 0: { 0: { v: 'Code' }, 1: { v: 'Unit Rate' } }, 1: { 0: { v: 'A' }, 1: { v: 1.5 } }, 2: { 0: { v: 'B' }, 1: { v: 2 } } } },
        },
      },
    })
    await engine.set({
      A1: 'Region', B1: 'Qty', C1: 'Price', D1: 'Total',
      A2: 'North', B2: 2, C2: 10,
      A3: 'South', B3: 3, C3: 20,
      A4: 'East', B4: 4, C4: 30,
      A5: 'West', B5: 5, C5: 40,
      A6: 'Total',
    })
    // The calculated column, as typed in each row.
    await engine.set({ D2: '=[@Qty]*[@Price]', D3: '=[@Qty]*[@Price]', D4: '=[@Qty]*[@Price]', D5: '=[@Qty]*[@Price]' })
    await engine.set({ B6: '=SUBTOTAL(109,[Qty])', D6: '=SUBTOTAL(109,Sales[Total])' })
  })

  afterAll(() => {
    engine.dispose()
    setTableLayout({ tables: [], sheets: {} })
  })

  it('calculates this-row formulas inside the table', () => {
    expect(engine.getRange('D2:D5').map((row) => row[0])).toEqual([20, 60, 120, 200])
    expect(engine.get('B6')).toBe(14)
    expect(engine.get('D6')).toBe(400)
  })

  it('evaluates every form', async () => {
    const results = await engine.evaluateAll([
      '=SUM(Sales[Total])',
      '=SUM(Sales[[Qty]:[Price]])',
      '=Sales[[#Totals],[Total]]',
      '=ROWS(Sales[#All])',
      '=ROWS(Sales)',
      '=INDEX(Sales[#Headers],1,3)',
      '=COUNTA(Sales[[#Headers],[#Data],[Region]])',
      '=SUM(sales[QTY])',
      '=SUM(Sales[])',
      "=SUM(Rates[Unit Rate])",
      '=SUM(Sales[Nope])',
      '=SUM(Nope[Qty])',
      '=XLOOKUP("East",Sales[Region],Sales[Total])',
      '=SUMIFS(Sales[Total],Sales[Region],"S*")',
    ])
    expect(results).toEqual([400, 114, 400, 6, 4, 'Price', 5, 14, 514, 3.5, '#REF!', '#REF!', 120, 60])
  })

  it('this row from outside the table: that row, or #VALUE! outside its rows', async () => {
    await engine.set({ H3: '=Sales[@Qty]*10', H20: '=Sales[@Qty]', H1: '=Sales[@Qty]' })
    expect(engine.get('H3')).toBe(30)
    expect(engine.get('H20')).toBe('#VALUE!')
    expect(engine.get('H1')).toBe('#VALUE!')
  })

  it('follows data edits through the rewritten references', async () => {
    await engine.set({ J1: '=SUM(Sales[Total])' })
    expect(engine.get('J1')).toBe(400)
    await engine.set({ B2: 12 })
    expect(engine.get('D2')).toBe(120)
    expect(engine.get('J1')).toBe(500)
    await engine.set({ B2: 2 })
  })

  it('takes a resized table after the layout changes and a recalculation', async () => {
    await engine.set({ K1: '=ROWS(Sales[Qty])' })
    expect(engine.get('K1')).toBe(4)
    layout(5)
    engine.univerAPI.getFormula().executeCalculation()
    await engine.evaluate('=1')
    expect(engine.get('K1')).toBe(5)
    layout(4)
    engine.univerAPI.getFormula().executeCalculation()
    await engine.evaluate('=1')
  })
})

describe('structured references in filled (shared) formulas', () => {
  it('give each row its own row although the engine moves shared formulas by their offset', async () => {
    setTableLayout({
      tables: [{ unitId: 'shared', sheetId: 's1', id: 't', name: 'T', sheetName: 'Sheet1', range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 1 }, columns: ['Qty', 'Double'], hasHeader: true, totalsRowCount: 0 }],
      sheets: { shared: { s1: 'Sheet1' } },
    })
    const engine = createHeadlessEngine({
      workbook: {
        id: 'shared',
        sheetOrder: ['s1'],
        sheets: {
          s1: {
            id: 's1', name: 'Sheet1', rowCount: 3000, columnCount: 60,
            cellData: {
              0: { 0: { v: 'Qty' }, 1: { v: 'Double' } },
              1: { 0: { v: 1 }, 1: { f: '=[@Qty]*2', si: 'fill1' } },
              2: { 0: { v: 2 }, 1: { si: 'fill1' } },
              3: { 0: { v: 3 }, 1: { si: 'fill1' } },
            },
          },
        },
      },
    })
    try {
      engine.univerAPI.getFormula().executeCalculation()
      await engine.evaluate('=1')
      expect(engine.getRange('B2:B4').map((row) => row[0])).toEqual([2, 4, 6])
    } finally {
      engine.dispose()
      setTableLayout({ tables: [], sheets: {} })
    }
  })
})
