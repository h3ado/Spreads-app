import { afterEach, describe, expect, it } from 'vitest'
import { setTableLayout } from '../../src/tables/layout'
import { at, createRig, type Rig, UNIT } from '../audit/helpers'

/**
 * Formula auditing reads references from the engine's own parse (src/audit/engine.ts),
 * which sees the structured references already rewritten for the cell in question, so
 * trace arrows and Evaluate Formula follow them without parsing the text themselves.
 */
let rig: Rig
afterEach(() => {
  rig?.dispose()
  setTableLayout({ tables: [], sheets: {} })
})

describe('auditing structured references', () => {
  it('traces precedents and dependents through them, row by row', async () => {
    setTableLayout({
      tables: [{ unitId: UNIT, sheetId: 's1', id: 't', name: 'Orders', sheetName: 'Sheet1', range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 2 }, columns: ['Qty', 'Price', 'Total'], hasHeader: true, totalsRowCount: 0 }],
      sheets: { [UNIT]: { s1: 'Sheet1', s2: 'My Data' } },
    })
    rig = createRig()
    await rig.set({ A1: 'Qty', B1: 'Price', C1: 'Total', A2: 1, B2: 10, A3: 2, B3: 20, A4: 3, B4: 30 })
    await rig.set({ C2: '=[@Qty]*[@Price]', C3: '=[@Qty]*[@Price]', C4: '=[@Qty]*[@Price]', E1: '=SUM(Orders[Total])' })
    expect(rig.engine.get('E1')).toBe(140)
    expect(await rig.precedents('C3')).toEqual(['A3', 'B3'])
    expect(await rig.precedents('E1')).toEqual(['C2:C4'])
    expect(await rig.dependents('A4')).toEqual(['C4'])
    expect(await rig.dependents('C2', 2)).toEqual(['E1'])
    // Evaluate Formula evaluates parts "in" the cell.
    const values = await rig.audit.evaluate({ unitId: UNIT, cell: at('C3'), expressions: ['[@Qty]', '[@Qty]*[@Price]', 'SUM(Orders[Qty])'] })
    expect(values).toEqual([{ type: 'number', value: 2 }, { type: 'number', value: 40 }, { type: 'number', value: 6 }])
  })
})
