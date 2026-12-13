import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { needsArrayEvaluation, stripFormulaPrefixes } from '../../src/io/xlsx/formulas'
import type { UniverTable } from '../../src/io/xlsx/tables'
import { exportWorkbook, importBytes, readParts } from '../io/helpers'

const RESOURCE = 'SHEET_TABLE_PLUGIN'

/** Orders on "Data": A1:D4 (Item, Qty, Price, Total), Total a calculated column; a report on "Report Sheet". */
function workbook(): Partial<IWorkbookData> {
  const column = (id: string, displayName: string, meta: Record<string, unknown> = {}) => ({ id, displayName, dataType: 'none', formula: '', meta, style: {} })
  const table = {
    id: 't1',
    name: 'Orders',
    range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 3 },
    options: { showHeader: true, showAutoFilter: true, tableStyleId: 'table-default-0' },
    filters: {},
    columns: [column('a', 'Item'), column('b', 'Qty'), column('c', 'Unit Price'), column('d', 'Total', { calculatedColumnFormula: '=[@Qty]*[@[Unit Price]]' })],
    meta: {},
  }
  const row = (item: string, qty: number, price: number, r: number) => ({
    0: { v: item }, 1: { v: qty, t: 2 }, 2: { v: price, t: 2 }, 3: { f: '=[@Qty]*[@[Unit Price]]', v: qty * price, t: 2 },
    ...(r === 1 ? { 5: { f: '=SUM(Orders[Total])', v: 0 } } : {}),
  })
  return {
    sheetOrder: ['d', 'r'],
    sheets: {
      d: { id: 'd', name: 'Data', cellData: { 0: { 0: { v: 'Item' }, 1: { v: 'Qty' }, 2: { v: 'Unit Price' }, 3: { v: 'Total' } }, 1: row('a', 2, 10, 1), 2: row('b', 3, 20, 2), 3: row('c', 4, 30, 3) } },
      r: { id: 'r', name: 'Report Sheet', cellData: { 0: { 0: { f: '=SUM(Orders[Total])', v: 200, t: 2 }, 1: { f: '=Orders[[#Totals],[Qty]]' } }, 2: { 0: { f: '=Orders[@Qty]', v: 3, t: 2 } } } },
    },
    resources: [{ name: RESOURCE, data: JSON.stringify({ d: { tables: [table], tableFilteredOutRows: [] } }) }],
  } as unknown as Partial<IWorkbookData>
}

describe('structured references in .xlsx files', () => {
  it('converts [#This Row] to @ when reading formula text', () => {
    expect(stripFormulaPrefixes('Sales[[#This Row],[Units]]*Sales[[#This Row],[Unit Price]]')).toBe('Sales[@Units]*Sales[@[Unit Price]]')
    expect(stripFormulaPrefixes('_xlfn.XLOOKUP(Sales[[#This Row],[Units]],Sales[Units],Sales[#All])')).toBe('XLOOKUP(Sales[@Units],Sales[Units],Sales[#All])')
  })

  it('writes this-row formulas as one-cell formulas, column references as arrays', () => {
    expect(needsArrayEvaluation('Orders[[#This Row],[Qty]]*Orders[[#This Row],[Unit Price]]')).toBe(false)
    expect(needsArrayEvaluation('[@Qty]*[@[Unit Price]]')).toBe(false)
    expect(needsArrayEvaluation('SUM(Orders[Total])')).toBe(false)
    expect(needsArrayEvaluation('Orders[Qty]*2')).toBe(true)
    expect(needsArrayEvaluation('SUM(Orders[@[Qty]:[Unit Price]]*2)')).toBe(true)
  })

  it('writes the file form and reads back what was typed', async () => {
    const bytes = await exportWorkbook(workbook())
    const parts = await readParts(bytes)
    const data = await parts.text('xl/worksheets/sheet1.xml')
    const report = await parts.text('xl/worksheets/sheet2.xml')
    const table = await parts.text('xl/tables/table1.xml')
    // Files name the table and never hold @.
    expect(data).toContain('<f>Orders[[#This Row],[Qty]]*Orders[[#This Row],[Unit Price]]</f>')
    expect(data).toContain('<f>SUM(Orders[Total])</f>')
    expect(data).not.toContain('@')
    expect(report).toContain('<f>SUM(Orders[Total])</f>')
    expect(report).toContain('<f>Orders[[#Totals],[Qty]]</f>')
    expect(report).toContain('<f>Orders[[#This Row],[Qty]]</f>')
    expect(table).toContain('<calculatedColumnFormula>Orders[[#This Row],[Qty]]*Orders[[#This Row],[Unit Price]]</calculatedColumnFormula>')
    // One-cell formulas, not array formulas.
    expect(data).not.toMatch(/t="array"/)

    const back = await importBytes('again.xlsx', bytes)
    const cells = back.sheet('Data').cellData!
    expect(cells[1][3].f).toBe('=[@Qty]*[@[Unit Price]]')
    expect(cells[3][3].f).toBe('=[@Qty]*[@[Unit Price]]')
    expect(cells[1][5].f).toBe('=SUM(Orders[Total])')
    const reportCells = back.sheet('Report Sheet').cellData!
    expect(reportCells[0][0].f).toBe('=SUM(Orders[Total])')
    expect(reportCells[2][0].f).toBe('=Orders[@Qty]')
    const [imported] = (back.resource<Record<string, { tables: UniverTable[] }>>(RESOURCE)?.[back.sheet('Data').id as string]?.tables ?? [])
    expect(imported.columns.map((column) => column.displayName)).toEqual(['Item', 'Qty', 'Unit Price', 'Total'])
    expect(imported.columns[3].meta.calculatedColumnFormula).toBe('=[@Qty]*[@[Unit Price]]')
  })
})
