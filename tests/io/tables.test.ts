import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import type { UniverTable } from '../../src/io/xlsx/tables'
import { exportWorkbook, hasOpenpyxl, importFixture, openpyxl, readParts, roundTrip } from './helpers'

const RESOURCE = 'SHEET_TABLE_PLUGIN'
type Resource = Record<string, { tables: UniverTable[] }>
const tablesOf = (book: Awaited<ReturnType<typeof importFixture>>, sheet = 'Sales') => book.resource<Resource>(RESOURCE)?.[book.sheet(sheet).id as string]?.tables ?? []

describe('tables', () => {
  it('imports name, range, totals row, style, columns, totals functions and calculated columns', async () => {
    const book = await importFixture('tables.xlsx')
    const [table] = tablesOf(book)
    expect(table.name).toBe('Sales')
    // Header + 4 data rows; the totals row stays outside Univer's table.
    expect(table.range).toEqual({ startRow: 0, endRow: 4, startColumn: 0, endColumn: 3 })
    expect(table.meta).toMatchObject({ totalsRowCount: 1, excelStyle: 'TableStyleMedium2', showRowStripes: true, showColumnStripes: false })
    expect(table.columns.map((c) => c.displayName)).toEqual(['Region', 'Units', 'Price', 'Total'])
    expect(table.columns[0].totalsRowLabel).toBe('Total')
    expect(table.columns[1].totalsRowFunction).toBe('sum')
    expect(table.columns[3].meta.calculatedColumnFormula).toBe('=Sales[[#This Row],[Units]]*Sales[[#This Row],[Price]]')
    // Structured references in cells stay as typed.
    expect(book.sheet('Sales').cellData![1][3].f).toBe('=Sales[[#This Row],[Units]]*Sales[[#This Row],[Price]]')
    expect(book.sheet('Sales').cellData![5][1].f).toBe('=SUBTOTAL(109,Sales[Units])')
  })

  it('exports a table part Excel accepts and reads it back the same', async () => {
    const first = await importFixture('tables.xlsx')
    const second = await roundTrip(first)
    const strip = (tables: UniverTable[]) => tables.map(({ id: _id, columns, ...rest }) => ({ ...rest, columns: columns.map(({ id: _cid, ...c }) => c) }))
    expect(strip(tablesOf(second))).toEqual(strip(tablesOf(first)))
    const part = await (await readParts(second.bytes)).text('xl/tables/table1.xml')
    expect(part).toContain('ref="A1:D6"')
    expect(part).toContain('totalsRowCount="1"')
    expect(part).toContain('<autoFilter ref="A1:D5"/>')
    expect(part).toContain('<calculatedColumnFormula>Sales[[#This Row],[Units]]*Sales[[#This Row],[Price]]</calculatedColumnFormula>')
  })

  it('fills empty header cells with the column names Excel requires', async () => {
    const workbook = {
      sheetOrder: ['s'],
      sheets: { s: { id: 's', name: 'S', cellData: { 1: { 0: { v: 1, t: 2 } } } } },
      resources: [{ name: RESOURCE, data: JSON.stringify({ s: { tables: [{ id: 't', name: 'My Table', range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 }, options: { showAutoFilter: true, tableStyleId: 'table-default-0' }, filters: {}, columns: [{ id: 'a', displayName: 'Column 1', dataType: 'none', formula: '', meta: {}, style: {} }, { id: 'b', displayName: 'Column 2', dataType: 'none', formula: '', meta: {}, style: {} }], meta: {} }], tableFilteredOutRows: [] } }) }],
    } as unknown as IWorkbookData
    const bytes = await exportWorkbook(workbook)
    const parts = await readParts(bytes)
    expect(await parts.text('xl/tables/table1.xml')).toMatch(/name="My_Table" displayName="My_Table" ref="A1:B3"/)
    if (hasOpenpyxl) {
      const header = openpyxl<string[]>(bytes, 'ws = openpyxl.load_workbook(path)["S"]\nprint(json.dumps([ws["A1"].value, ws["B1"].value, list(ws.tables.keys())[0]]))')
      expect(header).toEqual(['Column 1', 'Column 2', 'My_Table'])
    }
  })

  it.skipIf(!hasOpenpyxl)('is read by openpyxl', async () => {
    const { bytes } = await roundTrip(await importFixture('tables.xlsx'))
    const result = openpyxl<Record<string, unknown>>(bytes, [
      'ws = openpyxl.load_workbook(path)["Sales"]',
      't = ws.tables["Sales"]',
      'print(json.dumps({"ref": t.ref, "style": t.tableStyleInfo.name, "cols": [c.name for c in t.tableColumns], "fn": [c.totalsRowFunction for c in t.tableColumns]}))',
    ].join('\n'))
    expect(result).toEqual({ ref: 'A1:D6', style: 'TableStyleMedium2', cols: ['Region', 'Units', 'Price', 'Total'], fn: [null, 'sum', null, 'sum'] })
  })
})
