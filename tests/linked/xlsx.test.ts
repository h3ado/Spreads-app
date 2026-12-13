import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { FileReport } from '../../src/io/xlsx/report'
import { LINKED_RESOURCE, type LinkedState } from '../../src/linked/model'
import { exportWorkbook, importBytes, readParts } from '../io/helpers'

const state: LinkedState = {
  version: 1,
  sheets: {
    s1: {
      '0_0': { type: 'geography', id: 'FRA', display: 'France', fields: { 'Capital/Major City': 'Paris', Population: 68200000 }, fetchedAt: 1 },
      '1_0': { type: 'stock', id: 'XNAS:MSFT', display: 'Microsoft Corp (XNAS:MSFT)', fields: { Price: 410.5 }, fetchedAt: 1 },
      // Typed over since it was linked: not a linked cell any more.
      '2_0': { type: 'geography', id: 'JPN', display: 'Japan', fields: {}, fetchedAt: 1 },
    },
  },
}

const workbook: Partial<IWorkbookData> = {
  sheetOrder: ['s1'],
  sheets: {
    s1: {
      id: 's1',
      name: 'Data',
      cellData: {
        0: { 0: { v: 'France', t: 1 }, 1: { f: '=A1.Capital', v: 'Paris', t: 1 }, 2: { f: '=A1.[Population]/1000000', v: 68.2, t: 2 } },
        1: { 0: { v: 'Microsoft Corp (XNAS:MSFT)', t: 1 }, 1: { f: '=A2.[52 week high]', v: 450, t: 2 }, 2: { f: '=FIELDVALUE(A2,"Price")', v: 410.5, t: 2 } },
        2: { 0: { v: 'Germany', t: 1 }, 1: { f: '=IF(A1.Population>1,"big",1.5)', v: 'big', t: 1 } },
      },
    },
  },
  resources: [{ name: LINKED_RESOURCE, data: JSON.stringify(state) }],
}

describe('linked data types in .xlsx', () => {
  it('exports linked cells as text and dot syntax as Excel\'s _FV, with a report line', async () => {
    const report = new FileReport()
    const bytes = await exportWorkbook(workbook, report)
    const sheetXml = await (await readParts(bytes)).text('xl/worksheets/sheet1.xml')
    expect(sheetXml).toContain('<f>_FV(A1,"Capital")</f>')
    expect(sheetXml).toContain('<f>_FV(A1,"Population")/1000000</f>')
    expect(sheetXml).toContain('<f>_FV(A2,"52 week high")</f>')
    expect(sheetXml).toContain('<f>_xlfn.FIELDVALUE(A2,"Price")</f>')
    expect(sheetXml).toContain('<f>IF(_FV(A1,"Population")&gt;1,"big",1.5)</f>')
    expect(sheetXml).toContain('<v>450</v>')
    const line = report.items.find((item) => item.part === 'Linked data types')
    expect(line?.message).toBe('2 linked data cells saved as text; Excel will not see them as Stocks/Geography')
    expect(line?.severity).toBe('approximated')
  })

  it('imports _FV as the dot syntax, keeping the cached values, and says the cells came in as text', async () => {
    const bytes = await exportWorkbook(workbook)
    const book = await importBytes('linked.xlsx', bytes)
    const sheet = book.sheet('Data')
    expect(sheet.cellData![0][0]).toMatchObject({ v: 'France' })
    expect(sheet.cellData![0][1]).toMatchObject({ f: '=A1.Capital', v: 'Paris' })
    expect(sheet.cellData![0][2]).toMatchObject({ f: '=A1.Population/1000000', v: 68.2 })
    expect(sheet.cellData![1][1]).toMatchObject({ f: '=A2.[52 week high]', v: 450 })
    expect(sheet.cellData![1][2]).toMatchObject({ f: '=FIELDVALUE(A2,"Price")' })
    expect(sheet.cellData![2][1]).toMatchObject({ f: '=IF(A1.Population>1,"big",1.5)' })
    expect(book.resource(LINKED_RESOURCE)).toBeUndefined()
    const line = book.report.items.find((item) => item.part === 'Linked data types')
    expect(line?.message).toMatch(/^4 formulas read fields of Stocks\/Geography cells/)
  })

  it('writes no report line for workbooks without linked data', async () => {
    const report = new FileReport()
    await exportWorkbook({ sheetOrder: ['s'], sheets: { s: { id: 's', name: 'S', cellData: { 0: { 0: { v: 1.5, t: 2 }, 1: { f: '=STDEV.S(A1:A3)' } } } } } }, report)
    expect(report.items.some((item) => item.part === 'Linked data types')).toBe(false)
  })
})
