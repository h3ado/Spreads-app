import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { indentOf, indentPadding } from '../../src/xl/indent'
import { exportWorkbook, importBytes, readParts } from './helpers'

/**
 * What the ribbon's Excel buttons of pass 2 set and Excel stores: indent, double underline, tab
 * colour, hidden headings and "read-only recommended" survive xlsx export and import.
 */
const workbook = (): Partial<IWorkbookData> => ({
  sheetOrder: ['s1'],
  styles: {
    indent: { pd: indentPadding(2)! },
    right: { ht: 3, pd: indentPadding(3, 3)! },
    double: { ul: { s: 1, t: 10 } },
    single: { ul: { s: 1 } },
    accounting: { ul: { s: 1, t: 18 } },
    doubleAccounting: { ul: { s: 1, t: 19 } },
  },
  sheets: {
    s1: {
      id: 's1', name: 'Budget', tabColor: '#FF0000', rowCount: 20, columnCount: 8,
      rowHeader: { width: 46, hidden: 1 }, columnHeader: { height: 20, hidden: 1 },
      cellData: { 0: { 0: { v: 'in', s: 'indent' }, 1: { v: 'right', s: 'right' }, 2: { v: 'dbl', s: 'double' }, 3: { v: 'one', s: 'single' }, 4: { v: 'acc', s: 'accounting' }, 5: { v: 'dbl acc', s: 'doubleAccounting' } } },
    } as never,
  },
  resources: [{ name: 'SHEET_XL_FLAGS_PLUGIN', data: JSON.stringify({ version: 1, readOnlyRecommended: true }) }],
})

describe('xlsx: what the Excel ribbon buttons set', () => {
  it('writes indent, double underline, tab colour, hidden headings and read-only recommended as Excel stores them', async () => {
    const bytes = await exportWorkbook(workbook())
    const parts = await readParts(bytes)
    const styles = await parts.text('xl/styles.xml')
    expect(styles).toMatch(/<alignment[^>]*indent="2"/)
    expect(styles).toMatch(/<alignment[^>]*horizontal="right"[^>]*indent="3"|<alignment[^>]*indent="3"[^>]*horizontal="right"/)
    expect(styles).toMatch(/<u val="double"\/>/)
    expect(styles).toMatch(/<u val="singleAccounting"\/>/)
    expect(styles).toMatch(/<u val="doubleAccounting"\/>/)
    expect(await parts.text('xl/workbook.xml')).toMatch(/<fileSharing[^>]*readOnlyRecommended="1"/)
    const sheet = await parts.text('xl/worksheets/sheet1.xml')
    expect(sheet).toMatch(/<tabColor[^>]*rgb="FFFF0000"/)
    expect(sheet).toMatch(/showRowColHeaders="0"/)
  })

  it('reads them back', async () => {
    const again = await importBytes('ribbon.xlsx', await exportWorkbook(workbook()))
    const sheet = again.sheet('Budget')
    const styles = again.workbook.styles as Record<string, { pd?: { l?: number; r?: number }; ht?: number; ul?: { s?: number; t?: number } }>
    const style = (column: number) => {
      const s = sheet.cellData![0][column].s
      return typeof s === 'string' ? styles[s] : (s as (typeof styles)[string])
    }
    expect(indentOf(style(0))).toBe(2)
    expect(style(0).pd).toMatchObject(indentPadding(2)!)
    expect(indentOf(style(1))).toBe(3)
    expect(style(1).pd).toMatchObject(indentPadding(3, 3)!)
    expect(style(2).ul).toEqual({ s: 1, t: 10 })
    expect(style(3).ul).toEqual({ s: 1 })
    expect(style(4).ul).toEqual({ s: 1, t: 18 })
    expect(style(5).ul).toEqual({ s: 1, t: 19 })
    expect(String(sheet.tabColor).toUpperCase()).toBe('#FF0000')
    expect(sheet.rowHeader).toMatchObject({ hidden: 1 })
    expect(sheet.columnHeader).toMatchObject({ hidden: 1 })
    expect(again.resource('SHEET_XL_FLAGS_PLUGIN')).toEqual({ version: 1, readOnlyRecommended: true })
  })

  it('leaves the flag out of a workbook that does not ask to be opened read-only', async () => {
    const plain = workbook()
    plain.resources = []
    const bytes = await exportWorkbook(plain)
    expect(await (await readParts(bytes)).text('xl/workbook.xml')).not.toContain('readOnlyRecommended')
    expect((await importBytes('plain.xlsx', bytes)).resource('SHEET_XL_FLAGS_PLUGIN')).toBeUndefined()
  })
})
