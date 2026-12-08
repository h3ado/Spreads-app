import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { cellsToRanges } from '../../src/io/xlsx/protection'
import { exportWorkbook, hasOpenpyxl, importFixture, openpyxl, readParts, roundTrip } from './helpers'

type Extras = { sheets: Record<string, { protection?: Record<string, string>; unlocked?: string[]; hiddenFormulas?: string[] }>; workbook: { protection?: Record<string, string> } }

describe('protection', () => {
  it('collapses cells into ranges', () => {
    expect(cellsToRanges([[0, 0], [0, 1], [1, 0], [1, 1], [3, 4]])).toEqual(['A1:B2', 'E4'])
  })

  it('keeps sheet flags and password hashes, unlocked cells and workbook protection', async () => {
    const book = await importFixture('protection.xlsx')
    const extras = book.resource<Extras>('SHEET_XLSX_EXTRAS_PLUGIN')!
    const sheet = extras.sheets[book.sheet('Locked').id as string]
    expect(sheet.protection).toMatchObject({ sheet: '1', formatColumns: '0', sort: '0', autoFilter: '0' })
    // openpyxl writes the legacy 16-bit hash; no clear-text password exists anywhere.
    expect(sheet.protection!.password).toMatch(/^[0-9A-F]{4}$/)
    expect(JSON.stringify(extras)).not.toContain('secret')
    expect(sheet.unlocked).toEqual(['B1'])
    expect(sheet.hiddenFormulas).toEqual(['C1'])
    expect(extras.workbook.protection).toMatchObject({ lockStructure: '1' })
    expect(extras.sheets[book.sheet('Open').id as string]?.protection).toBeUndefined()
    expect(book.report.items.some((item) => item.part === 'Protection')).toBe(true)
  })

  it('writes the same protection back', async () => {
    const first = await importFixture('protection.xlsx')
    const second = await roundTrip(first)
    expect(second.resource('SHEET_XLSX_EXTRAS_PLUGIN')).toEqual(first.resource('SHEET_XLSX_EXTRAS_PLUGIN'))
    const parts = await readParts(second.bytes)
    expect(await parts.text('xl/worksheets/sheet1.xml')).toMatch(/<sheetProtection [^>]*sheet="1"/)
    expect(await parts.text('xl/workbook.xml')).toMatch(/<workbookProtection [^>]*lockStructure="1"/)
    if (hasOpenpyxl) {
      const result = openpyxl<Record<string, unknown>>(second.bytes, [
        'wb = openpyxl.load_workbook(path)',
        'ws = wb["Locked"]',
        'print(json.dumps({"sheet": ws.protection.sheet, "sort": ws.protection.sort, "b1": ws["B1"].protection.locked, "a1": ws["A1"].protection.locked, "c1hidden": ws["C1"].protection.hidden, "book": wb.security.lockStructure, "hash": ws.protection.password}))',
      ].join('\n'))
      expect(result).toMatchObject({ sheet: true, sort: false, b1: false, a1: true, c1hidden: true, book: true })
      expect(result.hash).toMatch(/^[0-9A-F]{4}$/)
    }
  })

  it('exports Univer range protection as locked ranges on a protected sheet', async () => {
    const workbook = {
      sheetOrder: ['s'],
      sheets: { s: { id: 's', name: 'S', cellData: { 0: { 0: { v: 1, t: 2 }, 1: { v: 2, t: 2 } } } } },
      resources: [{ name: 'SHEET_RANGE_PROTECTION_PLUGIN', data: JSON.stringify({ s: [{ ranges: [{ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }], permissionId: 'p', id: 'r', unitType: 3, subUnitId: 's' }] }) }],
    } as unknown as IWorkbookData
    const bytes = await exportWorkbook(workbook)
    expect(await (await readParts(bytes)).text('xl/worksheets/sheet1.xml')).toContain('<sheetProtection sheet="1" objects="1" scenarios="1"/>')
    if (hasOpenpyxl) {
      const result = openpyxl<boolean[]>(bytes, 'ws = openpyxl.load_workbook(path)["S"]\nprint(json.dumps([ws["A1"].protection.locked, ws["B1"].protection.locked]))')
      expect(result).toEqual([true, false])
    }
  })
})
