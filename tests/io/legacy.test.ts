import { describe, expect, it } from 'vitest'
import { formatOf, importOnlyFormatOf } from '../../src/io/index'
import { importFixture } from './helpers'

/**
 * The fixtures are written by SheetJS itself (no other .xls/.ods/.xlsb writer is
 * installed). Its community-edition writers leave some things out: no formulas in
 * .xls and .xlsb, no defined names in .xls. Those are not asserted for those files.
 */
const has = {
  'legacy.xls': { formulas: false, names: false, comments: true },
  'legacy.ods': { formulas: true, names: true, comments: true },
  'legacy.xlsb': { formulas: false, names: true, comments: true },
} as const

describe('.xls, .ods and .xlsb import (SheetJS-written fixtures)', () => {
  it('recognises the formats as import-only', () => {
    expect(importOnlyFormatOf('old.XLS')).toBe('xls')
    // .ods has its own reader and writer now (src/io/ods).
    expect(importOnlyFormatOf('calc.ods')).toBeNull()
    expect(formatOf('calc.ods')).toBe('ods')
    expect(importOnlyFormatOf('big.xlsb')).toBe('xlsb')
    expect(formatOf('old.xls')).toBeNull()
  })

  it.each(Object.keys(has) as Array<keyof typeof has>)('reads %s through the xlsx importer', async (name) => {
    const book = await importFixture(name)
    expect(book.workbook.sheetOrder).toHaveLength(2)
    const sheet = book.sheet('Stock')
    const cells = sheet.cellData!
    expect(cells[0][0]).toMatchObject({ v: 'Item', t: 1 })
    expect(cells[1][1]).toMatchObject({ v: 3, t: 2 })
    expect(cells[1][3]).toMatchObject({ v: 1.5 })
    if (has[name].formulas) expect(cells[3][3]).toMatchObject({ f: '=SUM(D2:D3)', v: 4.5 })
    expect((book.workbook.styles as Record<string, { n?: { pattern: string } }>)[cells[1][2].s as string]?.n?.pattern).toBe('0.00')
    expect(sheet.mergeData).toEqual([{ startRow: 5, endRow: 5, startColumn: 0, endColumn: 2 }])
    if (has[name].names) {
      const names = Object.values(book.resource<Record<string, { name: string; formulaOrRefString: string }>>('SHEET_DEFINED_NAME_PLUGIN') ?? {})
      expect(names.map((item) => item.name)).toEqual(['Prices'])
      expect(names[0].formulaOrRefString.replace(/\$/g, '')).toBe('Stock!C2:C3')
    }
    if (has[name].comments) {
      const notes = book.resource<Record<string, Record<string, Record<string, { note: string }>>>>('SHEET_NOTE_PLUGIN')
      expect(notes?.[sheet.id as string]?.[1]?.[0]?.note).toContain('Fresh stock')
    }
    if (name === 'legacy.ods') expect(book.report.items.some((item) => item.part === 'OpenDocument')).toBe(true)
    else expect(book.report.items.some((item) => item.part === 'File format' && item.severity === 'approximated')).toBe(true)
  })
})
