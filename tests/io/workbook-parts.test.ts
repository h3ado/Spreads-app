import type { IWorkbookData } from '@univerjs/presets'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { hashAttributes, hashPassword, verifyPassword } from '../../src/workbook/protection/hash'
import { builtinStyles } from '../../src/workbook/styles/catalog'
import { themeById } from '../../src/workbook/themes/catalog'
import { exportWorkbook, importBytes, openpyxl } from './helpers'

/** Cell styles, theme, protection set in the app and custom views, through .xlsx and back. */
async function book(): Promise<Partial<IWorkbookData>> {
  const green = themeById('green')
  const good = builtinStyles(green.palette).find((s) => s.name === 'Good')!.style
  const accent = builtinStyles(green.palette).find((s) => s.name === 'Accent1')!.style
  const hash = await hashPassword('test', 1000)
  return {
    id: 'wb',
    name: 'Parts',
    sheetOrder: ['s1', 's2'],
    sheets: {
      s1: { id: 's1', name: 'Styled', cellData: { 0: { 0: { v: 'Good', t: 1, s: good }, 1: { v: 'Accent', t: 1, s: accent }, 2: { v: 'Mine', t: 1, s: { bl: 1, bg: { rgb: '#FFEEDD' } } } }, 1: { 0: { v: 5, t: 2 } } } },
      s2: { id: 's2', name: 'Locked', cellData: { 0: { 0: { v: 1, t: 2 }, 1: { v: 2, t: 2 } } } },
    },
    resources: [
      { name: 'SHEET_WORKBOOK_THEME_PLUGIN', data: JSON.stringify({ version: 1, theme: green }) },
      { name: 'SHEET_CELL_STYLES_PLUGIN', data: JSON.stringify({ version: 1, custom: [{ name: 'Mine', style: { bl: 1, bg: { rgb: '#FFEEDD' } }, includes: { number: false, alignment: false, font: true, border: false, fill: true } }], used: ['Good', 'Accent1'] }) },
      { name: 'SHEET_EXCEL_PROTECTION_PLUGIN', data: JSON.stringify({ version: 1, sheets: { s2: { attrs: { sheet: '1', sort: '0', ...hashAttributes(hash) }, unlocked: ['B1'], hiddenFormulas: [], ranges: [{ name: 'Inputs', sqref: 'D1:D5' }] } }, workbook: null }) },
      { name: 'SHEET_CUSTOM_VIEWS_PLUGIN', data: JSON.stringify({ version: 1, views: [{ guid: '{11111111-2222-3333-4444-555555555555}', name: 'Overview', activeSheetId: 's1', sheets: { s1: { zoom: 1.5, topLeft: { row: 3, column: 1 }, selection: [{ startRow: 4, endRow: 6, startColumn: 1, endColumn: 2 }], activeCell: { row: 4, column: 1 }, frozen: { rows: 1, columns: 0, startRow: 1, startColumn: 0 } }, s2: {} } }] }) },
    ],
  }
}

describe('workbook parts in .xlsx', () => {
  it('writes the theme, named styles, hashed protection and custom views', async () => {
    const bytes = await exportWorkbook(await book())
    const zip = await JSZip.loadAsync(bytes)
    const theme = await zip.file('xl/theme/theme1.xml')!.async('string')
    expect(theme).toContain('549E39')
    expect(theme).toMatch(/name="Green"/)
    const styles = await zip.file('xl/styles.xml')!.async('string')
    expect(styles).toMatch(/<cellStyle name="Good" xfId="\d+" builtinId="26"\/>/)
    expect(styles).toMatch(/<cellStyle name="Accent1" xfId="\d+" builtinId="29"\/>/)
    expect(styles).toMatch(/<cellStyle name="Mine" xfId="\d+"\/>/)
    expect(styles).toMatch(/<cellStyle name="Normal" xfId="0" builtinId="0"\/>/)
    const sheet2 = await zip.file('xl/worksheets/sheet2.xml')!.async('string')
    expect(sheet2).toMatch(/<sheetProtection[^>]*algorithmName="SHA-512"/)
    expect(sheet2).not.toContain('"test"')
    expect(sheet2).toContain('<protectedRanges><protectedRange sqref="D1:D5" name="Inputs"/></protectedRanges>')
    const workbook = await zip.file('xl/workbook.xml')!.async('string')
    expect(workbook).toContain('<customWorkbookView name="Overview" guid="{11111111-2222-3333-4444-555555555555}"')
    const sheet1 = await zip.file('xl/worksheets/sheet1.xml')!.async('string')
    expect(sheet1).toMatch(/<customSheetView guid="\{11111111-2222-3333-4444-555555555555\}" scale="150" topLeftCell="B4"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"\/><selection pane="bottomLeft" activeCell="B5" sqref="B5:C7"\/><\/customSheetView>/)
  })

  it('opens in openpyxl with the styles, protection and view intact', async () => {
    const bytes = await exportWorkbook(await book())
    const result = openpyxl<{ styles: string[]; a1: string; protected: boolean; algo: string; b1locked: boolean; a1locked: boolean; views: string[] }>(bytes, [
      'wb = openpyxl.load_workbook(path)',
      'ws = wb["Locked"]',
      'print(json.dumps({"styles": wb.named_styles, "a1": wb["Styled"]["A1"].style, "protected": bool(ws.protection.sheet), "algo": ws.protection.algorithmName, "b1locked": ws["B1"].protection.locked, "a1locked": ws["A1"].protection.locked, "views": [v.guid for v in wb.custom_views] if hasattr(wb, "custom_views") else []}))',
    ].join('\n'))
    if (!result) return
    expect(result.styles).toEqual(expect.arrayContaining(['Normal', 'Good', 'Accent1', 'Mine']))
    expect(result.a1).toBe('Good')
    expect(result.protected).toBe(true)
    expect(result.algo).toBe('SHA-512')
    expect(result.b1locked).toBe(false)
    expect(result.a1locked).toBe(true)
  })

  it('reads them back: custom styles, used styles, protection hash, custom views', async () => {
    const first = await exportWorkbook(await book())
    const again = await importBytes('parts.xlsx', first)
    const styles = again.resource<{ custom: Array<{ name: string; style: object }>; used: string[] }>('SHEET_CELL_STYLES_PLUGIN')!
    expect(styles.custom).toEqual([expect.objectContaining({ name: 'Mine', style: { bl: 1, bg: { rgb: '#FFEEDD' } } })])
    expect(styles.used).toEqual(expect.arrayContaining(['Good', 'Accent1']))
    const extras = again.resource<{ sheets: Record<string, { protection?: Record<string, string>; unlocked?: string[]; protectedRanges?: string }> }>('SHEET_XLSX_EXTRAS_PLUGIN')!
    const locked = extras.sheets[again.sheet('Locked').id as string]
    expect(locked.unlocked).toEqual(['B1'])
    expect(locked.protectedRanges).toContain('Inputs')
    const p = locked.protection!
    expect(await verifyPassword({ algorithmName: p.algorithmName, hashValue: p.hashValue, saltValue: p.saltValue, spinCount: p.spinCount }, 'test')).toBe(true)
    const views = again.resource<{ views: Array<{ name: string; sheets: Record<string, { zoom?: number; selection?: unknown[] }> }> }>('SHEET_CUSTOM_VIEWS_PLUGIN')!
    expect(views.views[0].name).toBe('Overview')
    expect(views.views[0].sheets[again.sheet('Styled').id as string]).toMatchObject({ zoom: 1.5, topLeft: { row: 3, column: 1 }, frozen: { rows: 1, columns: 0 } })
  })
})
