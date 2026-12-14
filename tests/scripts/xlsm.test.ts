import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { encodeFile, FileReport } from '../../src/io/index'
import { unbase64 } from '../../src/io/xlsx/scripts'
import { SCRIPTS_RESOURCE } from '../../src/scripts/model'
import { buildVbaProject, readVbaProject, visibleSource } from '../../src/scripts/vba/project'
import { importBytes, readParts } from '../io/helpers'

const vba = buildVbaProject([
  { name: 'ThisWorkbook', kind: 'workbook', code: '' },
  { name: 'Sheet1', kind: 'sheet', code: '' },
  { name: 'Module1', kind: 'standard', code: 'Sub Hello(): MsgBox "Hi": End Sub' },
])

function base64(bytes: Uint8Array): string {
  return Buffer.from(bytes).toString('base64')
}

const scripts = { version: 1, scripts: [{ id: 'script-1', name: 'Hello', language: 'javascript', source: 'console.log("<hi> & \'bye\'")' }] }
/** As an older or hostile file would carry it: the flag never survives export or import. */
const withFlag = { ...scripts, allowNetwork: true }

function workbook(): IWorkbookData {
  return {
    id: 'wb', appVersion: '1', locale: 'enUS' as never, styles: {}, name: 'Macro',
    sheetOrder: ['s1'],
    sheets: { s1: { id: 's1', name: 'Sheet1', cellData: { 0: { 0: { v: 'x', t: 1 } } } } as never },
    resources: [
      { name: 'SHEET_XLSX_EXTRAS_PLUGIN', data: JSON.stringify({ version: 1, sheets: {}, workbook: { vbaProject: base64(vba), workbookPr: { codeName: 'ThisWorkbook' } } }) },
      { name: SCRIPTS_RESOURCE, data: JSON.stringify(withFlag) },
    ],
  } as IWorkbookData
}

describe('.xlsm and scripts in Excel files', () => {
  it('writes the VBA project back into an .xlsm, with the macro-enabled content type', async () => {
    const report = new FileReport()
    const bytes = await encodeFile('xlsm', workbook(), { report })
    const parts = await readParts(bytes)
    const types = await parts.text('[Content_Types].xml')
    expect(types).toContain('application/vnd.ms-excel.sheet.macroEnabled.main+xml')
    expect(types).toContain('Extension="bin" ContentType="application/vnd.ms-office.vbaProject"')
    expect(await parts.text('xl/_rels/workbook.xml.rels')).toContain('relationships/vbaProject')
    expect(await parts.text('xl/workbook.xml')).toMatch(/<workbookPr[^>]*codeName="ThisWorkbook"/)
    expect(await parts.text('xl/worksheets/sheet1.xml')).toMatch(/<sheetPr[^>]*codeName="Sheet1"/)
    const zip = (await import('jszip')).default
    const bin = await (await zip.loadAsync(bytes)).file('xl/vbaProject.bin')!.async('uint8array')
    expect(Buffer.from(bin).equals(Buffer.from(vba))).toBe(true)
  })

  it('round-trips the VBA project and the scripts through export and import', async () => {
    const bytes = await encodeFile('xlsm', workbook())
    const imported = await importBytes('again.xlsm', bytes)
    const extras = imported.resource<{ workbook: { vbaProject?: string }; sheets: Record<string, { codeName?: string }> }>('SHEET_XLSX_EXTRAS_PLUGIN')!
    expect(Buffer.from(unbase64(extras.workbook.vbaProject!)).equals(Buffer.from(vba))).toBe(true)
    expect(extras.sheets['sheet-1']?.codeName).toBe('Sheet1')
    expect(imported.resource(SCRIPTS_RESOURCE)).toEqual(scripts)
    expect(imported.report.items.some((item) => /VBA project \(macros\) was kept/.test(item.message))).toBe(true)
    // The module source can still be read.
    const project = readVbaProject(unbase64(extras.workbook.vbaProject!))
    expect(visibleSource(project.modules.find((m) => m.name === 'Module1')!.source)).toContain('MsgBox "Hi"')
  })

  it('keeps scripts but leaves VBA out of an .xlsx, and says so', async () => {
    const report = new FileReport()
    const bytes = await encodeFile('xlsx', workbook(), { report })
    const parts = await readParts(bytes)
    expect(parts.paths).not.toContain('xl/vbaProject.bin')
    expect(await parts.text('[Content_Types].xml')).not.toContain('macroEnabled')
    expect(report.items.some((item) => item.part === 'Macros' && /left out/.test(item.message))).toBe(true)
    const imported = await importBytes('plain.xlsx', bytes)
    expect(imported.resource(SCRIPTS_RESOURCE)).toEqual(scripts)
  })

  it('writes the scripts as a custom XML part Excel keeps', async () => {
    const parts = await readParts(await encodeFile('xlsx', workbook()))
    const item = parts.paths.find((p) => /^customXml\/item\d+\.xml$/.test(p))!
    expect(await parts.text(item)).toContain('urn:spreadsheet-app:scripts')
    expect(parts.paths).toContain(item.replace('item', 'itemProps'))
    expect(await parts.text(item.replace('customXml/', 'customXml/_rels/') + '.rels')).toContain('customXmlProps')
  })
})
