import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import type { UniverValidation } from '../../src/io/xlsx/validation'
import { exportWorkbook, hasOpenpyxl, importFixture, openpyxl, readParts, roundTrip } from './helpers'

const RESOURCE = 'SHEET_DATA_VALIDATION_PLUGIN'
type Book = Awaited<ReturnType<typeof importFixture>>
const rulesOf = (book: Book) => book.resource<Record<string, UniverValidation[]>>(RESOURCE)?.[book.sheet('Inputs').id as string] ?? []
const comparable = (rules: UniverValidation[]) => rules.map(({ uid: _uid, ...rest }) => rest)

describe('data validation', () => {
  it('imports every type with messages, alerts and list sources', async () => {
    const rules = rulesOf(await importFixture('validation.xlsx'))
    expect(rules.map((r) => r.type)).toEqual(['list', 'list', 'list', 'whole', 'decimal', 'date', 'decimal', 'textLength', 'custom', 'list'])
    expect(rules[0]).toMatchObject({ formula1: '["Yes","No","Maybe"]', allowBlank: true, showDropDown: true, showInputMessage: true, prompt: 'Pick one', promptTitle: 'Answer' })
    expect(rules[1]).toMatchObject({ formula1: '=Lists!$A$1:$A$4', errorStyle: 2, error: 'Not a region', errorTitle: 'Region', showErrorMessage: true })
    expect(rules[2]).toMatchObject({ formula1: '=Regions', showDropDown: false })
    expect(rules[3]).toMatchObject({ operator: 'between', formula1: '1', formula2: '10', errorStyle: 1 })
    expect(rules[4]).toMatchObject({ operator: 'greaterThan', formula1: '0.5', errorStyle: 0 })
    expect(rules[5]).toMatchObject({ operator: 'greaterThanOrEqual', formula1: '45292' })
    expect(rules[6]).toMatchObject({ operator: 'lessThan', formula1: '0.5', bizInfo: { excelType: 'time' } })
    expect(rules[7]).toMatchObject({ operator: 'lessThanOrEqual', formula1: '8', allowBlank: false })
    expect(rules[8]).toMatchObject({ formula1: '=AND(ISNUMBER(I1),I1>D1)', ranges: [{ startRow: 0, endRow: 4, startColumn: 8, endColumn: 8 }, { startRow: 0, endRow: 1, startColumn: 10, endColumn: 10 }] })
  })

  it('round-trips unchanged', async () => {
    const first = await importFixture('validation.xlsx')
    const second = await roundTrip(first)
    expect(comparable(rulesOf(second))).toEqual(comparable(rulesOf(first)))
  })

  it('exports a checkbox as a TRUE/FALSE list and reports it', async () => {
    const workbook = {
      sheetOrder: ['s'],
      sheets: { s: { id: 's', name: 'S', cellData: {} } },
      resources: [{ name: RESOURCE, data: JSON.stringify({ s: [{ uid: 'c', type: 'checkbox', ranges: [{ startRow: 0, endRow: 2, startColumn: 0, endColumn: 0 }] }] }) }],
    } as unknown as IWorkbookData
    const { FileReport } = await import('../../src/io/index')
    const report = new FileReport()
    const bytes = await exportWorkbook(workbook, report)
    const sheet = await (await readParts(bytes)).text('xl/worksheets/sheet1.xml')
    expect(sheet).toContain('<dataValidation type="list" sqref="A1:A3"><formula1>"TRUE,FALSE"</formula1></dataValidation>')
    expect(report.items.map((item) => item.message)).toContain('Checkboxes were exported as TRUE/FALSE dropdown lists')
  })

  it.skipIf(!hasOpenpyxl)('is read by openpyxl', async () => {
    const { bytes } = await roundTrip(await importFixture('validation.xlsx'))
    const result = openpyxl<Array<[string, string, string | null, string | null]>>(bytes, [
      'ws = openpyxl.load_workbook(path)["Inputs"]',
      'print(json.dumps([[dv.type, str(dv.sqref), dv.formula1, dv.errorStyle] for dv in ws.data_validations.dataValidation]))',
    ].join('\n'))
    expect(result[0]).toEqual(['list', 'A1:A5', '"Yes,No,Maybe"', null])
    expect(result[1]).toEqual(['list', 'B1:B5', 'Lists!$A$1:$A$4', 'warning'])
    expect(result[6]).toEqual(['time', 'G1:G5', '0.5', null])
  })
})
