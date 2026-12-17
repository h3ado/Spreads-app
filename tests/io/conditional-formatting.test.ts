import type { IWorkbookData } from '@univerjs/presets'
import ExcelJS from 'exceljs'
import { describe, expect, it } from 'vitest'
import type { UniverCfRule } from '../../src/io/xlsx/conditional-formatting'
import { exportWorkbook, hasOpenpyxl, importBytes, importFixture, openpyxl, readParts, roundTrip } from './helpers'

const RESOURCE = 'SHEET_CONDITIONAL_FORMATTING_PLUGIN'

function rulesOf(book: Awaited<ReturnType<typeof importFixture>>, sheet = 'CF'): UniverCfRule[] {
  return book.resource<Record<string, UniverCfRule[]>>(RESOURCE)?.[book.sheet(sheet).id as string] ?? []
}

/** Rules without their generated ids, for comparing two imports. */
const comparable = (rules: UniverCfRule[]) => rules.map(({ cfId: _id, ...rest }) => rest)

describe('conditional formatting import', () => {
  it('maps every rule type in priority order', async () => {
    const rules = rulesOf(await importFixture('conditional-formatting.xlsx'))
    const kinds = rules.map((r) => `${r.rule.type}/${(r.rule.subType as string) ?? ''}`)
    expect(kinds).toEqual([
      'highlightCell/number', 'highlightCell/number', 'highlightCell/text', 'highlightCell/duplicateValues',
      'highlightCell/rank', 'highlightCell/rank', 'highlightCell/average', 'highlightCell/average',
      'highlightCell/formula', 'colorScale/', 'colorScale/', 'dataBar/', 'iconSet/', 'iconSet/', 'iconSet/',
      'highlightCell/timePeriod', 'highlightCell/uniqueValues', 'highlightCell/text', 'highlightCell/text',
    ])
    expect(rules[0]).toMatchObject({ ranges: [{ startRow: 0, endRow: 9, startColumn: 0, endColumn: 0 }], stopIfTrue: false, rule: { operator: 'greaterThan', value: 20, style: { bg: { rgb: '#FFC7CE' }, cl: { rgb: '#9C0006' } } } })
    expect(rules[1]).toMatchObject({ stopIfTrue: true, rule: { operator: 'between', value: [-10, 10] } })
    expect(rules[2].rule).toMatchObject({ operator: 'containsText', value: 'apple', style: { bl: 1 } })
    expect(rules[4].rule).toMatchObject({ isBottom: false, isPercent: false, value: 3 })
    expect(rules[5].rule).toMatchObject({ isBottom: true, isPercent: true, value: 20 })
    expect(rules[6].rule).toMatchObject({ operator: 'greaterThan' })
    expect(rules[7].rule).toMatchObject({ operator: 'lessThan' })
    expect(rules[8].rule).toMatchObject({ value: '=MOD(E1,2)=0' })
    expect(rules[10].rule.config).toEqual([
      { index: 0, color: '#F8696B', value: { type: 'min' } },
      { index: 1, color: '#FFEB84', value: { type: 'percentile', value: 50 } },
      { index: 2, color: '#63BE7B', value: { type: 'max' } },
    ])
    expect(rules[11].rule).toMatchObject({ isShowValue: true, config: { min: { type: 'min' }, max: { type: 'max' }, positiveColor: '#638EC6' } })
    expect(rules[15].rule).toMatchObject({ operator: 'last7Days' })
    expect(rules[17].rule).toMatchObject({ operator: 'beginsWith', value: 'k' })
    expect(rules[18].rule).toMatchObject({ operator: 'containsBlanks' })
  })

  it('maps icon sets to Univer icons, best first, honouring reverse and show-icon-only', async () => {
    const rules = rulesOf(await importFixture('conditional-formatting.xlsx'))
    const arrows = rules[12].rule
    expect(arrows.isShowValue).toBe(true)
    expect(arrows.config).toEqual([
      { operator: 'greaterThanOrEqual', value: { type: 'percent', value: 67 }, iconType: '3Arrows', iconId: '0' },
      { operator: 'greaterThanOrEqual', value: { type: 'percent', value: 33 }, iconType: '3Arrows', iconId: '1' },
      { operator: 'lessThan', value: { type: 'percent', value: 33 }, iconType: '3Arrows', iconId: '2' },
    ])
    const rating = rules[13].rule
    expect(rating.isShowValue).toBe(false)
    // Reversed 5Rating: the highest values get the emptiest signal. Univer's 5Rating list runs from empty (0) to full (4).
    expect((rating.config as Array<{ iconId: string }>).map((c) => c.iconId)).toEqual(['0', '1', '2', '3', '4'])
    const lights = rules[14].rule
    expect((lights.config as Array<{ iconType: string; iconId: string }>).map((c) => c.iconId)).toEqual(['0', '1', '2', '3'])
  })

  it('reads a text rule without its text attribute (as ExcelJS writes it) from the rule formula', async () => {
    const workbook = new ExcelJS.Workbook()
    const sheet = workbook.addWorksheet('CF')
    sheet.getCell('A1').value = 'PASS'
    sheet.getCell('A2').value = 'FAIL'
    sheet.addConditionalFormatting({ ref: 'A1:A2', rules: [
      { type: 'containsText', operator: 'containsText', text: 'FAIL', priority: 1, style: { fill: { type: 'pattern', pattern: 'solid', bgColor: { argb: 'FFFFC7CE' } } } },
    ] })
    const bytes = new Uint8Array(await workbook.xlsx.writeBuffer())
    const [rule] = rulesOf(await importBytes('exceljs.xlsx', bytes))
    expect(rule.rule).toMatchObject({ subType: 'formula', value: '=NOT(ISERROR(SEARCH("FAIL",A1)))' })
  })
})

describe('conditional formatting export', () => {
  it('round-trips every rule unchanged', async () => {
    const first = await importFixture('conditional-formatting.xlsx')
    const second = await roundTrip(first)
    expect(comparable(rulesOf(second))).toEqual(comparable(rulesOf(first)))
    expect(second.exportReport.problems).toEqual([])
  })

  it('writes "show icon only" as showValue="0" (checked after Excel showed numbers)', async () => {
    const second = await roundTrip(await importFixture('conditional-formatting.xlsx'))
    const sheet = await (await readParts(second.bytes)).text('xl/worksheets/sheet1.xml')
    expect(sheet).toMatch(/<iconSet iconSet="5Rating" showValue="0" reverse="1">/)
  })

  it('writes data bars with their Excel 2010 extension and custom icon sets as x14 rules', async () => {
    const workbook = {
      sheetOrder: ['s'],
      sheets: { s: { id: 's', name: 'S', cellData: { 0: { 0: { v: -1, t: 2 } }, 1: { 0: { v: 5, t: 2 } } } } },
      resources: [{
        name: RESOURCE,
        data: JSON.stringify({
          s: [
            { cfId: 'a', stopIfTrue: false, ranges: [{ startRow: 0, endRow: 1, startColumn: 0, endColumn: 0 }], rule: { type: 'dataBar', isShowValue: false, config: { min: { type: 'num', value: -5 }, max: { type: 'max' }, isGradient: false, positiveColor: '#00FF00', nativeColor: '#FF0000' } } },
            {
              cfId: 'b', stopIfTrue: false, ranges: [{ startRow: 0, endRow: 1, startColumn: 1, endColumn: 1 }],
              rule: { type: 'iconSet', isShowValue: true, config: [
                { operator: 'greaterThanOrEqual', value: { type: 'num', value: 10 }, iconType: '3Flags', iconId: '0' },
                { operator: 'greaterThan', value: { type: 'num', value: 0 }, iconType: '3Stars', iconId: '1' },
                { operator: 'lessThanOrEqual', value: { type: 'num', value: 0 }, iconType: 'EMPTY_ICON_TYPE', iconId: '' },
              ] },
            },
          ],
        }),
      }],
    } as unknown as IWorkbookData
    const bytes = await exportWorkbook(workbook)
    const sheet = await (await readParts(bytes)).text('xl/worksheets/sheet1.xml')
    expect(sheet).toMatch(/<cfRule type="dataBar" priority="1"><dataBar showValue="0"><cfvo type="num" val="-5"\/><cfvo type="max"\/><color rgb="FF00FF00"\/><\/dataBar><extLst>/)
    expect(sheet).toContain('<x14:negativeFillColor rgb="FFFF0000"/>')
    expect(sheet).toContain('gradient="0"')
    expect(sheet).toMatch(/<x14:iconSet iconSet="3Stars" custom="1">/)
    expect(sheet).toContain('<x14:cfIcon iconSet="NoIcons" iconId="0"/>')
    const back = await importBytes('x.xlsx', bytes)
    const rules = back.resource<Record<string, UniverCfRule[]>>(RESOURCE)![back.workbook.sheetOrder![0]]
    expect(rules[0].rule).toMatchObject({ isShowValue: false, config: { min: { type: 'num', value: -5 }, isGradient: false, nativeColor: '#FF0000', positiveColor: '#00FF00' } })
    expect(rules[1].rule.config).toEqual([
      { operator: 'greaterThanOrEqual', value: { type: 'num', value: 10 }, iconType: '3Flags', iconId: '0' },
      { operator: 'greaterThan', value: { type: 'num', value: 0 }, iconType: '3Stars', iconId: '1' },
      { operator: 'lessThanOrEqual', value: { type: 'num', value: 0 }, iconType: 'EMPTY_ICON_TYPE', iconId: '' },
    ])
  })

  it.skipIf(!hasOpenpyxl)('is read by openpyxl with types, ranges and priorities', async () => {
    const { bytes } = await roundTrip(await importFixture('conditional-formatting.xlsx'))
    const result = openpyxl<Array<[string, string, number]>>(bytes, [
      'ws = openpyxl.load_workbook(path)["CF"]',
      'out = []',
      'for cf in ws.conditional_formatting:',
      '  for rule in cf.rules:',
      '    out.append([str(cf.sqref), rule.type, rule.priority])',
      'print(json.dumps(sorted(out, key=lambda r: r[2])))',
    ].join('\n'))
    expect(result.map((r) => r[1])).toEqual([
      'cellIs', 'cellIs', 'containsText', 'duplicateValues', 'top10', 'top10', 'aboveAverage', 'aboveAverage', 'expression',
      'colorScale', 'colorScale', 'dataBar', 'iconSet', 'iconSet', 'iconSet', 'timePeriod', 'uniqueValues', 'beginsWith', 'containsBlanks',
    ])
    expect(result[0]).toEqual(['A1:A10', 'cellIs', 1])
  })
})
