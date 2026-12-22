import type { ICellData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { CALCULATOR_TEMPLATES } from '../../src/workbook/templates/calculators'
import { book, col, dataBar, formulaIs, GOOD, rangeOf, sheet, textIs } from '../../src/workbook/templates/sheet-builder'
import { chart } from '../../src/workbook/templates/template-charts'

const resource = (data: ReturnType<typeof book>, name: string) => JSON.parse(data.resources!.find((r) => r.name === name)!.data) as Record<string, any>

/** What a template sheet can carry besides cells (src/workbook/templates/sheet-builder.ts). */
describe('template extras: dropdowns, tick boxes, conditional formats and charts', () => {
  it('reads A1 ranges and column letters', () => {
    expect(rangeOf('B5:D20')).toEqual({ startRow: 4, endRow: 19, startColumn: 1, endColumn: 3 })
    expect(rangeOf('AA3')).toEqual({ startRow: 2, endRow: 2, startColumn: 26, endColumn: 26 })
    expect([0, 25, 26, 33].map(col)).toEqual(['A', 'Z', 'AA', 'AH'])
  })

  it('writes data validation as Univer stores it: a JSON list or a range, tick boxes, whole numbers', () => {
    const data = book('T', [sheet('s1', 'S', { A1: 'x' }, {}, undefined, {
      lists: [['B2:B9', ['To do', 'Done']], ['C2:C9', '=$H$2:$H$9', false]],
      checks: ['D2:D9'],
      numbers: [['E2:E9', 1, 5]],
    })])
    const rules = resource(data, 'SHEET_DATA_VALIDATION_PLUGIN').s1
    expect(rules.map((r: { type: string }) => r.type)).toEqual(['list', 'list', 'checkbox', 'whole'])
    expect(rules[0]).toMatchObject({ formula1: '["To do","Done"]', showDropDown: true, errorStyle: 1, ranges: [{ startRow: 1, endRow: 8, startColumn: 1, endColumn: 1 }] })
    // A loose list warns (2) instead of refusing (1), and takes its items from a range.
    expect(rules[1]).toMatchObject({ formula1: '=$H$2:$H$9', errorStyle: 2 })
    expect(rules[3]).toMatchObject({ operator: 'between', formula1: '1', formula2: '5' })
    expect(new Set(rules.map((r: { uid: string }) => r.uid)).size).toBe(4)
  })

  it('writes conditional formats in priority order', () => {
    const data = book('T', [sheet('s1', 'S', { A1: 'x' }, {}, undefined, {
      formats: [textIs('A2:A9', 'Done', GOOD), formulaIs('A2:D9', '=$D2>3', { bl: 1 }), dataBar('B2:B9', '#63BE7B', 0, 1)],
    })])
    const rules = resource(data, 'SHEET_CONDITIONAL_FORMATTING_PLUGIN').s1
    expect(rules.map((r: { rule: { type: string; subType?: string } }) => r.rule.subType ?? r.rule.type)).toEqual(['text', 'formula', 'dataBar'])
    expect(rules[0]).toMatchObject({ cfId: 'cf-s1-1', stopIfTrue: false, rule: { operator: 'equal', value: 'Done', style: GOOD } })
    expect(rules[1].rule.value).toBe('=$D2>3')
    expect(rules[2].rule.config).toMatchObject({ min: { type: 'num', value: 0 }, max: { type: 'num', value: 1 }, positiveColor: '#63BE7B' })
  })

  it('places a chart at a cell, in pixels from the sheet\'s column widths', () => {
    const drawing = chart('s1', 'c1', 'column', 'A4:C10', 'Title', { at: 'D3', width: 400, height: 240 }, 'Alt text', { subtype: 'stacked', also: ['A20:C20'] })
    const data = book('T', [sheet('s1', 'S', { A1: 'x' }, { 0: 200, 1: 100 }, undefined, { drawings: [drawing] })])
    const placed = resource(data, 'SHEET_DRAWING_PLUGIN').s1
    expect(placed.order).toEqual(['c1'])
    // Row header 46 + A 200 + B 100 + C (default 88); column header 20 + two rows of 24.
    expect(placed.data.c1.transform).toMatchObject({ left: 434, top: 68, width: 400, height: 240 })
    expect(placed.data.c1).toMatchObject({ componentKey: 'sheet-chart', description: 'Alt text', subUnitId: 's1' })
    expect(placed.data.c1.axisAlignSheetTransform.from).toEqual({ column: 3, columnOffset: 0, row: 2, rowOffset: 0 })
    expect(placed.data.c1.data.spec).toMatchObject({ type: 'column', subtype: 'stacked', title: 'Title', source: { sheetId: 's1', range: { startRow: 3, endRow: 9, startColumn: 0, endColumn: 2 } }, extraRanges: [{ startRow: 19, endRow: 19, startColumn: 0, endColumn: 2 }] })
  })

  it('leaves resources out of a workbook whose sheets carry none', () => {
    expect(book('T', [sheet('s1', 'S', { A1: 'x' })]).resources).toBeUndefined()
  })
})

describe('Calculator templates', () => {
  it('has the six calculators, each a workbook with formulas and yellow inputs', () => {
    expect(CALCULATOR_TEMPLATES.map((t) => t.id)).toEqual(['compound', 'loan-compare', 'tip', 'units', 'dates', 'percent'])
    for (const t of CALCULATOR_TEMPLATES) {
      const data = t.build()
      const sheets = data.sheetOrder!.map((id) => data.sheets![id]!)
      const cells: ICellData[] = sheets.flatMap((s) => Object.values(s.cellData!).flatMap((row) => Object.values(row) as ICellData[]))
      expect(cells.filter((c) => c.f).length, t.id).toBeGreaterThan(5)
      expect(cells.some((c) => (c.s as { bg?: { rgb?: string } } | undefined)?.bg?.rgb === '#FFF2CC'), t.id).toBe(true)
      // No text that looks like a number (the "number stored as text" check would flag it).
      for (const c of cells) if (c.t === 1 && typeof c.v === 'string') expect(/^\s*[-+]?\d+(\.\d+)?\s*%?\s*$/.test(c.v), `${t.id}: "${c.v}"`).toBe(false)
    }
  })

  it('gives the compound interest sheet a year limit, a highlight for the chosen year and a chart', () => {
    const data = CALCULATOR_TEMPLATES[0].build()
    expect(resource(data, 'SHEET_DATA_VALIDATION_PLUGIN').compound[0]).toMatchObject({ type: 'whole', formula1: '1', formula2: '40' })
    expect(resource(data, 'SHEET_CONDITIONAL_FORMATTING_PLUGIN').compound[0].rule.value).toBe('=$A17=$B$7')
    expect(resource(data, 'SHEET_DRAWING_PLUGIN').compound.data['compound-chart'].data.spec).toMatchObject({ type: 'column', subtype: 'stacked', headers: true, categories: true })
  })

  it('takes the unit converter\'s dropdowns from its own table of units', () => {
    const data = CALCULATOR_TEMPLATES.find((t) => t.id === 'units')!.build()
    const rules = resource(data, 'SHEET_DATA_VALIDATION_PLUGIN').units
    expect(rules.every((r: { formula1: string }) => /^=\$F\$5:\$F\$\d+$/.test(r.formula1))).toBe(true)
  })
})
