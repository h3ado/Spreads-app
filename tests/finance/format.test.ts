import type { Injector } from '@univerjs/presets'
import { IUniverInstanceService, numfmt } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { applyNumberFormat, cellKind, colourByType, FINANCE_FORMATS, targetRanges, TYPE_COLOURS } from '../../src/finance/format'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

let engine: HeadlessEngine
afterEach(() => engine?.dispose())

function setup() {
  engine = createHeadlessEngine({
    workbook: {
      id: 'fmt',
      sheetOrder: ['s1', 's2'],
      sheets: { s1: { id: 's1', name: 'Model', rowCount: 100, columnCount: 20 }, s2: { id: 's2', name: 'Inputs', rowCount: 100, columnCount: 20 } },
    },
  })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  // Undo acts on the focused workbook; nothing focuses one without a UI.
  injector.get(IUniverInstanceService).focusUnit('fmt')
  const workbook = engine.univerAPI.getActiveWorkbook()!
  const sheet = workbook.getSheetBySheetId('s1')!
  const raw = (address: string) => {
    const { startRow, startColumn } = sheet.getRange(address).getRange()
    return sheet.getSheet().getCellRaw(startRow, startColumn)
  }
  const style = (address: string) => workbook.getWorkbook().getStyles().getStyleByCell(raw(address))
  const formulaOf = (row: number, column: number) => sheet.getRange(row, column).getFormula() || null
  return { injector, workbook, sheet, raw, style, formulaOf }
}

describe('finance number formats', () => {
  it('display as finance people expect', () => {
    const show = (id: string, value: number) => numfmt.format(FINANCE_FORMATS.find((f) => f.id === id)!.pattern, value)
    expect(show('thousands', 1_234_567)).toBe('1,235K')
    expect(show('millions', 1_234_567)).toBe('1.2M')
    expect(show('multiple', 8.5)).toBe('8.5x')
    expect(show('percent', 0.125)).toBe('12.5%')
    expect(show('negative-parens', -1234)).toBe('(1,234)')
    expect(show('accounting', -1234.5).replace(/\s+/g, '')).toBe('$(1,234.50)')
    expect(show('accounting-plain', 1234.5).trim()).toBe('1,234.50')
  })

  it('applies to every range of a selection as one undo step', async () => {
    const { injector, style, sheet } = setup()
    await engine.set({ A1: 1000, B2: 2000 })
    sheet.getRange('A1').setFontWeight('bold')
    const ranges = [sheet.getRange('A1:A2').getRange(), sheet.getRange('B2:C3').getRange()]
    expect(applyNumberFormat(injector, 'fmt', 's1', ranges, '#,##0,"K"')).toBe(6)
    expect(style('A1')?.n?.pattern).toBe('#,##0,"K"')
    expect(style('C3')?.n?.pattern).toBe('#,##0,"K"')
    // The rest of the style is kept.
    expect(style('A1')?.bl).toBe(1)
    await engine.univerAPI.undo()
    expect(style('A1')?.n).toBeFalsy()
    expect(style('B2')?.n).toBeFalsy()
    expect(style('A1')?.bl).toBe(1)
    await engine.univerAPI.redo()
    expect(style('B2')?.n?.pattern).toBe('#,##0,"K"')
  })
})

describe('colour by type', () => {
  it('tells inputs, formulas and links to other sheets apart', () => {
    expect(cellKind({ v: 5, t: 2 }, null)).toBe('input')
    expect(cellKind({ v: '5', t: 1 }, null)).toBeNull()
    expect(cellKind({ v: 'Revenue' }, null)).toBeNull()
    expect(cellKind({ v: 6 }, '=A1*2')).toBe('formula')
    expect(cellKind({ v: 6 }, '=Inputs!B2*2')).toBe('link')
    expect(cellKind({ v: 6 }, "='My Inputs'!B2")).toBe('link')
    expect(cellKind({ v: 6 }, '="a!b"&A1')).toBe('formula')
  })

  it('colours the sheet in one step and undoes in one step', async () => {
    const { injector, style, formulaOf, sheet } = setup()
    await engine.set({ A1: 'Revenue', B1: 100, B2: '=B1*1.1', B3: '=Inputs!A1+B2' })
    const ranges = targetRanges(sheet.getSheet(), [sheet.getRange('A1').getRange()])
    expect(ranges).toEqual([{ startRow: 0, startColumn: 0, endRow: 2, endColumn: 1 }])
    expect(colourByType(injector, 'fmt', 's1', ranges, formulaOf)).toEqual({ input: 1, formula: 1, link: 1 })
    expect(style('B1')?.cl?.rgb).toBe(TYPE_COLOURS.input)
    expect(style('B2')?.cl?.rgb).toBe(TYPE_COLOURS.formula)
    expect(style('B3')?.cl?.rgb).toBe(TYPE_COLOURS.link)
    expect(style('A1')?.cl).toBeFalsy()
    await engine.univerAPI.undo()
    for (const address of ['B1', 'B2', 'B3']) expect(style(address)?.cl, address).toBeFalsy()
    // Values and formulas are untouched by both.
    expect(engine.get('B1')).toBe(100)
    expect(formulaOf(2, 1)).toBe('=Inputs!A1+B2')
  })

  it('cuts whole columns to the used rows', () => {
    const { sheet } = setup()
    sheet.getRange('A1:B5').setValues([[1, 2], [1, 2], [1, 2], [1, 2], [1, 2]])
    expect(targetRanges(sheet.getSheet(), [{ startRow: 0, endRow: 99_999, startColumn: 0, endColumn: 0 }])).toEqual([{ startRow: 0, endRow: 4, startColumn: 0, endColumn: 0 }])
    expect(targetRanges(sheet.getSheet(), [{ startRow: 10, endRow: 30, startColumn: 3, endColumn: 4 }])).toEqual([{ startRow: 10, endRow: 30, startColumn: 3, endColumn: 4 }])
  })
})
