import type { Injector } from '@univerjs/presets'
import { IUniverInstanceService, numfmt } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { applyNumberFormat, FINANCE_FORMATS, FORMAT_PRESETS, formatById } from '../../src/finance/format'
import { applyPresentationStyle, HEADER_FILL, isTotalLabel, planPresentationStyle, PRESENTATION_NUMBER } from '../../src/finance/presentation'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const show = (id: string, value: number) => numfmt.format(formatById(id)!.pattern, value).trim()

describe('presentation format presets', () => {
  it('have unique ids that do not clash with the quick buttons', () => {
    const ids = [...FINANCE_FORMATS, ...FORMAT_PRESETS].map((f) => f.id)
    expect(new Set(ids).size).toBe(ids.length)
  })

  it('scale thousands, millions and billions with parentheses and a dash for zero', () => {
    expect(show('thousands-k', 1_234_567)).toBe('1,235K')
    expect(show('thousands-k', -1_234_567)).toBe('(1,235K)')
    expect(show('thousands-k', 0)).toBe('-')
    expect(show('thousands-000s', 1_234_567)).toBe('1,235')
    expect(show('thousands-000s', -987_654)).toBe('(988)')
    expect(show('millions-m', 1_234_567)).toBe('1.2M')
    expect(show('millions-m', -1_234_567)).toBe('(1.2M)')
    expect(show('millions-plain', 45_600_000)).toBe('45.6')
    expect(show('billions-b', 1_234_567_890)).toBe('1.2B')
    expect(show('billions-b', 0)).toBe('-')
  })

  it('keeps positive digits aligned with parenthesised negatives (the _) pad)', () => {
    expect(numfmt.format(formatById('neg-black')!.pattern, 1234)).toBe('1,234 ')
    expect(numfmt.format(formatById('neg-black')!.pattern, -1234)).toBe('(1,234)')
  })

  it('negatives red or black, multiples, bps, signed percentages and ISO currency', () => {
    expect(show('neg-red', -1234)).toBe('(1,234)')
    expect(formatById('neg-red')!.pattern).toContain('[Red]')
    expect(formatById('neg-black')!.pattern).not.toContain('[Red]')
    expect(show('neg-black-1dp', -1234.56)).toBe('(1,234.6)')
    expect(show('multiple-x', 8.5)).toBe('8.5x')
    expect(show('multiple-x', -2)).toBe('(2.0x)')
    expect(show('bps', 25)).toBe('25 bps')
    expect(show('bps', -12)).toBe('-12 bps')
    expect(show('bps', 0)).toBe('0 bps')
    expect(show('pct-signed', 0.0525)).toBe('+5.3%')
    expect(show('pct-signed', -0.0525)).toBe('-5.3%')
    expect(show('pct-signed', 0)).toBe('0.0%')
    expect(show('iso-usd', 1234.5)).toBe('USD 1,234.50')
    expect(show('iso-eur', -1234.5)).toBe('(EUR 1,234.50)')
    expect(show('iso-jpy', 1234.4)).toBe('JPY 1,234')
    expect(show('iso-gbp', 0)).toBe('GBP -')
  })

  it('show blank cells as blank and text as typed (a format applies to numbers only)', () => {
    expect(numfmt.format(formatById('millions-m')!.pattern, 'Revenue')).toBe('Revenue')
  })
})

let engine: HeadlessEngine
afterEach(() => engine?.dispose())

function setup() {
  engine = createHeadlessEngine({ workbook: { id: 'pres', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'P&L', rowCount: 50, columnCount: 10 } } } })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  injector.get(IUniverInstanceService).focusUnit('pres')
  const workbook = engine.univerAPI.getActiveWorkbook()!
  const sheet = workbook.getSheetBySheetId('s1')!
  const style = (address: string) => {
    const { startRow, startColumn } = sheet.getRange(address).getRange()
    return workbook.getWorkbook().getStyles().getStyleByCell(sheet.getSheet().getCellRaw(startRow, startColumn))
  }
  return { injector, workbook, sheet, style }
}

describe('presentation style', () => {
  it('recognises total rows by their label', () => {
    expect(isTotalLabel('Total revenue')).toBe(true)
    expect(isTotalLabel('Subtotal')).toBe(true)
    expect(isTotalLabel('Revenue totals')).toBe(true)
    expect(isTotalLabel('Totally new')).toBe(false)
    expect(isTotalLabel('Revenue')).toBe(false)
  })

  it('plans header, totals and number formats without touching formatted cells', () => {
    const cells: Record<string, { v: unknown; n?: string }> = {
      '0:0': { v: 'Line' }, '0:1': { v: 'FY24' }, '0:2': { v: 'FY25' },
      '1:0': { v: 'Revenue' }, '1:1': { v: 1000 }, '1:2': { v: 0.12, n: '0.0%' },
      '2:0': { v: 'Costs' }, '2:1': { v: -400 }, '2:2': { v: -500 },
      '3:0': { v: 'Total' }, '3:1': { v: 600 }, '3:2': { v: 700 },
    }
    const plan = planPresentationStyle({
      cell: (r, c) => (cells[`${r}:${c}`] ? { v: cells[`${r}:${c}`].v as number } : null),
      style: (r, c) => (cells[`${r}:${c}`]?.n ? { n: { pattern: cells[`${r}:${c}`].n! } } : null),
    }, { startRow: 0, endRow: 3, startColumn: 0, endColumn: 2 })
    expect(plan.headerRow).toBe(0)
    expect(plan.totalRows).toEqual([3])
    expect(plan.cells[1][1].s).toMatchObject({ n: { pattern: PRESENTATION_NUMBER }, ff: 'Arial', fs: 10 })
    expect((plan.cells[1][2].s as { n?: unknown }).n).toBeUndefined()
    expect(plan.cells[0][1].s).toMatchObject({ bl: 1, bg: { rgb: HEADER_FILL } })
    expect(plan.cells[3][1].s).toMatchObject({ bl: 1, bd: { t: { s: 1 }, b: { s: 7 } } })
  })

  it('applies as one undo step, gridlines included', async () => {
    const { injector, sheet, style } = setup()
    await engine.set({ A1: 'Line', B1: 'FY24', A2: 'Revenue', B2: 1234567, A3: 'Costs', B3: -34567, A4: 'Total', B4: '=B2+B3' })
    sheet.getRange('A2').setFontWeight('bold')
    const result = applyPresentationStyle(injector, 'pres', 's1', { startRow: 0, endRow: 3, startColumn: 0, endColumn: 1 }, null)
    expect(result?.totalRows).toEqual([3])
    expect(style('B2')?.n?.pattern).toBe(PRESENTATION_NUMBER)
    expect(style('B1')?.bg?.rgb).toBe(HEADER_FILL)
    expect(style('B4')?.bd?.b?.s).toBe(7)
    expect(style('A2')?.bl).toBe(1)
    expect(style('A3')?.ff).toBe('Arial')
    expect(sheet.getSheet().getConfig().showGridlines).toBe(0)
    // Values and formulas stay.
    expect(sheet.getRange('B4').getFormula()).toBe('=B2+B3')
    await engine.univerAPI.undo()
    expect(style('B2')?.n).toBeFalsy()
    expect(style('B1')?.bg).toBeFalsy()
    expect(style('B4')?.bd?.b).toBeFalsy()
    expect(style('A2')?.bl).toBe(1)
    expect(sheet.getSheet().getConfig().showGridlines).not.toBe(0)
    await engine.univerAPI.redo()
    expect(style('B4')?.bd?.b?.s).toBe(7)
  })

  it('formats a selection with one undo step (Millions preset)', async () => {
    const { injector, sheet } = setup()
    await engine.set({ A1: 1_234_567 })
    applyNumberFormat(injector, 'pres', 's1', [sheet.getRange('A1').getRange()], formatById('millions-m')!.pattern)
    const cell = sheet.getSheet().getCell(0, 0)
    expect(numfmt.format(formatById('millions-m')!.pattern, cell?.v as number).trim()).toBe('1.2M')
    await engine.univerAPI.undo()
    expect(sheet.getRange('A1').getValue()).toBe(1_234_567)
  })
})
