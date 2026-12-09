/**
 * The ToolPak on a workbook: ranges read from the sheet, output written as
 * static values to a range (refusing to overwrite unless told) or a new
 * sheet, one undo step each.
 */
import { afterEach, describe, expect, it } from 'vitest'
import { OverwriteError } from '../../src/analysis/toolpak/service'
import { AnalysisError } from '../../src/analysis/workbook'
import { type AnalysisRig, createAnalysisRig } from './helpers'

let rig: AnalysisRig
afterEach(() => rig?.dispose())

async function data() {
  rig = createAnalysisRig()
  await rig.set({
    A1: 'Sales', B1: 'Ads',
    A2: 12, B2: 1, A3: 15, B3: 2, A4: 14, B4: 2.5, A5: 20, B5: 4, A6: 22, B6: 4.5, A7: '=A6+3', B7: 6,
  })
}

describe('ToolPak on a workbook', () => {
  it('writes Descriptive Statistics to a new sheet as values, one undo step', async () => {
    await data()
    const run = await rig.toolpak.run({ tool: 'descriptive', options: { input: 'A1:B7', labels: true, summary: true, confidence: 95 }, output: { kind: 'sheet', name: 'Stats' } })
    expect(run.grid.rows).toBe(15)
    const values = rig.sheetValues('Stats')
    expect(values[0].slice(0, 4)).toEqual(['Sales', null, 'Ads', null])
    expect(values[1][0]).toBe('Mean')
    // The formula cell's value (25) is read, not its text.
    expect(values[1][1]).toBeCloseTo((12 + 15 + 14 + 20 + 22 + 25) / 6, 12)
    expect(values[13]).toEqual(['Count', 6, 'Count', 6])
    expect(values[14][0]).toBe('Confidence Level(95.0%)')
    // Static values, not formulas.
    const sheet = rig.engine.univerAPI.getActiveWorkbook()!.getSheets().find((s) => s.getSheetName() === 'Stats')!
    expect(sheet.getRange('B2').getFormula()).toBe('')
    await rig.engine.univerAPI.undo()
    expect(rig.engine.univerAPI.getActiveWorkbook()!.getSheets().map((s) => s.getSheetName())).toEqual(['Model'])
  })

  it('writes Regression to an output range and refuses to overwrite data unless asked', async () => {
    await data()
    const request = { tool: 'regression' as const, options: { inputY: 'A1:A7', inputX: 'B1:B7', labels: true, residuals: true }, output: { kind: 'range' as const, ref: 'D1' } }
    const run = await rig.toolpak.run(request)
    expect(rig.get('D1')).toBe('SUMMARY OUTPUT')
    expect(rig.get('D17')).toBe('Intercept')
    expect(rig.get('D18')).toBe('Ads')
    expect(rig.get('E5')).toBeCloseTo(run.grid.get(4, 1)!.value as number, 14)
    await expect(rig.toolpak.run(request)).rejects.toThrow(OverwriteError)
    await expect(rig.toolpak.run(request)).rejects.toThrow('Output range will overwrite existing data. Press OK to overwrite data in range: $D$1')
    await rig.toolpak.run({ ...request, overwrite: true })
    await rig.engine.univerAPI.undo()
    expect(rig.get('D1')).toBe('SUMMARY OUTPUT')
    await rig.engine.univerAPI.undo()
    expect(rig.get('D1')).toBeNull()
  })

  it('writes Excel errors as error values', async () => {
    await data()
    await rig.toolpak.run({ tool: 'moving-average', options: { input: 'A2:A7', interval: 3 }, output: { kind: 'range', ref: 'H1' } })
    await rig.engine.set({})
    expect(rig.get('H1')).toBe('#N/A')
    expect(rig.get('H3')).toBeCloseTo((12 + 15 + 14) / 3, 12)
  })

  it('explains input problems in Excel\'s words', async () => {
    await data()
    await expect(rig.toolpak.run({ tool: 'descriptive', options: { input: 'A1:B7', labels: false } })).rejects.toThrow('Input range contains non-numeric data.')
    await expect(rig.toolpak.run({ tool: 'descriptive', options: { input: 'nowhere' } })).rejects.toThrow(AnalysisError)
  })
})
