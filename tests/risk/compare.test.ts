import { afterEach, describe, expect, it } from 'vitest'
import { buildDcf } from '../../src/finance/templates/dcf'
import { at, createRig, type Rig } from './helpers'

let rig: Rig
afterEach(() => rig?.dispose())

describe('scenario comparison', () => {
  it('matches the values seen by switching the sheet to each scenario', async () => {
    rig = createRig(buildDcf())
    const sheetId = 'dcf'
    const { service } = rig
    const save = (name: string, growth: number, margin: number, beta: number) => service.saveScenario(sheetId, {
      name, comment: '', cells: [{ row: 5, column: 2, value: growth }, { row: 6, column: 2, value: margin }, { row: 15, column: 2, value: beta }],
    }, undefined, rig.unitId)
    const bear = save('Bear', 0.02, 0.18, 1.4)
    save('Base', 0.08, 0.25, 1.1)
    const bull = save('Bull', 0.14, 0.3, 0.9)
    const results = [at('C56', sheetId), at('C52', sheetId), at('D56', sheetId)]

    const compared = await service.compareScenarios(sheetId, results, { scenarioIds: [bull.id, bear.id], chart: true }, rig.unitId)
    // The comparison never switched the sheet: inputs are still the template's.
    expect(rig.get('C6', sheetId)).toBe(0.08)

    // Now switch for real, scenario by scenario, and read the same cells.
    for (const [i, scenario] of [bear, bull].entries()) {
      service.showScenario(sheetId, scenario.id, rig.unitId)
      await rig.engine.set({})
      const manual = results.map((cell) => rig.get(`${String.fromCharCode(65 + cell.column)}${cell.row + 1}`, sheetId) as number)
      compared.values[i].forEach((value, j) => expect(value as number).toBeCloseTo(manual[j], 9))
    }

    // The report: only the picked scenarios, in the list's order, with a chart block under it.
    const sheet = rig.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(compared.sheetId)!.getSheet()
    const v = (row: number, column: number) => sheet.getCellRaw(row, column)?.v ?? null
    expect([v(2, 4), v(2, 5)]).toEqual(['Bear', 'Bull'])
    expect(compared.charts).toHaveLength(1)
    const chart = compared.charts[0]
    expect(chart).toMatchObject({ type: 'bar', subtype: 'clustered' })
    expect(v(chart.range.startRow, 1)).toBe('Scenario')
    expect(v(chart.range.startRow, 2)).toBe('SharePrice')
    expect([v(chart.range.startRow + 1, 1), v(chart.range.startRow + 2, 1)]).toEqual(['Bear', 'Bull'])
    expect(v(chart.range.startRow + 1, 2) as number).toBeCloseTo(compared.values[0][0] as number, 9)
  })
})
