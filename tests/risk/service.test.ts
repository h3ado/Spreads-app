import { afterEach, describe, expect, it } from 'vitest'
import { ICommandService } from '@univerjs/presets'
import { readModel, type RiskModel } from '../../src/risk/model'
import { RISK_RESOURCE, SET_RISK_MODEL_MUTATION } from '../../src/risk/store'
import { keyedInfo } from '../../src/collab/ot/keyed'
import { FileReport } from '../../src/io/xlsx/report'
import { formulaFilter } from '../../src/io/xlsx/whatif'
import { at, createRig, type Rig } from './helpers'

let rig: Rig
afterEach(() => rig?.dispose())

const cellsOf = (rig: Rig, sheetId: string) => {
  const sheet = rig.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(sheetId)!.getSheet()
  return (row: number, column: number) => {
    const v = sheet.getCellRaw(row, column)?.v
    return v === undefined ? null : v
  }
}

describe('RISK.* functions', () => {
  it('return their mean in a normal recalculation', async () => {
    rig = createRig()
    await rig.formula({
      A1: '=RISK.NORMAL(100,15)',
      A2: '=RISK.LOGNORMAL(50,20)',
      A3: '=RISK.TRIANGULAR(2,5,11)',
      A4: '=RISK.UNIFORM(-3,7)',
      A5: '=RISK.PERT(0,3,12)',
      A6: '=RISK.DISCRETE({1,2,10},{2,1,1})',
      A7: '=RISK.NORMAL(0,-1)',
      A8: '=RISK.TRIANGULAR(5,1,2)',
      B1: 1, B2: 2, C1: 0.5, C2: 0.5,
      A9: '=RISK.DISCRETE(B1:B2,C1:C2)',
    })
    expect([1, 2, 3, 4, 5, 6, 9].map((r) => rig.get(`A${r}`))).toEqual([100, 50, 6, 2, 4, 3.5, 1.5])
    expect(rig.get('A7')).toBe('#NUM!')
    expect(rig.get('A8')).toBe('#NUM!')
  })

  it('draw in Monte Carlo trials, reproducibly, and the sheet keeps the mean', async () => {
    rig = createRig()
    await rig.formula({ A1: '=RISK.NORMAL(10,2)', A2: '=RISK.NORMAL(10,2)', B1: '=A1+A2' })
    expect(rig.risk.riskCells(rig.unitId)).toEqual([at('A1'), at('A2')])
    rig.risk.setModel({ ...readModel({}), outputs: [{ id: 'o', cell: at('B1') }], trials: 4000, seed: 5 }, rig.unitId)
    const result = await rig.risk.simulate({}, rig.unitId)
    const { mean, sd } = result.outputs[0].summary
    // Sum of two independent N(10, 2): N(20, 2√2).
    expect(mean).toBeCloseTo(20, 0)
    expect(Math.abs(sd - 2 * Math.SQRT2)).toBeLessThan(0.15)
    const again = await rig.risk.simulate({}, rig.unitId)
    expect(again.outputs[0].summary.mean).toBe(mean)
    const other = await rig.risk.simulate({ seed: 6 }, rig.unitId)
    expect(other.outputs[0].summary.mean).not.toBe(mean)
    expect(rig.get('A1')).toBe(10)
    expect(rig.get('B1')).toBe(20)
  })
})

describe('sensitivity', () => {
  it('ranks inputs by swing on a model with known derivatives', async () => {
    rig = createRig()
    // y = 3a + b² − 10c + 0·d at a=10, b=4, c=1, d=7. ±10%: a swings 3·2 = 6, b swings 4.4² − 3.6² = 6.4, c swings 10·0.2 = 2, d nothing.
    await rig.formula({ A1: 10, A2: 4, A3: 1, A4: 7, B1: '=3*A1+A2^2-10*A3+0*A4' })
    const result = await rig.risk.sensitivity({ output: at('B1'), inputs: [at('A4'), at('A3'), at('A2'), at('A1')].map((cell) => ({ cell })), spider: true }, rig.unitId)
    expect(result.base).toBe(36)
    expect(result.rows.map((row) => row.label)).toEqual(['A2', 'A1', 'A3', 'A4'])
    expect(result.rows.map((row) => row.swing)).toEqual([expect.closeTo(6.4, 10), 6, expect.closeTo(2, 10), 0])
    expect(result.rows[1]).toMatchObject({ low: 9, high: 11, outputLow: 33, outputHigh: 39 })
    // Explicit values and a percentage per input.
    const custom = await rig.risk.sensitivity({ output: at('B1'), inputs: [{ cell: at('A3'), low: 0, high: 3 }, { cell: at('A1'), percent: 0.5 }] }, rig.unitId)
    expect(custom.rows.map((row) => [row.label, row.swing])).toEqual([['A3', 30], ['A1', 30]])
    // The workbook is untouched and a report sheet was added with the tornado and spider charts.
    expect(rig.get('A1')).toBe(10)
    expect(result.report.charts.map((chart) => chart.type)).toEqual(['bar', 'line'])
    expect(result.report.charts[0]).toMatchObject({ overlap: 100, reverseCategories: true })
    const value = cellsOf(rig, result.sheetId)
    expect(value(5, 0)).toBe('Input')
    expect([value(7, 0), value(7, 4), value(7, 5), value(7, 6)]).toEqual(['A1', 33, 39, 6])
  })

  it('refuses inputs it cannot vary', async () => {
    rig = createRig()
    await rig.formula({ A1: 0, A2: 'text', B1: '=A1+1' })
    await expect(rig.risk.sensitivity({ output: at('B1'), inputs: [{ cell: at('A1') }] }, rig.unitId)).rejects.toThrow(/base value is 0/)
    await expect(rig.risk.sensitivity({ output: at('B1'), inputs: [{ cell: at('A2') }] }, rig.unitId)).rejects.toThrow(/must hold a number/)
    await expect(rig.risk.sensitivity({ output: at('A1'), inputs: [{ cell: at('B1') }] }, rig.unitId)).rejects.toThrow(/must contain a formula/)
  })
})

describe('Monte Carlo', () => {
  const model = (overrides: Partial<RiskModel> = {}): RiskModel => ({
    ...readModel({}),
    inputs: [
      { id: 'u', cell: at('A1'), distribution: { kind: 'uniform', min: 0, max: 10 } },
      { id: 'n', cell: at('A2'), distribution: { kind: 'normal', mean: 100, sd: 10 }, truncation: { lower: 90, upper: null } },
    ],
    outputs: [{ id: 'y', cell: at('B1'), threshold: 110 }, { id: 'z', cell: at('B2') }],
    trials: 3000,
    seed: 42,
    ...overrides,
  })

  it('simulates outputs through the scratch evaluator and writes the results', async () => {
    rig = createRig()
    await rig.formula({ A1: 5, A2: 100, B1: '=A1+A2', B2: '=IF(A1>5,1/0,A1)' })
    rig.risk.setModel(model({ rawTrials: true }), rig.unitId)
    let progressed = 0
    const result = await rig.risk.simulate({ onProgress: (done) => { progressed = done } }, rig.unitId)
    expect(result.completed).toBe(3000)
    expect(progressed).toBe(3000)
    // Inputs as sampled; the first output adds them up in every trial.
    const [u, n] = result.samples
    expect(Math.min(...n)).toBeGreaterThanOrEqual(90)
    const expected = Array.from(u, (value, t) => value + n[t]).reduce((a, b) => a + b, 0) / 3000
    expect(result.outputs[0].summary.mean).toBeCloseTo(expected, 9)
    expect(result.outputs[0].summary.above).toBeGreaterThan(0)
    // B2 is #DIV/0! whenever A1 > 5: about half the trials.
    expect(result.outputs[1].summary.errors).toBeGreaterThan(1300)
    expect(result.outputs[1].summary.errors).toBeLessThan(1700)
    expect(result.outputs[1].summary.max).toBeLessThanOrEqual(5)
    // The sheet itself still holds its values.
    expect(rig.get('A1')).toBe(5)
    expect(rig.get('B1')).toBe(105)
    // Results and raw trials sheets.
    const value = cellsOf(rig, result.sheetId)
    expect(value(0, 0)).toBe('Monte Carlo simulation')
    expect(result.report.charts.map((chart) => chart.type)).toEqual(['column', 'scatter', 'column', 'scatter'])
    const raw = cellsOf(rig, result.trialsSheetId!)
    expect([raw(0, 0), raw(0, 1), raw(1, 0), raw(1, 1), raw(3000, 0)]).toEqual(['Trial', 'A1', 1, u[0], 3000])
  })

  it('is reproducible with a seed and stops when cancelled', async () => {
    rig = createRig()
    await rig.formula({ A1: 5, A2: 100, B1: '=A1*A2', B2: '=A1' })
    rig.risk.setModel(model(), rig.unitId)
    const a = await rig.risk.simulate({}, rig.unitId)
    const b = await rig.risk.simulate({}, rig.unitId)
    expect(b.outputs[0].summary.percentiles).toEqual(a.outputs[0].summary.percentiles)
    let calls = 0
    const stopped = await rig.risk.simulate({ trials: 20_000, isCancelled: () => ++calls > 3 }, rig.unitId)
    expect(stopped.cancelled).toBe(true)
    expect(stopped.completed).toBeLessThan(20_000)
    expect(stopped.completed).toBeGreaterThan(0)
  })

  it('refuses a set-up it cannot run', async () => {
    rig = createRig()
    await expect(rig.risk.simulate({}, rig.unitId)).rejects.toThrow(/at least one uncertain input/)
    const bad = model({ correlations: [{ a: 'u', b: 'n', r: 1.5 }] })
    await expect(rig.risk.simulate({}, rig.unitId, bad)).rejects.toThrow(/between −1 and 1/)
  })

  it('saves the set-up in the workbook resource, undoably, with a unitId on the mutation', async () => {
    rig = createRig()
    const commands = rig.injector.get(ICommandService)
    const seen: Array<{ id: string; params: unknown }> = []
    const listener = commands.onCommandExecuted((command) => { if (command.id === SET_RISK_MODEL_MUTATION) seen.push(command as never) })
    rig.risk.setModel(model(), rig.unitId)
    listener.dispose()
    expect(seen).toHaveLength(1)
    expect((seen[0].params as { unitId: string }).unitId).toBe(rig.unitId)
    expect(keyedInfo({ id: SET_RISK_MODEL_MUTATION, params: seen[0].params } as never)?.key).toContain('risk.mutation.set-model')
    const snapshot = rig.engine.univerAPI.getActiveWorkbook()!.save()
    const saved = JSON.parse(snapshot.resources!.find((r) => r.name === RISK_RESOURCE)!.data)
    expect(readModel(saved)).toEqual(model())
    await commands.executeCommand('univer.command.undo')
    expect(rig.risk.model(rig.unitId).inputs).toEqual([])
  })
})

describe('xlsx export', () => {
  it('writes RISK.* formulas as their values, with a report line', () => {
    const report = new FileReport()
    const filter = formulaFilter(report)
    expect(filter('=RISK.NORMAL(1,2)*3')).toBeNull()
    expect(filter('=SUM(A1:A3)')).toBe('=SUM(A1:A3)')
    expect(report.items[0]).toMatchObject({ part: 'Formulas', severity: 'approximated' })
    expect(report.items[0].message).toMatch(/RISK\.\*/)
  })
})
