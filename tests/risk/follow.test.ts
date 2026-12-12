import { afterEach, describe, expect, it } from 'vitest'
import { emptyModel, type RiskModel } from '../../src/risk/model'
import { at, createRig, type Rig } from './helpers'

let rig: Rig
afterEach(() => rig?.dispose())

function setup(): RiskModel {
  const model: RiskModel = {
    ...emptyModel(),
    trials: 50,
    inputs: [
      { id: 'a', cell: at('B2'), distribution: { kind: 'normal', mean: 10, sd: 1 } },
      { id: 'b', cell: at('B3'), distribution: { kind: 'uniform', min: 1, max: 3 } },
      { id: 'c', cell: at('A1', 's2'), distribution: { kind: 'uniform', min: 0, max: 1 } },
    ],
    outputs: [{ id: 'o', cell: at('B5') }],
    correlations: [{ a: 'a', b: 'b', r: 0.3 }],
  }
  return rig.risk.setModel(model, rig.unitId)
}

const sheet = (id = 's1') => rig.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(id)!
const cells = () => rig.risk.model(rig.unitId)

describe('Monte Carlo set-up follows the sheet', () => {
  it('moves with rows inserted above, inside and after', async () => {
    rig = createRig()
    await rig.formula({ B2: 10, B3: 2, B5: '=B2*B3' })
    setup()
    sheet().insertRowBefore(0)
    expect(cells().inputs.map((i) => i.cell)).toEqual([at('B3'), at('B4'), at('A1', 's2')])
    expect(cells().outputs[0].cell).toEqual(at('B6'))
    sheet().insertRowBefore(3) // between the two inputs
    expect(cells().inputs.map((i) => i.cell)).toEqual([at('B3'), at('B5'), at('A1', 's2')])
    sheet().insertRowBefore(20) // after everything
    expect(cells().outputs[0].cell).toEqual(at('B7'))
    sheet().insertColumnBefore(0)
    expect(cells().inputs[0].cell).toEqual(at('C3'))
    expect(cells().inputs[2].cell).toEqual(at('A1', 's2'))
    expect(cells().correlations).toEqual([{ a: 'a', b: 'b', r: 0.3 }])
    const result = await rig.risk.simulate({}, rig.unitId)
    expect(result.completed).toBe(50)
    // The output still multiplies the two inputs after the moves.
    expect(result.outputs[0].summary.mean).toBeGreaterThan(10)
  })

  it('marks a deleted cell broken, refuses to run, and undo/redo move it back and forth', async () => {
    rig = createRig()
    await rig.formula({ B2: 10, B3: 2, B5: '=B2*B3' })
    const saved = setup()
    sheet().deleteRow(2) // B3: input b
    expect(cells().inputs[1]).toMatchObject({ id: 'b', broken: true })
    expect(cells().outputs[0].cell).toEqual(at('B4'))
    await expect(rig.risk.simulate({}, rig.unitId)).rejects.toThrow(/deleted cell \(#REF!\)/)
    await rig.engine.univerAPI.undo()
    expect(cells()).toEqual(saved)
    await rig.engine.univerAPI.redo()
    expect(cells().inputs[1].broken).toBe(true)
    await rig.engine.univerAPI.undo()
    sheet().insertRowBefore(0)
    await rig.engine.univerAPI.undo()
    expect(cells()).toEqual(saved)
  })

  it('leaves other sheets alone, follows changes there, and survives saving', async () => {
    rig = createRig()
    await rig.formula({ B2: 10, B3: 2, B5: '=B2*B3' })
    setup()
    sheet('s2').insertRowBefore(0)
    expect(cells().inputs.map((i) => i.cell)).toEqual([at('B2'), at('B3'), at('A2', 's2')])
    sheet('s2').deleteRow(1)
    expect(cells().inputs[2].broken).toBe(true)
    expect(cells().inputs[0].broken).toBeUndefined()
    const resource = rig.engine.snapshot().resources?.find((item) => item.name === 'SHEET_RISK_PLUGIN')
    expect(JSON.parse(resource!.data).inputs[2].broken).toBe(true)
  })
})
