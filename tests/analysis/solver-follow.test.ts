/** Solver models follow inserted/deleted rows and columns and renamed sheets, in the same undo step. */
import { afterEach, describe, expect, it } from 'vitest'
import { emptyModel, type SolverModel } from '../../src/analysis/solver/model'
import { SolverStatus } from '../../src/analysis/solver/problem'
import { type AnalysisRig, createAnalysisRig } from './helpers'

let rig: AnalysisRig
afterEach(() => rig?.dispose())

async function sheet() {
  rig = createAnalysisRig()
  await rig.set({
    B2: 100, C2: 100, D2: 100,
    B3: 1, C3: 1, D3: 0, E3: 450, F3: '=SUMPRODUCT($B$2:$D$2,B3:D3)',
    B4: 1, C4: 0, D4: 0, E4: 250, F4: '=SUMPRODUCT($B$2:$D$2,B4:D4)',
    B5: 2, C5: 2, D5: 1, E5: 800, F5: '=SUMPRODUCT($B$2:$D$2,B5:D5)',
    B6: 1, C6: 1, D6: 0, E6: 450, F6: '=SUMPRODUCT($B$2:$D$2,B6:D6)',
    B7: 2, C7: 1, D7: 1, E7: 600, F7: '=SUMPRODUCT($B$2:$D$2,B7:D7)',
    B8: 75, C8: 50, D8: 35,
    F9: '=SUMPRODUCT(B2:D2,B8:D8)',
  })
}

const model = (): SolverModel => ({
  ...emptyModel(),
  objective: '$F$9',
  variables: '$B$2:$D$2',
  constraints: [{ left: '$F$3:$F$7', relation: '<=', right: '$E$3:$E$7' }, { left: 'Model!$B$2', relation: '>=', right: '10' }],
  method: 'simplex',
})

const ws = () => rig.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!
const stored = () => rig.store.model('book', 's1')!

describe('Solver model references', () => {
  it('move with rows inserted above, inside and after, and still solve', async () => {
    await sheet()
    rig.store.setModel('book', 's1', model())
    ws().insertRowBefore(0)
    expect(stored().objective).toBe('$F$10')
    expect(stored().variables).toBe('$B$3:$D$3')
    expect(stored().constraints[0]).toEqual({ left: '$F$4:$F$8', relation: '<=', right: '$E$4:$E$8' })
    expect(stored().constraints[1]).toEqual({ left: 'Model!$B$3', relation: '>=', right: '10' })
    ws().insertRowBefore(5) // inside the constraint ranges: they grow
    expect(stored().constraints[0]).toEqual({ left: '$F$4:$F$9', relation: '<=', right: '$E$4:$E$9' })
    expect(stored().objective).toBe('$F$11')
    // (an empty constraint row is an error value to Solver, as in Excel; take it out again)
    await rig.engine.univerAPI.undo()
    expect(stored().constraints[0]).toEqual({ left: '$F$4:$F$8', relation: '<=', right: '$E$4:$E$8' })
    ws().insertRowBefore(40) // after everything
    expect(stored().objective).toBe('$F$10')
    ws().insertColumnBefore(0)
    expect(stored().variables).toBe('$C$3:$E$3')
    await rig.engine.set({})
    const outcome = await rig.solver.solve(stored())
    expect(outcome.result.status).toBe(SolverStatus.Optimal)
    expect(outcome.result.x.map((v) => Math.round(v))).toEqual([200, 200, 0])
  })

  it('shows #REF! for a deleted single cell, refuses to solve, and undo/redo restore', async () => {
    await sheet()
    rig.store.setModel('book', 's1', model())
    ws().deleteRow(8) // row 9: the objective
    expect(stored().objective).toBe('#REF!')
    expect(stored().variables).toBe('$B$2:$D$2')
    await expect(rig.solver.solve(stored())).rejects.toThrow(/#REF!\) in Set Objective/)
    await rig.engine.univerAPI.undo()
    expect(stored()).toEqual(model())
    await rig.engine.univerAPI.redo()
    expect(stored().objective).toBe('#REF!')
    await rig.engine.univerAPI.undo()
    ws().deleteRows(3, 2) // inside the constraint range: it shrinks
    expect(stored().constraints[0]).toEqual({ left: '$F$3:$F$5', relation: '<=', right: '$E$3:$E$5' })
    expect(stored().objective).toBe('$F$7')
  })

  it('follows a renamed sheet', async () => {
    await sheet()
    rig.store.setModel('book', 's1', model())
    ws().setName('Plan 2')
    expect(stored().constraints[1].left).toBe("'Plan 2'!$B$2")
    await rig.engine.univerAPI.undo()
    expect(stored().constraints[1].left).toBe('Model!$B$2')
  })
})
