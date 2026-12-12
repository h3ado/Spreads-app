/**
 * Feature references (Monte Carlo set-up, Solver model, scenarios) following a row
 * insert/delete in collaboration: the client that makes the change rewrites the
 * resource in the same step and sends it; the other client applies what it
 * receives and does not recompute (so nothing moves twice or is sent back).
 */
import { afterEach, describe, expect, it } from 'vitest'
import { SolverStore, SET_SOLVER_MODEL_MUTATION } from '../../src/analysis/store'
import { emptyModel as emptySolver } from '../../src/analysis/solver/model'
import { emptyModel, type RiskModel } from '../../src/risk/model'
import { RiskStore, SET_RISK_MODEL_MUTATION } from '../../src/risk/store'
import { SET_SCENARIOS_MUTATION } from '../../src/whatif/store'
import { WhatIfStore } from '../../src/whatif/store'
import type { LogEntry } from '../../src/collab/client'
import { createEngine, type Engine, Sim, type SimClient } from './sim'

const ROW = 1

interface Attached {
  risk: RiskStore
  solver: SolverStore
  whatif: WhatIfStore
}

let sim: Sim | null = null
let engines: Engine[] = []
let stores: Attached[] = []
afterEach(() => {
  sim?.dispose()
  stores.forEach((s) => [s.risk, s.solver, s.whatif].forEach((store) => store.dispose()))
  engines.forEach((engine) => engine.dispose())
  sim = null
  engines = []
  stores = []
})

function rig(): { sim: Sim; a: SimClient; b: SimClient } {
  engines = [createEngine(), createEngine()]
  stores = engines.map((engine) => ({ risk: new RiskStore(engine.injector), solver: new SolverStore(engine.injector), whatif: new WhatIfStore(engine.injector) }))
  sim = new Sim(engines)
  const [a, b] = sim.clients
  a.connect()
  b.connect()
  sim.settle()
  return { sim, a, b }
}

const at = (row: number, column = 1) => ({ sheetId: 's1', row, column })
const local = (client: SimClient, id: string, params: object) => {
  client.commands().syncExecuteCommand(id, params)
  client.replica.flushBatch()
}
const insertRows = (client: SimClient, row: number, count = 1) => client.run('sheet.command.insert-row', {
  unitId: client.unitId, subUnitId: 's1', direction: 0, range: { startRow: row, endRow: row + count - 1, startColumn: 0, endColumn: 11, rangeType: ROW },
})
const removeRows = (client: SimClient, row: number) => client.run('sheet.command.remove-row', {
  unitId: client.unitId, subUnitId: 's1', range: { startRow: row, endRow: row, startColumn: 0, endColumn: 11, rangeType: ROW },
})
const featureOps = (s: Sim) => s.store.log(s.docId).flatMap((entry: LogEntry) => entry.muts).filter((m: { id: string }) => /^(risk|analysis|whatif)\./.test(m.id))

describe('references follow rows in collaboration', () => {
  it('a remote insert moves the set-up once, and a remote delete marks it broken on both clients', async () => {
    const { sim, a, b } = rig()
    const model: RiskModel = { ...emptyModel(), inputs: [{ id: 'x', cell: at(4), distribution: { kind: 'normal', mean: 1, sd: 1 } }], outputs: [{ id: 'y', cell: at(8) }] }
    local(a, SET_RISK_MODEL_MUTATION, { unitId: a.unitId, model })
    local(a, SET_SOLVER_MODEL_MUTATION, { unitId: a.unitId, subUnitId: 's1', model: { ...emptySolver(), objective: '$B$9', variables: '$B$5:$B$6' } })
    local(a, SET_SCENARIOS_MUTATION, { unitId: a.unitId, subUnitId: 's1', scenarios: [{ id: 'sc', name: 'Up', comment: '', createdAt: 0, modifiedAt: 0, cells: [{ row: 4, column: 1, value: 2 }] }] })
    sim.settle()
    expect(featureOps(sim)).toHaveLength(3)

    await insertRows(a, 0, 2)
    sim.settle()
    for (const s of stores) {
      expect(s.risk.get(a.unitId).inputs[0].cell).toEqual(at(6))
      expect(s.risk.get(a.unitId).outputs[0].cell).toEqual(at(10))
      expect(s.solver.model(a.unitId, 's1')).toMatchObject({ objective: '$B$11', variables: '$B$7:$B$8' })
      expect(s.whatif.scenarios(a.unitId, 's1')[0].cells[0]).toEqual({ row: 6, column: 1, value: 2 })
    }
    // Only the inserting client sent the rewritten resources: one each.
    expect(featureOps(sim)).toHaveLength(6)

    await removeRows(b, 6)
    sim.settle()
    for (const s of stores) {
      expect(s.risk.get(a.unitId).inputs[0].broken).toBe(true)
      expect(s.risk.get(a.unitId).outputs[0].cell).toEqual(at(9))
      expect(s.solver.model(a.unitId, 's1')).toMatchObject({ objective: '$B$10', variables: '$B$7:$B$7' })
      expect(s.whatif.scenarios(a.unitId, 's1')[0].cells[0].broken).toBe(true)
    }
    expect(featureOps(sim)).toHaveLength(9)

    // Undo on the deleting client brings everything back for both.
    await b.run('univer.command.undo', {})
    sim.settle()
    for (const s of stores) {
      expect(s.risk.get(a.unitId).inputs[0]).toEqual({ id: 'x', cell: at(6), distribution: { kind: 'normal', mean: 1, sd: 1 } })
      expect(s.solver.model(a.unitId, 's1')).toMatchObject({ objective: '$B$11', variables: '$B$7:$B$8' })
    }
    expect(a.comparable()).toBe(b.comparable())
    expect(sim.reference(createEngine())).toBe(a.comparable())
  })
})
