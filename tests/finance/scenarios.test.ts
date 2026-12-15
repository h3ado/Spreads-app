import { IUndoRedoService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { blockLayout, generate, gridCases, newSet, readItem, scenarioNameProblem, statusFormula } from '../../src/finance/scenarios/model'
import { rewriteScenarioFunctions } from '../../src/finance/scenarios/rewrite'
import { ScenarioService } from '../../src/finance/scenarios/service'
import { ScenarioStore } from '../../src/finance/scenarios/store'
import { createRig as createWhatIfRig, type Rig as WhatIfRig } from '../whatif/helpers'

interface Rig extends WhatIfRig {
  scenarios: ScenarioService
  store: ScenarioStore
  unitId: string
  formula(cells: Record<string, string | number>, sheetId?: string): Promise<void>
  undoDepth(): number
  undo(): Promise<void>
  redo(): Promise<void>
}

let rig: Rig
afterEach(() => rig?.dispose())

function createRig(): Rig {
  const base = createWhatIfRig()
  const store = new ScenarioStore(base.injector)
  const scenarios = new ScenarioService(base.engine.univerAPI, store, base.service)
  const unitId = base.engine.univerAPI.getActiveWorkbook()!.getId()
  const undoRedo = base.injector.get(IUndoRedoService) as unknown as { _undoStacks: Map<string, unknown[]> }
  return {
    ...base,
    // The rig's what-if store keeps its name; this one is the scenario store.
    store: store as unknown as Rig['store'],
    scenarios,
    unitId,
    async formula(cells, sheetId = 's1') {
      const sheet = base.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(sheetId)!
      for (const [address, value] of Object.entries(cells)) sheet.getRange(address).setValue(value)
      await base.engine.set({})
    },
    undoDepth: () => undoRedo._undoStacks.get(unitId)?.length ?? 0,
    async undo() {
      await base.engine.univerAPI.undo()
      await base.engine.set({})
    },
    async redo() {
      await base.engine.univerAPI.redo()
      await base.engine.set({})
    },
    dispose() {
      store.dispose()
      base.dispose()
    },
  }
}

/**
 * A small NPV model on Sheet1:
 *   B1 Growth 5%, B2 Discount 10%, B3 Cash flow 100
 *   B5..B9: cash flows of years 1..5 = B3*(1+Growth)^(t-1); B10 NPV = NPV(Discount, B5:B9)
 */
async function npvModel(r: Rig): Promise<void> {
  await r.formula({ A1: 'Growth', B1: 0.05, A2: 'Discount rate', B2: 0.1, A3: 'Cash flow', B3: 100, A10: 'NPV' })
  for (let t = 1; t <= 5; t++) await r.formula({ [`A${4 + t}`]: `Year ${t}`, [`B${4 + t}`]: `=$B$3*(1+$B$1)^${t - 1}` })
  await r.formula({ B10: '=NPV(B2,B5:B9)' })
}

const npv = (growth: number, discount: number, flow = 100) => {
  let total = 0
  for (let t = 1; t <= 5; t++) total += (flow * (1 + growth) ** (t - 1)) / (1 + discount) ** t
  return total
}

describe('model', () => {
  it('reads back what it writes and drops what it cannot use', () => {
    const set = newSet('set-1', [{ name: 'Growth', value: 0.05 }])
    expect(readItem(JSON.parse(JSON.stringify(set)), 'set-1')).toEqual(set)
    expect(readItem({ kind: 'set', scenarios: [] }, 'x')).toBeNull()
    expect(readItem({ kind: 'set', scenarios: [{ id: 'a', name: 'A' }, { id: 'a', name: 'B' }], inputs: [{ name: 'G' }], values: { G: { a: 'x'.repeat(2000) } } }, 'x'))
      .toMatchObject({ scenarios: [{ id: 'a', name: 'A' }], values: { G: { a: null } } })
  })

  it('lays the block out with INDEX/MATCH live formulas and names', () => {
    const set = newSet('s', [{ name: 'Growth', value: 0.05 }, { name: 'Discount', value: 0.1 }])
    const layout = blockLayout(set, 'Scenario Inputs', 0, 0, 'Base')
    expect(layout.names).toEqual({
      active: "'Scenario Inputs'!$B$1",
      names: "'Scenario Inputs'!$B$3:$D$3",
      inputs: "'Scenario Inputs'!$A$4:$A$5",
      values: "'Scenario Inputs'!$B$4:$D$5",
    })
    expect(layout.cells.find((c) => c.row === 3 && c.column === 4)?.value).toBe('=INDEX($B4:$D4,MATCH($B$1,$B$3:$D$3,0))')
  })

  it('checks scenario names', () => {
    const set = newSet('s', [])
    expect(scenarioNameProblem(set, 'bull')).toMatch(/already/)
    expect(scenarioNameProblem(set, '12')).toMatch(/number/)
    expect(scenarioNameProblem(set, 'Stress')).toBeNull()
  })

  it('generates grid values', () => {
    expect(generate({ kind: 'steps', start: 0.02, step: 0.01, count: 3 }, null, 'g')).toEqual([0.02, 0.03, 0.04])
    expect(generate({ kind: 'around', percent: 0.2, count: 5 }, 10, 'g')).toEqual([8, 9, 10, 11, 12])
    expect(() => generate({ kind: 'steps', start: 0, step: 1, count: 51 }, null, 'g')).toThrow(/at most 50/)
    expect(gridCases([1, 2], [3, 4])).toEqual([[1, 3], [1, 4], [2, 3], [2, 4]])
  })

  it('writes a status formula that compares exact values', () => {
    expect(statusFormula([{ ref: '$B$1', value: 0.1 }, { ref: 'S!$C$2', value: 'x"y' }], 0)).toMatch(/^=IF\(IFERROR\(AND\(\$B\$1=0\.1,S!\$C\$2="x""y"\),FALSE\),"Up to date/)
  })

  it('rewrites SCENARIO() and SCENARIO.VALUE() for the engine only', () => {
    expect(rewriteScenarioFunctions('=SCENARIO()')).toBe('=__SCENARIO(Scenario_Active)')
    expect(rewriteScenarioFunctions('=scenario.value("Growth","Bull")*2')).toBe('=__SCENARIO.VALUE(Scenario_Active,Scenario_Names,Scenario_Inputs,Scenario_Values,"Growth","Bull")*2')
    expect(rewriteScenarioFunctions('="SCENARIO()"&MY.SCENARIO(1)')).toBe('="SCENARIO()"&MY.SCENARIO(1)')
  })
})

describe('live scenario set', () => {
  it('creates a set, inserts the block, links inputs and switches live with one undo step each', async () => {
    rig = createRig()
    await npvModel(rig)
    const { scenarios: svc, unitId } = rig
    const set = await svc.createSet(['B1', 'B2'], {}, unitId)
    // GROWTH is a function, so its label gets a suffix.
    expect(set.inputs.map((i) => i.name)).toEqual(['Growth_input', 'Discount_rate'])
    expect(set.scenarios.map((s) => s.name)).toEqual(['Base', 'Bull', 'Bear'])
    await svc.setValues({ Growth_input: { Bull: 0.08, Bear: 0.02 }, Discount_rate: { Bull: 0.09, Bear: 0.12 } }, unitId)
    const block = await svc.insertBlock('Inputs!A1', unitId)
    expect(block).toEqual({ sheetId: 's2', row: 0, column: 0 })
    await rig.engine.set({})
    expect(rig.get('B1', 's2')).toBe('Base')
    expect(rig.get('E4', 's2')).toBe(0.05)
    expect(rig.get('E5', 's2')).toBe(0.1)

    const depth = rig.undoDepth()
    await svc.linkInputs(undefined, unitId)
    expect(rig.undoDepth()).toBe(depth + 1)
    expect(rig.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!.getRange('B1').getFormula()).toBe('=Inputs!$E$4')
    expect(rig.get('B10') as number).toBeCloseTo(npv(0.05, 0.1), 9)

    await svc.switchTo('Bull', unitId)
    await rig.engine.set({})
    expect(rig.undoDepth()).toBe(depth + 2)
    expect(svc.activeScenario(unitId)).toBe('Bull')
    expect(rig.get('B1')).toBe(0.08)
    expect(rig.get('B10') as number).toBeCloseTo(npv(0.08, 0.09), 9)

    // The functions read the block through the engine.
    rig.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!.getRange('D1:D4')
      .setValues([['=SCENARIO()'], ['=SCENARIO.VALUE("Growth_input")'], ['=SCENARIO.VALUE("discount_rate","Bear")'], ['=SCENARIO.VALUE("Nope")']])
    await rig.engine.set({})
    expect([rig.get('D1'), rig.get('D2'), rig.get('D3'), rig.get('D4')]).toEqual(['Bull', 0.08, 0.12, '#N/A'])

    await rig.undo() // the four formulas
    await rig.undo() // the switch
    expect(svc.activeScenario(unitId)).toBe('Base')
    expect(rig.get('B10') as number).toBeCloseTo(npv(0.05, 0.1), 9)
    await rig.undo() // the link
    expect(rig.get('B1')).toBe(0.05)
    expect(rig.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!.getRange('B1').getFormula()).toBe('')
    expect(Object.keys(rig.store.primary(unitId)!.linked)).toEqual([])
    await rig.redo()
    expect(Object.keys(rig.store.primary(unitId)!.linked)).toEqual(['Growth_input', 'Discount_rate'])
  })
})
