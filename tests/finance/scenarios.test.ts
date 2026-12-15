import { IUndoRedoService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { blockLayout, generate, gridCases, newSet, readItem, scenarioNameProblem, statusFormula } from '../../src/finance/scenarios/model'
import { rewriteScenarioFunctions } from '../../src/finance/scenarios/rewrite'
import { ScenarioService } from '../../src/finance/scenarios/service'
import { ScenarioStore } from '../../src/finance/scenarios/store'
import { createRig as createWhatIfRig, type Rig as WhatIfRig } from '../whatif/helpers'

interface Rig extends WhatIfRig {
  scenarios: ScenarioService
  scenarioStore: ScenarioStore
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
    scenarioStore: store,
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
    expect(Object.keys(rig.scenarioStore.primary(unitId)!.linked)).toEqual([])
    await rig.redo()
    expect(Object.keys(rig.scenarioStore.primary(unitId)!.linked)).toEqual(['Growth_input', 'Discount_rate'])
  })
})

/** The NPV model with a linked Base/Bull/Bear set over growth and discount, the block on Inputs. */
async function linkedModel(): Promise<Rig> {
  const r = createRig()
  await npvModel(r)
  await r.scenarios.createSet(['B1', 'B2'], {}, r.unitId)
  await r.scenarios.setValues({ Growth_input: { Bull: 0.08, Bear: 0.02 }, Discount_rate: { Bull: 0.09, Bear: 0.12 } }, r.unitId)
  await r.scenarios.insertBlock('Inputs!A1', r.unitId)
  await r.scenarios.linkInputs(undefined, r.unitId)
  await r.engine.set({})
  return r
}

/** Every cell value of both sheets, to show a calculation changed nothing. */
function snapshot(r: Rig): string {
  const workbook = r.engine.univerAPI.getActiveWorkbook()!
  return JSON.stringify(['s1', 's2'].map((id) => workbook.getSheetBySheetId(id)!.getRange('A1:H12').getValues()))
}

describe('compare', () => {
  it('values every scenario with the scratch evaluator: no workbook change, no undo entry', async () => {
    rig = await linkedModel()
    const before = snapshot(rig)
    const depth = rig.undoDepth()
    const result = await rig.scenarios.compare(['B10', 'Growth_input'], rig.unitId)
    expect(result.scenarios).toEqual(['Base', 'Bull', 'Bear'])
    expect(result.outputs.map((o) => o.label)).toEqual(['NPV (Sheet1!B10)', 'Growth_input'])
    const expected = [[0.05, 0.1], [0.08, 0.09], [0.02, 0.12]].map(([g, d]) => npv(g, d))
    result.values[0].forEach((value, s) => expect(value as number).toBeCloseTo(expected[s], 9))
    expect(result.values[1]).toEqual([0.05, 0.08, 0.02])
    expect(snapshot(rig)).toBe(before)
    expect(rig.undoDepth()).toBe(depth)
    expect(rig.scenarios.activeScenario(rig.unitId)).toBe('Base')
  })

  it('matches switching for real, and writes a report with deltas as one undo step', async () => {
    rig = await linkedModel()
    const { result, sheetId } = await rig.scenarios.compareReport(['B10'], rig.unitId)
    const sheet = rig.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(sheetId)!
    const grid = sheet.getRange('A4:F5').getValues()
    expect(grid[0]).toEqual(['Output', 'Base', 'Bull', 'Bear', 'Bull vs Base', 'Bear vs Base'])
    expect(grid[1][4] as number).toBeCloseTo((result.values[0][1] as number) - (result.values[0][0] as number), 9)
    for (const [i, name] of ['Bull', 'Bear'].entries()) {
      await rig.scenarios.switchTo(name, rig.unitId)
      await rig.engine.set({})
      expect(rig.get('B10') as number).toBeCloseTo(result.values[0][i + 1] as number, 9)
    }
  })
})

describe('tornado', () => {
  it('orders inputs by swing with hand-checked numbers, draws its table, and goes out of date', async () => {
    rig = await linkedModel()
    const depth = rig.undoDepth()
    const result = await rig.scenarios.tornado({ output: 'B10', inputs: ['Growth_input', 'Discount_rate', 'B3'], percent: 0.1 }, rig.unitId)
    expect(rig.undoDepth()).toBe(depth + 1)
    // NPV of 100 growing 5%, discounted at 10%, over 5 years: 415.059127.
    expect(result.base as number).toBeCloseTo(415.059127, 5)
    expect(result.rows.map((row) => row.label)).toEqual(['Cash flow (Sheet1!B3)', 'Discount_rate', 'Growth_input'])
    const [flow, discount, growth] = result.rows
    expect(flow.swing).toBeCloseTo(83.011825, 5)
    expect(discount.outputLow as number).toBeCloseTo(426.261387, 5) // discount 9%
    expect(discount.outputHigh as number).toBeCloseTo(404.315020, 5) // discount 11%
    expect(discount.swing).toBeCloseTo(21.946367, 5)
    expect(growth.outputLow as number).toBeCloseTo(411.307386, 5) // growth 4.5%
    expect(growth.outputHigh as number).toBeCloseTo(418.845919, 5) // growth 5.5%
    // The table on its own sheet: changes from the base first (the chart's source), sorted.
    await rig.engine.set({})
    const sheet = rig.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(result.sheetId)!
    const table = sheet.getRange('A4:H7').getValues()
    expect(table[0]).toEqual(['Input', 'Change at low', 'Change at high', 'Low', 'High', 'Output at low', 'Output at high', 'Swing'])
    expect(table[2][1] as number).toBeCloseTo(11.202260, 5)
    expect(table[3][2] as number).toBeCloseTo(3.786792, 5)
    expect(rig.scenarios.tornadoStatus(result.id, rig.unitId)).toBe('up to date')
    // Changing an input (switching scenario) puts it out of date; Recompute brings it back.
    await rig.scenarios.switchTo('Bull', rig.unitId)
    await rig.engine.set({})
    expect(rig.scenarios.tornadoStatus(result.id, rig.unitId)).toBe('out of date')
    const again = await rig.scenarios.recomputeTornado(result.id, rig.unitId)
    await rig.engine.set({})
    expect(again.base as number).toBeCloseTo(npv(0.08, 0.09), 9)
    expect(rig.scenarios.tornadoStatus(result.id, rig.unitId)).toBe('up to date')
  })

  it('takes low and high from the scenarios when asked', async () => {
    rig = await linkedModel()
    const result = await rig.scenarios.tornado({ output: 'B10', inputs: [{ ref: 'Growth_input', mode: 'scenarios' }] }, rig.unitId)
    expect([result.rows[0].low, result.rows[0].high]).toEqual([0.02, 0.08])
    expect(result.rows[0].outputHigh as number).toBeCloseTo(npv(0.08, 0.1), 9)
  })
})

describe('two-way grid', () => {
  it('matches direct computation, changes nothing until written, and writes values with a colour-free headless fallback', async () => {
    rig = await linkedModel()
    const before = snapshot(rig)
    const depth = rig.undoDepth()
    const progress: number[] = []
    const result = await rig.scenarios.computeGrid({
      output: 'B10',
      rows: { input: 'Growth_input', generator: { kind: 'steps', start: 0.02, step: 0.02, count: 5 } },
      columns: { input: 'Discount_rate', generator: { kind: 'around', percent: 0.2, count: 5 } },
    }, { onProgress: (done) => progress.push(done) }, rig.unitId)
    expect(snapshot(rig)).toBe(before)
    expect(rig.undoDepth()).toBe(depth)
    expect(result.cancelled).toBe(false)
    expect(progress.at(-1)).toBe(25)
    expect(result.columnValues).toEqual([0.08, 0.09, 0.1, 0.11, 0.12])
    result.rowValues.forEach((g, r) => result.columnValues.forEach((d, c) => expect(result.values[r][c] as number).toBeCloseTo(npv(g, d), 9)))

    const written = await rig.scenarios.writeGrid(result, 'values', undefined, rig.unitId)
    expect(rig.undoDepth()).toBe(depth + 1)
    await rig.engine.set({})
    const sheet = rig.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(written.sheetId)!
    expect(sheet.getRange('B4:F4').getValues()[0]).toEqual([0.08, 0.09, 0.1, 0.11, 0.12])
    expect(sheet.getRange('A5:A9').getValues().map((row) => row[0])).toEqual([0.02, 0.04, 0.06, 0.08, 0.1])
    expect(sheet.getRange('D7').getValue() as number).toBeCloseTo(npv(0.06, 0.1), 9)
    expect(String(sheet.getRange('A2').getValue())).toMatch(/^Up to date \(computed /)
  })

  it('stops part-way when cancelled and writes nothing', async () => {
    rig = await linkedModel()
    let calls = 0
    const result = await rig.scenarios.computeGrid({
      output: 'B10',
      rows: { input: 'Growth_input', generator: { kind: 'steps', start: 0, step: 0.001, count: 50 } },
      columns: { input: 'Discount_rate', generator: { kind: 'steps', start: 0.05, step: 0.001, count: 50 } },
    }, { isCancelled: () => ++calls > 2 }, rig.unitId)
    expect(result.cancelled).toBe(true)
    expect(result.values.length).toBeLessThan(50)
    await expect(rig.scenarios.writeGrid(result, 'values', undefined, rig.unitId)).rejects.toThrow(/cancelled/)
  })

  it('writes a live data table that the what-if service keeps calculated', async () => {
    rig = await linkedModel()
    const result = await rig.scenarios.computeGrid({
      output: 'B10',
      rows: { input: 'Growth_input', generator: { kind: 'list', values: [0.03, 0.06] } },
      columns: { input: 'Discount_rate', generator: { kind: 'list', values: [0.08, 0.1] } },
    }, {}, rig.unitId)
    const written = await rig.scenarios.writeGrid(result, 'table', 'Sheet1!J1', rig.unitId)
    expect(rig.service.dataTables('s1', rig.unitId)).toHaveLength(1)
    await rig.service.tablesSettled(rig.unitId)
    await rig.engine.set({})
    expect(written.range).toEqual({ startRow: 0, endRow: 5, startColumn: 9, endColumn: 11 })
    expect(rig.get('K6') as number).toBeCloseTo(npv(0.06, 0.08), 9)
    expect(rig.get('L5') as number).toBeCloseTo(npv(0.03, 0.1), 9)
  })
})

describe('files', () => {
  it('saves the set in the .sheet resources and exports Excel <scenarios> on the selector, functions as values', async () => {
    rig = await linkedModel()
    rig.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!.getRange('D1').setValue('=SCENARIO.VALUE("Growth_input","Bull")')
    await rig.engine.set({})
    const data = rig.engine.univerAPI.getActiveWorkbook()!.save()
    const saved = JSON.parse(data.resources!.find((r) => r.name === 'SHEET_FIN_SCENARIOS_PLUGIN')!.data)
    expect(Object.values(saved.items as Record<string, { kind: string }>)[0].kind).toBe('set')

    const { exportWorkbook, importBytes, readParts } = await import('../io/helpers')
    const { FileReport } = await import('../../src/io/index')
    const report = new FileReport()
    const bytes = await exportWorkbook(data, report)
    const parts = await readParts(bytes)
    const inputs = await parts.text('xl/worksheets/sheet2.xml')
    expect(inputs).toMatch(/<scenarios[^>]*sqref="B1"/)
    expect(inputs).toContain('<scenario name="Bull" count="1"')
    expect(inputs).toContain('<inputCells r="B1" val="Bull"/>')
    const model = await parts.text('xl/worksheets/sheet1.xml')
    // INDEX/MATCH links stay formulas; SCENARIO.VALUE is written as its value.
    expect(model).toMatch(/<c r="B1"[^>]*><f>Inputs!\$E\$4<\/f>/)
    expect(model).toMatch(/<c r="D1"[^>]*><v>0.08<\/v>/)
    expect(report.items.some((item) => item.part === 'Scenarios')).toBe(true)

    const back = await importBytes('book.xlsx', bytes)
    const set = Object.values(back.resource<{ items: Record<string, { kind: string; inputs: unknown[] }> }>('SHEET_FIN_SCENARIOS_PLUGIN')!.items)[0]
    expect(set.inputs).toHaveLength(2)
    // The Excel scenarios written for the live set do not come back as Scenario Manager scenarios.
    expect(back.resource<{ scenarios: Record<string, unknown[]> }>('SHEET_WHATIF_PLUGIN')?.scenarios ?? {}).toEqual({})
  })
})

describe('managing the set', () => {
  it('rewrites the block on add, rename and delete, keeps links pointing at the Live column, and undoes each', async () => {
    rig = await linkedModel()
    const { scenarios: svc, unitId } = rig
    await svc.addScenario('Stress', 'Bear', unitId)
    await rig.engine.set({})
    expect(rig.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s2')!.getRange('A3:F3').getValues()[0]).toEqual(['Input', 'Base', 'Bull', 'Bear', 'Stress', 'Live'])
    // The Live column moved one to the right; the links followed.
    expect(rig.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!.getRange('B1').getFormula()).toBe('=Inputs!$F$4')
    await svc.switchTo('Stress', unitId)
    await rig.engine.set({})
    expect(rig.get('B10') as number).toBeCloseTo(npv(0.02, 0.12), 9)
    await svc.renameScenario('Stress', 'Downside', unitId)
    await rig.engine.set({})
    // The selector follows the rename, so the model still shows the same case.
    expect(svc.activeScenario(unitId)).toBe('Downside')
    expect(rig.get('B10') as number).toBeCloseTo(npv(0.02, 0.12), 9)
    await svc.deleteScenario('Downside', unitId)
    await rig.engine.set({})
    expect(svc.current(unitId)!.scenarios.map((s) => s.name)).toEqual(['Base', 'Bull', 'Bear'])
    expect(svc.activeScenario(unitId)).toBe('Base')
    await rig.undo()
    expect(svc.current(unitId)!.scenarios.map((s) => s.name)).toEqual(['Base', 'Bull', 'Bear', 'Downside'])
    expect(svc.activeScenario(unitId)).toBe('Downside')
  })

  it('adds and removes inputs; removing a linked input puts its Base value back', async () => {
    rig = await linkedModel()
    const { scenarios: svc, unitId } = rig
    await svc.addInputs(['B3'], unitId)
    expect(svc.current(unitId)!.inputs.map((i) => i.name)).toEqual(['Growth_input', 'Discount_rate', 'Cash_flow'])
    expect(svc.current(unitId)!.values.Cash_flow).toEqual({ s1: 100, s2: 100, s3: 100 })
    await svc.removeInput('Growth_input', unitId)
    await rig.engine.set({})
    const sheet = rig.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!
    expect(sheet.getRange('B1').getFormula()).toBe('')
    expect(rig.get('B1')).toBe(0.05)
    // Discount moved up a row in the block and its link followed.
    expect(sheet.getRange('B2').getFormula()).toBe('=Inputs!$E$4')
    await expect(svc.removeInput('Nope', unitId)).rejects.toThrow(/not an input/)
  })

  it('deletes the whole set in one step: links undone, block and names gone', async () => {
    rig = await linkedModel()
    const { scenarios: svc, unitId } = rig
    await svc.deleteSet(unitId)
    await rig.engine.set({})
    expect(rig.scenarioStore.primary(unitId)).toBeNull()
    expect(rig.engine.univerAPI.getActiveWorkbook()!.getDefinedName('Scenario_Active')).toBeNull()
    expect(rig.get('A1', 's2')).toBeNull()
    expect(rig.get('B1')).toBe(0.05)
    await rig.undo()
    expect(rig.scenarioStore.primary(unitId)).not.toBeNull()
    expect(rig.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!.getRange('B1').getFormula()).toBe('=Inputs!$E$4')
  })

  it('compare can also add a notebook page, in the same undo step', async () => {
    rig = await linkedModel()
    const { NotebookStore } = await import('../../src/notebook/store')
    const notebooks = new NotebookStore(rig.injector)
    const depth = rig.undoDepth()
    const { notebookId } = await rig.scenarios.compareReport(['B10'], rig.unitId, undefined, { notebook: true })
    expect(rig.undoDepth()).toBe(depth + 1)
    const notebook = notebooks.get(rig.unitId).notebooks.find((nb) => nb.id === notebookId)!
    expect(notebook.blocks.map((b) => b.type)).toEqual(['text', 'range'])
    expect((notebook.blocks[1] as { ref: string }).ref).toBe("'Scenario Compare'!A4:F5")
    notebooks.dispose()
  })

  it('keys its mutation per item for collaboration', async () => {
    const { keyedInfo } = await import('../../src/collab/ot/keyed')
    expect(keyedInfo({ id: 'finance.scenarios.mutation.set', params: { unitId: 'u', id: 'set-1', value: null } } as never)?.key).toBe('finance.scenarios.mutation.set::set-1')
  })
})
