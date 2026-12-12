import { afterEach, describe, expect, it } from 'vitest'
import { buildFlatSummary, buildSummary, changingCells, mergeScenarios, scenarioProblem, scenarioValue } from '../../src/whatif/scenarios'
import { WhatIfError } from '../../src/whatif/service'
import type { Scenario } from '../../src/whatif/state'
import { parseCellList, parseConstant, parseRef, formatRef } from '../../src/whatif/refs'
import { WHATIF_RESOURCE } from '../../src/whatif/store'
import { at, createRig, type Rig, UNIT } from './helpers'

let rig: Rig

afterEach(() => rig?.dispose())

const scenario = (name: string, cells: Array<[number, number, number]>, comment = ''): Scenario => ({
  id: name, name, comment, createdAt: 1, modifiedAt: 1, cells: cells.map(([row, column, value]) => ({ row, column, value })),
})

describe('scenario rules', () => {
  it('validates a draft', () => {
    const existing = [scenario('Base', [[0, 1, 1]])]
    const draft = { name: 'Best', comment: '', cells: [{ row: 0, column: 1, value: 2 }] }
    expect(scenarioProblem(draft, existing)).toBeNull()
    expect(scenarioProblem({ ...draft, name: '  ' }, existing)).toContain('Enter a name')
    expect(scenarioProblem({ ...draft, name: 'base' }, existing)).toContain('already exists')
    expect(scenarioProblem({ ...draft, name: 'base' }, existing, 'Base')).toBeNull()
    expect(scenarioProblem({ ...draft, cells: [] }, existing)).toContain('at least one changing cell')
    const many = Array.from({ length: 33 }, (_, i) => ({ row: i, column: 0, value: i }))
    expect(scenarioProblem({ ...draft, cells: many }, existing)).toContain('at most 32')
    expect(scenarioProblem({ ...draft, cells: many.slice(0, 32) }, existing)).toBeNull()
  })

  it('merges scenarios, renaming clashes after the source sheet', () => {
    let n = 0
    const merged = mergeScenarios([scenario('Base', [[0, 0, 1]])], [scenario('Base', [[0, 0, 5]]), scenario('Worst', [[0, 0, 9]])], 'Plan B', () => `new${++n}`, 99)
    expect(merged.map((item) => item.name)).toEqual(['Base', 'Base (Plan B)', 'Worst'])
    expect(merged.map((item) => item.id)).toEqual(['Base', 'new1', 'new2'])
    expect(merged[1].modifiedAt).toBe(99)
    expect(merged[1].cells).toEqual([{ row: 0, column: 0, value: 5 }])
  })

  it('lists changing cells once, in order of first use', () => {
    const list = [scenario('A', [[0, 1, 1], [1, 1, 2]]), scenario('B', [[1, 1, 3], [2, 1, 4]])]
    expect(changingCells(list)).toEqual([{ row: 0, column: 1 }, { row: 1, column: 1 }, { row: 2, column: 1 }])
    expect(scenarioValue(list[1], 0, 1)).toBeUndefined()
    expect(scenarioValue(list[1], 2, 1)).toBe(4)
  })

  it('lays out the summary like Excel', () => {
    const scenarios = [scenario('Best', [[0, 1, 10]]), scenario('Worst', [[0, 1, 1], [1, 1, 7]])]
    const cells = buildSummary({
      scenarios,
      changing: [{ row: 0, column: 1, label: 'Growth', current: 5 }, { row: 1, column: 1, label: '$B$2', current: 3 }],
      results: [{ label: 'Profit', current: 50, values: [100, 17] }],
    })
    const text = (row: number, column: number) => cells.find((cell) => cell.row === row && cell.column === column)
    expect(text(1, 1)?.value).toBe('Scenario Summary')
    expect([text(2, 3)?.value, text(2, 4)?.value, text(2, 5)?.value]).toEqual(['Current Values:', 'Best', 'Worst'])
    expect(text(3, 1)?.value).toBe('Changing Cells:')
    expect([text(4, 2)?.value, text(4, 3)?.value, text(4, 4)?.value, text(4, 5)?.value]).toEqual(['Growth', 5, 10, 1])
    // "Best" does not change B2, so it shows the current value and is not highlighted.
    expect(text(5, 4)).toMatchObject({ value: 3 })
    expect(text(5, 4)?.style).toBeUndefined()
    expect(text(5, 5)).toMatchObject({ value: 7, style: 'changed' })
    expect(text(6, 1)?.value).toBe('Result Cells:')
    expect([text(7, 2)?.value, text(7, 3)?.value, text(7, 4)?.value, text(7, 5)?.value]).toEqual(['Profit', 50, 100, 17])
    expect(String(text(8, 1)?.value)).toContain('Notes:')
  })

  it('lays out the flat report one row per scenario and result', () => {
    const cells = buildFlatSummary({
      scenarios: [scenario('Best', [[0, 1, 10]]), scenario('Worst', [[0, 1, 1]])],
      changing: [],
      results: [{ label: 'Profit', current: 0, values: [100, 17] }, { label: 'Tax', current: 0, values: [30, 5] }],
    })
    const rows = [0, 1, 2, 3, 4].map((row) => [0, 1, 2].map((column) => cells.find((cell) => cell.row === row && cell.column === column)?.value))
    expect(rows).toEqual([['Scenario', 'Result Cell', 'Value'], ['Best', 'Profit', 100], ['Best', 'Tax', 30], ['Worst', 'Profit', 17], ['Worst', 'Tax', 5]])
  })
})

describe('references typed into dialogs', () => {
  const sheets = [{ id: 's1', name: 'Sheet1' }, { id: 's2', name: 'My Inputs' }]
  it('parses cells and ranges, with and without a sheet', () => {
    expect(parseRef('$B$5', sheets, 's1')).toEqual({ sheetId: 's1', startRow: 4, endRow: 4, startColumn: 1, endColumn: 1 })
    expect(parseRef("='My Inputs'!A1:B2", sheets, 's1')).toEqual({ sheetId: 's2', startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 })
    expect(parseRef('sheet1!c3', sheets, 's2')?.sheetId).toBe('s1')
    expect(parseRef('Nowhere!A1', sheets, 's1')).toBeNull()
    expect(parseRef('hello', sheets, 's1')).toBeNull()
    expect(parseRef('', sheets, 's1')).toBeNull()
  })
  it('formats references back, naming the sheet only when it differs', () => {
    const range = { sheetId: 's2', startRow: 0, endRow: 0, startColumn: 1, endColumn: 1 }
    expect(formatRef(range, sheets, 's2')).toBe('$B$1')
    expect(formatRef(range, sheets, 's1')).toBe("'My Inputs'!$B$1")
  })
  it('flattens a list of references to cells', () => {
    expect(parseCellList('B1:B2, D4', sheets, 's1')).toEqual([at('B1'), at('B2'), at('D4')])
    expect(parseCellList('B1;B1', sheets, 's1')).toEqual([at('B1')])
    expect(parseCellList('B1, oops', sheets, 's1')).toBeNull()
  })
  it('reads typed constants', () => {
    expect(parseConstant('12.5')).toBe(12.5)
    expect(parseConstant('-1e3')).toBe(-1000)
    expect(parseConstant('5%')).toBe(0.05)
    expect(parseConstant('1,250')).toBe(1250)
    expect(parseConstant('TRUE')).toBe(true)
    expect(parseConstant('north')).toBe('north')
    expect(parseConstant('  ')).toBeNull()
  })
})

describe('scenarios on the formula engine', () => {
  async function model() {
    rig = createRig()
    // Units, price, cost -> revenue, profit.
    await rig.set({ B1: 100, B2: 20, B3: 12, B5: '=B1*B2', B6: '=B5-B1*B3' })
    const best = rig.service.saveScenario('s1', { name: 'Best', comment: 'strong demand', cells: [{ row: 0, column: 1, value: 150 }, { row: 1, column: 1, value: 22 }] })
    const worst = rig.service.saveScenario('s1', { name: 'Worst', comment: '', cells: [{ row: 0, column: 1, value: 60 }, { row: 2, column: 1, value: 14 }] })
    return { best, worst }
  }

  it('adds, edits and deletes scenarios, each as an undoable step', async () => {
    const { best, worst } = await model()
    expect(rig.service.scenarios('s1').map((item) => item.name)).toEqual(['Best', 'Worst'])
    expect(best.createdAt).toBeGreaterThan(0)
    const edited = rig.service.saveScenario('s1', { name: 'Best case', comment: 'x', cells: [{ row: 0, column: 1, value: 200 }] }, best.id)
    expect(edited.id).toBe(best.id)
    expect(edited.createdAt).toBe(best.createdAt)
    expect(rig.service.scenarios('s1')[0]).toMatchObject({ name: 'Best case', cells: [{ row: 0, column: 1, value: 200 }] })
    expect(() => rig.service.saveScenario('s1', { name: 'Worst', comment: '', cells: [{ row: 0, column: 1, value: 1 }] })).toThrow(WhatIfError)
    expect(rig.service.deleteScenario('s1', worst.id)).toBe(true)
    expect(rig.service.scenarios('s1')).toHaveLength(1)
    await rig.engine.univerAPI.undo()
    expect(rig.service.scenarios('s1').map((item) => item.name)).toEqual(['Best case', 'Worst'])
    await rig.engine.univerAPI.undo()
    expect(rig.service.scenarios('s1').map((item) => item.name)).toEqual(['Best', 'Worst'])
  })

  it('shows a scenario as one undoable step', async () => {
    const { best } = await model()
    expect(rig.service.showScenario('s1', best.id)).toBe(true)
    await rig.engine.set({})
    expect([rig.get('B1'), rig.get('B2'), rig.get('B3'), rig.get('B6')]).toEqual([150, 22, 12, 1500])
    await rig.engine.univerAPI.undo()
    await rig.engine.set({})
    expect([rig.get('B1'), rig.get('B2'), rig.get('B6')]).toEqual([100, 20, 800])
  })

  it('builds the summary sheet without switching the live sheet', async () => {
    await model()
    const sheetId = await rig.service.scenarioSummary('s1', [at('B5'), at('B6')])
    const workbook = rig.engine.univerAPI.getActiveWorkbook()!
    const summary = workbook.getSheetBySheetId(sheetId)!
    expect(summary.getSheetName()).toBe('Scenario Summary')
    const v = (address: string) => rig.get(address, sheetId)
    expect([v('B2'), v('D3'), v('E3'), v('F3')]).toEqual(['Scenario Summary', 'Current Values:', 'Best', 'Worst'])
    // Row 4 holds the comments; changing cells start in row 6.
    expect(v('E4')).toBe('strong demand')
    expect([v('C6'), v('D6'), v('E6'), v('F6')]).toEqual(['$B$1', 100, 150, 60])
    expect([v('C7'), v('D7'), v('E7'), v('F7')]).toEqual(['$B$2', 20, 22, 20])
    expect([v('C8'), v('D8'), v('E8'), v('F8')]).toEqual(['$B$3', 12, 12, 14])
    expect(v('B9')).toBe('Result Cells:')
    expect([v('C10'), v('D10'), v('E10'), v('F10')]).toEqual(['$B$5', 2000, 3300, 1200])
    expect([v('C11'), v('D11'), v('E11'), v('F11')]).toEqual(['$B$6', 800, 1500, 360])
    // The model was never changed to produce those numbers.
    expect([rig.get('B1'), rig.get('B2'), rig.get('B3'), rig.get('B6')]).toEqual([100, 20, 12, 800])
    // A second report gets its own sheet; the flat one is a plain table.
    const flatId = await rig.service.scenarioSummary('s1', [at('B6')], 'flat')
    expect(workbook.getSheetBySheetId(flatId)!.getSheetName()).toBe('Scenario PivotTable')
    expect([rig.get('A2', flatId), rig.get('B2', flatId), rig.get('C2', flatId)]).toEqual(['Best', '$B$6', 1500])
    expect(workbook.getSheetBySheetId(await rig.service.scenarioSummary('s1', []))!.getSheetName()).toBe('Scenario Summary 2')
  })

  it('labels cells with their defined names', async () => {
    await model()
    const workbook = rig.engine.univerAPI.getActiveWorkbook()!
    workbook.insertDefinedName('Units', 'Sheet1!$B$1')
    workbook.insertDefinedName('Profit', 'Sheet1!$B$6')
    const sheetId = await rig.service.scenarioSummary('s1', [at('B6')])
    expect(rig.get('C6', sheetId)).toBe('Units')
    expect(rig.get('C7', sheetId)).toBe('$B$2')
    expect(rig.get('C10', sheetId)).toBe('Profit')
  })

  it('merges scenarios from another sheet', async () => {
    await model()
    rig.service.saveScenario('s2', { name: 'Best', comment: '', cells: [{ row: 0, column: 1, value: 999 }] })
    expect(rig.service.mergeScenarios('s1', 's2')).toBe(1)
    expect(rig.service.scenarios('s1').map((item) => item.name)).toEqual(['Best', 'Worst', 'Best (Inputs)'])
    expect(rig.service.scenarios('s2')).toHaveLength(1)
    expect(() => rig.service.mergeScenarios('s2', 's1')).not.toThrow()
    await rig.engine.univerAPI.undo()
    await rig.engine.univerAPI.undo()
    expect(rig.service.scenarios('s1')).toHaveLength(2)
  })

  it('keeps changing cells on the same cells when rows are inserted or deleted', async () => {
    const { best, worst } = await model()
    const sheet = rig.engine.univerAPI.getActiveWorkbook()!.getActiveSheet()
    sheet.insertRowBefore(1)
    expect(rig.service.scenarios('s1')[0].cells).toEqual([{ row: 0, column: 1, value: 150 }, { row: 2, column: 1, value: 22 }])
    sheet.deleteRow(2)
    // A deleted changing cell is kept as #REF! (broken), not dropped, and the scenario refuses to run.
    expect(rig.service.scenarios('s1')[0].cells).toEqual([{ row: 0, column: 1, value: 150 }, { row: 2, column: 1, value: 22, broken: true }])
    expect(() => rig.service.showScenario('s1', best.id)).toThrow(/#REF!/)
    await expect(rig.service.compareScenarios('s1', [])).rejects.toThrow(/deleted cell/)
    await rig.engine.univerAPI.undo()
    expect(rig.service.scenarios('s1')[0].cells).toEqual([{ row: 0, column: 1, value: 150 }, { row: 2, column: 1, value: 22 }])
    await rig.engine.univerAPI.undo()
    expect(rig.service.scenarios('s1')).toEqual([best, worst])
    await rig.engine.univerAPI.redo()
    expect(rig.service.scenarios('s1')[0].cells).toEqual([{ row: 0, column: 1, value: 150 }, { row: 2, column: 1, value: 22 }])
    await rig.engine.univerAPI.redo()
    expect(rig.service.scenarios('s1')[0].cells[1].broken).toBe(true)
  })

  it('ignores inserts after its cells and on other sheets, follows inserted columns, and still compares', async () => {
    const { best, worst } = await model()
    const book = rig.engine.univerAPI.getActiveWorkbook()!
    book.getSheetBySheetId('s2')!.insertRowBefore(0)
    book.getSheetBySheetId('s1')!.insertRowBefore(10)
    expect(rig.service.scenarios('s1')).toEqual([best, worst])
    book.getSheetBySheetId('s1')!.insertColumnBefore(0)
    expect(rig.service.scenarios('s1')[1].cells).toEqual([{ row: 0, column: 2, value: 60 }, { row: 2, column: 2, value: 14 }])
    await rig.engine.set({})
    const result = await rig.service.compareScenarios('s1', [at('C6')])
    expect(result.values.map((row) => row[0])).toEqual([150 * 22 - 150 * 12, 60 * 20 - 60 * 14])
  })

  it('is saved in the workbook snapshot', async () => {
    const { best, worst } = await model()
    const resource = rig.engine.snapshot().resources?.find((item) => item.name === WHATIF_RESOURCE)
    expect(JSON.parse(resource!.data).scenarios.s1).toEqual([best, worst])
    expect(rig.store.get(UNIT).version).toBe(1)
  })
})
