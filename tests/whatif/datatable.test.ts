import type { Injector } from '@univerjs/presets'
import { CommandType, ICommandService, IUndoRedoService, IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { columnName, parseRange } from '../../src/io/a1'
import { arrangeResults, dataTableProblem, type DataTable, interiorOf, planTable, tableAt, tableFormulaText } from '../../src/whatif/datatable'
import type { CellValue } from '../../src/whatif/refs'
import { WhatIfError, WhatIfService } from '../../src/whatif/service'
import { WhatIfStore, WHATIF_RESOURCE } from '../../src/whatif/store'
import { createHeadlessEngine } from '../parity/engine'
import { at, createRig, type Rig, UNIT } from './helpers'

let rig: Rig

afterEach(() => rig?.dispose())

const range = (text: string) => parseRange(text)!
const address = (row: number, column: number) => `${columnName(column)}${row + 1}`

/** Creates a table and waits until its interior has been calculated. */
async function createTable(text: string, inputs: { row?: string; column?: string }, sheetId = 's1'): Promise<DataTable> {
  const table = rig.service.createDataTable(sheetId, {
    range: range(text),
    ...(inputs.row ? { rowInput: at(...split(inputs.row)) } : {}),
    ...(inputs.column ? { columnInput: at(...split(inputs.column)) } : {}),
  })
  await rig.service.tablesSettled()
  await rig.engine.set({})
  return table
}

/** `Inputs!B2` -> ['B2', 's2']; a bare address is on the first sheet. */
function split(ref: string): [string, string] {
  const [sheet, cell] = ref.includes('!') ? ref.split('!') : ['Sheet1', ref]
  return [cell, sheet === 'Inputs' ? 's2' : 's1']
}

/** What a formula cell shows after typing `values` into the input cells by hand; everything is put back afterwards. */
async function byHand(formula: string, values: Array<[string, CellValue]>): Promise<CellValue> {
  const saved = values.map(([ref]) => [ref, rig.get(...split(ref))] as const)
  for (const [ref, value] of values) await rig.set({ [split(ref)[0]]: value }, split(ref)[1])
  const result = rig.get(formula)
  for (const [ref, value] of saved) await rig.set({ [split(ref)[0]]: value }, split(ref)[1])
  return result
}

function expectSame(actual: CellValue, expected: CellValue): void {
  if (typeof expected === 'number') expect(actual).toBeCloseTo(expected, 9)
  else expect(actual).toBe(expected)
}

describe('data table layout', () => {
  const read = (cells: Record<string, CellValue>) => (row: number, column: number) => cells[address(row, column)] ?? null

  it('plans a two-variable table: every pairing of the top row with the left column', () => {
    const table: DataTable = { id: 't', range: range('A1:C3'), rowInput: at('F1'), columnInput: at('F2') }
    const plan = planTable('s1', table, read({ B1: 10, C1: 20, A2: 1, A3: 2 }))
    expect(plan.inputs).toEqual([at('F1'), at('F2')])
    expect(plan.targets).toEqual([at('A1')])
    expect(plan.cases).toEqual([[10, 1], [20, 1], [10, 2], [20, 2]])
    expect(arrangeResults(table, plan, [[11], [21], [12], [22]])).toEqual([[11, 21], [12, 22]])
  })

  it('plans a column-oriented table: values down the side, formulas across the top', () => {
    const table: DataTable = { id: 't', range: range('A1:C4'), columnInput: at('F2') }
    const plan = planTable('s1', table, read({ A2: 1, A3: 2, A4: 3 }))
    expect(plan.inputs).toEqual([at('F2')])
    expect(plan.targets).toEqual([at('B1'), at('C1')])
    expect(plan.cases).toEqual([[1], [2], [3]])
    expect(arrangeResults(table, plan, [[1, 10], [2, 20], [3, 30]])).toEqual([[1, 10], [2, 20], [3, 30]])
  })

  it('plans a row-oriented table: values across the top, formulas down the side', () => {
    const table: DataTable = { id: 't', range: range('A1:D3'), rowInput: at('F1') }
    const plan = planTable('s1', table, read({ B1: 1, C1: 2, D1: 3 }))
    expect(plan.targets).toEqual([at('A2'), at('A3')])
    expect(plan.cases).toEqual([[1], [2], [3]])
    expect(arrangeResults(table, plan, [[1, 10], [2, 20], [3, 30]])).toEqual([[1, 2, 3], [10, 20, 30]])
  })

  it('leaves cells of a cancelled run undefined', () => {
    const table: DataTable = { id: 't', range: range('A1:C3'), rowInput: at('F1'), columnInput: at('F2') }
    const plan = planTable('s1', table, () => 0)
    expect(arrangeResults(table, plan, [[1], [2], [3]])).toEqual([[1, 2], [3, undefined]])
  })

  it('rejects tables that cannot work', () => {
    const good = { range: range('A1:C4'), columnInput: at('F2') }
    expect(dataTableProblem('s1', good, [])).toBeNull()
    expect(dataTableProblem('s1', { range: range('A1:A4'), columnInput: at('F2') }, [])).toContain('Selection is not valid')
    expect(dataTableProblem('s1', { range: range('A1:C4') }, [])).toBe('Input cell reference is not valid.')
    expect(dataTableProblem('s1', { range: range('A1:C4'), columnInput: at('B2') }, [])).toBe('Input cell reference is not valid.')
    expect(dataTableProblem('s1', { range: range('A1:C4'), rowInput: at('F2'), columnInput: at('F2') }, [])).toBe('Input cell reference is not valid.')
    // An input cell at the same address on another sheet is fine.
    expect(dataTableProblem('s1', { range: range('A1:C4'), columnInput: at('B2', 's2') }, [])).toBeNull()
    expect(dataTableProblem('s1', { range: range('B2:E6'), columnInput: at('H1') }, [{ id: 'x', ...good }])).toBe('Cannot change part of a data table.')
  })

  it('knows which cells belong to a table', () => {
    const table: DataTable = { id: 't', range: range('B2:D5'), rowInput: at('F1'), columnInput: at('F2') }
    expect(interiorOf(table.range)).toEqual(range('C3:D5'))
    expect(tableAt([table], 2, 2)).toBe(table)
    expect(tableAt([table], 1, 2)).toBeNull()
    expect(tableAt([table], 2, 1)).toBeNull()
    expect(tableFormulaText(table, (cell) => address(cell.row, cell.column))).toBe('{=TABLE(F1,F2)}')
  })
})

describe('data tables on the formula engine', () => {
  it('fills a two-variable table with what typing each pair of inputs would give', async () => {
    rig = createRig()
    // Loan model: principal B1, annual rate B2, years B3 -> monthly payment B4.
    await rig.set({ B1: 250000, B2: 0.05, B3: 30, B4: '=PMT(B2/12,B3*12,-B1)' })
    // Table at D1:I7: rates across the top (row input B2), years down the side (column input B3).
    await rig.set({ D1: '=B4', E1: 0.03, F1: 0.04, G1: 0.05, H1: 0.06, I1: 0.07, D2: 10, D3: 15, D4: 20, D5: 25, D6: 30, D7: 40 })
    await createTable('D1:I7', { row: 'B2', column: 'B3' })
    for (const [cell, rate, years] of [['E2', 'E1', 'D2'], ['G4', 'G1', 'D4'], ['I7', 'I1', 'D7'], ['F6', 'F1', 'D6'], ['H3', 'H1', 'D3']]) {
      expectSame(rig.get(cell), await byHand('B4', [['B2', rig.get(rate)], ['B3', rig.get(years)]]))
    }
    expect(rig.get('G6')).toBeCloseTo(1342.05, 2)
    // The model itself is as it was.
    expect(rig.get('B2')).toBe(0.05)
    expect(rig.get('B3')).toBe(30)
  })

  it('fills a column-oriented table with several formulas', async () => {
    rig = createRig()
    await rig.set({ B1: 100, B2: 0.2, B3: '=B1*(1-B2)', B4: '=B1*B2', B5: '=IF(B2>0.5,"deep","normal")' })
    await rig.set({ E1: '=B3', F1: '=B4', G1: '=B5', D2: 0, D3: 0.1, D4: 0.25, D5: 0.6, D6: 1 })
    await createTable('D1:G6', { column: 'B2' })
    for (const row of [2, 3, 4, 5, 6]) {
      const input = rig.get(`D${row}`)
      expectSame(rig.get(`E${row}`), await byHand('B3', [['B2', input]]))
      expectSame(rig.get(`F${row}`), await byHand('B4', [['B2', input]]))
      expectSame(rig.get(`G${row}`), await byHand('B5', [['B2', input]]))
    }
    expect(rig.get('G5')).toBe('deep')
    expect(rig.get('E4')).toBe(75)
  })

  it('fills a row-oriented table with several formulas', async () => {
    rig = createRig()
    await rig.set({ B1: 12, B2: '=B1^2', B3: '=1/(B1-3)' })
    await rig.set({ D2: '=B2', D3: '=B3', E1: 1, F1: 3, G1: 5, H1: -2 })
    await createTable('D1:H3', { row: 'B1' })
    for (const column of ['E', 'F', 'G', 'H']) {
      const input = rig.get(`${column}1`)
      expectSame(rig.get(`${column}2`), await byHand('B2', [['B1', input]]))
      expectSame(rig.get(`${column}3`), await byHand('B3', [['B1', input]]))
    }
    // An input that makes the formula fail shows the error, as it would by hand.
    expect(rig.get('F3')).toBe('#DIV/0!')
  })

  it('substitutes into input cells on other sheets, for formulas that read other sheets', async () => {
    rig = createRig()
    await rig.set({ A1: 1000, A2: 0.1, A3: 3 }, 's2')
    await rig.set({ B1: '=Inputs!A1*(1+Inputs!A2)^Inputs!A3', B2: '=B1-Inputs!A1' })
    await rig.set({ D1: '=B2', E1: 0.05, F1: 0.1, G1: 0.2, D2: 1, D3: 5, D4: 10 })
    await createTable('D1:G4', { row: 'Inputs!A2', column: 'Inputs!A3' })
    for (const [cell, rate, years] of [['E2', 'E1', 'D2'], ['F3', 'F1', 'D3'], ['G4', 'G1', 'D4'], ['E4', 'E1', 'D4']]) {
      expectSame(rig.get(cell), await byHand('B2', [['Inputs!A2', rig.get(rate)], ['Inputs!A3', rig.get(years)]]))
    }
    expect(rig.get('G4')).toBeCloseTo(1000 * 1.2 ** 10 - 1000, 6)
    expect(rig.get('A2', 's2')).toBe(0.1)
  })

  it('matches hand substitution for randomly generated tables', async () => {
    rig = createRig()
    // Small deterministic generator, so a failure can be reproduced.
    let seed = 20261207
    const random = () => {
      seed = (seed * 1664525 + 1013904223) % 4294967296
      return seed / 4294967296
    }
    await rig.set({ B1: 3, B2: 4, B3: '=B1*B1+2*B2', B4: '=IF(B2=0,"none",ROUND(B1/B2,6))', B5: '=B3-B4*B1+SUM(B1:B2)' })
    const cells: Record<string, CellValue> = { D10: '=B5' }
    const rows = 6
    const columns = 5
    for (let c = 1; c <= columns; c++) cells[address(9, 3 + c)] = Math.round(random() * 200 - 100) / 4
    for (let r = 1; r <= rows; r++) cells[address(9 + r, 3)] = Math.round(random() * 40 - 10) / 2
    await rig.set(cells)
    await createTable(`D10:${address(9 + rows, 3 + columns)}`, { row: 'B1', column: 'B2' })
    for (let r = 1; r <= rows; r++) {
      for (let c = 1; c <= columns; c++) {
        const expected = await byHand('B5', [['B1', rig.get(address(9, 3 + c))], ['B2', rig.get(address(9 + r, 3))]])
        expectSame(rig.get(address(9 + r, 3 + c)), expected)
      }
    }
  }, 60_000)

  it('stays live: recalculates when the model or the input values change', async () => {
    rig = createRig()
    await rig.set({ B1: 100, B2: 2, B3: '=B1*B2', D1: '=B3', D2: 1, D3: 2, D4: 3, E1: 10, F1: 20, H1: '=SUM(E2:F4)' })
    await createTable('D1:F4', { row: 'B1', column: 'B2' })
    expect(rig.engine.getRange('E2:F4')).toEqual([[10, 20], [20, 40], [30, 60]])
    expect(rig.get('H1')).toBe(180)

    // A model formula changes.
    await rig.set({ B3: '=B1*B2+1' })
    await rig.service.tablesSettled()
    await rig.engine.set({})
    expect(rig.engine.getRange('E2:F4')).toEqual([[11, 21], [21, 41], [31, 61]])
    // A formula that reads the table follows it.
    expect(rig.get('H1')).toBe(186)

    // An input value in the table's own header changes.
    await rig.set({ F1: 50, D4: 10 })
    await rig.service.tablesSettled()
    await rig.engine.set({})
    expect(rig.engine.getRange('E2:F4')).toEqual([[11, 51], [21, 101], [101, 501]])
    expect(rig.get('H1')).toBe(786)
  })

  it('recalculates without an undo entry and with local-only writes', async () => {
    rig = createRig()
    await rig.set({ B1: 5, B2: '=B1*2', D1: 1, D2: 2, D3: 3, E1: '=B2' })
    // Cells the table is about to overwrite.
    await rig.set({ E2: 'old' })
    const commands = rig.injector.get(ICommandService)
    const undo = rig.injector.get(IUndoRedoService)
    const writes: Array<{ id: string; local: boolean }> = []
    const listener = commands.onCommandExecuted((command, options) => {
      if (command.type === CommandType.MUTATION && command.id === 'sheet.mutation.set-range-values') writes.push({ id: command.id, local: !!options?.onlyLocal })
    })
    await createTable('D1:E3', { column: 'B1' })
    expect(rig.engine.getRange('E2:E3')).toEqual([[4], [6]])
    const top = undo.pitchTopUndoElement()
    writes.length = 0

    await rig.set({ B2: '=B1*3' })
    await rig.service.tablesSettled()
    await rig.engine.set({})
    listener.dispose()
    expect(rig.engine.getRange('E2:E3')).toEqual([[6], [9]])
    // The only non-local write is the user's own edit of B2; filling the table adds no undo entry after it.
    expect(writes.filter((write) => !write.local)).toHaveLength(1)
    expect(writes.some((write) => write.local)).toBe(true)
    expect(undo.pitchTopUndoElement()).not.toBe(top)
    await rig.engine.univerAPI.undo()
    await rig.service.tablesSettled()
    await rig.engine.set({})
    expect(rig.get('B2')).toBe(10)
    expect(rig.engine.getRange('E2:E3')).toEqual([[4], [6]])
    expect(undo.pitchTopUndoElement()).toBe(top)
  })

  it('creates a table as one undoable change', async () => {
    rig = createRig()
    await rig.set({ B1: 5, B2: '=B1*2', D2: 1, D3: 2, E1: '=B2', E2: 'old', E3: 99 })
    const table = await createTable('D1:E3', { column: 'B1' })
    expect(rig.service.dataTables('s1')).toEqual([table])
    expect(rig.engine.getRange('E2:E3')).toEqual([[2], [4]])

    await rig.engine.univerAPI.undo()
    await rig.service.tablesSettled()
    await rig.engine.set({})
    expect(rig.service.dataTables('s1')).toEqual([])
    expect(rig.engine.getRange('E2:E3')).toEqual([['old'], [99]])

    await rig.engine.univerAPI.redo()
    await rig.service.tablesSettled()
    await rig.engine.set({})
    expect(rig.service.dataTables('s1')).toEqual([table])
    expect(rig.engine.getRange('E2:E3')).toEqual([[2], [4]])
  })

  it('refuses edits inside a table with Excel\'s message', async () => {
    const blocked: string[] = []
    rig = createRig(undefined, { onBlockedEdit: (message) => blocked.push(message) })
    await rig.set({ B1: 5, B2: '=B1*2', D2: 1, D3: 2, E1: '=B2' })
    await createTable('D1:E3', { column: 'B1' })
    const sheet = rig.engine.univerAPI.getActiveWorkbook()!.getActiveSheet()
    const attempt = (action: () => unknown) => {
      try {
        action()
      } catch {
        // A refused command surfaces as an exception from the facade; either way the cell must not change.
      }
    }
    attempt(() => sheet.getRange('E2').setValue(123))
    attempt(() => sheet.getRange('E3:F3').setValues([[1, 2]]))
    await rig.engine.set({})
    expect(blocked).toEqual(['Cannot change part of a data table.', 'Cannot change part of a data table.'])
    expect(rig.engine.getRange('E2:E3')).toEqual([[2], [4]])
    expect(rig.get('F3')).toBeNull()
    // The headers and everything outside remain editable.
    await rig.set({ D2: 7, F3: 'free' })
    await rig.service.tablesSettled()
    expect(rig.get('E2')).toBe(14)
    expect(rig.get('F3')).toBe('free')
    expect(blocked).toHaveLength(2)
  })

  it('removes a table, and undoing brings it back', async () => {
    rig = createRig()
    await rig.set({ B1: 5, B2: '=B1*2', D2: 1, D3: 2, E1: '=B2' })
    const table = await createTable('D1:E3', { column: 'B1' })
    expect(rig.service.removeDataTables('s1', [table.id])).toBe(true)
    await rig.service.tablesSettled()
    expect(rig.service.dataTables('s1')).toEqual([])
    expect(rig.engine.getRange('E2:E3')).toEqual([[null], [null]])
    // The cells are ordinary cells again.
    await rig.set({ E2: 'mine' })
    expect(rig.get('E2')).toBe('mine')
    await rig.engine.univerAPI.undo()
    await rig.engine.univerAPI.undo()
    await rig.service.tablesSettled()
    await rig.engine.set({})
    expect(rig.service.dataTables('s1')).toEqual([table])
    expect(rig.engine.getRange('E2:E3')).toEqual([[2], [4]])
  })

  it('follows its cells when rows and columns are inserted', async () => {
    rig = createRig()
    await rig.set({ B1: 5, B2: '=B1*2', D2: 1, D3: 2, E1: '=B2' })
    await createTable('D1:E3', { column: 'B1' })
    const sheet = rig.engine.univerAPI.getActiveWorkbook()!.getActiveSheet()
    sheet.insertRowBefore(0)
    sheet.insertColumnBefore(0)
    await rig.engine.set({})
    await rig.service.tablesSettled()
    const [moved] = rig.service.dataTables('s1')
    expect(moved.range).toEqual(range('E2:F4'))
    expect(moved.columnInput).toEqual(at('C2'))
    await rig.set({ C3: '=C2*5' })
    await rig.service.tablesSettled()
    expect(rig.engine.getRange('F3:F4')).toEqual([[5], [10]])
    // Undoing the edit and both inserts puts the table back where it was.
    await rig.engine.univerAPI.undo()
    await rig.engine.univerAPI.undo()
    await rig.engine.univerAPI.undo()
    await rig.engine.set({})
    await rig.service.tablesSettled()
    expect(rig.service.dataTables('s1')[0].range).toEqual(range('D1:E3'))
    expect(rig.service.dataTables('s1')[0].columnInput).toEqual(at('B1'))
    expect(rig.engine.getRange('E2:E3')).toEqual([[2], [4]])
  })

  it('reports problems as messages for the user', async () => {
    rig = createRig()
    await rig.set({ B1: 5, B2: '=B1*2' })
    expect(() => rig.service.createDataTable('s1', { range: range('D1:D5'), columnInput: at('B1') })).toThrow(WhatIfError)
    expect(() => rig.service.createDataTable('s1', { range: range('D1:E5') })).toThrow('Input cell reference is not valid.')
    expect(() => rig.service.createDataTable('s1', { range: range('D1:E5'), columnInput: at('E3') })).toThrow('Input cell reference is not valid.')
    expect(rig.service.dataTables('s1')).toEqual([])
  })

  it('is saved in the workbook and recalculated when the file is opened', async () => {
    rig = createRig()
    await rig.set({ B1: 5, B2: '=B1*2', D2: 1, D3: 2, E1: '=B2' })
    const table = await createTable('D1:E3', { column: 'B1' })
    const saved = rig.engine.snapshot()
    const resource = saved.resources?.find((item) => item.name === WHATIF_RESOURCE)
    expect(resource).toBeTruthy()
    expect(JSON.parse(resource!.data).tables.s1).toEqual([table])
    // Results are stored as plain values, so the file shows them even before recalculation.
    expect(saved.sheets.s1.cellData?.[1]?.[4]?.v).toBe(2)

    // A stale value in the file, as if the model had been edited elsewhere.
    const stale = JSON.parse(JSON.stringify(saved)) as typeof saved
    stale.sheets.s1.cellData![2][4] = { v: -1, t: 2 }
    stale.id = 'reopened'

    // A second app: the store is in place before the workbook is created, as in the browser.
    const other = createHeadlessEngine()
    const injector = (other.univerAPI as unknown as { _injector: Injector })._injector
    const store = new WhatIfStore(injector)
    const service = new WhatIfService(other.univerAPI, store)
    other.univerAPI.createWorkbook(stale)
    injector.get(IUniverInstanceService).focusUnit('reopened')
    expect(store.tables('reopened', 's1')).toEqual([table])
    expect(service.valueOf('reopened', at('E3'))).toBe(-1)
    const top = injector.get(IUndoRedoService).pitchTopUndoElement()
    await service.tablesSettled('reopened')
    expect(service.valueOf('reopened', at('E3'))).toBe(4)
    expect(service.valueOf('reopened', at('E2'))).toBe(2)
    // Opening a file and letting its tables recalculate is not an edit.
    expect(injector.get(IUndoRedoService).pitchTopUndoElement()).toBe(top)
    service.dispose()
    store.dispose()
    other.dispose()
  })

  it('drops everything about a workbook when it is closed', async () => {
    rig = createRig()
    await rig.set({ B1: 5, B2: '=B1*2', D2: 1, D3: 2, E1: '=B2' })
    await createTable('D1:E3', { column: 'B1' })
    expect(rig.store.hasTables(UNIT)).toBe(true)
    rig.engine.univerAPI.disposeUnit(UNIT)
    expect(rig.store.hasTables(UNIT)).toBe(false)
    expect(rig.store.get(UNIT).tables).toEqual({})
  })
})
