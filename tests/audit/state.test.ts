import type { Injector } from '@univerjs/presets'
import { ICommandService } from '@univerjs/presets'
import { ICalculateFormulaService } from '@univerjs/engine-formula'
import { afterEach, describe, expect, it } from 'vitest'
import { CalculationGate } from '../../src/audit/calc/gate'
import {
  addressMapper, AUDIT_RESOURCE, AuditStore, DEFAULT_RULES, emptyState, isDefaultState, moveIndex, readState, SET_IGNORED_MUTATION, SET_OPTIONS_MUTATION,
  SET_WATCHES_MUTATION, shiftIndex,
} from '../../src/audit/store'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { createRig, type Rig, twoSheets, UNIT } from './helpers'

let rig: Rig | undefined
let engine: HeadlessEngine | undefined
afterEach(() => {
  rig?.dispose()
  engine?.dispose()
  rig = undefined
  engine = undefined
})

describe('addresses follow the sheet', () => {
  it('shifts for inserted and deleted rows', () => {
    expect(shiftIndex(5, 'insert', 3, 2)).toBe(7)
    expect(shiftIndex(5, 'insert', 5, 1)).toBe(6)
    expect(shiftIndex(5, 'insert', 6, 1)).toBe(5)
    expect(shiftIndex(5, 'remove', 2, 2)).toBe(3)
    expect(shiftIndex(5, 'remove', 5, 1)).toBeNull()
    expect(shiftIndex(5, 'remove', 4, 3)).toBeNull()
    expect(shiftIndex(5, 'remove', 6, 2)).toBe(5)
  })

  it('follows moved rows', () => {
    // Rows 2-3 moved to before row 7: they become 5-6, rows 4-6 move up by two.
    expect([0, 2, 3, 4, 6, 7].map((row) => moveIndex(row, 2, 2, 7))).toEqual([0, 5, 6, 2, 4, 7])
    // Rows 6-7 moved to before row 2.
    expect([1, 2, 5, 6, 7, 8].map((row) => moveIndex(row, 6, 2, 2))).toEqual([1, 4, 7, 2, 3, 8])
  })

  it('maps Univer\'s mutations to cell moves', () => {
    const range = { startRow: 2, endRow: 3, startColumn: 1, endColumn: 1 }
    expect(addressMapper('sheet.mutation.insert-row', { range })!(5, 0)).toEqual([7, 0])
    expect(addressMapper('sheet.mutation.remove-rows', { range })!(3, 0)).toBeNull()
    expect(addressMapper('sheet.mutation.insert-col', { range })!(5, 1)).toEqual([5, 2])
    expect(addressMapper('sheet.mutation.remove-col', { range })!(5, 4)).toEqual([5, 3])
    expect(addressMapper('sheet.mutation.remove-sheet', {})!(1, 1)).toBeNull()
    expect(addressMapper('sheet.mutation.set-range-values', { range })).toBeNull()
  })
})

describe('saved audit state', () => {
  it('reads input defensively', () => {
    expect(readState(null)).toEqual(emptyState())
    const state = readState({
      watches: [{ sheetId: 's1', row: 1, column: 2 }, { sheetId: 's1', row: 1, column: 2 }, { sheetId: 5, row: 1, column: 1 }, { sheetId: 's1', row: -1, column: 0 }, null],
      ignored: { s1: ['3,4', 'bad', '3,4'], s2: 'nope', s3: [] },
      checking: false,
      rules: { hardCoded: true, errorValue: 'yes', unknownRule: true },
      calculation: 'manual',
    })
    expect(state.watches).toEqual([{ sheetId: 's1', row: 1, column: 2 }])
    expect(state.ignored).toEqual({ s1: ['3,4'] })
    expect(state.checking).toBe(false)
    expect(state.rules).toEqual({ ...DEFAULT_RULES, hardCoded: true })
    expect(state.calculation).toBe('manual')
    expect(isDefaultState(state)).toBe(false)
    expect(isDefaultState(emptyState())).toBe(true)
  })

  it('keeps the model check off unless asked for', () => {
    expect(DEFAULT_RULES.hardCoded).toBe(false)
    expect(DEFAULT_RULES.errorValue).toBe(true)
  })

  it('round-trips through the workbook snapshot and follows rows, columns and sheets', async () => {
    rig = createRig()
    const store = new AuditStore(rig.injector)
    const commands = rig.injector.get(ICommandService)
    const workbook = rig.engine.univerAPI.getActiveWorkbook()!
    commands.syncExecuteCommand(SET_WATCHES_MUTATION, { unitId: UNIT, watches: [{ sheetId: 's1', row: 4, column: 2 }, { sheetId: 's2', row: 0, column: 0 }, { sheetId: 's1', row: 9, column: 0 }] })
    commands.syncExecuteCommand(SET_IGNORED_MUTATION, { unitId: UNIT, subUnitId: 's1', cells: ['4,2', '7,7'] })
    commands.syncExecuteCommand(SET_OPTIONS_MUTATION, { unitId: UNIT, rules: { hardCoded: true }, calculation: 'manual' })

    const sheet = workbook.getSheetBySheetId('s1')!
    sheet.insertRowBefore(2)
    expect(store.get(UNIT).watches).toEqual([{ sheetId: 's1', row: 5, column: 2 }, { sheetId: 's2', row: 0, column: 0 }, { sheetId: 's1', row: 10, column: 0 }])
    expect(store.get(UNIT).ignored.s1).toEqual(['5,2', '8,7'])
    sheet.insertColumnBefore(0)
    expect(store.get(UNIT).watches[0]).toEqual({ sheetId: 's1', row: 5, column: 3 })
    // Deleting the row of a watch removes the watch; the others move up.
    sheet.deleteRow(5)
    expect(store.get(UNIT).watches).toEqual([{ sheetId: 's2', row: 0, column: 0 }, { sheetId: 's1', row: 9, column: 1 }])
    expect(store.get(UNIT).ignored.s1).toEqual(['7,8'])

    const saved = workbook.save()
    const resource = saved.resources?.find((item) => item.name === AUDIT_RESOURCE)
    expect(JSON.parse(resource!.data)).toMatchObject({ calculation: 'manual', rules: { hardCoded: true }, watches: [{ sheetId: 's2' }, { sheetId: 's1', row: 9, column: 1 }] })

    // A sheet rename changes nothing (watches hold sheet ids); removing the sheet drops its watches.
    workbook.getSheetBySheetId('s2')!.setName('Renamed')
    expect(store.get(UNIT).watches).toHaveLength(2)
    workbook.deleteSheet(workbook.getSheetBySheetId('s2')!)
    expect(store.get(UNIT).watches).toEqual([{ sheetId: 's1', row: 9, column: 1 }])

    // Open the saved file in a fresh engine: the state is back.
    store.dispose()
    rig.dispose()
    rig = undefined
    engine = createHeadlessEngine({ workbook: { ...twoSheets(), id: 'again' } })
    const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    const reopened = new AuditStore(injector)
    engine.univerAPI.disposeUnit('again')
    engine.univerAPI.createWorkbook({ ...saved, id: 'reopened' })
    expect(reopened.get('reopened').calculation).toBe('manual')
    expect(reopened.get('reopened').rules.hardCoded).toBe(true)
    expect(reopened.get('reopened').watches).toHaveLength(2)
    expect(reopened.ignoredSet('reopened', 's1')).toEqual(new Set(['7,8']))
    // Closing the workbook drops its state.
    engine.univerAPI.disposeUnit('reopened')
    expect(reopened.has('reopened')).toBe(false)
    reopened.dispose()
  })

  it('writes nothing for a workbook that uses the defaults', () => {
    rig = createRig()
    const store = new AuditStore(rig.injector)
    const saved = rig.engine.univerAPI.getActiveWorkbook()!.save()
    expect(saved.resources?.find((item) => item.name === AUDIT_RESOURCE)?.data ?? '').toBe('')
    store.dispose()
  })
})

describe('calculation mode', () => {
  const settle = async (target: Rig) => {
    // Longer than the engine's own debounce, and past any calculation that did start.
    await new Promise((resolve) => setTimeout(resolve, 60))
    await target.engine.univerAPI.getFormula().onCalculationResultApplied(2000).catch(() => {})
  }
  const write = (target: Rig, address: string, value: string | number, sheetId = 's1') =>
    target.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(sheetId)!.getRange(address).setValue(value)

  it('holds calculation back in manual mode until Calculate Now', async () => {
    rig = createRig()
    await rig.set({ A1: 1, B1: '=A1*10', C1: '=B1+1' })
    let manual = false
    const stale: boolean[] = []
    const gate = new CalculationGate(rig.injector, () => manual, (value) => stale.push(value))
    expect(rig.engine.get('C1')).toBe(11)

    manual = true
    gate.modeChanged()
    write(rig, 'A1', 5)
    await settle(rig)
    expect(rig.engine.get('B1')).toBe(10)
    expect(rig.engine.get('C1')).toBe(11)
    expect(gate.isStale()).toBe(true)
    // More edits keep accumulating.
    write(rig, 'A1', 7)
    await settle(rig)
    expect(rig.engine.get('B1')).toBe(10)

    gate.calculateNow()
    await settle(rig)
    expect(rig.engine.get('B1')).toBe(70)
    expect(rig.engine.get('C1')).toBe(71)
    expect(gate.isStale()).toBe(false)
    expect(stale).toEqual([true, false])

    // One permit, one calculation: the next edit waits again.
    write(rig, 'A1', 8)
    await settle(rig)
    expect(rig.engine.get('B1')).toBe(70)
    expect(gate.isStale()).toBe(true)

    // Back to automatic: what was waiting is calculated, and edits calculate at once.
    manual = false
    gate.modeChanged()
    await settle(rig)
    expect(rig.engine.get('B1')).toBe(80)
    await rig.set({ A1: 9 })
    expect(rig.engine.get('C1')).toBe(91)
    gate.dispose()
  })

  it('calculates one sheet and leaves the other waiting', async () => {
    rig = createRig()
    await rig.set({ A1: 1, B1: '=A1*10' })
    await rig.set({ A1: 1, B1: '=A1+100' }, 's2')
    let manual = true
    const gate = new CalculationGate(rig.injector, () => manual)
    const read = (address: string, sheetId: string) => rig!.engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId(sheetId)!.getSheet().getCellRaw(0, address === 'B1' ? 1 : 0)?.v
    write(rig, 'A1', 2)
    write(rig, 'A1', 2, 's2')
    await settle(rig)
    expect([read('B1', 's1'), read('B1', 's2')]).toEqual([10, 101])

    gate.calculateSheet(UNIT, 's1')
    await settle(rig)
    expect([read('B1', 's1'), read('B1', 's2')]).toEqual([20, 101])
    expect(gate.isStale()).toBe(true)

    gate.calculateNow()
    await settle(rig)
    expect([read('B1', 's1'), read('B1', 's2')]).toEqual([20, 102])
    expect(gate.isStale()).toBe(false)
    manual = false
    gate.dispose()
  })

  it('recalculates everything on Calculate Now when nothing is waiting', async () => {
    rig = createRig()
    await rig.set({ A1: '=RAND()' })
    const gate = new CalculationGate(rig.injector, () => false)
    const before = rig.engine.get('A1')
    gate.calculateNow()
    await settle(rig)
    expect(rig.engine.get('A1')).not.toBe(before)
    gate.dispose()
  })

  it('lets a freshly opened workbook calculate once in manual mode', async () => {
    rig = createRig()
    const gate = new CalculationGate(rig.injector, () => true)
    gate.permitNext()
    write(rig, 'A1', 3)
    write(rig, 'B1', '=A1*2')
    await settle(rig)
    expect(rig.engine.get('B1')).toBe(6)
    write(rig, 'A1', 4)
    await settle(rig)
    expect(rig.engine.get('B1')).toBe(6)
    gate.dispose()
  })

  it('restores the engine when disposed', async () => {
    rig = createRig()
    const gate = new CalculationGate(rig.injector, () => true)
    gate.dispose()
    await rig.set({ A1: 2, B1: '=A1*2' })
    expect(rig.engine.get('B1')).toBe(4)
    // A second gate can be installed after the first is gone.
    new CalculationGate(rig.injector, () => false).dispose()
    expect(rig.injector.get(ICalculateFormulaService)).toBeTruthy()
  })
})

describe('circular references and iteration (the engine\'s own)', () => {
  it('reports the cells of a loop and iterates when the workbook allows it', async () => {
    rig = createRig()
    const workbook = rig.engine.univerAPI.getActiveWorkbook()!
    const circular = () => new Promise<Array<{ row: number; column: number; iterations: number; converged?: boolean }>>((resolve) => {
      const off = rig!.engine.univerAPI.addEvent(rig!.engine.univerAPI.Event.CommandExecuted, (command) => {
        const params = command.params as { circularReferences?: Array<{ row: number; column: number; iterations: number; converged?: boolean }>; functionsExecutedState?: number } | undefined
        if (command.id !== 'formula.mutation.set-formula-calculation-notification' || params?.functionsExecutedState === undefined) return
        off.dispose()
        resolve(params.circularReferences ?? [])
      })
    })
    let reported = circular()
    await rig.set({ A1: '=B1*0.5+10', B1: '=A1', C1: '=A1*2' })
    expect((await reported).map((cell) => `${cell.row},${cell.column}`).sort()).toEqual(['0,0', '0,1'])
    expect(workbook.getCalculationSettings()).toEqual({ iterativeCalculation: false, maxIterations: 100, maxChange: 0.001 })

    reported = circular()
    workbook.setCalculationSettings({ iterativeCalculation: true, maxIterations: 100, maxChange: 0.001 })
    const cells = await reported
    await rig.engine.set({})
    // x = x/2 + 10 converges on 20.
    expect(rig.engine.get('A1') as number).toBeCloseTo(20, 2)
    expect(cells.every((cell) => cell.converged)).toBe(true)
    expect(cells[0].iterations).toBeGreaterThan(5)
    expect(cells[0].iterations).toBeLessThan(100)
    // The settings are part of the saved workbook.
    expect(workbook.save().calculationSettings).toEqual({ iterativeCalculation: true, maxIterations: 100, maxChange: 0.001 })
  })
})
