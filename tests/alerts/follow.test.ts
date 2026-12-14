import type { Injector, IWorkbookData } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { followAlertTargets, moveAlertRule } from '../../src/alerts/follow'
import { ALERTS_RESOURCE, type AlertRule, readRule, ruleDefinition, SET_ALERT_MUTATION } from '../../src/alerts/model'
import { KeyedResourceStore } from '../../src/util/keyed-resource'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const rule = (row: number, column: number, sheetId = 's1'): AlertRule => ({ id: 'a1', name: 'Cash', target: { kind: 'cell', sheetId, row, column }, condition: { kind: 'below', threshold: 0 } })

describe('alert targets follow the sheet (pure)', () => {
  it('moves, keeps and loses cell targets', () => {
    expect(moveAlertRule(rule(4, 1), [{ kind: 'insert', axis: 'row', sheetId: 's1', at: 0, count: 2 }]).target).toEqual({ kind: 'cell', sheetId: 's1', row: 6, column: 1 })
    const same = rule(4, 1)
    expect(moveAlertRule(same, [{ kind: 'insert', axis: 'row', sheetId: 's2', at: 0, count: 2 }])).toBe(same)
    expect(moveAlertRule(rule(4, 1), [{ kind: 'remove', axis: 'column', sheetId: 's1', at: 1, count: 1 }]).target).toEqual({ kind: 'cell', sheetId: 's1', row: 4, column: 1, lost: true })
    const name: AlertRule = { ...rule(0, 0), target: { kind: 'name', name: 'Cash' } }
    expect(moveAlertRule(name, [{ kind: 'insert', axis: 'row', sheetId: 's1', at: 0, count: 1 }])).toBe(name)
  })

  it('keeps the lost mark when read back from a file', () => {
    expect(readRule({ ...rule(1, 1), target: { kind: 'cell', sheetId: 's1', row: 1, column: 1, lost: true } })?.target).toEqual({ kind: 'cell', sheetId: 's1', row: 1, column: 1, lost: true })
  })
})

describe('alert targets follow Univer commands', () => {
  let engine: HeadlessEngine | null = null
  const disposers: Array<() => void> = []
  afterEach(() => {
    disposers.splice(0).forEach((d) => d())
    engine?.dispose()
    engine = null
  })

  it('in the same undo step as the insert or delete', async () => {
    engine = createHeadlessEngine({ workbook: { id: 'book', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Data', rowCount: 100, columnCount: 10 } } } as Partial<IWorkbookData> })
    const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    injector.get(IUniverInstanceService).focusUnit('book')
    const store = new KeyedResourceStore<AlertRule>(injector, { resource: ALERTS_RESOURCE, mutation: SET_ALERT_MUTATION, read: (raw, id) => readRule(raw, id), definition: ruleDefinition })
    const follow = followAlertTargets(injector, store)
    disposers.push(() => follow.dispose(), () => store.dispose())
    store.set('book', 'a1', rule(4, 1), { undoable: false })
    const commands = injector.get(ICommandService)
    const target = () => store.get('book', 'a1')!.target
    await commands.executeCommand('sheet.command.insert-row', { unitId: 'book', subUnitId: 's1', direction: 0, range: { startRow: 2, endRow: 3, startColumn: 0, endColumn: 9 } })
    expect(target()).toEqual({ kind: 'cell', sheetId: 's1', row: 6, column: 1 })
    await commands.executeCommand('univer.command.undo')
    expect(target()).toEqual({ kind: 'cell', sheetId: 's1', row: 4, column: 1 })
    await commands.executeCommand('sheet.command.remove-row', { unitId: 'book', subUnitId: 's1', range: { startRow: 4, endRow: 4, startColumn: 0, endColumn: 9 } })
    expect(target()).toMatchObject({ lost: true })
    await commands.executeCommand('univer.command.undo')
    expect(target()).toEqual({ kind: 'cell', sheetId: 's1', row: 4, column: 1 })
  })
})
