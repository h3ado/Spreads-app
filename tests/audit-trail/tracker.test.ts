import type { Injector } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { buildInputIndex } from '../../src/audit-trail/inputs'
import { AUDIT_MUTATION, editList, type InputEdit, isTracking, type Who } from '../../src/audit-trail/model'
import { AuditTrailStore } from '../../src/audit-trail/store'
import { InputTracker } from '../../src/audit-trail/tracker'
import { readIntegrityView } from '../../src/finance/integrity/view'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

interface Ctx {
  engine: HeadlessEngine
  injector: Injector
  store: AuditTrailStore
  tracker: InputTracker
  asked: InputEdit[]
  who: { current: Who }
}

let ctx: Ctx | null = null

function setup(): Ctx {
  const engine = createHeadlessEngine({
    workbook: { id: 'book', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Model', rowCount: 100, columnCount: 20 } } },
  })
  const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
  injector.get(IUniverInstanceService).focusUnit('book')
  const store = new AuditTrailStore(injector)
  const asked: InputEdit[] = []
  const who = { current: { name: 'You' } as Who }
  let clock = 1_000
  const tracker = new InputTracker(injector, store, {
    who: () => who.current,
    buildIndex: (unitId) => {
      const view = readIntegrityView(injector, unitId)
      return view ? buildInputIndex(view, { marked: store.get(unitId).settings.marked }) : null
    },
    onEdit: (_unitId, edit) => asked.push(edit),
    now: () => (clock += 1000),
  })
  return { engine, injector, store, tracker, asked, who }
}

const exec = (c: Ctx, id: string) => c.injector.get(ICommandService).executeCommand(id)

afterEach(() => {
  ctx?.tracker.dispose()
  ctx?.store.dispose()
  ctx?.engine.dispose()
  ctx = null
})

describe('input change log (real engine)', () => {
  it('logs nothing until tracking is on (default: on after the first sign-off)', async () => {
    ctx = setup()
    await ctx.engine.set({ A1: 'Growth', B1: 0.05, B2: '=B1*100' })
    await ctx.engine.set({ B1: 0.06 })
    expect(editList(ctx.store.get('book'))).toHaveLength(0)
    expect(isTracking(ctx.store.get('book'))).toBe(false)
  })

  it('logs typed constants that formulas read; not labels, unused numbers or formula cells', async () => {
    ctx = setup()
    await ctx.engine.set({ A1: 'Growth', B1: 0.05, C1: 7, B2: '=B1*100' })
    ctx.store.set('book', 'settings', { ...ctx.store.get('book').settings, tracking: true })
    await ctx.engine.set({ B1: 0.07 })
    await ctx.engine.set({ A1: 'Growth rate' })
    await ctx.engine.set({ C1: 8 })
    await ctx.engine.set({ B2: '=B1*200' })
    const edits = editList(ctx.store.get('book'))
    expect(edits).toHaveLength(1)
    expect(edits[0]).toMatchObject({ sheetId: 's1', sheetName: 'Model', who: { name: 'You' }, kinds: ['referenced'] })
    expect(edits[0].cells).toEqual([{ row: 0, col: 1, a1: 'B1', old: 0.05, new: 0.07 }])
    expect(ctx.asked.map((e) => e.id)).toEqual([edits[0].id])
    // The formula edit is counted, not listed.
    expect(ctx.store.get('book').counts.local.sheets.s1).toMatchObject({ formulas: 1, name: 'Model' })
  })

  it('marks an entry undone on undo (never deletes it) and active again on redo', async () => {
    ctx = setup()
    await ctx.engine.set({ B1: 5, B2: '=B1+1' })
    ctx.store.set('book', 'settings', { ...ctx.store.get('book').settings, tracking: true })
    await ctx.engine.set({ B1: 9 })
    const [edit] = editList(ctx.store.get('book'))
    expect(edit.undone).toBeUndefined()
    await exec(ctx, 'univer.command.undo')
    expect(ctx.engine.get('B1')).toBe(5)
    expect(ctx.store.get('book').edits[edit.id].undone).toBe(true)
    expect(editList(ctx.store.get('book'))).toHaveLength(1)
    await exec(ctx, 'univer.command.redo')
    expect(ctx.engine.get('B1')).toBe(9)
    expect(ctx.store.get('book').edits[edit.id].undone).toBeUndefined()
    expect(editList(ctx.store.get('book'))).toHaveLength(1)
  })

  it('keeps a reason attached after undo and redo', async () => {
    ctx = setup()
    await ctx.engine.set({ B1: 5, B2: '=B1+1' })
    ctx.store.set('book', 'settings', { ...ctx.store.get('book').settings, tracking: true })
    await ctx.engine.set({ B1: 6 })
    const [edit] = editList(ctx.store.get('book'))
    ctx.store.set('book', `edit:${edit.id}`, { ...edit, reason: 'Board update' })
    await exec(ctx, 'univer.command.undo')
    await exec(ctx, 'univer.command.redo')
    expect(ctx.store.get('book').edits[edit.id]).toMatchObject({ reason: 'Board update' })
  })

  it('names the collaborator who made the edit, and does not log changes that arrive from others', async () => {
    ctx = setup()
    await ctx.engine.set({ B1: 5, B2: '=B1+1' })
    ctx.store.set('book', 'settings', { ...ctx.store.get('book').settings, tracking: true })
    ctx.who.current = { id: 'u1', name: 'Ann' }
    await ctx.engine.set({ B1: 6 })
    expect(editList(ctx.store.get('book'))[0].who).toEqual({ id: 'u1', name: 'Ann' })
    // Bob's edit arrives as his mutations (cells + his log entry), applied from collaboration.
    const commands = ctx.injector.get(ICommandService)
    commands.syncExecuteCommand('sheet.mutation.set-range-values', { unitId: 'book', subUnitId: 's1', cellValue: { 0: { 1: { v: 7 } } } }, { fromCollab: true })
    expect(editList(ctx.store.get('book'))).toHaveLength(1)
    const bob: InputEdit = { id: 'bob-1', at: 9e12, sheetId: 's1', sheetName: 'Model', who: { id: 'u2', name: 'Bob' }, cells: [{ row: 0, col: 1, a1: 'B1', old: 6, new: 7 }] }
    commands.syncExecuteCommand(AUDIT_MUTATION, { unitId: 'book', key: 'edit:bob-1', value: bob }, { fromCollab: true })
    expect(editList(ctx.store.get('book')).map((e) => e.who.name)).toEqual(['Ann', 'Bob'])
  })

  it('logs cells marked as inputs and named inputs', async () => {
    ctx = setup()
    await ctx.engine.set({ D5: 100, E5: 'note' })
    ctx.store.set('book', 'settings', { ...ctx.store.get('book').settings, tracking: true, marked: [{ sheetId: 's1', startRow: 4, endRow: 4, startColumn: 3, endColumn: 3 }] })
    ctx.tracker.invalidate('book')
    await ctx.engine.set({ D5: 120, E5: 'other' })
    const edits = editList(ctx.store.get('book'))
    expect(edits).toHaveLength(1)
    expect(edits[0]).toMatchObject({ kinds: ['marked'], cells: [{ a1: 'D5', old: 100, new: 120 }] })
  })

  it('counts structure changes per sheet', async () => {
    ctx = setup()
    await ctx.engine.set({ B1: 1 })
    ctx.store.set('book', 'settings', { ...ctx.store.get('book').settings, tracking: true })
    await ctx.injector.get(ICommandService).executeCommand('sheet.command.insert-row', { unitId: 'book', subUnitId: 's1', direction: 0, range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 19 } })
    expect(ctx.store.get('book').counts.local.sheets.s1.structure).toBeGreaterThanOrEqual(1)
  })
})
