/**
 * Undo history: labels for undo entries (pure), the panel's rows and jump counts, and the
 * recorder + jump on a real headless Univer (its own undo service and commands).
 */
import { createUniver, ICommandService, IUndoRedoService, IUniverInstanceService, LocaleType, mergeLocales } from '@univerjs/presets'
import { UniverSheetsPlugin } from '@univerjs/sheets'
import sheetsEnUS from '@univerjs/sheets/locale/en-US'
import { afterEach, describe, expect, it } from 'vitest'
import { describeEntry, groupLabel, historyRows, humanise, jumpPlan, relativeTime } from '../../src/history/undo/model'
import { UndoHistoryController } from '../../src/history/undo/panel'
import { metaOf, nameUndoEntry, UndoRecorder } from '../../src/history/undo/recorder'

import '@univerjs/sheets/facade'

const SHEETS: Record<string, string> = { s1: 'Sales', s2: 'Notes' }
const sheetName = (id: string) => SHEETS[id]
const values = (cellValue: unknown) => ({ id: 'sheet.mutation.set-range-values', params: { unitId: 'u', subUnitId: 's1', cellValue } })

describe('labels', () => {
  it('edits, clears and formats name the cells, never their contents', () => {
    const edit = describeEntry({ commands: ['sheet.command.set-range-values'], redoMutations: [values({ 2: { 1: { v: 'secret salary 99' } } })] }, sheetName)
    expect(edit).toEqual({ label: 'Edit B3', sheet: 'Sales' })
    expect(JSON.stringify(edit)).not.toContain('secret')
    const block = describeEntry({ commands: ['sheet.command.set-range-values'], redoMutations: [values({ 2: { 1: { v: 1 }, 3: { f: '=A1' } }, 8: { 2: { v: 2 } } })] }, sheetName)
    expect(block.label).toBe('Edit B3:D9')
    expect(describeEntry({ commands: ['sheet.command.clear-selection-content'], redoMutations: [values({ 0: { 0: { v: null, p: null, f: null, si: null } } })] }, sheetName).label).toBe('Clear contents A1')
    expect(describeEntry({ commands: ['sheet.command.set-range-values'], redoMutations: [values({ 0: { 0: { v: null } } })] }).label).toBe('Clear A1')
    expect(describeEntry({ commands: ['sheet.command.set-bold'], redoMutations: [values({ 4: { 0: { s: { bl: 1 } }, 1: { s: { bl: 1 } } } })] }).label).toBe('Format A5:B5')
    // No command recorded: the mutation decides (style only → Format).
    expect(describeEntry({ redoMutations: [values({ 4: { 0: { s: 'abc' } } })] }).label).toBe('Format A5')
  })

  it('structure changes: rows, columns, moves, sorts, merges', () => {
    const row = { id: 'sheet.mutation.insert-row', params: { subUnitId: 's1', range: { startRow: 3, endRow: 4, startColumn: 0, endColumn: 25 } } }
    expect(describeEntry({ commands: ['sheet.command.insert-row-before'], redoMutations: [row] }, sheetName)).toEqual({ label: 'Insert rows 4:5', sheet: 'Sales' })
    const col = { id: 'sheet.mutation.remove-col', params: { subUnitId: 's1', range: { startRow: 0, endRow: 99, startColumn: 2, endColumn: 2 } } }
    expect(describeEntry({ commands: ['sheet.command.remove-col-by-range'], redoMutations: [col] }).label).toBe('Delete column C')
    expect(describeEntry({ redoMutations: [{ id: 'sheet.mutation.remove-rows', params: { subUnitId: 's1', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 9 } } }] }).label).toBe('Delete row 1')
    const move = { id: 'sheet.mutation.move-range', params: { from: { subUnitId: 's1', value: { 0: { 0: { v: 1 } } } }, to: { subUnitId: 's1', value: { 5: { 3: { v: 1 } }, 6: { 4: { v: 2 } } } } } }
    expect(describeEntry({ commands: ['sheet.command.move-range'], redoMutations: [move] }).label).toBe('Move D6:E7')
    expect(describeEntry({ commands: ['sheet.command.sort-range'], redoMutations: [{ id: 'sheet.mutation.reorder-range', params: { subUnitId: 's1', range: { startRow: 1, endRow: 9, startColumn: 0, endColumn: 2 } } }] }).label).toBe('Sort A2:C10')
    expect(describeEntry({ commands: ['sheet.command.add-worksheet-merge-all'], redoMutations: [{ id: 'sheet.mutation.add-worksheet-merge', params: { subUnitId: 's1', ranges: [{ startRow: 0, endRow: 1, startColumn: 0, endColumn: 2 }] } }] }).label).toBe('Merge A1:C2')
    expect(describeEntry({ redoMutations: [{ id: 'sheet.mutation.remove-worksheet-merge', params: { subUnitId: 's1', ranges: [{ startRow: 0, endRow: 1, startColumn: 0, endColumn: 2 }] } }] }).label).toBe('Unmerge A1:C2')
  })

  it('sheets: add, rename, delete (the deleted sheet’s name comes from the undo side)', () => {
    expect(describeEntry({ commands: ['sheet.command.insert-sheet'], redoMutations: [{ id: 'sheet.mutation.insert-sheet', params: { unitId: 'u', index: 2, sheet: { id: 's2', name: 'Notes' } } }] }, sheetName).label).toBe('Add sheet')
    expect(describeEntry({ commands: ['sheet.command.set-worksheet-name'], redoMutations: [{ id: 'sheet.mutation.set-worksheet-name', params: { subUnitId: 's2', name: 'Notes' } }] }, sheetName)).toEqual({ label: 'Rename sheet', sheet: 'Notes' })
    const removed = describeEntry({
      commands: ['sheet.command.remove-sheet'],
      redoMutations: [{ id: 'sheet.mutation.remove-sheet', params: { subUnitId: 'gone' } }],
      undoMutations: [{ id: 'sheet.mutation.insert-sheet', params: { sheet: { id: 'gone', name: 'Old data' } } }],
    }, sheetName)
    expect(removed).toEqual({ label: 'Delete sheet', sheet: 'Old data' })
  })

  it('paste, fill, table, chart, pivot and other features', () => {
    const cells = values({ 0: { 0: { v: 1 } }, 3: { 1: { v: 2 } } })
    expect(describeEntry({ commands: ['sheet.command.paste', 'sheet.command.set-range-values'], redoMutations: [cells] }).label).toBe('Paste A1:B4')
    expect(describeEntry({ commands: ['sheet.command.paste-value'], redoMutations: [cells] }).label).toBe('Paste values A1:B4')
    expect(describeEntry({ commands: ['sheet.command.auto-fill'], redoMutations: [cells] }).label).toBe('Fill A1:B4')
    expect(describeEntry({ commands: ['sheet.command.add-table'], redoMutations: [{ id: 'sheet.mutation.add-table', params: { subUnitId: 's1' } }] }).label).toBe('Table')
    expect(describeEntry({ redoMutations: [{ id: 'sheet.mutation.set-drawing-apply', params: { subUnitId: 's1', objects: [{ componentKey: 'sheet-chart' }] } }] }).label).toBe('Chart')
    expect(describeEntry({ redoMutations: [{ id: 'data.mutation.set-pivot', params: {} }] }).label).toBe('Pivot table')
    expect(describeEntry({ redoMutations: [{ id: 'notebook.mutation.set-notebook', params: {} }] }).label).toBe('Notebook edit')
    expect(describeEntry({ redoMutations: [{ id: 'query.mutation.set', params: {} }] }).label).toBe('Query steps')
    expect(describeEntry({ commands: ['sheet.command.set-frozen'], redoMutations: [{ id: 'sheet.mutation.set-frozen', params: {} }] }).label).toBe('Freeze panes')
  })

  it('undo groups and feature names win over commands; unknown ids are humanised', () => {
    const cells = [values({ 0: { 0: { v: 'x' } } })]
    expect(groupLabel('plugin:Text tools#3')).toBe('Plugin: Text tools')
    expect(describeEntry({ group: 'plugin:Text tools#3', commands: ['sheet.command.set-range-values'], redoMutations: cells }, sheetName)).toEqual({ label: 'Plugin: Text tools', sheet: 'Sales' })
    expect(describeEntry({ group: 'ai-proposal-2', redoMutations: cells }).label).toBe('AI change')
    expect(describeEntry({ group: 'script-run-1', redoMutations: cells }).label).toBe('Script run')
    expect(describeEntry({ group: 'ai-proposal-2', name: 'AI task step 2: Add totals', redoMutations: cells }).label).toBe('AI task step 2: Add totals')
    expect(describeEntry({ commands: ['sheet-tools.remove-duplicates'], redoMutations: [] }).label).toBe('Remove duplicates (sheet tools)')
    expect(describeEntry({ redoMutations: [{ id: 'my-feature.mutation.set-thing' }] }).label).toBe('Set thing (my feature)')
    expect(humanise('sheet.command.set-range-values')).toBe('Set range values')
  })

  it('relative times', () => {
    const now = 1_000_000_000
    expect(relativeTime(now - 5_000, now)).toBe('just now')
    expect(relativeTime(now - 125_000, now)).toBe('2 min ago')
    expect(relativeTime(now - 3 * 3_600_000, now)).toBe('3 h ago')
    expect(relativeTime(undefined, now)).toBe('')
  })
})

describe('rows and jumps', () => {
  it('lists redo (furthest first), the current point, undo (newest first) and the start', () => {
    const rows = historyRows(['e1', 'e2'], ['e4', 'e3'])
    expect(rows.map((r) => `${r.kind}:${r.item ?? ''}:${r.steps}`)).toEqual(['redo:e4:-2', 'redo:e3:-1', 'current::0', 'undo:e2:0', 'undo:e1:1', 'start::2'])
    expect(historyRows([], []).map((r) => r.kind)).toEqual(['current'])
  })

  it('clicking the second-oldest of four edits undoes two; a redo entry redoes up to it', () => {
    const rows = historyRows(['e1', 'e2', 'e3', 'e4'], [])
    const second = rows.find((r) => r.item === 'e2')!
    expect(jumpPlan(second)).toEqual({ command: 'undo', count: 2 })
    expect(jumpPlan(rows.find((r) => r.item === 'e4')!)).toBeNull()
    const after = historyRows(['e1', 'e2'], ['e4', 'e3'])
    expect(jumpPlan(after.find((r) => r.item === 'e4')!)).toEqual({ command: 'redo', count: 2 })
    expect(jumpPlan(after.find((r) => r.item === 'e3')!)).toEqual({ command: 'redo', count: 1 })
    expect(jumpPlan(after.find((r) => r.kind === 'start')!)).toEqual({ command: 'undo', count: 2 })
  })
})

// ------------------------------------------------------------------------- headless Univer

const UNIT = 'undo-book'

function rig() {
  const { univer, univerAPI } = createUniver({
    locale: LocaleType.EN_US,
    locales: { [LocaleType.EN_US]: mergeLocales(sheetsEnUS) },
    presets: [],
    plugins: [UniverSheetsPlugin],
  })
  univerAPI.createWorkbook({ id: UNIT, name: 'Book', sheetOrder: ['main'], sheets: { main: { id: 'main', name: 'Data', rowCount: 50, columnCount: 10 } } })
  const injector = univer.__getInjector()
  injector.get(IUniverInstanceService).focusUnit(UNIT)
  let clock = 1_000
  const recorder = new UndoRecorder(injector, () => clock)
  const commands = injector.get(ICommandService)
  const controller = new UndoHistoryController(univerAPI, recorder, commands)
  const sheet = () => univerAPI.getActiveWorkbook()!.getActiveSheet()
  const edit = (ref: string, value: number) => sheet().getRange(ref).setValue(value)
  const value = (ref: string) => sheet().getRange(ref).getValue()
  return {
    univerAPI, injector, recorder, controller, edit, value, commands,
    tick: (ms: number) => { clock += ms },
    labels: () => controller.rows().map((r) => `${r.kind}:${r.label}`),
    dispose: () => { controller.dispose(); recorder.dispose(); univerAPI.dispose() },
  }
}

let current: ReturnType<typeof rig> | null = null
afterEach(() => {
  current?.dispose()
  current = null
})

describe('on a headless Univer', () => {
  it('records the command and time of each entry and lists them with addresses', () => {
    const r = (current = rig())
    expect(r.recorder.readable).toBe(true)
    for (const [i, ref] of ['A1', 'A2', 'A3', 'A4'].entries()) {
      r.edit(ref, i + 1)
      r.tick(60_000)
    }
    const { undo } = r.recorder.stacks(UNIT)
    expect(undo).toHaveLength(4)
    expect(metaOf(undo[0])).toMatchObject({ time: 1_000, commands: ['sheet.command.set-range-values'] })
    expect(r.labels()).toEqual(['current:Current state', 'undo:Edit A4', 'undo:Edit A3', 'undo:Edit A2', 'undo:Edit A1', 'start:Start (before these changes)'])
    expect(r.controller.rows()[1].sheet).toBe('Data')
  })

  it('jumps back to the second-oldest edit and forward again; a new edit clears the redo list', async () => {
    const r = (current = rig())
    for (const [i, ref] of ['A1', 'A2', 'A3', 'A4'].entries()) r.edit(ref, i + 1)
    const second = r.controller.rows().find((row) => row.label === 'Edit A2')!
    expect(await r.controller.jump(second)).toBe(true)
    expect([r.value('A1'), r.value('A2'), r.value('A3'), r.value('A4')]).toEqual([1, 2, null, null])
    expect(r.labels()).toEqual(['redo:Edit A4', 'redo:Edit A3', 'current:Current state', 'undo:Edit A2', 'undo:Edit A1', 'start:Start (before these changes)'])
    const furthest = r.controller.rows()[0]
    expect(await r.controller.jump(furthest)).toBe(true)
    expect(r.value('A4')).toBe(4)
    expect(r.recorder.stacks(UNIT).redo).toHaveLength(0)
    // Back two, then a new edit: the stale redo entries are gone.
    await r.controller.jump(r.controller.rows().find((row) => row.label === 'Edit A2')!)
    r.edit('B1', 9)
    expect(r.labels()).toEqual(['current:Current state', 'undo:Edit B1', 'undo:Edit A2', 'undo:Edit A1', 'start:Start (before these changes)'])
  })

  it('labels undo groups and named entries; stops when the Undo command would act elsewhere', async () => {
    const r = (current = rig())
    const service = r.injector.get(IUndoRedoService)
    const group = service.beginUndoRedoGroup(UNIT, 'plugin:Text tools#1', 'append')
    r.edit('C1', 1)
    r.edit('C2', 2)
    group.dispose()
    r.edit('D1', 3)
    nameUndoEntry(service.pitchTopUndoElement(), 'AI task step 1: Fill D1')
    expect(r.labels()).toEqual(['current:Current state', 'undo:AI task step 1: Fill D1', 'undo:Plugin: Text tools', 'start:Start (before these changes)'])
    // Another unit takes focus: the Undo command would undo there, so the jump refuses.
    r.injector.get(IUniverInstanceService).focusUnit(null)
    expect(await r.controller.jump({ steps: 1 })).toBe(false)
    expect(r.controller.message).toMatch(/Finish editing the cell/)
    expect(r.value('D1')).toBe(3)
  })
})
