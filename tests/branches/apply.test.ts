import type { Injector, IWorkbookData } from '@univerjs/presets'
import { ICommandService, IUndoRedoService, IUniverInstanceService } from '@univerjs/presets'
import { afterEach, beforeEach, describe, expect, it } from 'vitest'
import { applyMergedWorkbook } from '../../src/branches/apply'
import { type MergeWorkbook, mergeWorkbooks } from '../../src/branches/merge'
import { BRANCHES_RESOURCE, MAIN, readBranches } from '../../src/branches/model'
import { BranchStore } from '../../src/branches/store'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const data = (): Partial<IWorkbookData> => ({
  id: 'book',
  name: 'Book',
  sheetOrder: ['s1', 's2'],
  sheets: {
    s1: { id: 's1', name: 'One', rowCount: 100, columnCount: 20, cellData: { 0: { 0: { v: 1, t: 2 }, 1: { v: 2, t: 2 } }, 1: { 0: { v: 'x', t: 1 } } } },
    s2: { id: 's2', name: 'Two', rowCount: 50, columnCount: 10, cellData: { 0: { 0: { v: 'keep', t: 1 } } } },
  },
})

describe('branch store and merge apply on a live workbook', () => {
  let engine: HeadlessEngine
  let injector: Injector
  let store: BranchStore
  const workbook = () => engine.univerAPI.getWorkbook('book')!
  const value = (sheet: string, row: number, column: number) => workbook().getSheetBySheetId(sheet)?.getRange(row, column).getValue() ?? null
  const undo = () => injector.get(ICommandService).syncExecuteCommand('univer.command.undo')

  beforeEach(() => {
    engine = createHeadlessEngine({ workbook: data() })
    injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    injector.get(IUniverInstanceService).focusUnit('book')
    store = new BranchStore(injector)
  })
  afterEach(() => {
    store.dispose()
    engine.dispose()
  })

  it('keeps branch metadata in the resource, changed by undoable keyed mutations', async () => {
    const branch = { id: 'b-1', name: 'what-if', baseVersionId: 'v1', baseSha256: '', createdAt: 5, parent: MAIN }
    const item = store.run('book', [store.branchMutations('book', 'b-1', branch), store.lineMutations('book', 'b-1', 'v1')])
    expect(item).toBeTruthy()
    expect(store.get('book')).toMatchObject({ current: 'b-1', mainHeadVersionId: 'v1', branches: [{ id: 'b-1', name: 'what-if' }] })
    const saved = workbook().save().resources?.find((r) => r.name === BRANCHES_RESOURCE)
    expect(readBranches(JSON.parse(saved!.data))).toEqual(store.get('book'))
    await undo()
    expect(store.get('book')).toEqual({ version: 1, current: MAIN, branches: [] })
    expect(workbook().save().resources?.find((r) => r.name === BRANCHES_RESOURCE)?.data ?? '').toBe('')
    // Mutations carry the unit id and a key (collaboration sends them keyed).
    const { redo } = store.branchMutations('book', 'b-2', null)
    expect(redo.params).toMatchObject({ unitId: 'book', key: 'b-2' })
  })

  it('writes a merge result as one undo step', async () => {
    const base = workbook().save() as unknown as MergeWorkbook
    const theirs = structuredClone(base)
    theirs.sheets!.s1!.cellData![0]![0] = { v: 10, t: 2 }
    theirs.sheets!.s3 = { id: 's3', name: 'Added', rowCount: 10, columnCount: 5, cellData: { 2: { 2: { v: 'new', t: 1, s: 'red' } } } }
    theirs.styles = { ...theirs.styles, red: { bg: { rgb: '#FF0000' } } }
    theirs.sheetOrder = ['s1', 's3', 's2']
    delete theirs.sheets!.s2
    theirs.sheetOrder = ['s1', 's3']
    // Ours: B1 edited in the grid.
    workbook().getSheetBySheetId('s1')!.getRange(0, 1).setValue(20)
    const ours = workbook().save() as unknown as MergeWorkbook
    const result = mergeWorkbooks(base, ours, theirs)
    expect(result.conflicts).toEqual([])
    const before = injector.get(IUndoRedoService).getUndoRedoStatus('book').undos
    const applied = applyMergedWorkbook(injector, 'book', result.merged, 'Merge what-if into main')
    expect(applied.error ?? 'ok').toBe('ok')
    expect(value('s1', 0, 0)).toBe(10)
    expect(value('s1', 0, 1)).toBe(20)
    expect(value('s3', 2, 2)).toBe('new')
    expect(workbook().getSheetBySheetId('s3')?.getRange(2, 2).getBackground()).toBe('#FF0000')
    expect(workbook().getSheetBySheetId('s2')).toBeNull()
    expect(workbook().getSheets().map((s) => s.getSheetId())).toEqual(['s1', 's3'])
    expect(injector.get(IUndoRedoService).getUndoRedoStatus('book').undos).toBe(before + 1)

    await undo()
    expect(value('s1', 0, 0)).toBe(1)
    expect(value('s1', 0, 1)).toBe(20)
    expect(workbook().getSheetBySheetId('s3')).toBeNull()
    expect(value('s2', 0, 0)).toBe('keep')
    expect(workbook().getSheets().map((s) => s.getSheetId())).toEqual(['s1', 's2'])
  })
})
