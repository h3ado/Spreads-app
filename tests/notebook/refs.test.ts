import type { Injector, IWorkbookData } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { type Notebook, newBlock, newNotebook } from '../../src/notebook/model'
import { moveNotebookRefs, moveNotebookText } from '../../src/notebook/refs'
import { NotebookStore } from '../../src/notebook/store'
import type { MoverContext } from '../../src/refs/mover'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'

const ctx: MoverContext = { homeSheetId: 's1', sheets: [{ id: 's1', name: 'Sheet1' }, { id: 's2', name: 'Data' }] }
const insertRow = { kind: 'insert', axis: 'row', sheetId: 's1', at: 0, count: 1 } as const

describe('notebook references (pure)', () => {
  it('moves inline live values but never their number format', () => {
    expect(moveNotebookText('Revenue {{=Sheet1!B2}} and {{B2 | h:mm}} and {{Revenue}}.', [insertRow], ctx))
      .toBe('Revenue {{=Sheet1!B3}} and {{B3 | h:mm}} and {{Revenue}}.')
    expect(moveNotebookText('{{ =SUM(B2:B9) | $#,##0 }}', [insertRow], ctx)).toBe('{{ =SUM(B3:B10) | $#,##0 }}')
    expect(moveNotebookText('{{not a reference here}} A1', [insertRow], ctx)).toBe('{{not a reference here}} A1')
  })

  it('moves range, chart and formula blocks and keeps untouched notebooks identical', () => {
    const notebook = newNotebook('N', [
      newBlock('range', { ref: 'Sheet1!A1:B3' }),
      newBlock('chart', { ref: 'A1:B3' }),
      newBlock('formula', { formula: '=SUM(Sheet1!B1:B3)' }),
      newBlock('text', { text: '{{=Data!A1}}' }),
    ])
    const moved = moveNotebookRefs(notebook, [insertRow], ctx)
    expect(moved.blocks.map((b) => ('ref' in b ? b.ref : 'formula' in b ? b.formula : 'text' in b ? b.text : ''))).toEqual(['Sheet1!A2:B4', 'A2:B4', '=SUM(Sheet1!B2:B4)', '{{=Data!A1}}'])
    expect(moveNotebookRefs(notebook, [{ kind: 'insert', axis: 'row', sheetId: 's1', at: 50, count: 1 }], ctx)).toBe(notebook)
  })
})

describe('notebook references follow Univer commands', () => {
  let engine: HeadlessEngine | null = null
  let store: NotebookStore | null = null
  afterEach(() => {
    store?.dispose()
    engine?.dispose()
    store = null
    engine = null
  })

  function open() {
    engine = createHeadlessEngine({
      workbook: {
        id: 'book', sheetOrder: ['s1', 's2'],
        sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 100, columnCount: 20 }, s2: { id: 's2', name: 'Data', rowCount: 100, columnCount: 20 } },
      } as Partial<IWorkbookData>,
    })
    const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    injector.get(IUniverInstanceService).focusUnit('book')
    store = new NotebookStore(injector)
    const notebook = newNotebook('Report', [
      newBlock('range', { ref: 'Sheet1!A1:B3' }),
      newBlock('text', { text: 'Value {{=Sheet1!B2}}' }),
      newBlock('range', { ref: 'Data!A1:B2' }),
    ])
    store.set('book', notebook.id, notebook, { undoable: false })
    const commands = injector.get(ICommandService)
    const current = (): Notebook => store!.get('book').notebooks[0]
    const refs = () => current().blocks.map((b) => (b.type === 'range' ? b.ref : b.type === 'text' ? b.text : ''))
    return { commands, refs }
  }

  it('insert a row above: same data, refs move; undo and redo move them back and forth', async () => {
    const { commands, refs } = open()
    expect(await commands.executeCommand('sheet.command.insert-row', { unitId: 'book', subUnitId: 's1', direction: 0, range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 19 } })).toBe(true)
    expect(refs()).toEqual(['Sheet1!A2:B4', 'Value {{=Sheet1!B3}}', 'Data!A1:B2'])
    await commands.executeCommand('univer.command.undo')
    expect(refs()).toEqual(['Sheet1!A1:B3', 'Value {{=Sheet1!B2}}', 'Data!A1:B2'])
    await commands.executeCommand('univer.command.redo')
    expect(refs()).toEqual(['Sheet1!A2:B4', 'Value {{=Sheet1!B3}}', 'Data!A1:B2'])
  })

  it('deleting rows makes a lost reference #REF!', async () => {
    const { commands, refs } = open()
    await commands.executeCommand('sheet.command.remove-row', { unitId: 'book', subUnitId: 's1', range: { startRow: 0, endRow: 4, startColumn: 0, endColumn: 19 } })
    expect(refs()).toEqual(['Sheet1!#REF!', 'Value {{=Sheet1!#REF!}}', 'Data!A1:B2'])
    await commands.executeCommand('univer.command.undo')
    expect(refs()[0]).toBe('Sheet1!A1:B3')
  })

  it('renaming and deleting a sheet', async () => {
    const { commands, refs } = open()
    await commands.executeCommand('sheet.command.set-worksheet-name', { unitId: 'book', subUnitId: 's1', name: 'Sales 2025' })
    expect(refs()).toEqual(["'Sales 2025'!A1:B3", "Value {{='Sales 2025'!B2}}", 'Data!A1:B2'])
    await commands.executeCommand('univer.command.undo')
    expect(refs()[0]).toBe('Sheet1!A1:B3')
    await commands.executeCommand('sheet.command.remove-sheet', { unitId: 'book', subUnitId: 's2' })
    expect(refs()[2]).toBe('#REF!')
    await commands.executeCommand('univer.command.undo')
    expect(refs()[2]).toBe('Data!A1:B2')
  })

  it('moving rows and cut-and-paste', async () => {
    const { commands, refs } = open()
    // Row 1 moved below row 3: B2 is now row 1.
    expect(await commands.executeCommand('sheet.command.move-rows', { unitId: 'book', subUnitId: 's1', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 19, rangeType: 1 }, fromRange: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 19 }, toRange: { startRow: 3, endRow: 3, startColumn: 0, endColumn: 19 } })).toBe(true)
    expect(refs()[1]).toBe('Value {{=Sheet1!B1}}')
    await commands.executeCommand('univer.command.undo')
    expect(refs()[1]).toBe('Value {{=Sheet1!B2}}')
    await commands.executeCommand('sheet.command.move-range', { fromRange: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 }, toRange: { startRow: 10, endRow: 12, startColumn: 4, endColumn: 5 } })
    expect(refs().slice(0, 2)).toEqual(['Sheet1!E11:F13', 'Value {{=Sheet1!F12}}'])
  })
})
