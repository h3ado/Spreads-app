import { afterEach, describe, expect, it } from 'vitest'
import { ICommandService, IUniverInstanceService } from '@univerjs/presets'
import type { Frame } from '../../src/audit/overlay'
import { changesBetween, highlightsOf } from '../../src/history/changes'
import { cellDataFor, restoreCell } from '../../src/history/controller'
import { highlightMarkup } from '../../src/history/overlay'
import type { Snapshot, SnapshotCell } from '../../src/workbook/diff'
import { createEngine, type Engine } from '../collab/sim'

let engine: Engine | null = null
afterEach(() => {
  engine?.dispose()
  engine = null
})

function open() {
  engine = createEngine()
  const unitId = 'book'
  engine.univerAPI.createWorkbook({ id: unitId, name: 'Book', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 20, columnCount: 10, cellData: { 0: { 0: { v: 1 } }, 2: { 1: { v: 'now' } } } } } })
  engine.injector.get(IUniverInstanceService).focusUnit(unitId)
  const commands = engine.injector.get(ICommandService)
  const sheet = () => engine!.univerAPI.getWorkbook(unitId)!.getSheetBySheetId('s1')!
  return { unitId, commands, sheet }
}

describe('restore this value', () => {
  it('is one write and one undo step', async () => {
    const { unitId, commands, sheet } = open()
    expect(await restoreCell(commands, { unitId, sheetId: 's1', row: 2, col: 1 }, { v: 'then' })).toBe(true)
    expect(sheet().getRange(2, 1).getValue()).toBe('then')
    await commands.executeCommand('univer.command.undo')
    expect(sheet().getRange(2, 1).getValue()).toBe('now')
    await commands.executeCommand('univer.command.redo')
    expect(sheet().getRange(2, 1).getValue()).toBe('then')
  })

  it('restores a formula, and an empty cell', async () => {
    const { unitId, commands, sheet } = open()
    await restoreCell(commands, { unitId, sheetId: 's1', row: 2, col: 1 }, { f: '=A1+1' })
    expect(sheet().getRange(2, 1).getFormula()).toBe('=A1+1')
    await restoreCell(commands, { unitId, sheetId: 's1', row: 2, col: 1 }, null)
    expect(sheet().getRange(2, 1).getValue() ?? null).toBeNull()
    expect(sheet().getRange(2, 1).getFormula()).toBe('')
    await commands.executeCommand('univer.command.undo')
    expect(sheet().getRange(2, 1).getFormula()).toBe('=A1+1')
  })

  it('cell data clears what the summary does not set', () => {
    expect(cellDataFor({ v: 5 })).toEqual({ v: 5, f: null, si: null, p: null })
    expect(cellDataFor({ f: '=1' })).toEqual({ f: '=1', si: null, p: null })
    expect(cellDataFor(null)).toEqual({ v: null, f: null, si: null, p: null })
  })
})

describe('show changes highlighting', () => {
  const book = (cells: Record<string, SnapshotCell>, styles: Snapshot['styles'] = {}): Snapshot => {
    const cellData: Record<number, Record<number, SnapshotCell>> = {}
    for (let r = 0; r < 6; r++) for (let c = 0; c < 4; c++) (cellData[r] ??= {})[c] = { v: `r${r}c${c}` }
    for (const [key, cell] of Object.entries(cells)) {
      const [r, c] = key.split(',').map(Number)
      ;(cellData[r] ??= {})[c] = cell
    }
    return { sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', cellData } }, styles }
  }
  // A frame whose cells are 10 x 10 px boxes, everything visible.
  const frame: Frame = {
    unitId: 'u',
    sheetId: 's1',
    zoom: 1,
    visible: [{ startRow: 0, endRow: 20, startColumn: 0, endColumn: 6 }],
    projection: {
      box: (r: { startRow: number; endRow: number; startColumn: number; endColumn: number }) => ({ left: r.startColumn * 10, right: (r.endColumn + 1) * 10, top: r.startRow * 10, bottom: (r.endRow + 1) * 10 }),
    } as unknown as Frame['projection'],
  }

  it('draws value, formula and format marks and an inserted-row band, from the compare', () => {
    const before = book({})
    const afterCells = book({ '1,1': { v: 'edited' }, '2,2': { f: '=A1', v: 0 }, '3,3': { v: 'r3c3', s: { bl: 1 } } })
    // Insert a row at 4 (shifts rows 4.. down).
    const sheet = afterCells.sheets!.s1!
    const shifted: Record<number, Record<number, SnapshotCell>> = {}
    for (const [r, cols] of Object.entries(sheet.cellData!)) shifted[Number(r) >= 4 ? Number(r) + 1 : Number(r)] = cols as Record<number, SnapshotCell>
    shifted[4] = { 0: { v: 'new row' }, 1: { v: 1 }, 2: { v: 2 }, 3: { v: 3 } }
    sheet.cellData = shifted
    const result = changesBetween(before, afterCells)
    const markup = highlightMarkup(highlightsOf('u', result), frame)
    expect(markup).toContain('<rect class="hi-cell hi-cell--value" x="11" y="11"')
    expect(markup).toContain('<rect class="hi-cell hi-cell--formula" x="21" y="21"')
    expect(markup).toContain('<rect class="hi-cell hi-cell--format" x="31" y="31"')
    expect(markup).toMatch(/<rect class="hi-band" x="0" y="40.5"/)
    // Nothing for another workbook, and nothing once cleared.
    expect(highlightMarkup(highlightsOf('other', result), frame)).toBe('')
    expect(highlightMarkup(null, frame)).toBe('')
  })
})
