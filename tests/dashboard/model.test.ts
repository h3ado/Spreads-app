import { describe, expect, it } from 'vitest'
import { align, applyLayout, distribute, equalSize, snapToGrid } from '../../src/dashboard/layout'
import { dashboardVerdict, DEFAULT_SETTINGS, type GuardContext, inInputCells, isDefault, readDashboard, toggleInputCells } from '../../src/dashboard/model'
import { dashboardFlag, dashboardLink } from '../../src/dashboard/share'

const cell = (row: number, column: number) => ({ startRow: row, endRow: row, startColumn: column, endColumn: column })

describe('dashboard settings', () => {
  it('reads saved settings defensively', () => {
    expect(readDashboard(undefined)).toEqual(DEFAULT_SETTINGS)
    expect(isDefault(readDashboard({}))).toBe(true)
    const settings = readDashboard({ openInDashboard: true, sheets: ['a', 3, 'b'], showTabs: false, grid: 20, inputCells: { a: [cell(1, 1), { startRow: 5, endRow: 1, startColumn: 0, endColumn: 0 }], b: 'x' } })
    expect(settings).toEqual({ openInDashboard: true, sheets: ['a', 'b'], showTabs: false, grid: 20, inputCells: { a: [cell(1, 1)] } })
    expect(readDashboard({ grid: 1000 }).grid).toBe(8)
  })

  it('decides input cells cell by cell, across adjacent ranges', () => {
    const ranges = [{ startRow: 0, endRow: 4, startColumn: 1, endColumn: 1 }, { startRow: 0, endRow: 4, startColumn: 2, endColumn: 2 }]
    expect(inInputCells(ranges, cell(3, 1))).toBe(true)
    expect(inInputCells(ranges, { startRow: 1, endRow: 2, startColumn: 1, endColumn: 2 })).toBe(true)
    expect(inInputCells(ranges, { startRow: 1, endRow: 5, startColumn: 1, endColumn: 2 })).toBe(false)
    expect(inInputCells(ranges, cell(0, 0))).toBe(false)
    expect(inInputCells([], cell(0, 0))).toBe(false)
  })

  it('marks and unmarks input cells, splitting a range around the unmarked part', () => {
    let settings = toggleInputCells(DEFAULT_SETTINGS, 's', { startRow: 0, endRow: 2, startColumn: 0, endColumn: 0 }, false)
    expect(settings.inputCells.s).toEqual([{ startRow: 0, endRow: 2, startColumn: 0, endColumn: 0 }])
    settings = toggleInputCells(settings, 's', cell(1, 0), true)
    expect(settings.inputCells.s).toEqual([cell(0, 0), cell(2, 0)])
    settings = toggleInputCells(settings, 's', { startRow: 0, endRow: 9, startColumn: 0, endColumn: 9 }, true)
    expect(settings.inputCells).toEqual({})
  })
})

describe('dashboard mode guard', () => {
  const COMMAND = 0
  const OPERATION = 1
  const MUTATION = 2
  const ctx = (overrides: Partial<GuardContext> = {}): GuardContext => ({
    sheets: ['dash'],
    activeSheetId: 'dash',
    editable: (sheetId, range) => sheetId === 'dash' && inInputCells([{ startRow: 4, endRow: 4, startColumn: 4, endColumn: 5 }], range),
    selection: () => [cell(0, 0)],
    drawingUpdateAllowed: (params) => (params as { ok?: boolean }).ok === true,
    ...overrides,
  })

  it('lets input cells be edited and refuses every other cell', () => {
    expect(dashboardVerdict({ id: 'sheet.command.set-range-values', type: COMMAND, params: { subUnitId: 'dash', range: cell(4, 4) } }, ctx())).toEqual({ allow: true })
    expect(dashboardVerdict({ id: 'sheet.command.set-range-values', type: COMMAND, params: { subUnitId: 'dash', range: cell(4, 5) } }, ctx())).toEqual({ allow: true })
    expect(dashboardVerdict({ id: 'sheet.command.set-range-values', type: COMMAND, params: { subUnitId: 'dash', range: cell(0, 0) } }, ctx()).allow).toBe(false)
    // Without a range the command acts on the selection.
    expect(dashboardVerdict({ id: 'sheet.command.clear-selection-content', type: COMMAND, params: {} }, ctx()).allow).toBe(false)
    expect(dashboardVerdict({ id: 'sheet.command.clear-selection-content', type: COMMAND, params: {} }, ctx({ selection: () => [cell(4, 4)] })).allow).toBe(true)
  })

  it('refuses structural and formatting edits', () => {
    for (const id of ['sheet.command.insert-row', 'sheet.command.remove-col', 'sheet.command.set-style', 'sheet.command.move-range', 'sheet.command.delete-drawing', 'sheet.command.set-worksheet-name', 'sheet.command.add-table', 'sheet.command.remove-sheet-filter']) {
      expect(dashboardVerdict({ id, type: COMMAND, params: {} }, ctx()).allow, id).toBe(false)
    }
  })

  it('keeps slicers, filters, selection, copy and undo working', () => {
    for (const id of ['sheet.command.set-table-filter', 'sheet.command.set-filter-criteria', 'sheet.command.copy', 'univer.command.undo', 'sheet.operation.set-selections', 'dashboard.toggle-mode', 'sheet.command.set-zoom-ratio']) {
      expect(dashboardVerdict({ id, type: id.includes('operation') ? OPERATION : COMMAND, params: {} }, ctx()).allow, id).toBe(true)
    }
  })

  it('lets slicers and controls change what they hold but not where they are', () => {
    expect(dashboardVerdict({ id: 'sheet.command.set-sheet-image', type: COMMAND, params: { ok: true } }, ctx()).allow).toBe(true)
    expect(dashboardVerdict({ id: 'sheet.command.set-sheet-image', type: COMMAND, params: { ok: false } }, ctx()).allow).toBe(false)
  })

  it('never stops mutations, and keeps the view on the dashboard sheets', () => {
    expect(dashboardVerdict({ id: 'sheet.mutation.set-range-values', type: MUTATION, params: {} }, ctx()).allow).toBe(true)
    expect(dashboardVerdict({ id: 'sheet.operation.set-worksheet-active', type: OPERATION, params: { subUnitId: 'data' } }, ctx()).allow).toBe(false)
    expect(dashboardVerdict({ id: 'sheet.operation.set-worksheet-active', type: OPERATION, params: { subUnitId: 'dash' } }, ctx()).allow).toBe(true)
  })
})

describe('layout helper', () => {
  const boxes = [
    { left: 53, top: 31, width: 100, height: 50 },
    { left: 210, top: 90, width: 60, height: 80 },
    { left: 400, top: 10, width: 40, height: 40 },
  ]

  it('snaps corners and sizes to the grid from the cell origin', () => {
    expect(snapToGrid([{ left: 53, top: 31, width: 100, height: 50 }], 10, { x: 46, y: 20 })).toEqual([{ left: 56, top: 30, width: 100, height: 50 }])
    expect(snapToGrid([{ left: 50, top: 22, width: 3, height: 3 }], 10)[0].width).toBe(10)
  })

  it('aligns to the outermost edge or the centre line', () => {
    expect(align(boxes, 'left').map((b) => b.left)).toEqual([53, 53, 53])
    expect(align(boxes, 'right').map((b) => b.left + b.width)).toEqual([440, 440, 440])
    expect(align(boxes, 'top').map((b) => b.top)).toEqual([10, 10, 10])
    expect(align(boxes, 'bottom').map((b) => b.top + b.height)).toEqual([170, 170, 170])
    expect(align(boxes, 'middle').map((b) => b.top + b.height / 2)).toEqual([90, 90, 90])
  })

  it('distributes with equal gaps, keeping the outer objects in place', () => {
    const out = distribute(boxes, 'horizontal')
    expect(out[0].left).toBe(53)
    expect(out[2].left).toBe(400)
    const gap1 = out[1].left - (out[0].left + out[0].width)
    const gap2 = out[2].left - (out[1].left + out[1].width)
    expect(Math.abs(gap1 - gap2)).toBeLessThanOrEqual(1)
    expect(distribute(boxes.slice(0, 2), 'vertical')).toEqual(boxes.slice(0, 2))
  })

  it('makes every object the size of the first', () => {
    expect(equalSize(boxes, 'both').map((b) => [b.width, b.height])).toEqual([[100, 50], [100, 50], [100, 50]])
    expect(equalSize(boxes, 'width').map((b) => [b.width, b.height])).toEqual([[100, 50], [100, 80], [100, 40]])
    expect(applyLayout(boxes, { kind: 'size', dimension: 'height' }).map((b) => b.height)).toEqual([50, 50, 50])
  })
})

describe('dashboard share links', () => {
  it('adds the dashboard flag to a view link and reads it back', () => {
    const link = dashboardLink('http://127.0.0.1:5202/#share=abc123', 'sheet-2')
    expect(link).toBe('http://127.0.0.1:5202/#share=abc123&dashboard=sheet-2')
    expect(dashboardFlag(link.split('#')[1])).toBe('sheet-2')
    expect(new URLSearchParams(link.split('#')[1]).get('share')).toBe('abc123')
    expect(dashboardFlag('#share=abc')).toBeNull()
  })
})
