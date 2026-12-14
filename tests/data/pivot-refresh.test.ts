import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import type { DataController } from '../../src/data/controller'
import { AUTO_REFRESH_DELAY_MS } from '../../src/data/model/auto-refresh'
import type { PivotGrid } from '../../src/data/pivot/layout'
import { DEFAULT_OPTIONS, type PivotDef } from '../../src/data/pivot/model'
import { PivotManager } from '../../src/data/pivots'
import { DataStore, SET_PIVOT_MUTATION, type SetPivotParams } from '../../src/data/store'

// The undo snapshot of a cell write reads Univer's live workbook, which these tests do not run.
vi.mock('@univerjs/sheets', async (original) => ({ ...(await original<typeof import('@univerjs/sheets')>()), SetRangeValuesUndoMutationFactory: () => ({}) }))

const UNIT = 'book'
const SET_RANGE_VALUES = 'sheet.mutation.set-range-values'

function pivot(more: Partial<PivotDef> = {}): PivotDef {
  return {
    id: 'p1',
    name: 'PivotTable1',
    source: { kind: 'range', sheetId: 'data', range: { startRow: 0, endRow: 8, startColumn: 0, endColumn: 3 } },
    rows: [{ column: 'Region' }],
    columns: [],
    values: [{ column: 'Revenue', aggregate: 'sum' }],
    filters: [],
    options: { ...DEFAULT_OPTIONS },
    anchor: { sheetId: 'out', row: 0, column: 0 },
    footprint: { rows: 3, columns: 2 },
    chartArea: null,
    chartIds: [],
    ...more,
  }
}

const GRID: PivotGrid = {
  cells: [[{ v: 'Region', role: 'corner' }, { v: 'Sum of Revenue', role: 'columnHeader' }], [{ v: 'East', role: 'rowHeader' }, { v: 1, role: 'value' }]],
  rows: 2, columns: 2, headerRows: 1, headerColumns: 1, messages: [], chartArea: null,
}

/** Just enough of the data controller and Univer for the pivot manager's own logic. */
function setup(defs: PivotDef[]) {
  const store = new DataStore()
  store.load(UNIT, { version: 3, tables: [], pivots: defs, model: { relationships: [], measures: [], calculatedColumns: [], diagram: [] }, dataSheets: [] } as never)
  let listener: ((command: { id: string; type: number; params: unknown }) => void) | null = null
  const executed: Array<{ redo: Array<{ id: string; params: unknown }>; undoable: boolean; label?: string }> = []
  const sheet = { getCellRaw: () => null, getRowCount: () => 1000, getColumnCount: () => 26 }
  const workbook = { getSheetBySheetId: () => sheet, getSheets: () => [], getStyles: () => ({ getStyleByCell: () => null }) }
  const controller = {
    disposed: false,
    store,
    injector: { get: () => ({ getDrawingData: () => ({}) }) },
    api: {
      Event: {},
      addEvent: () => ({ dispose() {} }),
      getWorkbook: () => ({ getWorkbook: () => workbook }),
    },
    onCommand: (fn: typeof listener) => {
      listener = fn
      return { dispose() {} }
    },
    activeUnitId: () => UNIT,
    bump: () => {},
    notify: () => {},
    getPanel: () => null,
    execute: (unitId: string, redo: Array<{ id: string; params: unknown }>, _undo: unknown, undoable: boolean, label?: string) => {
      executed.push({ redo, undoable, label })
      for (const mutation of redo) if (mutation.id === SET_PIVOT_MUTATION) store.setPivot(mutation.params as SetPivotParams)
    },
  } as unknown as DataController
  const manager = new PivotManager(controller)
  store.subscribe((event) => event.type === 'pivot' && manager.onStore(event))
  const computed: string[] = []
  vi.spyOn(manager, 'compute').mockImplementation(async (_unitId, def) => {
    computed.push(def.id)
    return GRID
  })
  const edit = (sheetId: string, row: number, column: number) => listener!({ id: SET_RANGE_VALUES, type: 2, params: { unitId: UNIT, subUnitId: sheetId, cellValue: { [row]: { [column]: { v: 5 } } } } })
  return { manager, store, computed, executed, edit }
}

describe('pivots refresh when their data changes', () => {
  beforeEach(() => vi.useFakeTimers())
  afterEach(() => vi.useRealTimers())

  it('redraws once, 500 ms after the last edit inside the source', async () => {
    const { computed, edit } = setup([pivot()])
    await Promise.resolve()
    edit('data', 2, 1)
    vi.advanceTimersByTime(300)
    edit('data', 3, 1)
    vi.advanceTimersByTime(AUTO_REFRESH_DELAY_MS - 1)
    expect(computed).toEqual([])
    vi.advanceTimersByTime(1)
    await vi.runAllTimersAsync()
    expect(computed).toEqual(['p1'])
    expect(AUTO_REFRESH_DELAY_MS).toBe(500)
  })

  it('ignores edits outside the source and on other sheets', async () => {
    const { computed, edit } = setup([pivot()])
    await Promise.resolve()
    edit('data', 20, 1)
    edit('other', 2, 1)
    await vi.runAllTimersAsync()
    expect(computed).toEqual([])
  })

  it('only marks the pivot stale when "Refresh when data changes" is off', async () => {
    const { manager, computed, edit } = setup([pivot({ refreshOnChange: false })])
    await Promise.resolve()
    edit('data', 2, 1)
    await vi.runAllTimersAsync()
    expect(computed).toEqual([])
    expect(manager.isStale('p1')).toBe(true)
  })

  it('writes the refreshed cells without an undo step of its own', async () => {
    const { manager, executed, edit } = setup([pivot()])
    await Promise.resolve()
    edit('data', 2, 1)
    await vi.runAllTimersAsync()
    expect(manager.problem('p1')).toBeNull()
    expect(executed).toHaveLength(1)
    expect(executed[0].undoable).toBe(false)
    expect(executed[0].redo.some((mutation) => mutation.id === SET_RANGE_VALUES)).toBe(true)
  })

  it('redraws after a structural follow that asks for it, never clearing the old place', async () => {
    const { store, computed, executed } = setup([pivot()])
    await Promise.resolve()
    const moved = pivot({ anchor: { sheetId: 'out', row: 4, column: 0 } })
    store.setPivot({ unitId: UNIT, id: 'p1', pivot: moved, follow: 'quiet' })
    await vi.runAllTimersAsync()
    expect(computed).toEqual([])
    store.setPivot({ unitId: UNIT, id: 'p1', pivot: { ...moved, footprint: { rows: 5, columns: 2 } }, follow: 'refresh' })
    await vi.runAllTimersAsync()
    expect(computed).toEqual(['p1'])
    // Only the (stretched) footprint at the new place is cleared: rows 4..8, never rows 0..2.
    const cleared = executed[0].redo.find((mutation) => mutation.id === SET_RANGE_VALUES)!.params as { cellValue: Record<string, unknown> }
    expect(Object.keys(cleared.cellValue).map(Number).sort((a, b) => a - b)).toEqual([4, 5, 6, 7, 8])
  })

  it('names user changes in the undo history', async () => {
    const { manager, executed } = setup([pivot()])
    await Promise.resolve()
    vi.useRealTimers()
    await manager.setCalculatedField('p1', { name: 'Margin', formula: 'Revenue - Cost' })
    expect(executed.at(-1)).toMatchObject({ undoable: true, label: 'Add calculated field Margin' })
  })
})
