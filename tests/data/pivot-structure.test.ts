import { describe, expect, it } from 'vitest'
import { followPivots } from '../../src/data/pivot/follow'
import { DEFAULT_OPTIONS, type PivotDef } from '../../src/data/pivot/model'
import { followPivot, followTable, type TableShape, tableForRange, tableSourceRange } from '../../src/data/pivot/shift'
import { SET_PIVOT_MUTATION } from '../../src/data/store'

/** Source A1:D9 on sheet "data"; output at F3, 5 rows × 3 columns, on the same sheet. */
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
    anchor: { sheetId: 'data', row: 2, column: 5 },
    footprint: { rows: 5, columns: 3 },
    chartArea: null,
    chartIds: [],
    ...more,
  }
}

const rows = (kind: 'insert' | 'remove', at: number, count: number, sheetId = 'data') => ({ kind, axis: 'row' as const, sheetId, at, count })
const cols = (kind: 'insert' | 'remove', at: number, count: number, sheetId = 'data') => ({ kind, axis: 'column' as const, sheetId, at, count })

describe('pivot source follows structure changes', () => {
  it('grows when rows are inserted inside it, without redrawing for blank rows', () => {
    const result = followPivot(pivot({ anchor: { sheetId: 'out', row: 0, column: 0 } }), rows('insert', 4, 2))!
    expect(result.next.source).toMatchObject({ range: { startRow: 0, endRow: 10 } })
    expect(result.refresh).toBe(false)
    // On the same sheet the insert also splits the output beside it, which needs a redraw.
    expect(followPivot(pivot(), rows('insert', 4, 2))!.refresh).toBe(true)
  })

  it('moves when rows are inserted above it or columns to its left', () => {
    expect(followPivot(pivot(), rows('insert', 0, 3))!.next.source).toMatchObject({ range: { startRow: 3, endRow: 11 } })
    expect(followPivot(pivot(), cols('insert', 0, 1))!.next.source).toMatchObject({ range: { startColumn: 1, endColumn: 4 } })
  })

  it('grows when columns are inserted inside it', () => {
    expect(followPivot(pivot(), cols('insert', 2, 1))!.next.source).toMatchObject({ range: { startColumn: 0, endColumn: 4 } })
  })

  it('shrinks and redraws when rows inside it are deleted', () => {
    const result = followPivot(pivot(), rows('remove', 3, 2))!
    expect(result.next.source).toMatchObject({ range: { startRow: 0, endRow: 6 } })
    expect(result.refresh).toBe(true)
  })

  it('becomes invalid when all of it is deleted', () => {
    const result = followPivot(pivot({ anchor: { sheetId: 'other', row: 0, column: 0 } }), cols('remove', 0, 4))!
    expect(result.next.source).toMatchObject({ deleted: true })
    expect(result.refresh).toBe(true)
  })

  it('ignores changes on other sheets and below or right of it', () => {
    expect(followPivot(pivot(), rows('insert', 0, 3, 'elsewhere'))).toBeNull()
    expect(followPivot(pivot({ anchor: { sheetId: 'out', row: 0, column: 0 } }), rows('insert', 20, 3))).toBeNull()
  })
})

describe('pivot output follows structure changes', () => {
  it('moves down when rows are inserted above it, and right for columns to its left', () => {
    const down = followPivot(pivot({ source: { kind: 'table', tableId: 't' } }), rows('insert', 1, 4))!
    expect(down.next.anchor).toEqual({ sheetId: 'data', row: 6, column: 5 })
    expect(down.next.footprint).toEqual({ rows: 5, columns: 3 })
    expect(down.refresh).toBe(false)
    const right = followPivot(pivot({ source: { kind: 'table', tableId: 't' } }), cols('insert', 4, 2))!
    expect(right.next.anchor).toEqual({ sheetId: 'data', row: 2, column: 7 })
  })

  it('moves up when rows above it are deleted', () => {
    expect(followPivot(pivot({ source: { kind: 'table', tableId: 't' } }), rows('remove', 0, 2))!.next.anchor.row).toBe(0)
  })

  it('stretches over rows inserted inside it and redraws to close the gap', () => {
    const result = followPivot(pivot({ source: { kind: 'table', tableId: 't' } }), rows('insert', 4, 2))!
    expect(result.next.anchor.row).toBe(2)
    expect(result.next.footprint).toEqual({ rows: 7, columns: 3 })
    expect(result.refresh).toBe(true)
  })

  it('shrinks when some of its rows are deleted, and forgets its cells when all are', () => {
    const some = followPivot(pivot({ source: { kind: 'table', tableId: 't' } }), rows('remove', 1, 3))!
    expect(some.next.anchor.row).toBe(1)
    expect(some.next.footprint).toEqual({ rows: 3, columns: 3 })
    expect(some.refresh).toBe(true)
    const all = followPivot(pivot({ source: { kind: 'table', tableId: 't' } }), cols('remove', 5, 3))!
    expect(all.next.footprint).toBeNull()
    expect(all.refresh).toBe(false)
  })

  it('moves source and output together when both are pushed', () => {
    const result = followPivot(pivot(), rows('insert', 0, 1))!
    expect(result.next.anchor.row).toBe(3)
    expect(result.next.source).toMatchObject({ range: { startRow: 1, endRow: 9 } })
  })

  it('moves an output that has not been drawn yet by its anchor', () => {
    const result = followPivot(pivot({ footprint: null, source: { kind: 'table', tableId: 't' } }), rows('insert', 0, 2))!
    expect(result.next.anchor.row).toBe(4)
  })
})

describe('structural commands give undoable set-pivot mutations', () => {
  const store = (defs: PivotDef[]) => ({ pivots: () => defs })

  it('pairs each move with its undo and marks follows', () => {
    const before = pivot()
    const result = followPivots(store([before]), { ...rows('remove', 3, 1), unitId: 'u' })!
    expect(result.redos).toHaveLength(1)
    expect(result.redos[0]).toMatchObject({ id: SET_PIVOT_MUTATION, params: { unitId: 'u', id: 'p1', follow: 'refresh' } })
    expect(result.undos[0]).toMatchObject({ id: SET_PIVOT_MUTATION, params: { pivot: before, follow: 'refresh' } })
  })

  it('changes nothing on a sheet rename (sheets are kept by id)', () => {
    expect(followPivots(store([pivot()]), { kind: 'rename', unitId: 'u', sheetId: 'data', oldName: 'Data', newName: 'Sales' })).toBeNull()
  })

  it('deletes a pivot with the sheet it is on, and only that one', () => {
    const onOther = pivot({ id: 'p2', anchor: { sheetId: 'report', row: 0, column: 0 } })
    const result = followPivots(store([pivot(), onOther]), { kind: 'remove-sheet', unitId: 'u', sheetId: 'report', name: 'Report' })!
    expect(result.redos.map((m) => (m.params as { id: string; pivot: unknown }))).toEqual([{ unitId: 'u', id: 'p2', pivot: null, follow: 'quiet' }])
    expect((result.undos[0].params as { pivot: PivotDef }).pivot).toBe(onOther)
  })
})

describe('table sources', () => {
  const table: TableShape = { id: 'tbl', sheetId: 'data', range: { startRow: 0, endRow: 8, startColumn: 0, endColumn: 3 }, hasHeader: true, totalsRowCount: 0 }

  it('reads the header and data rows, not the totals row', () => {
    expect(tableSourceRange({ ...table, totalsRowCount: 1 })).toEqual({ startRow: 0, endRow: 7, startColumn: 0, endColumn: 3 })
    expect(tableSourceRange({ ...table, hasHeader: false })).toBeNull()
  })

  it('links a new pivot to the table its range is', () => {
    expect(tableForRange(pivot().source, [table])?.id).toBe('tbl')
    expect(tableForRange({ kind: 'range', sheetId: 'data', range: { startRow: 0, endRow: 5, startColumn: 0, endColumn: 3 } }, [table])).toBeNull()
  })

  it('follows the table as it grows or moves', () => {
    const source = { kind: 'range' as const, sheetId: 'data', range: table.range, table: 'tbl' }
    expect(followTable(source, [table])).toBeNull()
    expect(followTable(source, [{ ...table, range: { ...table.range, endRow: 12 } }])).toEqual({ ...source, range: { ...table.range, endRow: 12 } })
    expect(followTable(source, [{ ...table, sheetId: 'moved' }])).toMatchObject({ sheetId: 'moved' })
    // A table that is not listed (deleted, or not loaded yet) leaves the last range in place.
    expect(followTable(source, [])).toBeNull()
    // A plain range never follows a table.
    expect(followTable(pivot().source, [{ ...table, range: { ...table.range, endRow: 12 } }])).toBeNull()
  })
})
