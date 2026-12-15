import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { keyedInfo, sameKeyConflict } from '../../../src/collab/ot/keyed'
import { decodeState, encodeState, STATE_VERSION } from '../../../src/data/db/persist'
import { dependentPivots, RefreshScheduler, refreshesOnChange } from '../../../src/data/model/auto-refresh'
import { migrateModel } from '../../../src/data/model/types'
import { DEFAULT_OPTIONS, migratePivot, type PivotDef } from '../../../src/data/pivot/model'
import { shiftPivot } from '../../../src/data/pivot/shift'
import {
  DataStore, MODEL_MUTATIONS, SET_CALCULATED_COLUMN_MUTATION, SET_DATE_TABLE_MUTATION, SET_DIAGRAM_POSITION_MUTATION, SET_MEASURE_MUTATION, SET_RELATIONSHIP_MUTATION,
} from '../../../src/data/store'
import { RELATIONSHIPS, SECOND_ROUTE, TABLES } from './star'

const pivot = (id: string, source: PivotDef['source'], more: Partial<PivotDef> = {}): PivotDef => ({
  id, name: id, source, rows: [], columns: [], values: [], filters: [], options: DEFAULT_OPTIONS,
  anchor: { sheetId: 's1', row: 4, column: 2 }, footprint: { rows: 3, columns: 2 }, chartArea: null, chartIds: [], ...more,
})

/** A SHEET_DATA_PLUGIN payload as written before the data model existed (version 1). */
const V1_PAYLOAD = JSON.stringify({
  version: 1,
  tables: [{ id: 'tbl_1', name: 'sales', source: { fileName: 'sales.csv', format: 'csv', size: 10, hash: '' }, columns: [{ name: 'amount', type: 'DOUBLE', kind: 'number' }], rowCount: 2, storage: 'opfs', bytes: 100 }],
  pivots: [{ id: 'p1', name: 'P', source: { kind: 'table', tableId: 'tbl_1' }, rows: [], columns: [], values: [{ column: 'amount', aggregate: 'sum' }], filters: [], options: {}, anchor: { sheetId: 's', row: 0, column: 0 }, footprint: null }],
})

describe('SHEET_DATA_PLUGIN migration', () => {
  it('reads a version 1 payload with an empty model and writes the current version', () => {
    const state = decodeState(V1_PAYLOAD)
    expect(state.version).toBe(3)
    expect(STATE_VERSION).toBe(3)
    expect(state.dataSheets).toEqual([])
    expect(state.model).toEqual({ relationships: [], measures: [], calculatedColumns: [], diagram: {}, dateTables: [] })
    expect(state.tables[0].name).toBe('sales')
    expect(state.pivots[0].values[0]).toEqual({ column: 'amount', aggregate: 'sum', showAs: 'none' })
    expect(state.pivots[0].refreshOnChange).toBeUndefined()
    const store = new DataStore()
    store.load('u', state)
    expect(JSON.parse(store.serialize('u')).version).toBe(3)
  })

  it('round-trips the model and drops damaged entries', () => {
    const model = {
      relationships: [...RELATIONSHIPS, { id: 'bad' }, null],
      measures: [{ id: 'm', tableId: 'sales', name: 'Margin', expression: 'SUM(Profit)/SUM(Revenue)', format: '0%' }, { id: 'x', name: 'no table' }],
      calculatedColumns: [{ id: 'c', tableId: 'sales', name: 'Big', expression: '[Revenue] > 10', type: 'BOOLEAN' }],
      diagram: { sales: { x: 10.4, y: 20 }, products: { x: 'a', y: 1 } },
    }
    const state = decodeState(JSON.stringify({ version: 2, tables: [], pivots: [], model }))
    expect(state.model.relationships).toEqual(RELATIONSHIPS)
    expect(state.model.measures).toEqual([model.measures[0]])
    expect(state.model.calculatedColumns).toHaveLength(1)
    expect(state.model.diagram).toEqual({ sales: { x: 10, y: 20 } })
    expect(decodeState(encodeState(state))).toEqual(state)
    expect(migrateModel(undefined)).toEqual({ relationships: [], measures: [], calculatedColumns: [], diagram: {}, dateTables: [] })
  })

  it('keeps a range table\'s source range and the refresh switch', () => {
    const table = { id: 't', name: 'r', source: { fileName: 'Sheet1!A1:B3', format: 'csv', size: 1, hash: '', range: { sheetId: 's', range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 1 } } }, columns: [], rowCount: 2, storage: 'opfs' }
    const state = decodeState(JSON.stringify({ version: 2, tables: [table], pivots: [{ ...JSON.parse(V1_PAYLOAD).pivots[0], refreshOnChange: false }] }))
    expect(state.tables[0].source.range).toEqual(table.source.range)
    expect(state.pivots[0].refreshOnChange).toBe(false)
    expect(migratePivot({ ...JSON.parse(V1_PAYLOAD).pivots[0], values: [{ column: 'M', aggregate: 'sum', measure: 'm1' }] })?.values[0].measure).toBe('m1')
  })
})

describe('store', () => {
  it('applies model mutations, emits events and counts as content', () => {
    const store = new DataStore()
    const events: unknown[] = []
    store.subscribe((event) => events.push(event))
    expect(store.isEmpty('u')).toBe(true)
    store.setModel(MODEL_MUTATIONS[SET_RELATIONSHIP_MUTATION], { unitId: 'u', id: 'r1', value: RELATIONSHIPS[0] })
    store.setModel(MODEL_MUTATIONS[SET_MEASURE_MUTATION], { unitId: 'u', id: 'm', value: { id: 'm', tableId: 'sales', name: 'M', expression: 'SUM(Revenue)' } })
    store.setModel(MODEL_MUTATIONS[SET_DIAGRAM_POSITION_MUTATION], { unitId: 'u', id: 'sales', value: { x: 1, y: 2 } })
    expect(store.isEmpty('u')).toBe(false)
    expect(store.relationships('u')).toEqual([RELATIONSHIPS[0]])
    expect(store.model('u').diagram).toEqual({ sales: { x: 1, y: 2 } })
    expect(events).toContainEqual({ type: 'model', unitId: 'u', part: 'relationship', id: 'r1', before: null, after: RELATIONSHIPS[0] })
    store.setModel('relationship', { unitId: 'u', id: 'r1', value: null })
    expect(store.relationships('u')).toEqual([])
    expect(JSON.parse(store.serialize('u')).model.measures).toHaveLength(1)
    expect(Object.keys(MODEL_MUTATIONS)).toEqual([SET_RELATIONSHIP_MUTATION, SET_MEASURE_MUTATION, SET_CALCULATED_COLUMN_MUTATION, SET_DIAGRAM_POSITION_MUTATION, SET_DATE_TABLE_MUTATION])
    // Date-table marks are saved, undone and keyed like the rest of the model.
    store.setModel('dateTable', { unitId: 'u', id: 'dates', value: { tableId: 'dates', column: 'Date' } })
    expect(store.dateTables('u')).toEqual(new Map([['dates', 'Date']]))
    expect(JSON.parse(store.serialize('u')).model.dateTables).toEqual([{ tableId: 'dates', column: 'Date' }])
    expect(keyedInfo({ id: SET_DATE_TABLE_MUTATION, params: { unitId: 'u', id: 'dates', value: null } })?.key).toMatch(/dates/)
  })
})

describe('collaboration', () => {
  it('keys each model mutation by unit and item id', () => {
    for (const id of Object.keys(MODEL_MUTATIONS)) {
      const info = keyedInfo({ id, params: { unitId: 'u', id: 'item1', value: {} } })
      expect(info?.key).toBe(`${id}:${''}:item1`)
    }
  })

  it('resolves concurrent edits of the same relationship (last writer wins) and keeps different ones', () => {
    const local = { id: SET_RELATIONSHIP_MUTATION, params: { unitId: 'u', id: 'r1', value: { ...RELATIONSHIPS[0], active: false } } }
    const remote = { id: SET_RELATIONSHIP_MUTATION, params: { unitId: 'u', id: 'r1', value: RELATIONSHIPS[0] } }
    const other = { id: SET_MEASURE_MUTATION, params: { unitId: 'u', id: 'm1', value: null } }
    expect(sameKeyConflict(local, remote, keyedInfo(local)!, keyedInfo(remote)!)).toEqual([[local], []])
    expect(sameKeyConflict(local, other, keyedInfo(local)!, keyedInfo(other)!)).toEqual([[local], [other]])
  })
})

describe('auto refresh', () => {
  beforeEach(() => vi.useFakeTimers())
  afterEach(() => vi.useRealTimers())

  it('runs once per pivot after a burst of changes', () => {
    const run = vi.fn()
    const scheduler = new RefreshScheduler(run, 300)
    scheduler.schedule(['a'])
    vi.advanceTimersByTime(100)
    scheduler.schedule(['a', 'b'])
    vi.advanceTimersByTime(100)
    scheduler.schedule(['a'])
    expect(run).not.toHaveBeenCalled()
    vi.advanceTimersByTime(300)
    expect(run.mock.calls).toEqual([['b'], ['a']])
    vi.advanceTimersByTime(1000)
    expect(run).toHaveBeenCalledTimes(2)
    scheduler.schedule(['a'])
    scheduler.dispose()
    vi.advanceTimersByTime(1000)
    expect(run).toHaveBeenCalledTimes(2)
  })

  it('finds the pivots that read a table directly or through relationships', () => {
    const pivots = [
      pivot('overSales', { kind: 'table', tableId: 'sales' }),
      pivot('overProducts', { kind: 'table', tableId: 'products' }),
      pivot('overCustomers', { kind: 'table', tableId: 'customers' }, { refreshOnChange: false }),
      pivot('overCells', { kind: 'range', sheetId: 's', range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 } }),
    ]
    const ids = (tableId: string, rels = RELATIONSHIPS) => dependentPivots(pivots, tableId, TABLES, rels).map((p) => p.id)
    expect(ids('sales')).toEqual(['overSales'])
    expect(ids('categories')).toEqual(['overSales', 'overProducts'])
    expect(ids('customers')).toEqual(['overSales', 'overCustomers'])
    expect(ids('products', [...RELATIONSHIPS, SECOND_ROUTE])).toEqual(['overSales', 'overProducts', 'overCustomers'])
    expect(pivots.map(refreshesOnChange)).toEqual([true, true, false, true])
  })

  it('a table change redraws each dependent pivot once (fake timers end to end)', () => {
    const refresh = vi.fn()
    const scheduler = new RefreshScheduler(refresh)
    const pivots = [pivot('p1', { kind: 'table', tableId: 'sales' }), pivot('p2', { kind: 'table', tableId: 'sales' }, { refreshOnChange: false })]
    const follow = (tableId: string) => scheduler.schedule(dependentPivots(pivots, tableId, TABLES, RELATIONSHIPS).filter(refreshesOnChange).map((p) => p.id))
    // A connection refresh replaces Products, then Sales, then the view of Sales is rebuilt: three signals.
    follow('products')
    follow('sales')
    follow('sales')
    vi.runAllTimers()
    expect(refresh.mock.calls).toEqual([['p1']])
  })
})

describe('pivots follow inserted rows and columns', () => {
  const def = pivot('p', { kind: 'range', sheetId: 's1', range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 1 } }, { anchor: { sheetId: 's1', row: 6, column: 4 } })
  it('moves the anchor and the source range', () => {
    expect(shiftPivot(def, { kind: 'insert', axis: 'row', sheetId: 's1', at: 2, count: 3 })).toMatchObject({ anchor: { row: 9, column: 4 }, source: { range: { startRow: 0, endRow: 6 } } })
    expect(shiftPivot(def, { kind: 'insert', axis: 'column', sheetId: 's1', at: 0, count: 1 })).toMatchObject({ anchor: { row: 6, column: 5 }, source: { range: { startColumn: 1, endColumn: 2 } } })
    expect(shiftPivot(def, { kind: 'remove', axis: 'row', sheetId: 's1', at: 1, count: 2 })).toMatchObject({ anchor: { row: 4 }, source: { range: { startRow: 0, endRow: 1 } } })
    // Removing the anchor's own row puts the pivot on the first row after the removed block.
    expect(shiftPivot(def, { kind: 'remove', axis: 'row', sheetId: 's1', at: 5, count: 3 }).anchor.row).toBe(5)
  })

  it('leaves pivots on other sheets and below/right of nothing alone', () => {
    expect(shiftPivot(def, { kind: 'insert', axis: 'row', sheetId: 'other', at: 0, count: 5 })).toBe(def)
    expect(shiftPivot(def, { kind: 'insert', axis: 'row', sheetId: 's1', at: 20, count: 5 })).toBe(def)
  })

  it('undoing an insert (removing the same rows) restores the definition', () => {
    const inserted = shiftPivot(def, { kind: 'insert', axis: 'row', sheetId: 's1', at: 2, count: 3 })
    expect(shiftPivot(inserted, { kind: 'remove', axis: 'row', sheetId: 's1', at: 2, count: 3 })).toEqual(def)
  })
})
