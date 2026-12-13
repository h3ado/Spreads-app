import { afterAll, beforeAll, describe, expect, it } from 'vitest'
import { dataSheetCells, EXPORT_STYLES } from '../../src/bigsheet/export'
import { fillDataSheets, setSnapshotFiller } from '../../src/bigsheet/export-hook'
import { columnIndexOf, columnLetters, type DataSheetDef, migrateDataSheet } from '../../src/bigsheet/model'
import type { SheetSource } from '../../src/bigsheet/queries'
import { decodeState, encodeState, STATE_VERSION } from '../../src/data/db/persist'
import { ident, int, sql } from '../../src/data/db/sql'
import { DataStore, SET_DATA_SHEET_MUTATION } from '../../src/data/store'
import { FileReport } from '../../src/io/xlsx/report'
import { openTestDb, type TestDb } from '../data/helpers'

const TABLE = {
  id: 'tbl_1', name: 'big', source: { fileName: 'big.csv', format: 'csv', size: 10, hash: 'h' },
  columns: [{ name: 'id', type: 'BIGINT', kind: 'number' }, { name: 'day', type: 'DATE', kind: 'date' }, { name: 'name', type: 'VARCHAR', kind: 'text' }],
  rowCount: 12, storage: 'opfs', bytes: 100,
}
const SHEET: DataSheetDef = {
  id: 'sheet_big', tableId: 'tbl_1',
  view: { sort: [{ column: 'id', descending: true }], filters: [{ column: 'name', op: 'in', values: ['a', null] }], search: 'x', widths: { id: 80 } },
}

describe('data sheets in SHEET_DATA_PLUGIN', () => {
  it('round-trips the definition and view (version 3)', () => {
    expect(STATE_VERSION).toBe(3)
    const state = decodeState(JSON.stringify({ version: 3, tables: [TABLE], pivots: [], model: {}, dataSheets: [SHEET] }))
    expect(state.dataSheets).toEqual([SHEET])
    const store = new DataStore()
    store.load('u', state)
    expect(store.dataSheet('u', 'sheet_big')).toEqual(SHEET)
    expect(store.isEmpty('u')).toBe(false)
    const again = decodeState(store.serialize('u'))
    expect(again.version).toBe(3)
    expect(again.dataSheets).toEqual([SHEET])
    expect(decodeState(encodeState(again)).dataSheets).toEqual([SHEET])
  })

  it('reads version 2 files as having no data sheets', () => {
    const state = decodeState(JSON.stringify({ version: 2, tables: [TABLE], pivots: [], model: { relationships: [], measures: [], calculatedColumns: [], diagram: {} } }))
    expect(state.version).toBe(3)
    expect(state.dataSheets).toEqual([])
  })

  it('drops damaged entries and data sheets whose table is gone; repairs views', () => {
    const state = decodeState(JSON.stringify({
      version: 3, tables: [TABLE], pivots: [], model: {},
      dataSheets: [null, { id: 'x' }, { id: 'orphan', tableId: 'tbl_gone', view: {} }, { id: 's2', tableId: 'tbl_1', view: { sort: [{ column: 'id' }, 'bad'], widths: { id: 3, name: 120, other: 'wide' }, filters: [{ nope: 1 }] } }],
    }))
    expect(state.dataSheets).toEqual([{ id: 's2', tableId: 'tbl_1', view: { sort: [{ column: 'id', descending: false }], filters: [], search: '', widths: { name: 120 } } }])
    expect(migrateDataSheet({ id: '', tableId: 't' })).toBeNull()
  })

  it('the set-data-sheet mutation handler stores, replaces and removes, telling listeners', () => {
    const store = new DataStore()
    const events: unknown[] = []
    store.subscribe((event) => events.push(event))
    store.setDataSheet({ unitId: 'u', id: SHEET.id, value: SHEET })
    store.setDataSheet({ unitId: 'u', id: SHEET.id, value: { ...SHEET, view: { ...SHEET.view, search: '' } } })
    expect(store.dataSheets('u')[0].view.search).toBe('')
    store.setDataSheet({ unitId: 'u', id: SHEET.id, value: null })
    expect(store.dataSheets('u')).toEqual([])
    expect(events).toHaveLength(3)
    expect(events[2]).toMatchObject({ type: 'dataSheet', id: SHEET.id, after: null })
    // Collaboration keys app mutations by `id`; the name starts with `data.` like the others.
    expect(SET_DATA_SHEET_MUTATION.startsWith('data.')).toBe(true)
  })

  it('column letters', () => {
    expect([0, 25, 26, 701, 702].map(columnLetters)).toEqual(['A', 'Z', 'AA', 'ZZ', 'AAA'])
    expect(['A', 'z', 'AA', 'XFD', '1A'].map(columnIndexOf)).toEqual([0, 25, 26, 16383, -1])
  })
})

describe('export of a data sheet to cells', () => {
  let db: TestDb
  let source: SheetSource
  beforeAll(async () => {
    db = await openTestDb()
    db.run(sql`CREATE TABLE big AS SELECT i AS id, DATE '2024-01-01' + CAST(i AS INTEGER) AS day, CASE WHEN i % 3 = 0 THEN NULL ELSE 'n' || CAST(i AS VARCHAR) END AS name FROM range(${int(12)}) t(i)`)
    source = { table: ident('big'), base: TABLE.columns as SheetSource['base'], calc: [], calcColumns: [] }
  })
  afterAll(() => db.close())
  const stream = (statement: Parameters<TestDb['run']>[0], onBatch: (rows: Array<Array<string | number | boolean | null>>) => void) => {
    onBatch(db.run(statement).rows)
    return Promise.resolve()
  }

  it('writes field names in row 1 and every row as values when it fits, with an info line', async () => {
    const report = new FileReport()
    const sheet = await dataSheetCells({ id: 's', name: 'Big' }, source, 12, stream, report)
    const cells = sheet.cellData as Record<number, Record<number, { v: unknown; s?: string }>>
    expect(cells[0][0]).toMatchObject({ v: 'id', s: 'bigsheet-header' })
    expect(cells[1][0].v).toBe(0)
    // Dates are serial numbers with a date format.
    expect(cells[1][1]).toMatchObject({ v: 45292, s: 'bigsheet-date' })
    expect(cells[1][2]).toBeUndefined()
    expect(cells[12][2].v).toBe('n11')
    expect(report.items).toEqual([expect.objectContaining({ part: 'Data sheets', severity: 'info', message: expect.stringContaining('12 rows written as values') })])
  })

  it('stops at the row limit and says so in the report (Excel: 1,048,576 rows including the field names)', async () => {
    const report = new FileReport()
    const sheet = await dataSheetCells({ id: 's', name: 'Big' }, source, 12, stream, report, 5)
    expect(Object.keys(sheet.cellData!)).toHaveLength(5)
    expect(report.problems).toHaveLength(1)
    expect(report.problems[0].message).toBe('"Big": the first 4 of 12 rows were written as values (the format\'s limit is 5 rows including the field names). Export as Parquet keeps every row')
    const real = new FileReport()
    await dataSheetCells({ id: 's', name: 'Huge' }, source, 3_000_000, () => Promise.resolve(), real)
    expect(real.problems[0].message).toContain('the first 1,048,575 of 3,000,000 rows')
  })

  it('the export hook passes snapshots through untouched without data sheets, and only for cell formats', async () => {
    const snapshot = { id: 'u', sheetOrder: ['a'], sheets: { a: { id: 'a' } } } as never
    expect(await fillDataSheets('xlsx', snapshot)).toBe(snapshot)
    setSnapshotFiller(async (format, data) => ({ ...data, styles: EXPORT_STYLES as never, name: format }))
    expect((await fillDataSheets('xlsx', snapshot)).name).toBe('xlsx')
    expect(await fillDataSheets('sheet', snapshot)).toBe(snapshot)
    setSnapshotFiller(null)
  })

  it('an xlsx file can be written from the filled sheet', async () => {
    const sheet = await dataSheetCells({ id: 's', name: 'Big', rowCount: 100, columnCount: 26 }, source, 12, stream)
    const { workbookToXlsx } = await import('../../src/io/xlsx')
    const bytes = await workbookToXlsx({ id: 'u', name: 'wb', appVersion: '1', locale: 'enUS' as never, styles: EXPORT_STYLES as never, sheetOrder: ['s'], sheets: { s: sheet as never } } as never)
    const back = await (await import('../../src/io/xlsx')).xlsxToWorkbook(bytes, 'wb.xlsx')
    const s = Object.values(back.sheets!)[0]!
    expect((s.cellData as Record<number, Record<number, { v: unknown }>>)[12][0].v).toBe(11)
  })
})
