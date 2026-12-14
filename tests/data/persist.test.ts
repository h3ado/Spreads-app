import { describe, expect, it } from 'vitest'
import { fingerprint } from '../../src/data/db/hash'
import { decodeState, EMBED_LIMIT, encodedSize, encodeState, fromBase64, type PersistedState, planStorage, tableOf, toBase64 } from '../../src/data/db/persist'
import { columnsOf, rowsOf } from '../../src/data/db/rows'
import {
  epochMsFromSerial, formatBytes, formatFromFileName, isoDate, isoDateTime, kindOfType, serialFromEpochMs, tableNameFromFile, tableNameProblem, uniqueName,
} from '../../src/data/model'
import { DEFAULT_OPTIONS } from '../../src/data/pivot/model'
import { migrateSlicer, periodEnd, periodOf, periodsBetween, periodStart, slicerFilter, slicerFilters, type SlicerSpec } from '../../src/data/pivot/slicers'

describe('persistence', () => {
  const state: PersistedState = {
    version: 3,
    tables: [
      {
        id: 'tbl_1',
        name: 'sales',
        source: { fileName: 'sales.csv', format: 'csv', size: 1234, hash: 'sha256:abc' },
        columns: [{ name: 'region', type: 'VARCHAR', kind: 'text' }, { name: 'amount', type: 'DOUBLE', kind: 'number' }],
        rowCount: 8,
        storage: 'embedded',
        data: toBase64(new Uint8Array([80, 65, 82, 49, 0, 255])),
        bytes: 6,
      },
      {
        id: 'tbl_2',
        name: 'big',
        source: { fileName: 'big.parquet', format: 'parquet', size: 5e9, hash: 'sampled-sha256:def' },
        columns: [{ name: 'id', type: 'BIGINT', kind: 'number' }],
        rowCount: 5_000_000,
        storage: 'opfs',
        bytes: 80_000_000,
      },
    ],
    pivots: [{
      id: 'pivot_1',
      name: 'PivotTable1',
      source: { kind: 'table', tableId: 'tbl_1' },
      rows: [{ column: 'region' }],
      columns: [],
      values: [{ column: 'amount', aggregate: 'sum', showAs: 'none' }],
      filters: [{ column: 'region', op: 'in', values: ['East', null] }],
      options: DEFAULT_OPTIONS,
      anchor: { sheetId: 'sheet-2', row: 0, column: 0 },
      footprint: { rows: 4, columns: 2 },
      chartArea: null,
      chartIds: [],
    }],
    model: { relationships: [], measures: [], calculatedColumns: [], diagram: {}, dateTables: [] },
    dataSheets: [],
  }

  it('round-trips through JSON', () => {
    const decoded = decodeState(encodeState(state))
    expect(decoded).toEqual(JSON.parse(JSON.stringify(state)))
    expect(fromBase64(decoded.tables[0].data!)).toEqual(new Uint8Array([80, 65, 82, 49, 0, 255]))
    expect(tableOf(decoded.tables[1])).toEqual({ id: 'tbl_2', name: 'big', source: state.tables[1].source, columns: state.tables[1].columns, rowCount: 5_000_000 })
  })

  it('tolerates damaged input', () => {
    expect(decodeState('')).toEqual({ version: 3, tables: [], pivots: [], model: { relationships: [], measures: [], calculatedColumns: [], diagram: {}, dateTables: [] }, dataSheets: [] })
    expect(decodeState('{not json')).toEqual({ version: 3, tables: [], pivots: [], model: { relationships: [], measures: [], calculatedColumns: [], diagram: {}, dateTables: [] }, dataSheets: [] })
    expect(decodeState('null')).toEqual({ version: 3, tables: [], pivots: [], model: { relationships: [], measures: [], calculatedColumns: [], diagram: {}, dateTables: [] }, dataSheets: [] })
    const partial = decodeState(JSON.stringify({ tables: [{ id: 'a' }, { id: 'b', name: 'ok', columns: [{ name: 'x', type: 'DATE' }, { nope: 1 }] }, 7], pivots: [{}, null] }))
    expect(partial.pivots).toEqual([])
    expect(partial.tables).toHaveLength(1)
    expect(partial.tables[0]).toMatchObject({ id: 'b', name: 'ok', storage: 'opfs', rowCount: 0, columns: [{ name: 'x', type: 'DATE', kind: 'date' }] })
  })

  it('treats embedded-without-data as a reference', () => {
    const decoded = decodeState(JSON.stringify({ tables: [{ id: 'a', name: 'a', columns: [], storage: 'embedded' }] }))
    expect(decoded.tables[0].storage).toBe('opfs')
    expect(decoded.tables[0].data).toBeUndefined()
  })

  it('base64 round-trips binary data of any length', () => {
    for (const length of [0, 1, 2, 3, 4, 0x8000 - 1, 0x8000, 0x8000 + 1, 100_000]) {
      const bytes = new Uint8Array(length)
      for (let i = 0; i < length; i++) bytes[i] = (i * 31 + 7) & 255
      const text = toBase64(bytes)
      expect(text.length).toBe(encodedSize(length))
      expect(fromBase64(text)).toEqual(bytes)
    }
  })

  it('embeds within the budget, smallest tables first', () => {
    const mb = 1024 * 1024
    expect(EMBED_LIMIT).toBe(32 * mb)
    expect(planStorage([{ id: 'a', bytes: 10 * mb }, { id: 'b', bytes: 13 * mb }])).toEqual(new Map([['a', 'embedded'], ['b', 'embedded']]))
    // 24 MB of bytes is exactly 32 MB of base64.
    expect(planStorage([{ id: 'a', bytes: 24 * mb }]).get('a')).toBe('embedded')
    expect(planStorage([{ id: 'a', bytes: 24 * mb + 1 }]).get('a')).toBe('opfs')
    expect(planStorage([{ id: 'big', bytes: 80 * mb }, { id: 'lookup', bytes: 1 * mb }, { id: 'mid', bytes: 23 * mb }, { id: 'other', bytes: 2 * mb }]))
      .toEqual(new Map([['lookup', 'embedded'], ['other', 'embedded'], ['mid', 'opfs'], ['big', 'opfs']]))
    expect(planStorage([]).size).toBe(0)
  })

  it('fingerprints file contents', async () => {
    const a = await fingerprint(new Blob(['region,amount\nEast,1\n']))
    expect(a).toBe(await fingerprint(new Blob(['region,amount\nEast,1\n'])))
    expect(a).not.toBe(await fingerprint(new Blob(['region,amount\nEast,2\n'])))
    expect(a).toMatch(/^sha256:[0-9a-f]{64}$/)
  })
})

describe('model helpers', () => {
  it('classifies database types', () => {
    expect(['BIGINT', 'DOUBLE', 'DECIMAL(18,3)', 'integer', 'UTINYINT', 'HUGEINT'].map(kindOfType)).toEqual(new Array(6).fill('number'))
    expect(['VARCHAR', 'DATE', 'TIMESTAMP', 'TIMESTAMP WITH TIME ZONE', 'BOOLEAN', 'INTERVAL', 'INTEGER[]', 'STRUCT(a INTEGER)'].map(kindOfType))
      .toEqual(['text', 'date', 'datetime', 'datetime', 'boolean', 'other', 'number', 'other'])
  })

  it('names tables after files', () => {
    expect(tableNameFromFile('Sales 2024 (final).csv')).toBe('sales_2024_final')
    expect(tableNameFromFile('/tmp/dir/2024-data.parquet')).toBe('t_2024_data')
    expect(tableNameFromFile('.csv')).toBe('table')
    expect(tableNameFromFile('"; drop table x;--.json')).toBe('drop_table_x')
    expect(uniqueName('sales', ['Sales', 'sales_2'])).toBe('sales_3')
    expect(tableNameProblem('sales', ['SALES'])).toMatch(/already/)
    expect(tableNameProblem(' ', [])).toMatch(/needs a name/)
    expect(tableNameProblem('__arg_1', [])).toMatch(/reserved/)
    expect(tableNameProblem('my table', ['other'])).toBeNull()
  })

  it('recognises formats and prints sizes', () => {
    expect(['a.csv', 'a.TSV', 'a.parquet', 'a.json', 'a.ndjson', 'a.jsonl', 'a.xlsx'].map(formatFromFileName)).toEqual(['csv', 'tsv', 'parquet', 'json', 'ndjson', 'ndjson', null])
    expect([0, 1023, 1024, 1536, 5 * 1024 ** 3].map(formatBytes)).toEqual(['0 B', '1023 B', '1.0 KB', '1.5 KB', '5.0 GB'])
  })

  it('converts dates to and from spreadsheet serials', () => {
    expect(serialFromEpochMs(Date.UTC(2024, 0, 1))).toBe(45292)
    expect(epochMsFromSerial(45292)).toBe(Date.UTC(2024, 0, 1))
    expect(isoDate(Date.UTC(2024, 1, 29))).toBe('2024-02-29')
    expect(isoDateTime(Date.UTC(2024, 1, 29, 13, 5, 9))).toBe('2024-02-29 13:05:09')
    expect(isoDateTime(Date.UTC(2024, 1, 29))).toBe('2024-02-29')
  })

  it('reads Arrow batches, including 64-bit and decimal values', () => {
    const vector = (values: unknown[]) => ({ length: values.length, get: (i: number) => values[i] })
    const batch = {
      numRows: 2,
      schema: {
        fields: [
          { name: 'big', type: { typeId: 2, toString: () => 'Int64' } },
          { name: 'dec', type: { typeId: 7, scale: 2, toString: () => 'Decimal' } },
          { name: 'day', type: { typeId: 8, toString: () => 'Date32' } },
          { name: 'list', type: { typeId: 12, toString: () => 'List' } },
          { name: 'text', type: { typeId: 5, toString: () => 'Utf8' } },
        ],
      },
      getChildAt: (i: number) => [
        vector([5n, null]),
        vector([new Uint32Array([125, 0, 0, 0]), new Uint32Array([0xffffff83, 0xffffffff, 0xffffffff, 0xffffffff])]),
        vector([Date.UTC(2020, 0, 2), null]),
        vector([{ toJSON: () => [1, 2] }, null]),
        vector(['a', null]),
      ][i],
    }
    expect(columnsOf(batch).map((c) => c.kind)).toEqual(['number', 'number', 'date', 'other', 'text'])
    expect(rowsOf(batch)).toEqual([[5, 1.25, Date.UTC(2020, 0, 2), '[1,2]', 'a'], [null, -1.25, null, null, null]])
  })
})

describe('slicers', () => {
  const list: SlicerSpec = { id: 's1', pivotIds: ['p1', 'p2'], column: 'region', kind: 'list', selected: ['East', null] }
  const timeline: SlicerSpec = { id: 's2', pivotIds: ['p2'], column: 'day', kind: 'timeline', selected: null, unit: 'quarter', from: '2024-Q1', to: '2024-Q2' }

  it('turns a selection into a filter', () => {
    expect(slicerFilter(list)).toEqual({ column: 'region', op: 'in', values: ['East', null], group: undefined })
    expect(slicerFilter({ ...list, selected: null })).toBeNull()
    expect(slicerFilter({ ...list, selected: [] })).toEqual({ column: 'region', op: 'in', values: [], group: undefined })
    expect(slicerFilter({ ...list, group: { kind: 'date', by: 'year' }, selected: [2024] })).toMatchObject({ group: { kind: 'date', by: 'year' } })
  })

  it('turns a timeline span into a date range', () => {
    expect(slicerFilter(timeline)).toEqual({ column: 'day', op: 'dateRange', from: '2024-01-01', to: '2024-06-30' })
    expect(slicerFilter({ ...timeline, unit: 'month', from: '2024-02', to: '2024-02' })).toEqual({ column: 'day', op: 'dateRange', from: '2024-02-01', to: '2024-02-29' })
    expect(slicerFilter({ ...timeline, unit: 'year', from: '2023', to: null })).toEqual({ column: 'day', op: 'dateRange', from: '2023-01-01', to: null })
    expect(slicerFilter({ ...timeline, from: null, to: null })).toBeNull()
  })

  it('composes the slicers bound to each pivot', () => {
    expect(slicerFilters([list, timeline], 'p1')).toEqual([slicerFilter(list)])
    expect(slicerFilters([list, timeline], 'p2')).toEqual([slicerFilter(list), slicerFilter(timeline)])
    expect(slicerFilters([list, timeline], 'p3')).toEqual([])
    expect(slicerFilters([{ ...list, selected: null }, timeline], 'p2')).toEqual([slicerFilter(timeline)])
  })

  it('knows period boundaries', () => {
    expect(periodStart('2024-Q3', 'quarter')).toBe('2024-07-01')
    expect(periodEnd('2024-Q3', 'quarter')).toBe('2024-09-30')
    expect(periodEnd('2023-02', 'month')).toBe('2023-02-28')
    expect(periodEnd('2024', 'year')).toBe('2024-12-31')
    expect(periodStart('nonsense', 'month')).toBeNull()
    expect(periodOf('2024-05-17', 'quarter')).toBe('2024-Q2')
    expect(periodOf('2024-05-17', 'month')).toBe('2024-05')
    expect(periodOf('2024-05-17', 'year')).toBe('2024')
    expect(periodsBetween('2023-11-20', '2024-02-01', 'month')).toEqual(['2023-11', '2023-12', '2024-01', '2024-02'])
    expect(periodsBetween('2023-11-20', '2024-02-01', 'quarter')).toEqual(['2023-Q4', '2024-Q1'])
    expect(periodsBetween('2023-11-20', '2025-02-01', 'year')).toEqual(['2023', '2024', '2025'])
    expect(periodsBetween('0001-01-01', '9999-12-31', 'month')).toHaveLength(2400)
  })

  it('reads a saved slicer defensively', () => {
    expect(migrateSlicer(null)).toBeNull()
    expect(migrateSlicer({ column: 'x', pivotIds: ['a', 3], selected: 'all', unit: 'decade' })).toMatchObject({ column: 'x', pivotIds: ['a'], selected: null, unit: 'month', kind: 'list' })
  })
})
