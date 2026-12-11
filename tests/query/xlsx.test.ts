import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { encodeFile, FileReport } from '../../src/io/index'
import { readQueriesPart } from '../../src/io/xlsx/queries'
import { QUERIES_RESOURCE, type QueriesResource } from '../../src/query/model'
import { importBytes, readParts } from '../io/helpers'

const resource: QueriesResource = {
  version: 1,
  queries: [
    {
      id: 'q1', name: 'Sales <clean> & co', source: { kind: 'range', sheetId: 'second', area: { row: 0, column: 0, rows: 10, columns: 3 } },
      steps: [
        { id: 's1', type: 'filter', group: { join: 'or', items: [{ column: 'Region', op: 'contains', value: '<East> & "West"' }] } },
        { id: 's2', type: 'addColumn', name: 'Net', expression: 'if [Qty] > 0 then [Amount] * 0.9 else 0' },
        { id: 's3', type: 'changeType', changes: [{ column: 'Day', to: 'date' }], locale: { decimal: ',', dateOrder: 'dmy' }, name: 'Dates' },
      ],
      destination: { kind: 'sheet', sheetId: 'first', row: 2, column: 1, table: true },
      lastRefreshed: '2026-12-10T12:00:00.000Z', rowCount: 3, area: { sheetId: 'first', row: 2, column: 1, rows: 4, columns: 4 }, tableId: 'query-table-q1',
    },
    {
      id: 'q2', name: 'Joined', source: { kind: 'connection', connectionId: 'c1' },
      steps: [{ id: 'm', type: 'merge', queryId: 'q1', join: 'anti', keys: [{ left: 'a', right: 'Region' }], expand: [] }],
      destination: { kind: 'duckdb', table: 'joined' }, loadOptions: { refreshWithSource: false },
    },
  ],
}

function workbook(): IWorkbookData {
  return {
    id: 'wb', appVersion: '1', locale: 'enUS' as never, styles: {}, name: 'Queries',
    sheetOrder: ['first', 'second'],
    sheets: {
      first: { id: 'first', name: 'Report', cellData: { 0: { 0: { v: 'x', t: 1 } } } } as never,
      second: { id: 'second', name: 'Raw data', cellData: { 0: { 0: { v: 'Region', t: 1 } } } } as never,
    },
    resources: [{ name: QUERIES_RESOURCE, data: JSON.stringify(resource) }],
  } as IWorkbookData
}

describe('queries in Excel files', () => {
  it('writes the queries into a custom XML part, sheet references with names', async () => {
    const report = new FileReport()
    const bytes = await encodeFile('xlsx', workbook(), { report })
    const parts = await readParts(bytes)
    let found: { queries: Array<Record<string, unknown>> } | null = null
    for (const path of parts.paths.filter((p) => /^customXml\/item\d+\.xml$/.test(p))) {
      const text = await parts.text(path)
      if (text.includes('urn:spreadsheet-app:queries')) found = readQueriesPart(text) as never
    }
    expect(found!.queries[0].source).toMatchObject({ sheetId: 'second', sheetName: 'Raw data' })
    expect(found!.queries[0].destination).toMatchObject({ sheetId: 'first', sheetName: 'Report' })
    expect(report.items.some((entry) => /2 queries were saved/.test(entry.message))).toBe(true)
  })

  it('comes back after export and import, matched to sheets by name', async () => {
    const imported = await importBytes('again.xlsx', await encodeFile('xlsx', workbook()))
    const back = imported.resource<QueriesResource>(QUERIES_RESOURCE)!
    const idOf = (name: string) => Object.values(imported.workbook.sheets ?? {}).find((sheet) => sheet?.name === name)!.id
    const [q1, q2] = resource.queries
    expect(back.queries).toEqual([
      { ...q1, source: { ...q1.source, sheetId: idOf('Raw data') }, destination: { ...q1.destination, sheetId: idOf('Report') }, area: { ...q1.area!, sheetId: idOf('Report') } },
      q2,
    ])
  })

  it('writes nothing for a workbook without queries', async () => {
    const data = workbook()
    data.resources = []
    const parts = await readParts(await encodeFile('xlsx', data))
    for (const path of parts.paths.filter((p) => p.startsWith('customXml/'))) expect(await parts.text(path)).not.toContain('queries')
  })
})
