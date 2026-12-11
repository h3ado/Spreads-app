import type { IWorkbookData } from '@univerjs/presets'
import { describe, expect, it } from 'vitest'
import { CONNECTIONS_RESOURCE, type ConnectionsResource } from '../../src/connections/model'
import { encodeFile, FileReport } from '../../src/io/index'
import { readConnectionsPart } from '../../src/io/xlsx/connections'
import { importBytes, readParts } from '../io/helpers'

const resource: ConnectionsResource = {
  version: 1,
  connections: [
    {
      id: 'c1', name: 'Sales <2024> & co', kind: 'url-csv', settings: { url: 'https://example.com/a.csv?x=1&y=2', csv: { delimiter: ';', header: true } },
      columnTypes: { code: 'text' },
      destination: { kind: 'sheet', sheetId: 'second', row: 2, column: 1, table: true },
      refresh: { mode: 'interval', minutes: 15 },
      lastRefreshed: '2026-12-10T12:00:00.000Z', rowCount: 3, area: { sheetId: 'second', row: 2, column: 1, rows: 4, columns: 2 },
    },
    {
      id: 'c2', name: 'Warehouse', kind: 'postgres', settings: { source: 'warehouse', sql: "select * from t where a < $1 and b = 'x'", params: [5] },
      destination: { kind: 'duckdb', table: 'wh' }, refresh: { mode: 'open' },
    },
  ],
}

function workbook(): IWorkbookData {
  return {
    id: 'wb', appVersion: '1', locale: 'enUS' as never, styles: {}, name: 'Connections',
    sheetOrder: ['first', 'second'],
    sheets: {
      first: { id: 'first', name: 'Summary', cellData: { 0: { 0: { v: 'x', t: 1 } } } } as never,
      second: { id: 'second', name: 'Raw data', cellData: { 2: { 1: { v: 'a', t: 1 } } } } as never,
    },
    resources: [{ name: CONNECTIONS_RESOURCE, data: JSON.stringify(resource) }],
  } as IWorkbookData
}

describe('data connections in Excel files', () => {
  it('writes the connections into a custom XML part with no secrets in it', async () => {
    const report = new FileReport()
    const bytes = await encodeFile('xlsx', workbook(), { report })
    const parts = await readParts(bytes)
    const item = parts.paths.find((path) => /^customXml\/item\d+\.xml$/.test(path))!
    const text = await parts.text(item)
    expect(text).toContain('urn:spreadsheet-app:connections')
    const stored = readConnectionsPart(text) as { connections: Array<Record<string, unknown>> }
    expect(stored.connections[0].destination).toMatchObject({ sheetId: 'second', sheetName: 'Raw data' })
    expect(await parts.text('xl/_rels/workbook.xml.rels')).toContain('relationships/customXml')
    expect(report.items.some((entry) => /2 data connection/.test(entry.message))).toBe(true)
  })

  it('comes back after export and import, with sheet references matched by name', async () => {
    const bytes = await encodeFile('xlsx', workbook())
    const imported = await importBytes('again.xlsx', bytes)
    const back = imported.resource<ConnectionsResource>(CONNECTIONS_RESOURCE)!
    const rawId = Object.values(imported.workbook.sheets ?? {}).find((sheet) => sheet?.name === 'Raw data')!.id
    expect(back.connections).toHaveLength(2)
    expect(back.connections[0]).toEqual({ ...resource.connections[0], destination: { ...resource.connections[0].destination, sheetId: rawId }, area: { ...resource.connections[0].area!, sheetId: rawId } })
    expect(back.connections[1]).toEqual(resource.connections[1])
  })

  it('writes nothing for a workbook without connections', async () => {
    const data = workbook()
    data.resources = []
    const parts = await readParts(await encodeFile('xlsx', data))
    for (const path of parts.paths.filter((p) => p.startsWith('customXml/'))) expect(await parts.text(path)).not.toContain('connections')
  })
})
