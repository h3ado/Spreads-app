import type { FUniver, Injector, IWorkbookData, Univer } from '@univerjs/presets'
import { IUniverInstanceService } from '@univerjs/presets'
import { createServer, type Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import { afterAll, describe, expect, it } from 'vitest'
import { createConnectionsProxy } from '../../server/connections/proxy.mjs'
import { fetchConnectionTable } from '../../src/connections/client'
import { ConnectionsController } from '../../src/connections/controller'
import { tableToCsv } from '../../src/connections/convert'
import { ConnectionStore } from '../../src/connections/store'
import { sql } from '../../src/data/db/sql'
import { openTestDb } from '../data/helpers'
import { createHeadlessEngine } from '../parity/engine'

/**
 * Loading a large CSV through a data connection (docs/data-connections.md, "Large imports").
 *
 *   CONNECTIONS_BENCH=1 npx vitest run tests/connections/bench.test.ts
 *
 * CONNECTIONS_BENCH_ROWS sets the row count (default 200,000). A CSV with six columns
 * (number, date, text, number, boolean, text) is generated here and served by a local
 * HTTP server on 127.0.0.1; the connections endpoint runs with CONN_ALLOW_PRIVATE=1 so it
 * may reach it. Timed: the server's download + parse + typed JSON answer; the browser
 * side's JSON parse; writing into a sheet (headless engine, one undo step) and refreshing
 * over the previous result; loading into DuckDB (WebAssembly build, Node) the way the
 * DuckDB destination does (CSV text, read_csv auto-detect).
 */

const BENCH = !!process.env.CONNECTIONS_BENCH
const ROWS = Number(process.env.CONNECTIONS_BENCH_ROWS ?? 200_000)
const servers: Server[] = []
afterAll(() => servers.forEach((server) => server.close()))

function generateCsv(rows: number): Buffer {
  const regions = ['North', 'South', 'East', 'West']
  const lines = ['id,day,region,amount,paid,note']
  const start = Date.UTC(2020, 0, 1)
  for (let i = 0; i < rows; i++) {
    const day = new Date(start + (i % 2000) * 86_400_000).toISOString().slice(0, 10)
    lines.push(`${i + 1},${day},${regions[i % 4]},${((i * 7919) % 100000) / 100},${i % 3 === 0 ? 'TRUE' : 'FALSE'},"note ${i}, with comma"`)
  }
  return Buffer.from(lines.join('\n') + '\n')
}

async function listen(handler: Parameters<typeof createServer>[1]): Promise<string> {
  const server = createServer(handler)
  servers.push(server)
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
  return `http://127.0.0.1:${(server.address() as AddressInfo).port}`
}

const ms = (start: number) => Math.round(performance.now() - start)
const mb = (bytes: number) => `${(bytes / 1024 / 1024).toFixed(1)} MB`

describe.skipIf(!BENCH)('data connection benchmark', () => {
  it(`loads ${ROWS.toLocaleString()} CSV rows into a sheet and into DuckDB`, async () => {
    const csv = generateCsv(ROWS)
    // Served in 64 KB pieces, as a real server would send it.
    const upstream = await listen((_req, res) => {
      res.writeHead(200, { 'content-type': 'text/csv' })
      let at = 0
      const pump = () => {
        while (at < csv.length) {
          const chunk = csv.subarray(at, at + 65536)
          at += chunk.length
          if (!res.write(chunk)) return void res.once('drain', pump)
        }
        res.end()
      }
      pump()
    })
    const proxy = createConnectionsProxy({ env: { CONN_ALLOW_PRIVATE: '1' } })
    const base = await listen((req, res) => void proxy.handle(req, res))
    const fetchImpl = ((url: string, init?: RequestInit) => fetch(`${base}${url}`, { ...init, headers: { ...(init?.headers as Record<string, string>), origin: base } })) as typeof fetch
    const request = { kind: 'url-csv', url: `${upstream}/big.csv` }

    // ---- server: download, parse, type, answer (measured end to end from the client)
    global.gc?.()
    const heapBefore = process.memoryUsage().heapUsed
    let t = performance.now()
    const response = await fetchImpl('/api/connections/fetch', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(request) })
    const text = await response.text()
    const serverMs = ms(t)
    const heapPeak = process.memoryUsage().heapUsed
    t = performance.now()
    const parsed = JSON.parse(text) as { rows: unknown[][]; columns: Array<{ name: string; type: string }> }
    const parseMs = ms(t)
    expect(parsed.rows.length).toBe(ROWS)
    expect(parsed.columns.map((c) => c.type)).toEqual(['number', 'date', 'text', 'number', 'boolean', 'text'])

    // ---- into a sheet
    const workbook: Partial<IWorkbookData> = { id: 'book', name: 'Book', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Data', rowCount: 1000, columnCount: 26 } } }
    const engine = createHeadlessEngine({ workbook })
    const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
    injector.get(IUniverInstanceService).focusUnit('book')
    const store = new ConnectionStore(injector)
    const controller = new ConnectionsController({ univer: { __getInjector: () => injector } as unknown as Univer, univerAPI: engine.univerAPI as unknown as FUniver }, store, {
      fetchImpl,
      notify: () => {},
      confirm: () => true,
      schedulerHost: (refresh) => ({ refresh, now: () => 0, setTimeout: () => 0, clearTimeout: () => {}, visible: () => true, onVisibilityChange: () => () => {} }),
    })
    controller.save({ id: 'big', name: 'Big', kind: 'url-csv', settings: { url: request.url }, destination: { kind: 'sheet', sheetId: 's1', row: 0, column: 0, table: false }, refresh: { mode: 'manual' } })
    t = performance.now()
    expect(await controller.refresh('big', { interactive: true })).toBe(true)
    const sheetFirstMs = ms(t)
    const sheet = engine.univerAPI.getActiveWorkbook()!.getSheetBySheetId('s1')!
    expect(sheet.getRange(`A${ROWS + 1}`).getValue()).toBe(ROWS)
    t = performance.now()
    expect(await controller.refresh('big', { interactive: true })).toBe(true)
    const sheetAgainMs = ms(t)
    t = performance.now()
    await engine.univerAPI.undo()
    const undoMs = ms(t)

    // Sheet write alone (no network): the time spent in the grid.
    t = performance.now()
    const table = await fetchConnectionTable(request, { fetchImpl })
    const fetchOnlyMs = ms(t)

    // ---- into DuckDB, as the DuckDB destination does it
    const db = await openTestDb()
    t = performance.now()
    const csvText = tableToCsv(table)
    const toCsvMs = ms(t)
    t = performance.now()
    db.registerText('conn.csv', csvText)
    db.run(sql`CREATE OR REPLACE TABLE big AS SELECT * FROM read_csv(${'conn.csv'}, auto_detect = true, sample_size = 20000)`)
    const duckMs = ms(t)
    const count = db.run(sql`SELECT count(*), min(day), sum(amount) FROM big`)
    expect(Number(count.rows[0][0])).toBe(ROWS)
    db.close()

    controller.dispose()
    store.dispose()
    engine.dispose()

    console.log([
      `data connection benchmark, ${ROWS.toLocaleString()} rows x 6 columns, CSV ${mb(csv.length)}, JSON answer ${mb(text.length)}`,
      `  server download + parse + typed JSON answer: ${serverMs} ms (heap grew ${mb(heapPeak - heapBefore)} in this process, client copy included)`,
      `  browser-side JSON parse: ${parseMs} ms`,
      `  fetch + parse again (no sheet): ${fetchOnlyMs} ms`,
      `  refresh into a sheet (fetch + write, one undo step): ${sheetFirstMs} ms`,
      `  refresh again over the previous result: ${sheetAgainMs} ms`,
      `  undo of that refresh: ${undoMs} ms`,
      `  DuckDB: rows to CSV ${toCsvMs} ms, read_csv into a table ${duckMs} ms`,
    ].join('\n'))
  }, 600_000)
})
