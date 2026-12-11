import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http'
import type { AddressInfo } from 'node:net'
import { gzipSync } from 'node:zlib'
import { afterEach, describe, expect, it } from 'vitest'
import { createCsvParser, detectDelimiter, parseCsvTable } from '../../server/connections/csv.mjs'
import { checkUrl, googleSheetsCsvUrl, guardedFetch, isPrivateAddress } from '../../server/connections/net.mjs'
import { createConnectionsProxy } from '../../server/connections/proxy.mjs'
import { listSources, readSources, restUrl, scrub } from '../../server/connections/sources.mjs'
import { coerce, dateFromText, followJsonPath, inferType, recordsOf, tableFromRecords } from '../../server/connections/table.mjs'
import { validateFetchRequest } from '../../server/connections/validate.mjs'

const servers: Server[] = []
afterEach(() => {
  for (const server of servers.splice(0)) server.close()
})

type Handler = (req: IncomingMessage, res: ServerResponse) => void
async function listen(handler: Handler): Promise<{ base: string; port: number; hits: IncomingMessage[] }> {
  const hits: IncomingMessage[] = []
  const server = createServer((req, res) => {
    hits.push(req)
    handler(req, res)
  })
  servers.push(server)
  await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
  const port = (server.address() as AddressInfo).port
  return { base: `http://127.0.0.1:${port}`, port, hits }
}

async function readAll(body: AsyncIterable<Uint8Array>): Promise<string> {
  const chunks: Buffer[] = []
  for await (const chunk of body) chunks.push(Buffer.from(chunk))
  return Buffer.concat(chunks).toString('utf8')
}

describe('CSV parsing', () => {
  it('handles quotes, doubled quotes, line breaks in quotes, CRLF and a BOM', () => {
    const table = parseCsvTable('﻿name,note,amount\r\n"Smith, J","said ""hi""\nthen left",12.5\r\nLee,,-3\r\n')
    expect(table.columns).toEqual([{ name: 'name', type: 'text' }, { name: 'note', type: 'text' }, { name: 'amount', type: 'number' }])
    expect(table.rows).toEqual([['Smith, J', 'said "hi"\nthen left', 12.5], ['Lee', null, -3]])
    expect(table.truncated).toBe(false)
  })

  it('gives the same rows when the text arrives one character at a time', () => {
    const text = 'a;b\n"x;1";"multi\r\nline"\n2;"q""q"\n'
    const rows: string[][] = []
    const parser = createCsvParser({ onRow: (row) => void rows.push(row) })
    for (const ch of text) parser.push(ch)
    parser.end()
    expect(parser.delimiter).toBe(';')
    expect(rows).toEqual([['a', 'b'], ['x;1', 'multi\r\nline'], ['2', 'q"q']])
  })

  it('detects tab, semicolon and pipe delimiters, and takes a given one', () => {
    expect(detectDelimiter('a\tb\tc')).toBe('\t')
    expect(detectDelimiter('a;b;c')).toBe(';')
    expect(detectDelimiter('a|b|c')).toBe('|')
    expect(detectDelimiter('"a;b",c')).toBe(',')
    expect(parseCsvTable('a,b;c\n1,2;3', { delimiter: ';' }).columns.map((c) => c.name)).toEqual(['a,b', 'c'])
  })

  it('works without a header row, fills short rows and names blank or repeated headers', () => {
    expect(parseCsvTable('1,2\n3', { header: false })).toMatchObject({ columns: [{ name: 'Column1' }, { name: 'Column2' }], rows: [[1, 2], [3, null]] })
    expect(parseCsvTable('a,,a\n1,2,3').columns.map((c) => c.name)).toEqual(['a', 'Column2', 'a 2'])
  })

  it('decodes other text encodings', () => {
    const bytes = new Uint8Array([0x6e, 0x61, 0x6d, 0x65, 0x0a, 0x43, 0x61, 0x66, 0xe9, 0x0a]) // "name\nCafé" in windows-1252
    expect(parseCsvTable(bytes, { encoding: 'windows-1252' }).rows).toEqual([['Café']])
  })

  it('detects types: numbers (not codes with leading zeros), booleans, dates, date-times', () => {
    const table = parseCsvTable('n,code,flag,day,when,mixed\n1,007,TRUE,2024-02-29,2024-03-01T09:30:00Z,1\n2.5,010,false,2024-03-01,2024-03-01 10:00,x\n')
    expect(table.columns.map((c) => c.type)).toEqual(['number', 'text', 'boolean', 'date', 'datetime', 'text'])
    expect(table.rows[0]).toEqual([1, '007', true, '2024-02-29', '2024-03-01T09:30:00', '1'])
  })

  it('stops at the row cap and says the table was truncated', () => {
    const text = 'a\n' + Array.from({ length: 50 }, (_, i) => i).join('\n')
    const table = parseCsvTable(text, { maxRows: 10 })
    expect(table.rows.length).toBe(10)
    expect(table.truncated).toBe(true)
  })
})

describe('values and types', () => {
  it('reads ISO dates and date-times, applying offsets, and refuses impossible days', () => {
    expect(dateFromText('2024-02-30')).toBeNull()
    expect(dateFromText('2024-03-01T10:00:00+02:00')).toEqual({ type: 'datetime', iso: '2024-03-01T08:00:00' })
    expect(dateFromText('2024-03-01T10:00:00.250Z')).toEqual({ type: 'datetime', iso: '2024-03-01T10:00:00.250' })
  })

  it('keeps big integers that a double cannot hold as text', () => {
    expect(inferType(['12345678901234567890'])).toBe('text')
    expect(coerce('12345678901234567890', 'number')).toBe('12345678901234567890')
    expect(coerce('42', 'number')).toBe(42)
    expect(coerce(1, 'boolean')).toBe(true)
    expect(coerce('2024-01-02', 'text')).toBe('2024-01-02')
    expect(coerce(true, 'text')).toBe('TRUE')
  })
})

describe('JSON records', () => {
  it('flattens nested objects into dotted columns and keeps arrays as JSON text', () => {
    const table = tableFromRecords([
      { id: 1, name: 'A', address: { city: 'Oslo', geo: { lat: 59.9 } }, tags: ['x', 'y'] },
      { id: 2, name: 'B', extra: true, address: { city: 'Rome' } },
    ], { maxRows: 100 })
    expect(table.columns).toEqual([
      { name: 'id', type: 'number' }, { name: 'name', type: 'text' }, { name: 'address.city', type: 'text' },
      { name: 'address.geo.lat', type: 'number' }, { name: 'tags', type: 'text' }, { name: 'extra', type: 'boolean' },
    ])
    expect(table.rows[0]).toEqual([1, 'A', 'Oslo', 59.9, '["x","y"]', null])
    expect(table.rows[1]).toEqual([2, 'B', 'Rome', null, null, true])
  })

  it('follows a JSON path, or finds the first list on its own', () => {
    const doc = { meta: { n: 2 }, data: { items: [{ a: 1 }, { a: 2 }] }, 'odd key': [[1]] }
    expect(followJsonPath(doc, '$.data.items[1].a')).toBe(2)
    expect(recordsOf(doc, 'data.items')).toHaveLength(2)
    expect(recordsOf(doc, "$['odd key']")).toEqual([[1]])
    expect(recordsOf({ results: [1, 2] })).toEqual([1, 2])
    expect(() => recordsOf(doc, 'meta')).toThrow(/does not lead to a list/)
    expect(() => recordsOf(doc, 'nope.x')).toThrow(/does not lead anywhere/)
  })

  it('reads arrays of arrays with a header row, and plain values as one column', () => {
    expect(tableFromRecords([['x', 'y'], [1, 'a'], [2, 'b']], { maxRows: 10, header: true })).toMatchObject({ columns: [{ name: 'x' }, { name: 'y' }], rows: [[1, 'a'], [2, 'b']] })
    expect(tableFromRecords([3, 4], { maxRows: 10 })).toMatchObject({ columns: [{ name: 'value', type: 'number' }], rows: [[3], [4]] })
    expect(tableFromRecords([{ a: 1 }, { a: 2 }, { a: 3 }], { maxRows: 2 })).toMatchObject({ truncated: true, rows: [[1], [2]] })
  })
})

describe('Google Sheets URLs', () => {
  it('turns edit, view and published links into the CSV export address', () => {
    expect(googleSheetsCsvUrl('https://docs.google.com/spreadsheets/d/1AbC-xyz_9/edit#gid=123')).toBe('https://docs.google.com/spreadsheets/d/1AbC-xyz_9/export?format=csv&gid=123')
    expect(googleSheetsCsvUrl('https://docs.google.com/spreadsheets/d/1AbC/edit?usp=sharing')).toBe('https://docs.google.com/spreadsheets/d/1AbC/export?format=csv')
    expect(googleSheetsCsvUrl('https://docs.google.com/spreadsheets/d/e/2PACX-1v/pubhtml?gid=7&single=true')).toBe('https://docs.google.com/spreadsheets/d/e/2PACX-1v/pub?output=csv&gid=7&single=true')
    expect(googleSheetsCsvUrl('https://docs.google.com/spreadsheets/d/1AbC/export?format=csv&gid=5')).toBe('https://docs.google.com/spreadsheets/d/1AbC/export?format=csv&gid=5')
  })

  it('refuses other sites', () => {
    expect(() => googleSheetsCsvUrl('https://evil.example/spreadsheets/d/1/edit')).toThrow()
    expect(() => googleSheetsCsvUrl('http://docs.google.com/spreadsheets/d/1/edit')).toThrow()
    expect(() => googleSheetsCsvUrl('https://docs.google.com/document/d/1/edit')).toThrow()
  })
})

describe('SSRF guard', () => {
  it('classes private, loopback, link-local and reserved addresses', () => {
    for (const ip of ['127.0.0.1', '10.1.2.3', '172.16.0.1', '172.31.255.255', '192.168.1.1', '169.254.169.254', '100.64.0.1', '0.0.0.0', '224.0.0.1', '255.255.255.255',
      '::1', '::', 'fe80::1', 'fc00::1', 'fd12:3456::1', '::ffff:127.0.0.1', '::ffff:7f00:1', '::ffff:10.0.0.1', '64:ff9b::a00:1', '2002:7f00:1::', 'ff02::1', 'nonsense']) {
      expect(isPrivateAddress(ip), ip).toBe(true)
    }
    for (const ip of ['8.8.8.8', '172.32.0.1', '1.1.1.1', '2606:4700:4700::1111', '::ffff:8.8.8.8', '100.128.0.1']) expect(isPrivateAddress(ip), ip).toBe(false)
  })

  it('refuses other schemes and credentials in the URL', () => {
    for (const url of ['file:///etc/passwd', 'ftp://example.com/x', 'gopher://x', 'javascript:alert(1)', 'data:text/csv,a']) expect(() => checkUrl(url), url).toThrow(/Only http and https/)
    expect(() => checkUrl('https://user:pw@example.com/')).toThrow(/credentials/i)
  })

  it('refuses loopback addresses, also spelled oddly or behind a host name', async () => {
    const { base, port, hits } = await listen((_req, res) => res.end('a\n1'))
    await expect(guardedFetch(base)).rejects.toMatchObject({ code: 'blocked' })
    await expect(guardedFetch(`http://2130706433:${port}/`)).rejects.toMatchObject({ code: 'blocked' })
    await expect(guardedFetch(`http://[::ffff:127.0.0.1]:${port}/`)).rejects.toMatchObject({ code: 'blocked' })
    await expect(guardedFetch(`http://sneaky.example:${port}/`, { resolve: async () => [{ address: '8.8.8.8', family: 4 }, { address: '127.0.0.1', family: 4 }] })).rejects.toMatchObject({ code: 'blocked' })
    expect(hits).toHaveLength(0)
    // Allowed when private addresses are switched on.
    expect(await readAll((await guardedFetch(base, { allowPrivate: true })).body)).toBe('a\n1')
  })

  it('connects to the address it checked, not to a second DNS answer', async () => {
    const { port } = await listen((req, res) => res.end(`host=${req.headers.host}`))
    let calls = 0
    const resolve = async () => (calls++ === 0 ? [{ address: '127.0.0.1', family: 4 }] : [{ address: '10.9.9.9', family: 4 }])
    const isBlocked = (address: string) => address !== '127.0.0.1'
    const result = await guardedFetch(`http://public.example:${port}/`, { resolve, isBlocked })
    expect(await readAll(result.body)).toBe(`host=public.example:${port}`)
    expect(calls).toBe(1)
  })

  it('checks every redirect, refuses redirects into the private network and stops after 5', async () => {
    const { port } = await listen((req, res) => {
      const url = new URL(req.url ?? '/', 'http://x')
      if (url.pathname === '/to-private') res.writeHead(302, { location: `http://internal.example:${port}/secret` }).end()
      else if (url.pathname === '/to-file') res.writeHead(302, { location: 'file:///etc/passwd' }).end()
      else if (url.pathname === '/loop') res.writeHead(302, { location: `/loop?n=${Number(url.searchParams.get('n') ?? 0) + 1}` }).end()
      else if (url.pathname === '/hop') res.writeHead(301, { location: `http://other.example:${port}/end` }).end()
      else res.end(`end auth=${req.headers.authorization ?? '-'} key=${req.headers['x-api-key'] ?? '-'}`)
    })
    const resolve = async () => [{ address: '127.0.0.1', family: 4 }]
    const isBlocked = (_address: string, host: string) => host === 'internal.example' || host === '127.0.0.1'
    const options = { resolve, isBlocked }
    await expect(guardedFetch(`http://public.example:${port}/to-private`, options)).rejects.toMatchObject({ code: 'blocked' })
    await expect(guardedFetch(`http://public.example:${port}/to-file`, options)).rejects.toMatchObject({ code: 'blocked' })
    await expect(guardedFetch(`http://public.example:${port}/loop`, options)).rejects.toThrow(/Too many redirects/)
    const ok = await guardedFetch(`http://public.example:${port}/loop?n=1`, { ...options, maxRedirects: 10 }).catch((e) => e)
    expect(ok).toBeInstanceOf(Error) // an endless loop is still refused
    // Secret headers do not follow a redirect to another origin; others do.
    const hop = await guardedFetch(`http://public.example:${port}/hop`, { ...options, headers: { authorization: 'Bearer s3cret', 'x-api-key': 'k3y', accept: 'text/csv' }, secretHeaders: ['authorization', 'x-api-key'] })
    expect(await readAll(hop.body)).toBe('end auth=- key=-')
    expect(hop.redirects).toBe(1)
  })

  it('caps the bytes read, after decompression too', async () => {
    const big = 'x'.repeat(200_000)
    const { base } = await listen((req, res) => {
      if (req.url === '/gz') res.writeHead(200, { 'content-encoding': 'gzip' }).end(gzipSync(big))
      else res.writeHead(200, { 'content-length': String(big.length) }).end(big)
    })
    await expect(guardedFetch(base, { allowPrivate: true, maxBytes: 1000 })).rejects.toMatchObject({ code: 'too-large' })
    const gz = await guardedFetch(`${base}/gz`, { allowPrivate: true, maxBytes: 1000 })
    await expect(readAll(gz.body)).rejects.toMatchObject({ code: 'too-large' })
    expect((await readAll((await guardedFetch(`${base}/gz`, { allowPrivate: true })).body)).length).toBe(200_000)
  })

  it('times out', async () => {
    const { base } = await listen(() => {})
    await expect(guardedFetch(base, { allowPrivate: true, timeoutMs: 200 })).rejects.toMatchObject({ code: 'timeout' })
  })
})

describe('sources', () => {
  const env = {
    CONN_WAREHOUSE_URL: 'postgres://reader:Sup3rSecret@db.internal:5432/sales',
    CONN_CRM_URL: 'https://api.example.com/v2/',
    CONN_CRM_TOKEN: 'tok_ABCDEF123',
    CONN_CRM_HEADERS: '{"X-Api-Key":"key_987654"}',
    CONN_BAD_URL: 'ftp://nope',
    OTHER: 'x',
  }

  it('reads sources from the environment and lists only names and kinds', () => {
    const { sources, problems } = readSources(env)
    expect(listSources(sources)).toEqual([{ name: 'crm', kind: 'rest' }, { name: 'warehouse', kind: 'postgres' }])
    expect(problems.join('\n')).toContain('CONN_BAD_URL')
    expect(problems.join('\n')).not.toContain('ftp://nope')
    const crm = sources.get('crm')
    expect(crm?.kind === 'rest' && crm.headers).toEqual({ 'X-Api-Key': 'key_987654', Authorization: 'Bearer tok_ABCDEF123' })
  })

  it('keeps REST paths under the source URL', () => {
    expect(restUrl('https://api.example.com/v2/', '/orders?status=open').href).toBe('https://api.example.com/v2/orders?status=open')
    expect(restUrl('https://api.example.com/v2?key=1', 'orders').href).toBe('https://api.example.com/v2/orders?key=1')
    expect(restUrl('https://api.example.com/v2/', '').href).toBe('https://api.example.com/v2/')
    expect(() => restUrl('https://api.example.com/v2/', 'https://evil.example/')).toThrow()
    expect(() => restUrl('https://api.example.com/v2/', '//evil.example/x')).toThrow()
    expect(() => restUrl('https://api.example.com/v2/', '../admin')).toThrow()
    expect(() => restUrl('https://api.example.com/v2/', '%2e%2e/admin')).toThrow()
  })

  it('scrubs secrets from messages', () => {
    const { sources } = readSources(env)
    expect(scrub('failed for postgres://reader:Sup3rSecret@db.internal:5432/sales', sources.get('warehouse'))).not.toContain('Sup3rSecret')
    expect(scrub('bad token tok_ABCDEF123', sources.get('crm'))).toBe('bad token ***')
  })

  it('the sources endpoint shows no secrets and refuses other origins', async () => {
    const proxy = createConnectionsProxy({ env })
    const { base } = await listen((req, res) => void proxy.handle(req, res).then((handled) => handled || res.writeHead(404).end()))
    const response = await fetch(`${base}/api/connections/sources`)
    const text = await response.text()
    expect(JSON.parse(text)).toMatchObject({ ok: true, sources: [{ name: 'crm', kind: 'rest' }, { name: 'warehouse', kind: 'postgres' }] })
    for (const secret of ['Sup3rSecret', 'tok_ABCDEF123', 'key_987654', 'db.internal', 'api.example.com']) expect(text).not.toContain(secret)
    const cross = await fetch(`${base}/api/connections/fetch`, { method: 'POST', headers: { 'content-type': 'application/json', origin: 'https://evil.example' }, body: '{}' })
    expect(cross.status).toBe(403)
  })
})

describe('request validation', () => {
  it('accepts the fields of each kind and fills defaults', () => {
    expect(validateFetchRequest({ kind: 'url-csv', url: ' https://x.example/a.csv ', csv: { delimiter: ';', header: false, encoding: 'Windows-1252' } })).toEqual({
      ok: true,
      request: { kind: 'url-csv', url: 'https://x.example/a.csv', method: 'GET', format: 'csv', csv: { delimiter: ';', header: false, encoding: 'windows-1252' } },
    })
    expect(validateFetchRequest({ kind: 'postgres', source: 'Warehouse', sql: 'select 1', params: [1] })).toMatchObject({ ok: true, request: { source: 'warehouse' } })
  })

  it('refuses unknown fields, headers from the browser and incomplete requests', () => {
    for (const bad of [
      null, [], { kind: 'ftp', url: 'x' }, { kind: 'url-csv' }, { kind: 'url-csv', url: 'x', headers: { a: 'b' } },
      { kind: 'postgres', source: 'w' }, { kind: 'postgres', sql: 'select 1' }, { kind: 'rest', source: 'a', url: 'https://x' },
      { kind: 'url-csv', url: 'x', csv: { delimiter: '"' } }, { kind: 'url-csv', url: 'x', csv: { encoding: 'utf-7' } },
      { kind: 'rest', url: 'https://x', body: '{}' }, { kind: 'url-csv', url: 'x', maxRows: 0 }, { kind: 'postgres', source: 'bad name', sql: 'select 1' },
    ]) expect(validateFetchRequest(bad).ok, JSON.stringify(bad)).toBe(false)
  })
})

describe('fetch endpoint', () => {
  async function proxyWith(env: Record<string, string>) {
    const proxy = createConnectionsProxy({ env })
    const { base } = await listen((req, res) => void proxy.handle(req, res).then((handled) => handled || res.writeHead(404).end()))
    const post = (body: unknown) => fetch(`${base}/api/connections/fetch`, { method: 'POST', headers: { 'content-type': 'application/json', origin: base }, body: JSON.stringify(body) })
    return { post, base }
  }

  it('fetches CSV and JSON from a URL as a normalised table', async () => {
    const upstream = await listen((req, res) => {
      if (req.url === '/a.csv') res.writeHead(200, { 'content-type': 'text/csv' }).end('id,price,day\n1,2.5,2024-01-02\n2,3,2024-01-03\n')
      else res.writeHead(200, { 'content-type': 'application/json' }).end(JSON.stringify({ data: { items: [{ id: 1, who: { name: 'A' } }] } }))
    })
    const { post } = await proxyWith({ CONN_ALLOW_PRIVATE: '1' })
    const csv = await (await post({ kind: 'url-csv', url: `${upstream.base}/a.csv` })).json()
    expect(csv).toEqual({ ok: true, columns: [{ name: 'id', type: 'number' }, { name: 'price', type: 'number' }, { name: 'day', type: 'date' }], truncated: false, rows: [[1, 2.5, '2024-01-02'], [2, 3, '2024-01-03']] })
    const json = await (await post({ kind: 'url-json', url: `${upstream.base}/j`, jsonPath: '$.data.items' })).json()
    expect(json).toMatchObject({ columns: [{ name: 'id' }, { name: 'who.name' }], rows: [[1, 'A']] })
  })

  it('refuses private addresses unless CONN_ALLOW_PRIVATE is set', async () => {
    const upstream = await listen((_req, res) => res.end('a\n1'))
    const { post } = await proxyWith({})
    const response = await post({ kind: 'url-csv', url: upstream.base })
    expect(response.status).toBe(403)
    expect((await response.json()).error.code).toBe('blocked')
    expect(upstream.hits).toHaveLength(0)
  })

  it('applies the row cap and the byte cap from the environment', async () => {
    const upstream = await listen((_req, res) => res.end('n\n' + Array.from({ length: 1000 }, (_, i) => i).join('\n')))
    const { post } = await proxyWith({ CONN_ALLOW_PRIVATE: '1', CONN_MAX_ROWS: '100' })
    const capped = await (await post({ kind: 'url-csv', url: upstream.base })).json()
    expect(capped.rows.length).toBe(100)
    expect(capped.truncated).toBe(true)
    expect((await (await post({ kind: 'url-csv', url: upstream.base, maxRows: 5 })).json()).rows.length).toBe(5)
    const small = await proxyWith({ CONN_ALLOW_PRIVATE: '1', CONN_MAX_BYTES: '100' })
    const tooBig = await small.post({ kind: 'url-csv', url: upstream.base })
    expect(tooBig.status).toBe(413)
  })

  it('sends a REST source\'s token to its own URL only, and never shows it', async () => {
    const upstream = await listen((req, res) => res.writeHead(200, { 'content-type': 'application/json' }).end(JSON.stringify([{ path: req.url, auth: req.headers.authorization === 'Bearer tok_SECRET' }])))
    const { post } = await proxyWith({ CONN_ALLOW_PRIVATE: '1', CONN_API_URL: `${upstream.base}/v1/`, CONN_API_TOKEN: 'tok_SECRET' })
    const result = await (await post({ kind: 'rest', source: 'api', path: 'orders?x=1' })).json()
    expect(result.rows).toEqual([['/v1/orders?x=1', true]])
    const outside = await post({ kind: 'rest', source: 'api', path: 'https://evil.example/' })
    expect(outside.status).toBe(400)
    const missing = await (await post({ kind: 'rest', source: 'nope', path: 'x' })).json()
    expect(missing.error.code).toBe('not-configured')
  })

  it('reports Postgres errors without the connection string', async () => {
    const proxy = createConnectionsProxy({
      env: { CONN_DB_URL: 'postgres://u:Pa55word@db.example/x' },
      pg: () => ({
        connect: async () => { throw Object.assign(new Error('connect ECONNREFUSED postgres://u:Pa55word@db.example/x'), { code: 'ECONNREFUSED' }) },
        query: async () => ({ rows: [], fields: [] }),
        end: async () => {},
      }),
    })
    const { base } = await listen((req, res) => void proxy.handle(req, res))
    const response = await fetch(`${base}/api/connections/fetch`, { method: 'POST', headers: { 'content-type': 'application/json', origin: base }, body: JSON.stringify({ kind: 'postgres', source: 'db', sql: 'select 1' }) })
    const text = await response.text()
    expect(response.status).toBe(502)
    expect(text).toContain('ECONNREFUSED')
    expect(text).not.toContain('Pa55word')
  })
})
