/**
 * SEC EDGAR financial statement import: the server's client and routes (server/edgar/) against
 * fictional companyfacts fixtures served by an injected fetch (server/edgar/fixtures) — no network —
 * and the pure mapping (src/finance/edgar/): concept fallbacks, period selection, restatements,
 * Q4 derivation, IFRS, the derived "Other" lines, the sheet layout and the integrity checks on it,
 * the model mapping, and the data table rows.
 */
import { mkdtempSync, writeFileSync } from 'node:fs'
import { createServer, request, type Server } from 'node:http'
import type { AddressInfo } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { Injector, IWorkbookData } from '@univerjs/presets'
import { ICommandService, IUniverInstanceService } from '@univerjs/presets'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import * as core from '../../electron/core.cjs'
import { guardedFetch } from '../../server/connections/net.mjs'
import { wantedConcepts } from '../../server/edgar/concepts.mjs'
import { createEdgarClient, createRateLimiter, NOT_CONFIGURED_MESSAGE, userAgentProblem } from '../../server/edgar/client.mjs'
import { FAKE_CIK, fakeCompanyFacts, fakeEdgarFetch } from '../../server/edgar/fake.mjs'
import { EDGAR_ROUTES, eurocorpCompanyFacts, fixtureFetch, widgetsCompanyFacts, WIDGETS_FILINGS } from '../../server/edgar/fixtures/index.mjs'
import { createEdgarProxy } from '../../server/edgar/proxy.mjs'
import { checkCik, checkSearchQuery, MAX_FACTS_PER_UNIT, readCompanyFacts, readTickers } from '../../server/edgar/validate.mjs'
import { loadServerEnv } from '../../server/env.mjs'
import { readCompanies, readCompanyFacts as readFactsInPage } from '../../src/finance/edgar/client'
import { LONG_COLUMNS, longRows, planModel, planSheet, type ModelTarget, sheetNameFor, toCsv } from '../../src/finance/edgar/layout'
import { buildStatements, type Statements } from '../../src/finance/edgar/statements'
import type { CompanyFacts } from '../../src/finance/edgar/types'
import { writeStatementsSheet } from '../../src/finance/edgar/write'
import { runIntegrity } from '../../src/finance/integrity/engine'
import { plainWorkbook, type PlainCell } from '../../src/finance/integrity/plain'
import { readIntegrityView } from '../../src/finance/integrity/view'
import { columnLabel } from '../../src/audit/formula/parse'
import { createHeadlessEngine } from '../parity/engine'

const UA = 'SpreadsheetTests/1.0 edgar-tests@tests.invalid'
const NOW = Date.parse('2026-12-15T12:00:00Z')
const M = 1e6

let warnings: string[] = []
beforeEach(() => {
  warnings = []
  vi.spyOn(console, 'warn').mockImplementation((...args: unknown[]) => void warnings.push(args.map(String).join(' ')))
})
afterEach(() => {
  vi.restoreAllMocks()
  // The contact address never reaches a log line.
  expect(warnings.join('\n')).not.toContain('edgar-tests@tests.invalid')
})

/** A client over the fixtures, with no waiting for the rate limit. */
function client(extra: Partial<Parameters<typeof createEdgarClient>[0]> = {}, routes = EDGAR_ROUTES) {
  const { fetch, calls } = fixtureFetch(routes)
  let now = NOW
  const edgar = createEdgarClient({ userAgent: UA, fetch, now: () => now, limiter: createRateLimiter({ now: () => now, sleep: async (ms) => void (now += ms) }), ...extra })
  return { edgar, calls, advance: (ms: number) => void (now += ms) }
}

const facts = (raw: unknown, cik: string, ticker: string | null = null): CompanyFacts => ({ ...readCompanyFacts(raw, wantedConcepts(), cik)!, ticker })
const widgets = () => facts(widgetsCompanyFacts(), '0000000042', 'WIDG')
const eurocorp = () => facts(eurocorpCompanyFacts(), '0000000077', 'EURC')
const ALL = ['is', 'ps', 'bs', 'cf'] as const

/** A statement row's values (in millions for money, as is otherwise). */
function row(st: Statements, key: string, section?: string): Array<number | null> {
  const r = st.rows.find((x) => x.key === key && (!section || x.section === section))
  if (!r) throw new Error(`no row ${key}`)
  return r.cells.map((c) => (c.value === null ? null : r.unit === 'money' ? Math.round(c.value / M * 1000) / 1000 : c.value))
}

// ===================================================================== server: validation

describe('server: reading EDGAR answers strictly', () => {
  it('the ticker file: bad CIKs and tickers are skipped, CIKs padded to ten digits', () => {
    const list = readTickers({ 0: { cik_str: 320193, ticker: 'aapl', title: 'Apple Inc.' }, 1: { cik_str: 'x', ticker: 'BAD', title: 'n' }, 2: { cik_str: 5, ticker: 'no good', title: 'n' }, 3: 'junk', 4: { cik_str: 7, ticker: 'OK', title: '\u0000Name‮' } })
    expect(list).toEqual([{ cik: '0000320193', ticker: 'AAPL', name: 'Apple Inc.' }, { cik: '0000000007', ticker: 'OK', name: 'Name' }])
    expect(readTickers([1, 2])).toBeNull()
  })

  it('company facts: only the mapped concepts, malformed facts dropped, extra fields ignored', () => {
    const read = readCompanyFacts(widgetsCompanyFacts(), wantedConcepts(), '0000000042')!
    expect(read.name).toBe('Fictional Widgets Inc.')
    expect(read.dropped).toBe(3)
    expect(Object.keys(read.concepts)).not.toContain('us-gaap:SomethingNotMapped')
    const revenue = read.concepts['us-gaap:RevenueFromContractWithCustomerExcludingAssessedTax'].units.USD
    expect(revenue.every((f) => typeof f.val === 'number')).toBe(true)
    expect(Object.keys(revenue[0]).sort()).toEqual(['accn', 'end', 'filed', 'form', 'fp', 'fy', 'start', 'val'])
    // A CIK in the answer that isn't the one asked for: refused.
    expect(readCompanyFacts(widgetsCompanyFacts(), wantedConcepts(), '0000000077')).toBeNull()
    expect(readCompanyFacts({ facts: 'x' }, wantedConcepts(), '0000000042')).toBeNull()
  })

  it('caps the facts kept per unit (the newest are kept)', () => {
    const many = Array.from({ length: MAX_FACTS_PER_UNIT + 50 }, (_, i) => ({ end: `${2000 + Math.floor(i / 365)}-01-01`, val: i, accn: '0000000001-24-000001', fy: 2024, fp: 'FY', form: '10-K', filed: '2024-01-01' }))
    const read = readCompanyFacts({ cik: 1, entityName: 'X', facts: { 'us-gaap': { Assets: { units: { USD: many, 'bad unit!': many } } } } }, wantedConcepts(), '0000000001')!
    const kept = read.concepts['us-gaap:Assets'].units.USD
    expect(kept).toHaveLength(MAX_FACTS_PER_UNIT)
    expect(kept[0].val).toBe(50)
    expect(Object.keys(read.concepts['us-gaap:Assets'].units)).toEqual(['USD'])
    expect(read.dropped).toBe(50)
  })

  it('route parameters', () => {
    expect(checkSearchQuery(new URLSearchParams('q=  Apple   Inc. '))).toEqual({ ok: true, q: 'Apple Inc.' })
    for (const bad of ['', 'x'.repeat(61), 'a<script>', 'a;b']) expect(checkSearchQuery(new URLSearchParams({ q: bad })).ok, bad).toBe(false)
    expect(checkCik(new URLSearchParams('cik=320193'))).toEqual({ ok: true, cik: '0000320193' })
    for (const bad of ['', '0', '12345678901', '1e5', '-1', '42abc']) expect(checkCik(new URLSearchParams({ cik: bad })).ok, bad).toBe(false)
  })
})

// ===================================================================== server: the client

describe('server: the EDGAR client', () => {
  it('searches by ticker, name and CIK; the ticker file is fetched once a day', async () => {
    const { edgar, calls, advance } = client()
    expect((await edgar.search('widg')).map((c) => c.ticker)).toEqual(['WIDG', 'WIDGW'])
    expect((await edgar.search('gadgets')).map((c) => c.ticker)).toEqual(['GADG'])
    expect((await edgar.search('Fictional Widgets')).map((c) => c.ticker)).toEqual(['WIDG', 'WIDGW'])
    expect((await edgar.search('77')).map((c) => c.ticker)).toEqual(['EURC'])
    expect(calls).toHaveLength(1)
    advance(24 * 3600_000 + 1)
    await edgar.search('widg')
    expect(calls).toHaveLength(2)
  })

  it('sends SEC_USER_AGENT and only to www.sec.gov and data.sec.gov over https; facts kept 6 h', async () => {
    const { edgar, calls, advance } = client()
    await edgar.search('WIDG')
    const data = await edgar.facts('0000000042')
    expect(data).toMatchObject({ cik: '0000000042', ticker: 'WIDG', name: 'Fictional Widgets Inc.' })
    await edgar.facts('0000000042')
    expect(calls.map((c) => c.url)).toEqual(['https://www.sec.gov/files/company_tickers.json', 'https://data.sec.gov/api/xbrl/companyfacts/CIK0000000042.json'])
    for (const call of calls) expect(call.headers['user-agent']).toBe(UA)
    advance(6 * 3600_000 + 1)
    await edgar.facts('0000000042')
    expect(calls).toHaveLength(3)
  })

  it('host allow-list: exactly the two SEC hosts over https on 443, also for redirects', async () => {
    const { edgar } = client()
    expect(edgar.allowUrl(new URL('https://www.sec.gov/files/company_tickers.json'))).toBe(true)
    expect(edgar.allowUrl(new URL('https://data.sec.gov/api/xbrl/companyfacts/CIK0000000042.json'))).toBe(true)
    for (const url of ['http://data.sec.gov/x', 'https://sec.gov/x', 'https://data.sec.gov.evil.example/x', 'https://evil.example/x', 'https://data.sec.gov:8443/x', 'https://u:p@data.sec.gov/x', 'https://efts.sec.gov/x']) {
      expect(edgar.allowUrl(new URL(url)), url).toBe(false)
    }
    // The guarded fetch applies the same allow-list to a redirect.
    const server: Server = createServer((_req, res) => res.writeHead(302, { location: 'https://evil.example/' }).end())
    await new Promise<void>((resolve) => server.listen(0, '127.0.0.1', resolve))
    try {
      const port = (server.address() as AddressInfo).port
      await expect(guardedFetch(`http://127.0.0.1:${port}/`, { allowPrivate: true, allowUrl: (url) => url.hostname === '127.0.0.1' || edgar.allowUrl(url) })).rejects.toMatchObject({ code: 'blocked' })
    } finally {
      server.close()
    }
  })

  it('without SEC_USER_AGENT: no request at all, and a message that says how to set it', async () => {
    const { fetch, calls } = fixtureFetch(EDGAR_ROUTES)
    for (const userAgent of [undefined, '', '   ']) {
      const edgar = createEdgarClient({ userAgent, fetch })
      expect(edgar.configured).toBe(false)
      await expect(edgar.search('WIDG')).rejects.toMatchObject({ code: 'not-configured', message: NOT_CONFIGURED_MESSAGE })
      await expect(edgar.facts('0000000042')).rejects.toMatchObject({ code: 'not-configured' })
    }
    expect(NOT_CONFIGURED_MESSAGE).toContain('Set SEC_USER_AGENT in .env.local (e.g. `YourApp/1.0 your-email@example.com`)')
    expect(calls).toHaveLength(0)
  })

  it('an unusable SEC_USER_AGENT is refused before any request', () => {
    expect(userAgentProblem(UA)).toBeNull()
    expect(userAgentProblem('YourApp/1.0 your-email@example.com')).toMatch(/example address/)
    expect(userAgentProblem('Just a name')).toMatch(/contact e-mail/)
    expect(userAgentProblem('App a@b.co\r\nX-Injected: 1')).toMatch(/plain characters/)
    expect(userAgentProblem(`App ${'x'.repeat(200)}@b.co`)).toMatch(/plain characters/)
  })

  it('size cap: a companyfacts answer over the cap is refused', async () => {
    const { edgar } = client({ factsMaxBytes: 4096 })
    await expect(edgar.facts('0000000042')).rejects.toMatchObject({ code: 'upstream', message: expect.stringMatching(/larger than/) })
  })

  it('statuses: 404 not found, 403/429 rate limited; messages are the app\'s own, scrubbed of the contact address', async () => {
    const route = (status: number) => () => ({ status, body: { message: `denied for ${UA}` } })
    expect(await client({}, route(404)).edgar.facts('0000000099').catch((e) => e)).toMatchObject({ code: 'not-found' })
    for (const status of [403, 429]) expect(await client({}, route(status)).edgar.facts('0000000042').catch((e) => e)).toMatchObject({ code: 'rate-limited' })
    const failing = createEdgarClient({ userAgent: UA, fetch: async () => { throw new Error(`connect failed for ${UA}`) } })
    const error = await failing.facts('0000000042').catch((e: Error) => e)
    expect(error).toMatchObject({ code: 'upstream', message: 'Could not reach SEC EDGAR.' })
    expect(failing.scrub(`hello ${UA} edgar-tests@tests.invalid`)).not.toContain('edgar-tests@tests.invalid')
  })

  it('rate limit: at most 5 requests a second; a long queue is refused', async () => {
    let now = 0
    const sleeps: number[] = []
    const limiter = createRateLimiter({ now: () => now, sleep: async (ms) => { sleeps.push(ms); now += ms } })
    const starts: number[] = []
    await Promise.all(Array.from({ length: 12 }, () => limiter.take().then(() => starts.push(now))))
    for (let i = 5; i < starts.length; i++) expect(starts[i] - starts[i - 5], `request ${i}`).toBeGreaterThanOrEqual(1000)
    expect(starts.filter((t) => t < 1000)).toHaveLength(5)

    const blocked = createRateLimiter({ maxQueue: 2, now: () => 0, sleep: () => new Promise(() => {}) })
    void blocked.take()
    void blocked.take()
    await expect(blocked.take()).rejects.toMatchObject({ code: 'rate-limited' })

    // The client goes through its limiter for every request that is not cached.
    let clock = 0
    const waits: number[] = []
    const { fetch } = fixtureFetch(EDGAR_ROUTES)
    const edgar = createEdgarClient({ userAgent: UA, fetch, now: () => clock, limiter: createRateLimiter({ perSecond: 1, now: () => clock, sleep: async (ms) => { waits.push(ms); clock += ms } }) })
    await edgar.search('WIDG')
    await edgar.facts('0000000042')
    await edgar.facts('0000000077')
    expect(waits.length).toBeGreaterThanOrEqual(2)
  })
})

// ===================================================================== server: the routes

describe('server: /api/edgar routes', () => {
  let server: Server | null = null
  afterEach(() => {
    server?.close()
    server = null
  })
  async function start(edgar: ReturnType<typeof createEdgarClient>) {
    const proxy = createEdgarProxy({ client: edgar })
    server = createServer((req, res) => void proxy.handle(req, res).then((handled) => { if (!handled) res.writeHead(404).end() }))
    await new Promise<void>((resolve) => server!.listen(0, '127.0.0.1', resolve))
    const base = `http://127.0.0.1:${(server!.address() as AddressInfo).port}`
    const get = async (path: string, headers: Record<string, string> = {}, method = 'GET') => {
      const response = await fetch(`${base}${path}`, { method, headers })
      const text = await response.text()
      expect(text).not.toContain('edgar-tests@tests.invalid')
      return { status: response.status, json: text ? JSON.parse(text) : null }
    }
    return { get, base }
  }

  it('status, search and facts; bad parameters 400; unknown CIK 404', async () => {
    const { get, base } = await start(client().edgar)
    expect(await get('/api/edgar/status')).toEqual({ status: 200, json: { configured: true, fake: false } })
    expect(await get('/api/edgar/search?q=WIDG')).toMatchObject({ status: 200, json: { ok: true, data: [{ cik: '0000000042', ticker: 'WIDG', name: 'Fictional Widgets Inc.' }, { ticker: 'WIDGW' }] } })
    const factsAnswer = await get('/api/edgar/facts?cik=42')
    expect(factsAnswer).toMatchObject({ status: 200, json: { ok: true, data: { cik: '0000000042', ticker: 'WIDG', dropped: 3 } } })
    // What the page reads back is the same.
    expect(readFactsInPage(factsAnswer.json.data)).toMatchObject({ cik: '0000000042', ticker: 'WIDG', name: 'Fictional Widgets Inc.' })
    expect(await get('/api/edgar/search?q=%3Cscript%3E')).toMatchObject({ status: 400, json: { ok: false, error: { code: 'invalid-request' } } })
    expect(await get('/api/edgar/facts?cik=abc')).toMatchObject({ status: 400 })
    expect(await get('/api/edgar/facts?cik=99')).toMatchObject({ status: 404, json: { ok: false, error: { code: 'not-found' } } })
    expect((await get('/api/edgar/facts?cik=42', { origin: base }, 'POST')).status).toBe(405)
    expect((await get('/api/edgar/nothing')).status).toBe(404)
  })

  it('refuses other origins and hosts (same rules as the market-data proxy)', async () => {
    const { get } = await start(client().edgar)
    expect(await get('/api/edgar/search?q=WIDG', { origin: 'https://evil.example' })).toMatchObject({ status: 403, json: { ok: false, error: { code: 'forbidden' } } })
    expect(await get('/api/edgar/search?q=WIDG', { 'sec-fetch-site': 'cross-site' })).toMatchObject({ status: 403 })
    // DNS rebinding: a Host that isn't this server's.
    const port = (server!.address() as AddressInfo).port
    const status = await new Promise<number>((resolve, reject) => {
      request({ host: '127.0.0.1', port, path: '/api/edgar/search?q=WIDG', headers: { host: `evil.example:${port}` } }, (res) => {
        res.resume()
        resolve(res.statusCode ?? 0)
      }).on('error', reject).end()
    })
    expect(status).toBe(403)
  })

  it('without SEC_USER_AGENT: status says so, every call 503 with the message, nothing sent', async () => {
    const { fetch, calls } = fixtureFetch(EDGAR_ROUTES)
    const { get } = await start(createEdgarClient({ fetch }))
    expect(await get('/api/edgar/status')).toEqual({ status: 200, json: { configured: false, fake: false, message: NOT_CONFIGURED_MESSAGE } })
    expect(await get('/api/edgar/search?q=WIDG')).toEqual({ status: 503, json: { ok: false, error: { code: 'not-configured', message: NOT_CONFIGURED_MESSAGE } } })
    expect(calls).toHaveLength(0)
  })

  it('the development stand-in (EDGAR_FAKE) serves FAKE without the network or SEC_USER_AGENT', async () => {
    const edgar = createEdgarClient({ userAgent: 'SpreadsheetApp-Fake/1.0 fake@localhost.invalid', fetch: fakeEdgarFetch(), fake: true })
    const { get } = await start(edgar)
    expect((await get('/api/edgar/status')).json).toEqual({ configured: true, fake: true })
    expect((await get('/api/edgar/search?q=FAKE')).json.data[0]).toEqual({ cik: String(FAKE_CIK).padStart(10, '0'), ticker: 'FAKE', name: 'Fake Industries Inc.' })
    expect((await get(`/api/edgar/facts?cik=${FAKE_CIK}`)).json.data).toMatchObject({ name: 'Fake Industries Inc.', ticker: 'FAKE' })
  })
})

describe('environment allow-lists', () => {
  it('server/env.mjs reads SEC_USER_AGENT from .env.local', () => {
    const dir = mkdtempSync(join(tmpdir(), 'edgar-env-'))
    writeFileSync(join(dir, '.env.local'), `SEC_USER_AGENT="${UA}"\nSEC_OTHER=1\n`)
    const before = process.env.SEC_USER_AGENT
    delete process.env.SEC_USER_AGENT
    try {
      expect(loadServerEnv(dir)).toEqual(['SEC_USER_AGENT'])
      expect(process.env.SEC_USER_AGENT).toBe(UA)
      expect(process.env.SEC_OTHER).toBeUndefined()
    } finally {
      if (before === undefined) delete process.env.SEC_USER_AGENT
      else process.env.SEC_USER_AGENT = before
    }
  })

  it('electron/core.cjs passes SEC_USER_AGENT to the desktop server', () => {
    expect(core.parseServerEnv(`SEC_USER_AGENT=${UA}\nSEC_OTHER=1`)).toEqual({ SEC_USER_AGENT: UA })
  })
})

// ===================================================================== mapping

describe('mapping: annual periods', () => {
  const st = buildStatements(widgets(), { frequency: 'annual', count: 4, statements: [...ALL] })

  it('periods by date, labelled with the filer\'s fiscal years (53-week years included)', () => {
    expect(st.periods.map((p) => [p.label, p.start, p.end])).toEqual([
      ['FY2021', '2020-09-27', '2021-09-25'], ['FY2022', '2021-09-26', '2022-09-24'], ['FY2023', '2022-09-25', '2023-09-30'], ['FY2024', '2023-10-01', '2024-09-28'],
    ])
    expect(buildStatements(widgets(), { frequency: 'annual', count: 2, statements: [...ALL] }).periods.map((p) => p.label)).toEqual(['FY2023', 'FY2024'])
    expect(st).toMatchObject({ taxonomy: 'us-gaap', currency: 'USD' })
  })

  it('concept fallbacks in priority order, per period', () => {
    expect(row(st, 'revenue')).toEqual([900, 1010, 1100, 1200])
    expect(st.lines.revenue.map((v) => v?.concept)).toEqual(['us-gaap:SalesRevenueNet', ...Array(3).fill('us-gaap:RevenueFromContractWithCustomerExcludingAssessedTax')])
  })

  it('restatements: the latest filing wins and the earlier value is kept for the note', () => {
    expect(st.lines.cogs[1]).toMatchObject({ value: 605 * M, accn: '0000000042-23-000012', restated: { value: 600 * M, accn: '0000000042-22-000010' } })
    expect(st.lines.netIncome[3]).toMatchObject({ value: 200 * M, accn: WIDGETS_FILINGS.K24A.accn, form: '10-K/A', restated: { value: 202 * M } })
    expect(st.warnings.join(' ')).toMatch(/restated/)
  })

  it('missing concepts: gross profit as a total, no R&D line, total liabilities derived', () => {
    expect(row(st, 'grossProfit')).toEqual([360, 405, 450, 500])
    expect(st.rows.some((r) => r.key === 'rnd')).toBe(false)
    expect(row(st, 'totalLiabilities')).toEqual([380, 390, 420, 440])
    const other = st.rows.find((r) => r.key === 'otherNonCurrentLiabilities')!
    expect(other.label).toBe('Other non-current liabilities (derived)')
    expect(other.cells[0].why).toMatch(/total liabilities \(not reported: total liabilities and equity less total equity\)/)
  })

  it('"Other" lines make each total equal the filer\'s reported figure, and the balance sheet balances', () => {
    expect(row(st, 'otherCurrentAssets')).toEqual([20, 20, 25, 30])
    expect(row(st, 'otherEquity')).toEqual([-10, -10, -10, -10])
    expect(row(st, 'otherOpex')).toEqual([0, 0, 0, 10])
    expect(row(st, 'currentAssets')).toEqual([350, 390, 440, 500])
    expect(row(st, 'totalAssets')).toEqual(row(st, 'liabilitiesAndEquity'))
    expect(row(st, 'netIncome', 'is')).toEqual([140, 160, 184, 200])
    expect(row(st, 'operatingCf')).toEqual([190, 210, 240, 260])
    // Cash outflows are shown negative so their block adds up.
    expect(row(st, 'capex')).toEqual([-60, -65, -80, -85])
    expect(row(st, 'investingCf')).toEqual([-70, -75, -90, -95])
    for (const r of st.rows.filter((x) => x.type === 'derived')) expect(r.label).toMatch(/\(derived\)$/)
  })

  it('per share, weighted shares and cover-page shares outstanding', () => {
    expect(row(st, 'epsBasic')).toEqual([1.4, 1.6, 1.84, 2])
    expect(row(st, 'sharesDiluted')).toEqual([101.4 * M, 101.2 * M, 101.1 * M, 101 * M])
    // From the cover of the 10-K that followed each year end (none for FY2021 in the fixture).
    expect(row(st, 'sharesOutstanding')).toEqual([null, 100 * M, 99 * M, 98 * M])
  })

  it('only the statements asked for', () => {
    const bs = buildStatements(widgets(), { frequency: 'annual', count: 2, statements: ['bs'] })
    expect(new Set(bs.rows.map((r) => r.section))).toEqual(new Set(['bs']))
  })
})

describe('mapping: quarterly periods', () => {
  const st = buildStatements(widgets(), { frequency: 'quarterly', count: 8, statements: [...ALL] })

  it('quarters by date, with Q4 closing each fiscal year', () => {
    expect(st.periods.map((p) => p.label)).toEqual(['Q1 FY2023', 'Q2 FY2023', 'Q3 FY2023', 'Q4 FY2023', 'Q1 FY2024', 'Q2 FY2024', 'Q3 FY2024', 'Q4 FY2024'])
    expect(st.periods[7]).toMatchObject({ start: '2024-06-30', end: '2024-09-28' })
  })

  it('Q4 = FY − Q1..Q3 for flows, marked derived', () => {
    expect(row(st, 'revenue')).toEqual([260, 270, 275, 295, 280, 290, 300, 330])
    const q4 = st.rows.find((r) => r.key === 'revenue')!.cells[7]
    expect(q4.kind).toBe('derived')
    expect(q4.why).toMatch(/FY 0000000042-24-000011 less the 3 earlier quarters/)
    // Net income: FY from the 10-K/A (200) less 45 + 47 + 49.
    expect(st.lines.netIncome[7]?.value).toBe(59 * M)
  })

  it('cash flows reported year to date are turned into quarters', () => {
    expect(row(st, 'operatingCf')).toEqual([55, 60, 60, 65, 60, 65, 65, 70])
    expect(st.lines.operatingCf[5]?.derived).toMatch(/6M YTD .* less 3M YTD/)
    expect(st.lines.operatingCf[7]?.derived).toMatch(/^FY .* less 9M YTD/)
  })

  it('per-share figures are never derived; balances are the quarter-end instants', () => {
    expect(row(st, 'epsDiluted')).toEqual([0.43, 0.44, 0.45, null, 0.45, 0.47, 0.49, null])
    expect(row(st, 'cash')).toEqual([null, null, null, 150, 160, 165, 170, 180])
    // Total assets typed in where its lines are missing; a formula where they are there.
    expect(st.rows.find((r) => r.key === 'totalAssets')!.cells.map((c) => c.kind)).toEqual(['empty', 'empty', 'empty', 'formula', 'reported', 'reported', 'reported', 'formula'])
  })

  it('no totals made from partial lines: no operating income without its costs', () => {
    expect(st.rows.some((r) => r.key === 'operatingIncome' || r.key === 'pretax')).toBe(false)
    expect(st.rows.find((r) => r.key === 'netIncome' && r.section === 'is')!.cells.every((c) => c.kind === 'reported')).toBe(true)
  })
})

describe('mapping: IFRS filers', () => {
  const st = buildStatements(eurocorp(), { frequency: 'annual', count: 5, statements: [...ALL] })

  it('reads ifrs-full concepts in the filer\'s currency', () => {
    expect(st).toMatchObject({ taxonomy: 'ifrs-full', currency: 'EUR' })
    expect(st.periods.map((p) => p.label)).toEqual(['FY2023', 'FY2024'])
    expect(row(st, 'revenue')).toEqual([5000, 5400])
    expect(row(st, 'netIncome', 'is')).toEqual([560, 635])
    expect(row(st, 'epsBasic')).toEqual([2.8, 3.18])
    expect(st.lines.revenue[0]?.concept).toBe('ifrs-full:Revenue')
  })

  it('non-controlling interests close the balance sheet as a derived line', () => {
    expect(row(st, 'equity')).toEqual([3900, 4300])
    expect(row(st, 'nciAndOther')).toEqual([100, 100])
    expect(row(st, 'liabilitiesAndEquity')).toEqual(row(st, 'totalAssets'))
  })
})

// ===================================================================== the sheet and the integrity checks

/** The plan as a plain workbook for the integrity checks, formulas evaluated (they only add rows of their column). */
function plain(plan: ReturnType<typeof planSheet>): Record<string, PlainCell> {
  const values = new Map<string, number>()
  const out: Record<string, PlainCell> = {}
  const rows = Object.keys(plan.cells).map(Number).sort((a, b) => a - b)
  for (const r of rows) {
    for (const [c, cell] of Object.entries(plan.cells[r])) {
      const address = `${columnLabel(Number(c))}${r + 1}`
      const fmt = cell.s && typeof cell.s === 'object' ? (cell.s as { n?: { pattern?: string } }).n?.pattern ?? null : null
      if (cell.f) {
        const body = cell.f.slice(1)
        const sum = /^SUM\(([A-Z]+)(\d+):[A-Z]+(\d+)\)$/.exec(body)
        let v = 0
        if (sum) for (let i = Number(sum[2]); i <= Number(sum[3]); i++) v += values.get(`${sum[1]}${i}`) ?? 0
        else for (const [, sign, ref] of body.matchAll(/([+-]?)([A-Z]+\d+)/g)) v += (sign === '-' ? -1 : 1) * (values.get(ref) ?? 0)
        values.set(address, v)
        out[address] = { f: cell.f, v, fmt: fmt ?? undefined }
      } else if (typeof cell.v === 'number') {
        values.set(address, cell.v)
        out[address] = { v: cell.v, fmt: fmt ?? undefined }
      } else if (typeof cell.v === 'string') out[address] = cell.v
    }
  }
  return out
}

describe('the statements sheet', () => {
  it('lays out labels in column A, periods across, totals as formulas, units in the headings, notes with concept and accession', () => {
    const st = buildStatements(widgets(), { frequency: 'annual', count: 3, statements: [...ALL] })
    const plan = planSheet(st, { scale: 1e6, loadedOn: '2026-12-15' })
    expect(plan.name).toBe('WIDG financials')
    expect(sheetNameFor({ company: { cik: '0000000042', ticker: null, name: 'x' } })).toBe('CIK 42 financials')
    expect(plan.cells[3][1].v).toBe('FY2022')
    const at = (key: string, section = 'bs') => plan.rows[`${section}:${key}`]
    expect(plan.cells[at('currentAssets')][1].f).toBe(`=SUM(B${at('cash') + 1}:B${at('currentAssets')})`)
    expect(plan.cells[at('totalAssets')][1].f).toBe(`=SUM(B${at('currentAssets') + 1}:B${at('totalAssets')})`)
    expect(plan.cells[at('liabilitiesAndEquity')][1].f).toBe(`=B${at('totalLiabilities') + 1}+B${at('equity') + 1}`)
    expect(plan.cells[at('grossProfit', 'is')][1].f).toBe(`=B${at('revenue', 'is') + 1}-B${at('cogs', 'is') + 1}`)
    expect(plan.cells[at('cash')][1]).toMatchObject({ v: 120, t: 2 })
    // Inputs blue; derived italic.
    expect((plan.cells[at('cash')][1].s as { cl?: { rgb?: string } }).cl?.rgb).toBe('#0000FF')
    expect((plan.cells[at('otherEquity')][1].s as { it?: number }).it).toBe(1)
    const headings = Object.values(plan.cells).map((r) => r[0]?.v).filter((v) => typeof v === 'string' && /^(Income|Per share|Balance|Cash flow) .*\(USD/.test(v))
    expect(headings).toEqual(['Income statement (USD millions)', 'Per share and shares (USD per share; shares in millions)', 'Balance sheet (USD millions)', 'Cash flow (USD millions)'])
    const cogsNote = plan.notes.find((n) => n.row === at('cogs', 'is'))!.text
    expect(cogsNote).toContain('FY2022: us-gaap:CostOfRevenue, 0000000042-23-000012 (10-K filed 2023-11-03); restated (first reported 600,000,000 in 0000000042-22-000010)')
    expect(plan.notes.find((n) => n.row === at('otherCurrentAssets'))!.text).toMatch(/not reported by the filer/)
  })

  it('scale choice: thousands and billions', () => {
    const st = buildStatements(widgets(), { frequency: 'annual', count: 1, statements: ['bs'] })
    const k = planSheet(st, { scale: 1e3, loadedOn: '2026-12-15' })
    expect(k.cells[k.rows['bs:cash']][1].v).toBe(180_000)
    expect(Object.values(k.cells).some((r) => r[0]?.v === 'Balance sheet (USD thousands)')).toBe(true)
    const b = planSheet(st, { scale: 1e9, loadedOn: '2026-12-15' })
    expect(b.cells[b.rows['bs:cash']][1].v).toBeCloseTo(0.18, 12)
  })

  it('passes the integrity checks\' totals and units rules (annual US GAAP, IFRS, the stand-in company)', () => {
    const cases: Array<[string, Statements]> = [
      ['widgets', buildStatements(widgets(), { frequency: 'annual', count: 4, statements: [...ALL] })],
      ['eurocorp', buildStatements(eurocorp(), { frequency: 'annual', count: 2, statements: [...ALL] })],
      ['fake', buildStatements(facts(fakeCompanyFacts(2026), '0000999999', 'FAKE'), { frequency: 'annual', count: 5, statements: [...ALL] })],
    ]
    for (const [name, st] of cases) {
      for (const scale of [1e6, 1e3] as const) {
        const result = runIntegrity(plainWorkbook({ sheets: { [sheetNameFor(st)]: plain(planSheet(st, { scale, loadedOn: '2026-12-15' })) } }))
        const findings = result.findings.filter((f) => f.rule === 'totals-tie' || f.rule === 'unit-mismatch' || f.rule === 'sign-convention')
        expect(findings.map((f) => `${name} ${scale}: ${f.rule} ${f.message}`)).toEqual([])
      }
    }
  })

  it('a balance sheet whose filer leaves lines out still balances, through a labelled derived line', () => {
    const raw = widgetsCompanyFacts() as { facts: Record<string, Record<string, unknown>> }
    delete raw.facts['us-gaap'].LiabilitiesAndStockholdersEquity
    delete raw.facts['us-gaap'].AssetsCurrent
    const st = buildStatements(facts(raw, '0000000042', 'WIDG'), { frequency: 'annual', count: 4, statements: ['bs'] })
    expect(row(st, 'totalAssets')).toEqual(row(st, 'liabilitiesAndEquity'))
    expect(st.rows.find((r) => r.key === 'nciAndOther')?.cells.every((c) => c.why?.includes('reported total assets'))).toBe(true)
    const result = runIntegrity(plainWorkbook({ sheets: { S: plain(planSheet(st, { scale: 1e6, loadedOn: '2026-12-15' })) } }))
    expect(result.findings.filter((f) => f.rule === 'totals-tie')).toEqual([])
  })

  it('writes the sheet in a live workbook as one undo step; the integrity checks find nothing there', async () => {
    const engine = createHeadlessEngine({ workbook: { id: 'book', sheetOrder: ['s1'], sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 100, columnCount: 20 } } } as Partial<IWorkbookData> })
    try {
      const injector = (engine.univerAPI as unknown as { _injector: Injector })._injector
      injector.get(IUniverInstanceService).focusUnit('book')
      const st = buildStatements(widgets(), { frequency: 'annual', count: 4, statements: [...ALL] })
      const written = writeStatementsSheet(engine.univerAPI, 'book', planSheet(st, { scale: 1e6, loadedOn: '2026-12-15' }), 'Load SEC financials (WIDG)')
      expect(written.name).toBe('WIDG financials')
      engine.univerAPI.getFormula().executeCalculation()
      await engine.univerAPI.getFormula().onCalculationResultApplied()
      const sheet = engine.univerAPI.getWorkbook('book')!.getSheetBySheetId(written.sheetId)!
      const labels = sheet.getRange('A1:A80').getValues().map((r) => r[0])
      const total = labels.indexOf('Total assets') + 1
      expect(sheet.getRange(`B${total}:E${total}`).getValues()[0]).toEqual([800, 860, 950, 1040])
      const findings = runIntegrity(readIntegrityView(injector, 'book')!).findings.filter((f) => f.sheetId === written.sheetId && (f.rule === 'totals-tie' || f.rule === 'unit-mismatch'))
      expect(findings.map((f) => f.message)).toEqual([])
      await injector.get(ICommandService).executeCommand('univer.command.undo')
      expect(engine.univerAPI.getWorkbook('book')!.getSheets().map((s) => s.getSheetName())).toEqual(['Sheet1'])
    } finally {
      engine.dispose()
    }
  })
})

// ===================================================================== a model's actuals

describe('loading into a three-statement model', () => {
  const fake = () => facts(fakeCompanyFacts(2026), '0000999999', 'FAKE')
  const target = (over: Partial<ModelTarget> = {}): ModelTarget => ({
    label: 'Three-statement model',
    currency: 'USD',
    scale: 1e3,
    periodicity: 'year',
    actuals: [{ column: 2, end: '2024-12-31', label: 'FY2024' }, { column: 3, end: '2025-12-31', label: 'FY2025' }],
    rows: { histRevenue: 20, histCogs: 21, histSga: 22, histRnd: 23, histDa: 24, histInterest: 25, histTax: 26, histCash: 28, histAr: 29, histInventory: 30, histPpe: 31, histAp: 32, histDebt: 33, histShareCapital: 34, histRetained: 35 },
    ...over,
  })

  it('matches periods by end date and writes each line in the model\'s units, costs positive', () => {
    const st = buildStatements(fake(), { frequency: 'annual', count: 3, statements: ['is', 'bs', 'cf'] })
    const plan = planModel(st, target())
    expect(plan.problem).toBeNull()
    expect(plan.matches.map((m) => [m.model, m.edgar?.label])).toEqual([['FY2024', 'FY2024'], ['FY2025', 'FY2025']])
    expect(plan.writes).toHaveLength(30)
    const revenue = plan.writes.find((w) => w.key === 'histRevenue' && w.period === 'FY2025')!
    expect(revenue).toMatchObject({ row: 20, column: 3, value: 1360_000, source: { concept: 'us-gaap:Revenues' } })
    expect(plan.writes.find((w) => w.key === 'histCogs' && w.period === 'FY2025')!.value).toBe(789_000)
    expect(plan.writes.find((w) => w.key === 'histDa' && w.period === 'FY2025')!.value).toBe(62_000)
    // Other assets and liabilities aren't in the model: the leftover is shown, not hidden.
    expect(plan.imbalance).toHaveLength(2)
  })

  it('refuses a frequency, currency or calendar that doesn\'t fit', () => {
    const st = buildStatements(fake(), { frequency: 'annual', count: 3, statements: ['is'] })
    expect(planModel(st, target({ periodicity: 'quarter' })).problem).toMatch(/Quarterly/)
    expect(planModel(st, target({ periodicity: 'month' })).problem).toMatch(/months/)
    expect(planModel(st, target({ currency: 'EUR' })).problem).toMatch(/EUR.*USD/)
    expect(planModel(st, target({ actuals: [{ column: 2, end: '2019-06-30', label: 'FY2019' }] })).problem).toMatch(/None of the model's actual periods/)
    const partly = planModel(st, target({ actuals: [{ column: 2, end: '2019-12-31', label: 'FY2019' }, { column: 3, end: '2025-12-31', label: 'FY2025' }] }))
    expect(partly.matches.map((m) => m.edgar?.label ?? null)).toEqual([null, 'FY2025'])
    expect(partly.writes.every((w) => w.column === 3)).toBe(true)
  })
})

// ===================================================================== data table and the page's reader

describe('data table rows and the page\'s reader', () => {
  it('long format: one row per figure, in the filer\'s units, derived ones marked', () => {
    const st = buildStatements(widgets(), { frequency: 'quarterly', count: 2, statements: ['is'] })
    const rows = longRows(st, ['is'])
    expect(LONG_COLUMNS).toEqual(['line', 'concept', 'period', 'period_start', 'period_end', 'value', 'unit', 'form', 'filed', 'accn', 'derived'])
    expect(rows).toContainEqual(['revenue', 'us-gaap:RevenueFromContractWithCustomerExcludingAssessedTax', 'Q4 FY2024', '2024-06-30', '2024-09-28', 330 * M, 'USD', '10-K', '2024-11-01', '0000000042-24-000011', true])
    expect(rows.some((r) => r[0] === 'cash')).toBe(false)
    expect(toCsv(['a', 'b'], [['x,"y"', 1], ['line\nbreak', true]])).toBe('a,b\r\n"x,""y""",1\r\n"line\nbreak",true\r\n')
  })

  it('the page reads server answers strictly', () => {
    expect(readCompanies([{ cik: '0000000042', ticker: 'WIDG', name: 'A <b>name</b>' }, { cik: '42', ticker: 'X', name: 'n' }, { cik: '0000000001', ticker: 'bad!', name: 'n' }]))
      .toEqual([{ cik: '0000000042', ticker: 'WIDG', name: 'A <b>name</b>' }])
    expect(readFactsInPage({ cik: '0000000042', name: 'X', concepts: { 'us-gaap:Assets': { units: { USD: [{ val: 'x', end: '2024-01-01' }] } }, '__proto__:x': {} } })).toMatchObject({ concepts: {} })
    expect(readFactsInPage({ cik: 'nope' })).toBeNull()
  })
})
