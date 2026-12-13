// @ts-check
/**
 * The data-connection endpoints. The browser asks this server for data; the
 * server fetches it (URL, REST API, Google Sheets, Postgres) and answers with one
 * normalised table. Credentials stay here (named sources in `.env.local`, see
 * docs/data-connections.md and sources.mjs).
 *
 *   GET  /api/connections/sources -> { sources: [{ name, kind }] }
 *   POST /api/connections/fetch   { kind, url | source, … } -> { columns, rows, truncated }
 *
 * Failures are `{ ok: false, error: { code, message } }` with a matching status.
 * Same Host/Origin rules as the AI proxy. The answer is written row by row, so
 * the server holds the parsed rows once, not a second copy as one JSON string.
 *
 * Limits (environment): CONN_MAX_ROWS (default 1,000,000), CONN_MAX_BYTES
 * (default 50 MB of downloaded data), CONN_TIMEOUT_MS (default 30 s),
 * CONN_ALLOW_PRIVATE=1 to allow local-network addresses, at most 4 fetches at once.
 *
 * Mounted by the Vite dev server (server/vite-plugin.mjs) and the production
 * server (server/index.mjs).
 */
import { isLoopbackRequest, LOCAL_ONLY_MESSAGE } from '../local-only.mjs'
import { checkOrigin } from '../validate.mjs'
import { createCsvTableBuilder } from './csv.mjs'
import { ConnectionError, ERROR_STATUS, isConnectionError } from './errors.mjs'
import { googleSheetsCsvUrl, guardedFetch } from './net.mjs'
import { databaseMessage, pgClient, runReadOnlyQuery } from './postgres.mjs'
import { listSources, readSources, restUrl, scrub, sourceFor } from './sources.mjs'
import { recordsOf, tableFromRecords } from './table.mjs'
import { MAX_FETCH_BODY_BYTES, validateFetchRequest } from './validate.mjs'

/**
 * @typedef {import('node:http').IncomingMessage} Request
 * @typedef {import('node:http').ServerResponse} Response
 * @typedef {import('./table.mjs').Table} Table
 * @typedef {import('./validate.mjs').FetchRequest} FetchRequest
 * @typedef {{
 *   env?: Record<string, string | undefined>,
 *   extraHosts?: string[],
 *   resolve?: import('./net.mjs').Resolver,
 *   pg?: (connectionString: string, timeoutMs: number) => import('./postgres.mjs').PgClient | Promise<import('./postgres.mjs').PgClient>,
 *   maxConcurrent?: number,
 * }} ConnectionsProxyOptions
 */

/** @param {string | undefined} value @param {number} fallback */
const positive = (value, fallback) => {
  const n = Number(value)
  return Number.isFinite(n) && n > 0 ? Math.floor(n) : fallback
}

/** Limits from the environment. @param {Record<string, string | undefined>} env */
export function limitsFromEnv(env) {
  return {
    maxRows: positive(env.CONN_MAX_ROWS, 1_000_000),
    maxBytes: positive(env.CONN_MAX_BYTES, 50 * 1024 * 1024),
    timeoutMs: positive(env.CONN_TIMEOUT_MS, 30_000),
    allowPrivate: env.CONN_ALLOW_PRIVATE === '1' || env.CONN_ALLOW_PRIVATE === 'true',
  }
}

/** @param {Response} res @param {number} status @param {unknown} body */
function sendJson(res, status, body) {
  res.writeHead(status, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' })
  res.end(JSON.stringify(body))
}

/** @param {Response} res @param {keyof typeof ERROR_STATUS} code @param {string} message */
function sendError(res, code, message) {
  sendJson(res, ERROR_STATUS[code], { ok: false, error: { code, message } })
}

/** @param {Request} req @returns {Promise<string>} */
function readBody(req) {
  return new Promise((resolve, reject) => {
    let size = 0
    /** @type {Buffer[]} */
    const chunks = []
    req.on('data', (chunk) => {
      size += chunk.length
      if (size > MAX_FETCH_BODY_BYTES) {
        reject(new ConnectionError('too-large', 'Request too large.'))
        chunks.length = 0
        if (size > 16 * MAX_FETCH_BODY_BYTES) req.destroy()
      } else chunks.push(chunk)
    })
    req.on('end', () => (size > MAX_FETCH_BODY_BYTES ? undefined : resolve(Buffer.concat(chunks).toString('utf8'))))
    req.on('error', reject)
  })
}

/**
 * Writes a table as JSON, a batch of rows at a time, waiting when the socket is full.
 * @param {Response} res @param {Table} table
 */
async function writeTable(res, table) {
  res.writeHead(200, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' })
  const write = (/** @type {string} */ text) => (res.write(text) ? Promise.resolve() : new Promise((resolve) => res.once('drain', resolve)))
  await write(`{"ok":true,"columns":${JSON.stringify(table.columns)},"truncated":${table.truncated},"rows":[`)
  const BATCH = 2000
  for (let start = 0; start < table.rows.length; start += BATCH) {
    const end = Math.min(start + BATCH, table.rows.length)
    let text = start ? ',' : ''
    for (let i = start; i < end; i++) text += (i > start ? ',' : '') + JSON.stringify(table.rows[i])
    await write(text)
    if (res.destroyed) return
  }
  res.end(']}')
}

/** @param {ConnectionsProxyOptions} [options] */
export function createConnectionsProxy(options = {}) {
  const env = options.env ?? process.env
  const limits = limitsFromEnv(env)
  const { sources, problems } = readSources(env)
  for (const problem of problems) console.warn('[connections]', problem)
  const maxConcurrent = options.maxConcurrent ?? 4
  let running = 0

  /**
   * Downloads and parses a URL as CSV or JSON.
   * @param {URL | string} url @param {FetchRequest} request @param {number} maxRows
   * @param {{ headers?: Record<string, string>, secret?: string[] }} [auth]
   * @returns {Promise<Table>}
   */
  const fetchUrl = async (url, request, maxRows, auth = {}) => {
    const hasBody = request.method === 'POST' && request.body !== undefined
    const response = await guardedFetch(url, {
      method: request.method,
      body: hasBody ? request.body : undefined,
      headers: {
        accept: request.format === 'csv' ? 'text/csv, text/plain;q=0.9, */*;q=0.5' : 'application/json, */*;q=0.5',
        ...(hasBody ? { 'content-type': 'application/json' } : {}),
        ...auth.headers,
      },
      secretHeaders: auth.secret,
      allowPrivate: limits.allowPrivate,
      timeoutMs: limits.timeoutMs,
      maxBytes: limits.maxBytes,
      resolve: options.resolve,
    })
    if (request.format === 'csv') {
      const builder = createCsvTableBuilder({ ...request.csv, maxRows })
      for await (const chunk of response.body) {
        // The row cap was reached: stop downloading.
        if (!builder.write(chunk)) break
      }
      const table = builder.finish()
      if (!table.columns.length && /text\/html/i.test(response.contentType)) throw new ConnectionError('upstream', 'The address answered with a web page, not CSV. Is it shared publicly?')
      return table
    }
    /** @type {Buffer[]} */
    const chunks = []
    for await (const chunk of response.body) chunks.push(Buffer.from(chunk))
    let doc
    try {
      const buffer = Buffer.concat(chunks)
      chunks.length = 0
      doc = JSON.parse(new TextDecoder('utf-8').decode(buffer))
    } catch {
      throw new ConnectionError('upstream', /text\/html/i.test(response.contentType) ? 'The address answered with a web page, not JSON.' : 'The answer is not valid JSON.')
    }
    try {
      return tableFromRecords(recordsOf(doc, request.jsonPath), { maxRows, header: request.csv.header })
    } catch (error) {
      throw new ConnectionError('invalid-request', error instanceof Error ? error.message : String(error))
    }
  }

  /** @param {FetchRequest} request @returns {Promise<Table>} */
  const run = async (request) => {
    const maxRows = Math.min(request.maxRows ?? limits.maxRows, limits.maxRows)
    switch (request.kind) {
      case 'url-csv':
      case 'url-json':
        return fetchUrl(/** @type {string} */ (request.url), request, maxRows)
      case 'google-sheets':
        return fetchUrl(googleSheetsCsvUrl(/** @type {string} */ (request.url)), request, maxRows)
      case 'rest': {
        if (!request.source) return fetchUrl(/** @type {string} */ (request.url), request, maxRows)
        const source = sourceFor(sources, request.source, 'rest')
        if (source.kind !== 'rest') throw new ConnectionError('invalid-request', 'Not a REST source.')
        try {
          return await fetchUrl(restUrl(source.url, request.path), request, maxRows, { headers: source.headers, secret: Object.keys(source.headers) })
        } catch (error) {
          if (isConnectionError(error)) throw new ConnectionError(error.code, scrub(error.message, source))
          throw error
        }
      }
      case 'postgres': {
        const source = sourceFor(sources, /** @type {string} */ (request.source), 'postgres')
        const connect = () => (options.pg ?? pgClient)(source.url, limits.timeoutMs)
        try {
          return await runReadOnlyQuery(connect, { sql: /** @type {string} */ (request.sql), params: request.params, maxRows, timeoutMs: limits.timeoutMs })
        } catch (error) {
          if (isConnectionError(error)) throw error
          throw new ConnectionError('database', scrub(databaseMessage(error), source))
        }
      }
    }
    throw new ConnectionError('invalid-request', 'Unknown connection kind.')
  }

  /**
   * @param {Request} req @param {Response} res
   * @returns {Promise<boolean>} whether the request was for this API
   */
  async function handle(req, res) {
    const url = new URL(req.url ?? '/', 'http://localhost')
    if (!url.pathname.startsWith('/api/connections/')) return false
    // Uses secrets from .env.local and reaches the owner's network: this machine only.
    if (!isLoopbackRequest(req)) {
      sendError(res, 'forbidden', LOCAL_ONLY_MESSAGE)
      return true
    }

    const verdict = checkOrigin({
      method: req.method,
      host: req.headers.host,
      origin: /** @type {string | undefined} */ (req.headers.origin),
      secFetchSite: /** @type {string | undefined} */ (req.headers['sec-fetch-site']),
    }, { port: req.socket.localPort ?? 0, extraHosts: options.extraHosts })
    if (!verdict.ok) {
      sendError(res, 'forbidden', verdict.message ?? 'Forbidden.')
      return true
    }

    if (url.pathname === '/api/connections/sources' && req.method === 'GET') {
      sendJson(res, 200, { ok: true, sources: listSources(sources), allowPrivate: limits.allowPrivate, maxRows: limits.maxRows })
      return true
    }
    if (url.pathname !== '/api/connections/fetch' || req.method !== 'POST') {
      sendJson(res, 404, { ok: false, error: { code: 'not-found', message: 'Not found.' } })
      return true
    }
    if (!String(req.headers['content-type'] ?? '').startsWith('application/json')) {
      sendError(res, 'invalid-request', 'Send JSON.')
      return true
    }
    let body
    try {
      body = JSON.parse(await readBody(req))
    } catch (error) {
      if (isConnectionError(error)) sendError(res, error.code, error.message)
      else sendError(res, 'invalid-request', 'Invalid JSON.')
      return true
    }
    const checked = validateFetchRequest(body)
    if (!checked.ok) {
      sendError(res, 'invalid-request', checked.message)
      return true
    }
    if (running >= maxConcurrent) {
      sendJson(res, 429, { ok: false, error: { code: 'busy', message: 'Too many connections are refreshing at once; try again in a moment.' } })
      return true
    }
    running++
    try {
      const table = await run(checked.request)
      await writeTable(res, table)
    } catch (error) {
      if (isConnectionError(error)) sendError(res, error.code, error.message)
      else {
        // Raw errors can carry addresses or keys: log the class of problem, show a generic message.
        console.warn('[connections] fetch failed:', error instanceof Error ? error.name : typeof error)
        sendError(res, 'upstream', 'The data could not be fetched.')
      }
    } finally {
      running--
    }
    return true
  }

  return { handle, sources: () => listSources(sources), limits }
}
