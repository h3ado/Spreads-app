// @ts-check
/**
 * Read-only Postgres queries for data connections.
 *
 * - One statement only: checked here (outside strings, comments and quoted names,
 *   no `;` except a trailing one), and the query always goes over Postgres'
 *   extended protocol, which refuses several statements on its own.
 * - Only SELECT, WITH, VALUES and TABLE queries; the query is wrapped as
 *   `SELECT * FROM (…) LIMIT n+1` so the row cap holds in the database.
 * - Inside `BEGIN READ ONLY`, with `SET LOCAL statement_timeout` and
 *   `TimeZone = 'UTC'`, always rolled back.
 * - Values only as parameters ($1, $2…), never pasted into the text.
 * - Every value comes back as text (no driver parsing) and is converted here by
 *   type: numbers, booleans, dates as ISO text, json as text, int8/numeric beyond
 *   what a double holds exactly kept as text.
 */
import { ConnectionError } from './errors.mjs'
import { dateFromText, numberFromText, typeColumns, uniqueNames } from './table.mjs'

/** @typedef {import('./table.mjs').Table} Table */
/** @typedef {import('./table.mjs').ColumnType} ColumnType */
/**
 * The parts of a `pg` Client this module uses (a fake in tests).
 * @typedef {{
 *   connect(): Promise<unknown>,
 *   query(config: { text: string, values?: unknown[], rowMode?: 'array', queryMode?: 'extended', types?: unknown }): Promise<{ rows: unknown[][], fields: Array<{ name: string, dataTypeID: number }> }>,
 *   end(): Promise<unknown>,
 * }} PgClient
 */

export const MAX_PARAMS = 100
export const MAX_SQL_LENGTH = 100_000

/** Postgres type OIDs. */
const OID = {
  bool: 16, int8: 20, int2: 21, int4: 23, oid: 26, float4: 700, float8: 701, numeric: 1700,
  date: 1082, timestamp: 1114, timestamptz: 1184, json: 114, jsonb: 3802, money: 790,
}
const NUMERIC = new Set([OID.int2, OID.int4, OID.int8, OID.oid, OID.float4, OID.float8, OID.numeric])

/** Every value as Postgres' own text: no driver-side parsing into local-time Dates or lossy numbers. */
const TEXT_TYPES = { getTypeParser: () => (/** @type {string} */ value) => value }

/**
 * The SQL with strings, quoted names, dollar-quoted bodies and comments blanked
 * out, so keywords and `;` can be looked for safely. Throws on an unterminated one.
 * @param {string} sql
 */
export function stripLiterals(sql) {
  let out = ''
  for (let i = 0; i < sql.length;) {
    const ch = sql[i]
    const next = sql[i + 1]
    if (ch === '-' && next === '-') {
      const end = sql.indexOf('\n', i)
      i = end < 0 ? sql.length : end
      out += ' '
      continue
    }
    if (ch === '/' && next === '*') {
      // Postgres block comments nest.
      let depth = 0
      let j = i
      while (j < sql.length) {
        if (sql[j] === '/' && sql[j + 1] === '*') (depth++, j += 2)
        else if (sql[j] === '*' && sql[j + 1] === '/') {
          depth--
          j += 2
          if (!depth) break
        } else j++
      }
      if (depth) throw new ConnectionError('invalid-request', 'The query has an unfinished /* comment.')
      i = j
      out += ' '
      continue
    }
    if (ch === "'" || ch === '"') {
      let j = i + 1
      for (;;) {
        if (j >= sql.length) throw new ConnectionError('invalid-request', `The query has an unfinished ${ch === "'" ? 'string' : 'quoted name'}.`)
        if (sql[j] === ch) {
          if (sql[j + 1] === ch) j += 2
          else break
        } else j++
      }
      out += ch === "'" ? "''" : '"x"'
      i = j + 1
      continue
    }
    if (ch === '$') {
      const tag = /^\$(?:[A-Za-z_][A-Za-z0-9_]*)?\$/.exec(sql.slice(i))
      if (tag && !/[A-Za-z0-9_]/.test(sql[i - 1] ?? '')) {
        const end = sql.indexOf(tag[0], i + tag[0].length)
        if (end < 0) throw new ConnectionError('invalid-request', 'The query has an unfinished $$ string.')
        out += "''"
        i = end + tag[0].length
        continue
      }
    }
    out += ch
    i++
  }
  return out
}

/**
 * Checks a query: one statement, a read (SELECT/WITH/VALUES/TABLE).
 * Returns the query without a trailing `;`.
 * @param {unknown} sql
 */
export function checkQuery(sql) {
  if (typeof sql !== 'string' || !sql.trim()) throw new ConnectionError('invalid-request', 'Write a query.')
  if (sql.length > MAX_SQL_LENGTH) throw new ConnectionError('invalid-request', 'The query is too long.')
  const query = sql.trim().replace(/;\s*$/, '')
  const bare = stripLiterals(query)
  if (bare.includes(';')) throw new ConnectionError('invalid-request', 'Only one statement can run: remove the ";" between statements.')
  const first = /^\s*\(*\s*([A-Za-z]+)/.exec(bare)?.[1]?.toUpperCase()
  if (!first || !['SELECT', 'WITH', 'VALUES', 'TABLE'].includes(first)) throw new ConnectionError('invalid-request', 'Only queries that read data (SELECT, WITH, VALUES or TABLE) can run.')
  // SELECT … INTO creates a table; the read-only transaction refuses it too, this just says why sooner.
  if (/\bINTO\b/i.test(bare) && /^\s*\(*\s*SELECT\b/i.test(bare) && !/\bINSERT\s+INTO\b/i.test(bare)) throw new ConnectionError('invalid-request', 'SELECT … INTO writes a table; only reading is allowed.')
  return query
}

/** @param {unknown} params @returns {Array<string | number | boolean | null>} */
export function checkParams(params) {
  if (params === undefined || params === null) return []
  if (!Array.isArray(params) || params.length > MAX_PARAMS) throw new ConnectionError('invalid-request', `Parameters must be a list of at most ${MAX_PARAMS} values.`)
  for (const value of params) {
    const ok = value === null || typeof value === 'boolean' || (typeof value === 'number' && Number.isFinite(value)) || (typeof value === 'string' && value.length <= 10_000)
    if (!ok) throw new ConnectionError('invalid-request', 'Each parameter must be text, a number, TRUE/FALSE or empty.')
  }
  return /** @type {Array<string | number | boolean | null>} */ (params)
}

/** @param {number} oid @returns {ColumnType} */
export function columnTypeOf(oid) {
  if (NUMERIC.has(oid)) return 'number'
  if (oid === OID.bool) return 'boolean'
  if (oid === OID.date) return 'date'
  if (oid === OID.timestamp || oid === OID.timestamptz) return 'datetime'
  return 'text'
}

/**
 * One value from Postgres text to the table's JSON value.
 * @param {unknown} raw @param {number} oid
 * @returns {import('./table.mjs').Value}
 */
export function pgValue(raw, oid) {
  if (raw === null || raw === undefined) return null
  const text = typeof raw === 'string' ? raw : Buffer.isBuffer(raw) ? `\\x${raw.toString('hex')}` : String(raw)
  if (NUMERIC.has(oid)) {
    if (text === 'NaN' || /Infinity/.test(text)) return text
    // Up to 15 significant digits a spreadsheet holds exactly; longer values (bigint ids) stay text.
    return numberFromText(text) ?? (oid === OID.float4 || oid === OID.float8 ? Number(text) : text)
  }
  if (oid === OID.bool) return text === 't' || text === 'true'
  if (oid === OID.date) return dateFromText(text)?.iso ?? text // BC dates and infinity stay text
  if (oid === OID.timestamp || oid === OID.timestamptz) {
    // "2024-03-01 09:30:00.123456+00": milliseconds are as precise as a spreadsheet serial gets.
    const normal = text.replace(' ', 'T').replace(/(\.\d{3})\d+/, '$1').replace(/([+-]\d{2})$/, '$1:00')
    return dateFromText(normal)?.iso ?? text
  }
  return text
}

/**
 * Runs a read-only query. `connect` makes a client (a fresh `pg.Client` in the
 * server, a fake in tests); it is always closed.
 * @param {() => PgClient | Promise<PgClient>} connect
 * @param {{ sql: string, params?: unknown, maxRows: number, timeoutMs: number }} request
 * @returns {Promise<Table>}
 */
export async function runReadOnlyQuery(connect, request) {
  const query = checkQuery(request.sql)
  const values = checkParams(request.params)
  const maxRows = Math.max(1, Math.floor(request.maxRows))
  const timeoutMs = Math.max(100, Math.floor(request.timeoutMs))
  const client = await connect()
  let began = false
  try {
    await client.connect()
    await client.query({ text: 'BEGIN READ ONLY' })
    began = true
    // Integers built here, not user text: SET cannot take parameters.
    await client.query({ text: `SET LOCAL statement_timeout = ${timeoutMs}` })
    await client.query({ text: "SET LOCAL TimeZone = 'UTC'" })
    const result = await client.query({
      text: `SELECT * FROM (\n${query}\n) AS connection_query LIMIT ${maxRows + 1}`,
      values,
      // Extended protocol even without parameters: Postgres then refuses a second statement itself.
      queryMode: 'extended',
      rowMode: 'array',
      types: TEXT_TYPES,
    })
    const truncated = result.rows.length > maxRows
    const fields = result.fields
    const rows = (truncated ? result.rows.slice(0, maxRows) : result.rows).map((row) => fields.map((field, c) => pgValue(row[c], field.dataTypeID)))
    const names = uniqueNames(fields.map((field) => field.name))
    /** @type {Record<string, ColumnType>} */
    const fixed = Object.fromEntries(names.map((name, c) => [name, columnTypeOf(fields[c].dataTypeID)]))
    return { columns: typeColumns(rows, names, fixed), rows, truncated }
  } finally {
    if (began) await client.query({ text: 'ROLLBACK' }).catch(() => {})
    await client.end().catch(() => {})
  }
}

/**
 * A `pg` client for a connection string (loaded on first use, so the server
 * starts without it when no database source is configured).
 * @param {string} connectionString @param {number} timeoutMs
 * @returns {Promise<PgClient>}
 */
export async function pgClient(connectionString, timeoutMs) {
  const name = 'pg'
  /** @type {any} */
  const pg = await import(name)
  const Client = pg.default?.Client ?? pg.Client
  return new Client({
    connectionString,
    connectionTimeoutMillis: Math.min(timeoutMs, 15_000),
    query_timeout: timeoutMs + 2_000,
    application_name: 'spreadsheet-app-connection',
  })
}

/**
 * The message for a failed query: Postgres' own message for database errors
 * (`relation "x" does not exist`), a generic one for anything else.
 * @param {unknown} error
 */
export function databaseMessage(error) {
  const e = /** @type {{ code?: unknown, message?: unknown, severity?: unknown }} */ (error)
  if (e && typeof e.code === 'string' && /^[0-9A-Z]{5}$/.test(e.code) && typeof e.message === 'string') {
    if (e.code === '57014') return 'The query took too long and was stopped (CONN_TIMEOUT_MS).'
    if (e.code === '25006') return 'The query tried to change data; connections only read.'
    return `The database said: ${e.message}`
  }
  const code = typeof e?.code === 'string' ? ` (${e.code})` : ''
  return `Could not reach the database${code}.`
}
