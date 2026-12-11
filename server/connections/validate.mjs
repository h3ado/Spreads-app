// @ts-check
/**
 * Checks a fetch request from the browser before the server acts on it. Only
 * the fields below pass; anything else is refused with a 400. The browser can
 * never send headers, credentials or a connection string: those come from a
 * named source on the server.
 */
import { ENCODINGS } from './csv.mjs'
import { SOURCE_NAME } from './sources.mjs'

export const KINDS = /** @type {const} */ (['url-csv', 'url-json', 'rest', 'google-sheets', 'postgres'])
export const MAX_FETCH_BODY_BYTES = 256 * 1024
const MAX_URL = 4096
const MAX_REST_BODY = 100_000
const FIELDS = new Set(['kind', 'url', 'source', 'path', 'method', 'body', 'format', 'jsonPath', 'csv', 'sql', 'params', 'maxRows'])

/**
 * @typedef {{
 *   kind: typeof KINDS[number],
 *   url?: string,
 *   source?: string,
 *   path?: string,
 *   method: 'GET' | 'POST',
 *   body?: string,
 *   format: 'csv' | 'json',
 *   jsonPath?: string,
 *   csv: { delimiter?: string, header: boolean, encoding: string },
 *   sql?: string,
 *   params?: unknown[],
 *   maxRows?: number,
 * }} FetchRequest
 * @typedef {{ ok: true, request: FetchRequest } | { ok: false, message: string }} Checked
 */

/** @param {string} message @returns {Checked} */
const fail = (message) => ({ ok: false, message })

/** @param {unknown} value @returns {value is Record<string, unknown>} */
const isObject = (value) => typeof value === 'object' && value !== null && !Array.isArray(value)

/** @param {unknown} value @param {number} max */
const optionalText = (value, max) => value === undefined || (typeof value === 'string' && value.length <= max)

/**
 * @param {unknown} body
 * @returns {Checked}
 */
export function validateFetchRequest(body) {
  if (!isObject(body)) return fail('The request must be a JSON object.')
  for (const key of Object.keys(body)) if (!FIELDS.has(key)) return fail(`Field "${key}" is not accepted.`)
  const kind = /** @type {FetchRequest['kind']} */ (body.kind)
  if (!KINDS.includes(kind)) return fail(`kind must be one of ${KINDS.join(', ')}.`)
  if (!optionalText(body.url, MAX_URL)) return fail('url must be text.')
  if (!optionalText(body.path, MAX_URL)) return fail('path must be text.')
  if (!optionalText(body.jsonPath, 500)) return fail('jsonPath must be text.')
  if (!optionalText(body.sql, 100_000)) return fail('sql must be text.')
  if (!optionalText(body.body, MAX_REST_BODY)) return fail(`body must be text of at most ${MAX_REST_BODY} characters.`)
  if (body.source !== undefined && (typeof body.source !== 'string' || !SOURCE_NAME.test(body.source.toLowerCase()))) return fail('source must be a source name (letters, digits and _).')
  if (body.method !== undefined && body.method !== 'GET' && body.method !== 'POST') return fail('method must be GET or POST.')
  if (body.format !== undefined && body.format !== 'csv' && body.format !== 'json') return fail('format must be csv or json.')
  if (body.maxRows !== undefined && (typeof body.maxRows !== 'number' || !Number.isInteger(body.maxRows) || body.maxRows < 1)) return fail('maxRows must be a positive whole number.')
  if (body.params !== undefined && !Array.isArray(body.params)) return fail('params must be a list.')

  /** @type {FetchRequest['csv']} */
  const csv = { header: true, encoding: 'utf-8' }
  if (body.csv !== undefined) {
    if (!isObject(body.csv)) return fail('csv must be an object.')
    for (const key of Object.keys(body.csv)) if (!['delimiter', 'header', 'encoding'].includes(key)) return fail(`csv.${key} is not accepted.`)
    const { delimiter, header, encoding } = body.csv
    if (delimiter !== undefined && delimiter !== '' && (typeof delimiter !== 'string' || [...delimiter].length !== 1 || /["\r\n]/.test(delimiter))) return fail('csv.delimiter must be one character (not a quote or line break), or empty to detect it.')
    if (header !== undefined && typeof header !== 'boolean') return fail('csv.header must be true or false.')
    if (encoding !== undefined && (typeof encoding !== 'string' || !ENCODINGS.includes(encoding.toLowerCase()))) return fail(`csv.encoding must be one of ${ENCODINGS.join(', ')}.`)
    if (typeof delimiter === 'string' && delimiter) csv.delimiter = delimiter
    if (typeof header === 'boolean') csv.header = header
    if (typeof encoding === 'string') csv.encoding = encoding.toLowerCase()
  }

  if (kind === 'postgres') {
    if (!body.source) return fail('A database connection needs a source name.')
    if (!body.sql) return fail('A database connection needs a query.')
  } else if (kind === 'rest') {
    if (!body.source && !body.url) return fail('A REST connection needs a URL, or a source and a path.')
    if (body.source && body.url) return fail('Give either a source (with a path) or a URL, not both.')
  } else if (!body.url) return fail('A URL is needed.')
  if (body.body !== undefined && body.method !== 'POST') return fail('A body can only be sent with POST.')

  return {
    ok: true,
    request: {
      kind,
      ...(typeof body.url === 'string' ? { url: body.url.trim() } : {}),
      ...(typeof body.source === 'string' ? { source: body.source.toLowerCase() } : {}),
      ...(typeof body.path === 'string' ? { path: body.path } : {}),
      method: body.method === 'POST' ? 'POST' : 'GET',
      ...(typeof body.body === 'string' ? { body: body.body } : {}),
      format: kind === 'url-csv' || kind === 'google-sheets' ? 'csv' : kind === 'url-json' ? 'json' : body.format === 'csv' ? 'csv' : 'json',
      ...(typeof body.jsonPath === 'string' && body.jsonPath.trim() ? { jsonPath: body.jsonPath.trim() } : {}),
      csv,
      ...(typeof body.sql === 'string' ? { sql: body.sql } : {}),
      ...(Array.isArray(body.params) ? { params: body.params } : {}),
      ...(typeof body.maxRows === 'number' ? { maxRows: body.maxRows } : {}),
    },
  }
}
