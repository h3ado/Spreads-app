// @ts-check
/**
 * Named connection sources, configured only on the server (`.env.local`):
 *
 *   CONN_WAREHOUSE_URL=postgres://user:password@db.internal:5432/sales   -> postgres source "warehouse"
 *   CONN_CRM_URL=https://api.example.com/v2/                              -> REST source "crm"
 *   CONN_CRM_TOKEN=…            (sent as Authorization: Bearer …)
 *   CONN_CRM_HEADERS={"X-Api-Key":"…"}
 *
 * A workbook names a source; the URL, password, token and headers never leave
 * this process. `listSources` gives the browser names and kinds only.
 */
import { ConnectionError } from './errors.mjs'

/** @typedef {{ name: string, kind: 'postgres', url: string } | { name: string, kind: 'rest', url: string, headers: Record<string, string> }} Source */

export const SOURCE_NAME = /^[a-z][a-z0-9_]{0,39}$/

/**
 * Reads every source from an environment.
 * @param {Record<string, string | undefined>} env
 * @returns {{ sources: Map<string, Source>, problems: string[] }} problems name the variable, never its value
 */
export function readSources(env) {
  /** @type {Map<string, Source>} */
  const sources = new Map()
  const problems = []
  for (const [key, value] of Object.entries(env)) {
    const match = /^CONN_([A-Z][A-Z0-9_]*)_URL$/.exec(key)
    if (!match || !value) continue
    const name = match[1].toLowerCase()
    if (!SOURCE_NAME.test(name)) {
      problems.push(`${key}: the source name is too long or not valid.`)
      continue
    }
    const url = value.trim()
    if (/^postgres(?:ql)?:\/\//i.test(url)) {
      sources.set(name, { name, kind: 'postgres', url })
      continue
    }
    if (!/^https?:\/\//i.test(url)) {
      problems.push(`${key}: must be a postgres:// or http(s):// URL.`)
      continue
    }
    /** @type {Record<string, string>} */
    const headers = {}
    const rawHeaders = env[`CONN_${match[1]}_HEADERS`]
    if (rawHeaders) {
      try {
        const parsed = JSON.parse(rawHeaders)
        if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) throw new Error('not an object')
        for (const [header, headerValue] of Object.entries(parsed)) {
          if (/^[!#$%&'*+.^_`|~0-9A-Za-z-]+$/.test(header) && typeof headerValue === 'string' && !/[\r\n]/.test(headerValue)) headers[header] = headerValue
          else problems.push(`CONN_${match[1]}_HEADERS: header "${header}" was skipped (bad name or value).`)
        }
      } catch {
        problems.push(`CONN_${match[1]}_HEADERS: must be a JSON object of header names to text values.`)
      }
    }
    const token = env[`CONN_${match[1]}_TOKEN`]
    if (token && !/[\r\n]/.test(token)) headers.Authorization = `Bearer ${token.trim()}`
    sources.set(name, { name, kind: 'rest', url, headers })
  }
  return { sources, problems }
}

/**
 * What the browser may see: names and kinds, sorted.
 * @param {Map<string, Source>} sources
 */
export function listSources(sources) {
  return [...sources.values()].map(({ name, kind }) => ({ name, kind })).sort((a, b) => a.name.localeCompare(b.name))
}

/**
 * @param {Map<string, Source>} sources @param {string} name @param {'postgres' | 'rest'} kind
 * @returns {Source}
 */
export function sourceFor(sources, name, kind) {
  const source = sources.get(String(name).toLowerCase())
  if (!source) throw new ConnectionError('not-configured', `There is no source named "${name}". Add CONN_${String(name).toUpperCase()}_URL to .env.local and restart the server.`)
  if (source.kind !== kind) throw new ConnectionError('invalid-request', `The source "${source.name}" is a ${source.kind === 'postgres' ? 'database' : 'REST API'} source.`)
  return source
}

/**
 * The URL of a REST request: the source's base URL with `path` (and query) added.
 * The result must stay on the source's origin and under its path, so a workbook
 * cannot send the source's token somewhere else.
 * @param {string} base @param {string} [path]
 */
export function restUrl(base, path = '') {
  const root = new URL(base)
  const rel = String(path ?? '').trim()
  if (/^[a-z][a-z0-9+.-]*:/i.test(rel) || rel.startsWith('//')) throw new ConnectionError('invalid-request', 'For a source, give a path (like /orders?status=open), not a full URL.')
  const basePath = root.pathname.endsWith('/') ? root.pathname : `${root.pathname}/`
  const joined = new URL(rel.replace(/^\/+/, ''), new URL(basePath, root.origin))
  if (!rel) {
    joined.pathname = root.pathname
    joined.search = root.search
  } else if (root.search) {
    // Query parameters of the base URL (an API key, say) stay unless the path sets them.
    for (const [key, value] of root.searchParams) if (!joined.searchParams.has(key)) joined.searchParams.set(key, value)
  }
  if (joined.origin !== root.origin || !(joined.pathname + '/').startsWith(basePath) && joined.pathname !== root.pathname) {
    throw new ConnectionError('invalid-request', 'The path must stay under the source\'s URL.')
  }
  return joined
}

/**
 * Removes anything secret from a message before it is logged or shown.
 * @param {string} message @param {Source | null | undefined} source
 */
export function scrub(message, source) {
  let out = String(message)
  if (!source) return out
  const secrets = [source.url]
  try {
    const parsed = new URL(source.url)
    if (parsed.password) secrets.push(decodeURIComponent(parsed.password), parsed.password)
  } catch {
    // Not a URL: nothing more to take out.
  }
  // Whole header values, and their parts ("Bearer <token>").
  if (source.kind === 'rest') for (const value of Object.values(source.headers)) secrets.push(value, ...value.split(/\s+/).filter((part) => part.length >= 8))
  for (const secret of secrets) if (secret && secret.length >= 4) out = out.split(secret).join('***')
  return out
}
