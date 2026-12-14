/**
 * Data connections: what a workbook remembers about each one.
 *
 * Kept in the `SHEET_CONNECTIONS_PLUGIN` resource as
 * `{ version: 1, connections: Connection[] }`. A connection holds no secret: a
 * database or an authenticated API is named by a *source* that the server
 * resolves from `.env.local` (docs/data-connections.md).
 */
import type { Column, ColumnType } from '../../server/connections/table.mjs'

export type { Column, ColumnType }
export const CONNECTIONS_RESOURCE = 'SHEET_CONNECTIONS_PLUGIN' as const

export type ConnectionKind = 'url-csv' | 'url-json' | 'rest' | 'google-sheets' | 'postgres'
export const CONNECTION_KINDS: ConnectionKind[] = ['url-csv', 'url-json', 'rest', 'google-sheets', 'postgres']

export const KIND_LABELS: Record<ConnectionKind, string> = {
  'url-csv': 'CSV from URL',
  'url-json': 'JSON from URL',
  rest: 'REST API',
  'google-sheets': 'Google Sheets',
  postgres: 'Postgres database',
}

export type Scalar = string | number | boolean | null

export interface CsvSettings {
  /** One character; empty or missing detects it from the first line. */
  delimiter?: string
  /** First row holds column names (default true). */
  header?: boolean
  encoding?: string
}

export interface ConnectionSettings {
  /** url-csv, url-json, google-sheets, and rest without a source. */
  url?: string
  /** rest (optional) and postgres (required): a source name configured on the server. */
  source?: string
  /** rest with a source: path and query under the source's URL. */
  path?: string
  method?: 'GET' | 'POST'
  /** rest POST body (JSON text). */
  body?: string
  /** rest: how to read the answer (default json). */
  format?: 'csv' | 'json'
  /** JSON: path to the array of records (`$.data.items`). */
  jsonPath?: string
  csv?: CsvSettings
  /** postgres */
  sql?: string
  params?: Scalar[]
}

export type Destination =
  | { kind: 'sheet'; sheetId: string; row: number; column: number; /** Make the result a table (with filter buttons). */ table: boolean }
  | { kind: 'duckdb'; /** Data table name for SQL() and pivots. */ table: string }

export interface RefreshPolicy {
  mode: 'manual' | 'open' | 'interval'
  /** For `interval`: minutes between refreshes while the workbook is open. */
  minutes?: number
}

/** The cells the last refresh wrote (header included), so the next one can clear them. */
export interface LoadedArea {
  sheetId: string
  row: number
  column: number
  rows: number
  columns: number
}

export interface Connection {
  id: string
  name: string
  kind: ConnectionKind
  settings: ConnectionSettings
  /** Column types the user chose in the preview, by column name (others are detected). */
  columnTypes?: Record<string, ColumnType>
  destination: Destination
  refresh: RefreshPolicy
  /** ISO time of the last successful refresh. */
  lastRefreshed?: string | null
  lastError?: string | null
  /** Data rows loaded by the last refresh (header not counted). */
  rowCount?: number | null
  truncated?: boolean
  /** Where the result is: the cell area (sheet destination). */
  area?: LoadedArea | null
  /** The Univer table (sheet destination with `table`) or DuckDB data table id. */
  tableId?: string | null
}

export interface ConnectionsResource {
  version: 1
  connections: Connection[]
}

export const emptyResource = (): ConnectionsResource => ({ version: 1, connections: [] })

export const MIN_INTERVAL_MINUTES = 1
export const MAX_INTERVAL_MINUTES = 24 * 60

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)
const text = (value: unknown, max = 100_000): string | undefined => (typeof value === 'string' ? value.slice(0, max) : undefined)
const int = (value: unknown, fallback: number, min = 0, max = Number.MAX_SAFE_INTEGER) =>
  typeof value === 'number' && Number.isFinite(value) ? Math.min(max, Math.max(min, Math.floor(value))) : fallback
const COLUMN_TYPES: ColumnType[] = ['text', 'number', 'boolean', 'date', 'datetime']

function readSettings(raw: unknown): ConnectionSettings {
  const s = isObject(raw) ? raw : {}
  const out: ConnectionSettings = {}
  for (const key of ['url', 'source', 'path', 'body', 'jsonPath', 'sql'] as const) {
    const value = text(s[key])
    if (value !== undefined && value !== '') out[key] = value
  }
  if (s.method === 'POST' || s.method === 'GET') out.method = s.method
  if (s.format === 'csv' || s.format === 'json') out.format = s.format
  if (isObject(s.csv)) {
    const csv: CsvSettings = {}
    if (typeof s.csv.delimiter === 'string' && [...s.csv.delimiter].length === 1) csv.delimiter = s.csv.delimiter
    if (typeof s.csv.header === 'boolean') csv.header = s.csv.header
    if (typeof s.csv.encoding === 'string' && s.csv.encoding) csv.encoding = s.csv.encoding.slice(0, 40)
    out.csv = csv
  }
  if (Array.isArray(s.params)) {
    out.params = s.params.slice(0, 100).map((value) => (value === null || ['string', 'number', 'boolean'].includes(typeof value) ? value as Scalar : String(value)))
  }
  return out
}

function readDestination(raw: unknown): Destination {
  if (isObject(raw) && raw.kind === 'duckdb' && typeof raw.table === 'string' && raw.table) return { kind: 'duckdb', table: raw.table.slice(0, 63) }
  const d = isObject(raw) ? raw : {}
  return { kind: 'sheet', sheetId: text(d.sheetId, 200) ?? '', row: int(d.row, 0), column: int(d.column, 0), table: d.table === true }
}

function readArea(raw: unknown): LoadedArea | null {
  if (!isObject(raw) || typeof raw.sheetId !== 'string') return null
  const rows = int(raw.rows, 0)
  const columns = int(raw.columns, 0)
  if (!rows || !columns) return null
  return { sheetId: raw.sheetId, row: int(raw.row, 0), column: int(raw.column, 0), rows, columns }
}

/** One connection from stored JSON, with anything unknown or damaged dropped. Null when it cannot be one. */
export function readConnection(raw: unknown): Connection | null {
  if (!isObject(raw) || typeof raw.id !== 'string' || !raw.id) return null
  const kind = CONNECTION_KINDS.includes(raw.kind as ConnectionKind) ? raw.kind as ConnectionKind : null
  if (!kind) return null
  const refresh = isObject(raw.refresh) ? raw.refresh : {}
  const mode = refresh.mode === 'open' || refresh.mode === 'interval' ? refresh.mode : 'manual'
  const connection: Connection = {
    id: raw.id.slice(0, 100),
    name: text(raw.name, 200) || 'Connection',
    kind,
    settings: readSettings(raw.settings),
    destination: readDestination(raw.destination),
    refresh: mode === 'interval' ? { mode, minutes: int(refresh.minutes, 60, MIN_INTERVAL_MINUTES, MAX_INTERVAL_MINUTES) } : { mode },
  }
  if (isObject(raw.columnTypes)) {
    const types: Record<string, ColumnType> = {}
    for (const [name, type] of Object.entries(raw.columnTypes)) if (COLUMN_TYPES.includes(type as ColumnType)) types[name] = type as ColumnType
    if (Object.keys(types).length) connection.columnTypes = types
  }
  if (typeof raw.lastRefreshed === 'string') connection.lastRefreshed = raw.lastRefreshed
  if (typeof raw.lastError === 'string') connection.lastError = raw.lastError.slice(0, 2000)
  if (typeof raw.rowCount === 'number') connection.rowCount = int(raw.rowCount, 0)
  if (raw.truncated === true) connection.truncated = true
  const area = readArea(raw.area)
  if (area) connection.area = area
  if (typeof raw.tableId === 'string' && raw.tableId) connection.tableId = raw.tableId
  return connection
}

export function readResource(raw: unknown): ConnectionsResource {
  if (!isObject(raw) || !Array.isArray(raw.connections)) return emptyResource()
  const seen = new Set<string>()
  const connections: Connection[] = []
  for (const entry of raw.connections) {
    const connection = readConnection(entry)
    if (!connection || seen.has(connection.id)) continue
    seen.add(connection.id)
    connections.push(connection)
  }
  return { version: 1, connections }
}

export function newConnectionId(): string {
  return `conn-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`
}

/** A name for a new connection from its address or source. */
export function suggestName(kind: ConnectionKind, settings: ConnectionSettings): string {
  if (kind === 'postgres') return settings.source ? `${settings.source} query` : 'Query'
  if (kind === 'rest' && settings.source) return `${settings.source}${settings.path ? ` ${settings.path.replace(/[?#].*$/, '').split('/').filter(Boolean).pop() ?? ''}` : ''}`.trim()
  try {
    const url = new URL(settings.url ?? '')
    if (kind === 'google-sheets') return 'Google Sheet'
    const file = url.pathname.split('/').filter(Boolean).pop()
    return (file ? decodeURIComponent(file).replace(/\.[a-z0-9]+$/i, '') : url.hostname).slice(0, 60) || 'Connection'
  } catch {
    return KIND_LABELS[kind]
  }
}

/** The request the server's /api/connections/fetch takes for a connection. */
export function fetchRequestOf(connection: Pick<Connection, 'kind' | 'settings'>, maxRows?: number): Record<string, unknown> {
  const s = connection.settings
  const request: Record<string, unknown> = { kind: connection.kind }
  if (connection.kind === 'postgres') {
    request.source = s.source
    request.sql = s.sql
    if (s.params?.length) request.params = s.params
  } else if (connection.kind === 'rest') {
    if (s.source) {
      request.source = s.source
      request.path = s.path ?? ''
    } else request.url = s.url
    request.method = s.method ?? 'GET'
    if (s.method === 'POST' && s.body) request.body = s.body
    request.format = s.format ?? 'json'
  } else request.url = s.url
  if (s.jsonPath && (connection.kind === 'url-json' || (connection.kind === 'rest' && (s.format ?? 'json') === 'json'))) request.jsonPath = s.jsonPath
  if (s.csv && connection.kind !== 'postgres') {
    const csv: Record<string, unknown> = {}
    if (s.csv.delimiter) csv.delimiter = s.csv.delimiter
    if (s.csv.header !== undefined) csv.header = s.csv.header
    if (s.csv.encoding) csv.encoding = s.csv.encoding
    if (Object.keys(csv).length) request.csv = csv
  }
  if (maxRows) request.maxRows = maxRows
  return request
}

/** What is missing before a connection can be fetched, or null. */
export function settingsProblem(kind: ConnectionKind, s: ConnectionSettings): string | null {
  if (kind === 'postgres') {
    if (!s.source) return 'Choose a database source.'
    if (!s.sql?.trim()) return 'Write a query.'
    return null
  }
  if (kind === 'rest' && s.source) return null
  if (!s.url?.trim()) return 'Enter a URL.'
  try {
    const url = new URL(s.url.trim())
    if (url.protocol !== 'http:' && url.protocol !== 'https:') return 'Only http and https URLs work.'
    if (url.username || url.password) return 'Do not put credentials in the URL: configure a source on the server (see docs/data-connections.md).'
  } catch {
    return 'That is not a valid URL.'
  }
  return null
}

/** What a refresh writes back into a connection or query (not part of what it fetches or runs). */
export const STATUS_KEYS = ['lastRefreshed', 'lastError', 'rowCount', 'truncated', 'area', 'tableId'] as const

/**
 * A connection's or query's definition (what it fetches or runs, where, how often) as
 * a stable string: status fields left out, keys sorted. Two values with the same key
 * do the same thing; a collaborator changing only the status (their refresh) is not
 * a change that needs the owner's approval again.
 */
export function definitionKey(value: unknown, omit: readonly string[] = STATUS_KEYS): string {
  const walk = (v: unknown, top: boolean): unknown => {
    if (Array.isArray(v)) return v.map((x) => walk(x, false))
    if (!v || typeof v !== 'object') return v
    const out: Record<string, unknown> = {}
    for (const key of Object.keys(v).sort()) {
      if (top && omit.includes(key)) continue
      const item = (v as Record<string, unknown>)[key]
      if (item !== undefined) out[key] = walk(item, false)
    }
    return out
  }
  return JSON.stringify(walk(value, true) ?? null)
}
