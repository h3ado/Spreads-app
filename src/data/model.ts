/**
 * Shapes shared by the whole data feature: tables, their columns, filters and
 * what is written into a workbook file. Pure types and helpers; no engine imports,
 * so both the eager entry (`index.ts`) and the lazy runtime can use it.
 */

/** How a column behaves in the UI. The database type is kept alongside it. */
export type ColumnKind = 'number' | 'text' | 'date' | 'datetime' | 'boolean' | 'other'

export interface Column {
  name: string
  /** DuckDB type name, e.g. `BIGINT`, `VARCHAR`, `DATE`. */
  type: string
  kind: ColumnKind
  /** A nested-table column (a query merge's result before it is expanded): the columns of its rows. */
  fields?: Column[]
}

export type SourceFormat = 'csv' | 'tsv' | 'parquet' | 'json' | 'ndjson'

export interface DataTable {
  id: string
  /** Name the user sees and writes in SQL. Unique within a workbook, compared without case. */
  name: string
  source: {
    fileName: string
    format: SourceFormat
    /** Size of the imported file in bytes. */
    size: number
    /** Fingerprint of the imported file, checked when the user re-links it (see `db/hash.ts`). */
    hash: string
    /**
     * Set when the table was made from cells of a sheet (Data panel > Add range as table);
     * the table is re-read when those cells change. `range` is zero-based and inclusive.
     */
    range?: { sheetId: string; range: { startRow: number; endRow: number; startColumn: number; endColumn: number } }
  }
  columns: Column[]
  rowCount: number
}

/** Where a table's rows live in a saved workbook. */
export type StorageMode = 'embedded' | 'opfs'

/** A table as written into the workbook file. */
export interface PersistedTable extends DataTable {
  storage: StorageMode
  /** Parquet export, base64. Present only when `storage` is `embedded`. */
  data?: string
  /** Size of the Parquet export in bytes, when known. */
  bytes?: number
}

export type CellScalar = string | number | boolean | null

// ------------------------------------------------------------------ filters

export type DateGrouping = 'year' | 'quarter' | 'month' | 'week' | 'day'

/** How a field is bucketed before it is used as a pivot key or a slicer item. */
export type Grouping = { kind: 'date'; by: DateGrouping } | { kind: 'bin'; size: number }

export type TextOp = 'contains' | 'equals' | 'startsWith' | 'endsWith' | 'notContains'

export type Filter =
  /** Keep rows whose (optionally grouped) value is one of `values`; `null` stands for empty. */
  | { column: string; op: 'in'; values: CellScalar[]; group?: Grouping }
  | { column: string; op: 'notIn'; values: CellScalar[]; group?: Grouping }
  | { column: string; op: 'text'; match: TextOp; text: string; caseSensitive?: boolean }
  | { column: string; op: 'range'; min?: number | null; max?: number | null }
  /** Inclusive range of ISO dates (`YYYY-MM-DD`). */
  | { column: string; op: 'dateRange'; from?: string | null; to?: string | null }
  | { column: string; op: 'empty'; empty: boolean }

// ------------------------------------------------------------------ helpers

const NUMERIC = /^(TINYINT|SMALLINT|INTEGER|BIGINT|HUGEINT|UTINYINT|USMALLINT|UINTEGER|UBIGINT|UHUGEINT|FLOAT|DOUBLE|REAL|DECIMAL|NUMERIC|INT\d*)\b/i

/** Maps a DuckDB type name to how the UI should treat the column. */
export function kindOfType(type: string): ColumnKind {
  const t = type.trim().toUpperCase()
  if (NUMERIC.test(t)) return 'number'
  if (t === 'BOOLEAN' || t === 'BOOL') return 'boolean'
  if (t === 'DATE') return 'date'
  if (t.startsWith('TIMESTAMP') || t === 'DATETIME') return 'datetime'
  if (t.startsWith('VARCHAR') || t === 'TEXT' || t === 'STRING' || t === 'CHAR' || t === 'UUID' || t.startsWith('ENUM')) return 'text'
  return 'other'
}

export function newId(prefix: string): string {
  const random = typeof crypto !== 'undefined' && 'randomUUID' in crypto
    ? crypto.randomUUID().replace(/-/g, '').slice(0, 16)
    : `${Date.now().toString(36)}${Math.random().toString(36).slice(2, 10)}`
  return `${prefix}_${random}`
}

/**
 * A table name derived from a file name: the base name with anything that is not a
 * letter, digit or underscore replaced, so it can be typed in SQL without quoting.
 */
export function tableNameFromFile(fileName: string): string {
  const base = fileName.replace(/^.*[\\/]/, '').replace(/\.[^.]+$/, '')
  let name = base.normalize('NFKC').replace(/[^\p{L}\p{N}_]+/gu, '_').replace(/^_+|_+$/g, '')
  if (!name) name = 'table'
  if (/^\p{N}/u.test(name)) name = `t_${name}`
  return name.toLowerCase()
}

/** `name`, or `name_2`, `name_3`… when it is taken (names are compared without case). */
export function uniqueName(wanted: string, taken: Iterable<string>): string {
  const used = new Set([...taken].map((name) => name.toLowerCase()))
  if (!used.has(wanted.toLowerCase())) return wanted
  for (let n = 2; ; n++) {
    const candidate = `${wanted}_${n}`
    if (!used.has(candidate.toLowerCase())) return candidate
  }
}

/** Why a name cannot be used for a table, or null when it is fine. */
export function tableNameProblem(name: string, taken: Iterable<string>): string | null {
  const trimmed = name.trim()
  if (!trimmed) return 'A table needs a name.'
  if (trimmed.length > 63) return 'A table name can have at most 63 characters.'
  if (trimmed.includes('\0')) return 'That name contains a character that cannot be used.'
  if (trimmed.startsWith('__')) return 'Names starting with two underscores are reserved.'
  if ([...taken].some((other) => other.toLowerCase() === trimmed.toLowerCase())) return `There is already a table named "${trimmed}".`
  return null
}

export function formatFromFileName(fileName: string): SourceFormat | null {
  const ext = fileName.toLowerCase().match(/\.([a-z0-9]+)$/)?.[1]
  switch (ext) {
    case 'csv':
    case 'txt':
      return 'csv'
    case 'tsv':
    case 'tab':
      return 'tsv'
    case 'parquet':
    case 'pq':
      return 'parquet'
    case 'json':
      return 'json'
    case 'ndjson':
    case 'jsonl':
      return 'ndjson'
    default:
      return null
  }
}

export function formatBytes(bytes: number): string {
  if (!Number.isFinite(bytes) || bytes < 0) return ''
  const units = ['B', 'KB', 'MB', 'GB', 'TB']
  let value = bytes
  let unit = 0
  while (value >= 1024 && unit < units.length - 1) {
    value /= 1024
    unit++
  }
  return `${value >= 100 || unit === 0 ? Math.round(value) : value.toFixed(1)} ${units[unit]}`
}

export function formatCount(n: number): string {
  return Math.round(n).toLocaleString('en-US')
}

const MS_PER_DAY = 86_400_000
/** Days between the spreadsheet epoch (1899-12-30) and the Unix epoch. */
const EPOCH_OFFSET_DAYS = 25569

/** Milliseconds since the Unix epoch (UTC) as a spreadsheet serial date. */
export function serialFromEpochMs(ms: number): number {
  return ms / MS_PER_DAY + EPOCH_OFFSET_DAYS
}

export function epochMsFromSerial(serial: number): number {
  return Math.round((serial - EPOCH_OFFSET_DAYS) * MS_PER_DAY)
}

const pad = (n: number, width = 2) => String(n).padStart(width, '0')

/** `YYYY-MM-DD` for a UTC instant. */
export function isoDate(ms: number): string {
  const d = new Date(ms)
  return `${pad(d.getUTCFullYear(), 4)}-${pad(d.getUTCMonth() + 1)}-${pad(d.getUTCDate())}`
}

/** `YYYY-MM-DD HH:MM:SS` for a UTC instant; the time is dropped when it is midnight. */
export function isoDateTime(ms: number): string {
  const d = new Date(ms)
  const time = `${pad(d.getUTCHours())}:${pad(d.getUTCMinutes())}:${pad(d.getUTCSeconds())}`
  return time === '00:00:00' ? isoDate(ms) : `${isoDate(ms)} ${time}`
}
