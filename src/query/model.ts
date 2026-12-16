/**
 * Queries (Power Query-style data cleaning): what a workbook remembers about each.
 *
 * Kept in the `SHEET_QUERIES_PLUGIN` resource as `{ version: 1, queries: Query[] }`.
 * A query reads a source (a data connection, cells, a DuckDB data table or another
 * query), applies typed steps and loads the result into cells, a DuckDB table or
 * nowhere ("connection only", for other queries to use). Steps are data, never SQL:
 * `compile.ts` turns them into statements in which every name is quoted and every
 * value is a bound parameter.
 *
 * Pure: no engine imports.
 */

import { type CategoryRule, MAX_RULES, readRule } from './bank-steps'

export const QUERIES_RESOURCE = 'SHEET_QUERIES_PLUGIN' as const

export type Scalar = string | number | boolean | null

// ------------------------------------------------------------------ sources

export interface CellArea {
  row: number
  column: number
  rows: number
  columns: number
}

export type QuerySource =
  /** A data connection's result (its DuckDB table, or the cells it loaded). */
  | { kind: 'connection'; connectionId: string }
  /** Cells; the first row holds the column names. */
  | { kind: 'range'; sheetId: string; area: CellArea }
  /** A Univer table (Insert > Table, or a connection loaded as a table). */
  | { kind: 'sheet-table'; tableId: string }
  /** A DuckDB data table (an imported file). */
  | { kind: 'data-table'; tableId: string }
  /** Another query's result. */
  | { kind: 'query'; queryId: string }

// ------------------------------------------------------------------ steps

export type FilterOp =
  | 'equals' | 'notEquals' | 'contains' | 'notContains' | 'beginsWith' | 'endsWith'
  | 'gt' | 'gte' | 'lt' | 'lte' | 'between' | 'blank' | 'notBlank'

export const FILTER_OPS: FilterOp[] = ['equals', 'notEquals', 'contains', 'notContains', 'beginsWith', 'endsWith', 'gt', 'gte', 'lt', 'lte', 'between', 'blank', 'notBlank']

export const FILTER_OP_LABELS: Record<FilterOp, string> = {
  equals: 'equals', notEquals: 'does not equal', contains: 'contains', notContains: 'does not contain',
  beginsWith: 'begins with', endsWith: 'ends with', gt: 'is greater than', gte: 'is greater than or equal to',
  lt: 'is less than', lte: 'is less than or equal to', between: 'is between', blank: 'is blank', notBlank: 'is not blank',
}

export interface FilterCondition {
  column: string
  op: FilterOp
  value?: Scalar
  /** Upper bound for `between` (inclusive). */
  value2?: Scalar
  /** Text comparisons; default false (case-insensitive, like Excel). */
  caseSensitive?: boolean
}

export interface FilterGroup {
  join: 'and' | 'or'
  items: Array<FilterCondition | FilterGroup>
}

export type TargetType = 'text' | 'number' | 'integer' | 'boolean' | 'date' | 'datetime'
export const TARGET_TYPES: TargetType[] = ['text', 'number', 'integer', 'boolean', 'date', 'datetime']
export const TARGET_TYPE_LABELS: Record<TargetType, string> = {
  text: 'Text', number: 'Decimal number', integer: 'Whole number', boolean: 'True/False', date: 'Date', datetime: 'Date/Time',
}

/** How text is read when changing its type. */
export interface ParseLocale {
  /** Decimal separator; the other of `.` and `,` is taken as a thousands separator. */
  decimal: '.' | ','
  /** Order of day, month and year in dates written with / . or - */
  dateOrder: 'ymd' | 'dmy' | 'mdy'
}

export const DEFAULT_LOCALE: ParseLocale = { decimal: '.', dateOrder: 'mdy' }

export type Aggregate = 'count' | 'countRows' | 'countDistinct' | 'sum' | 'avg' | 'min' | 'max'
export const AGGREGATES: Aggregate[] = ['countRows', 'count', 'countDistinct', 'sum', 'avg', 'min', 'max']
export const AGGREGATE_LABELS: Record<Aggregate, string> = {
  countRows: 'Count rows', count: 'Count values', countDistinct: 'Count distinct', sum: 'Sum', avg: 'Average', min: 'Min', max: 'Max',
}

/** `anti` is the left anti join (kept under its first name so saved queries still read). */
export type JoinKind = 'left' | 'right' | 'full' | 'inner' | 'anti' | 'rightAnti'
export const JOIN_KINDS: JoinKind[] = ['left', 'right', 'full', 'inner', 'anti', 'rightAnti']
export const JOIN_LABELS: Record<JoinKind, string> = {
  left: 'Left outer (all from first, matching from second)',
  right: 'Right outer (all from second, matching from first)',
  full: 'Full outer (all rows from both)',
  inner: 'Inner (only matching rows)',
  anti: 'Left anti (rows only in first)',
  rightAnti: 'Right anti (rows only in second)',
}

/** How fuzzy merge scores two text keys: Jaro-Winkler on the characters, or the share of words in common (Jaccard). */
export type FuzzyMethod = 'jaroWinkler' | 'tokens'
export const FUZZY_METHOD_LABELS: Record<FuzzyMethod, string> = {
  jaroWinkler: 'Similar spelling (Jaro-Winkler)',
  tokens: 'Words in common, any order (token Jaccard)',
}

/**
 * How the keys of a merge are compared. Text keys can ignore case and surrounding spaces.
 * With `fuzzy`, text key pairs also match when their similarity (0-1, on the keys trimmed and
 * in lower case) reaches `threshold`; `maxMatches` keeps only the best matches of each row.
 */
export interface MergeMatch {
  ignoreCase?: boolean
  trim?: boolean
  fuzzy?: { threshold: number; method?: FuzzyMethod; maxMatches?: number }
}

/**
 * What a merge or append reads besides the query being edited: another query's id, or a
 * table written as `@data-table:<id>`, `@sheet-table:<id>` or `@connection:<id>`.
 */
export type CombineRef = string

/** The source a table reference reads, or null for a query id. */
export function refSource(ref: CombineRef): QuerySource | null {
  const m = /^@(data-table|sheet-table|connection):(.+)$/.exec(ref)
  if (!m) return null
  if (m[1] === 'connection') return { kind: 'connection', connectionId: m[2] }
  return { kind: m[1] as 'data-table' | 'sheet-table', tableId: m[2] }
}

/** The reference to a source (a query source becomes its query id). */
export function sourceRef(source: QuerySource): CombineRef {
  switch (source.kind) {
    case 'query': return source.queryId
    case 'connection': return `@connection:${source.connectionId}`
    case 'data-table': return `@data-table:${source.tableId}`
    case 'sheet-table': return `@sheet-table:${source.tableId}`
    case 'range': return ''
  }
}

export type TextTransform = 'trim' | 'clean' | 'collapse' | 'upper' | 'lower' | 'proper'
export const TEXT_TRANSFORMS: TextTransform[] = ['trim', 'clean', 'collapse', 'upper', 'lower', 'proper']
export const TEXT_TRANSFORM_LABELS: Record<TextTransform, string> = {
  trim: 'Trim', clean: 'Clean', collapse: 'Trim and collapse spaces', upper: 'UPPERCASE', lower: 'lowercase', proper: 'Capitalize Each Word',
}

/**
 * Extract (text out of text): the first/last N characters, a range, the text before/after a
 * delimiter (its first occurrence, or its last with `fromEnd`), between two delimiters, the
 * N-th part split by a delimiter (negative: from the end), only the digits, or the initials of
 * the words joined by `delimiter`. An empty result is null (blank).
 */
export type ExtractMode = 'first' | 'last' | 'range' | 'before' | 'after' | 'between' | 'token' | 'digits' | 'initials'
export const EXTRACT_MODES: ExtractMode[] = ['first', 'last', 'range', 'before', 'after', 'between', 'token', 'digits', 'initials']
export const EXTRACT_MODE_LABELS: Record<ExtractMode, string> = {
  first: 'First characters', last: 'Last characters', range: 'Range of characters', before: 'Text before delimiter', after: 'Text after delimiter',
  between: 'Text between delimiters', token: 'Part split by delimiter', digits: 'Digits only', initials: 'Initials of the words',
}

/** Date patterns of the Format Date step: d dd m mm mmm mmmm yy yyyy ddd dddd, other characters literal. */
export const DATE_PATTERN_TOKENS = ['yyyy', 'yy', 'mmmm', 'mmm', 'mm', 'm', 'dddd', 'ddd', 'dd', 'd'] as const

export type StepBody =
  | { type: 'filter'; group: FilterGroup }
  | { type: 'keepColumns'; columns: string[] }
  | { type: 'removeColumns'; columns: string[] }
  /** The listed columns first, in this order; the rest keep their order after them. */
  | { type: 'reorderColumns'; columns: string[] }
  | { type: 'rename'; renames: Array<{ from: string; to: string }> }
  | { type: 'changeType'; changes: Array<{ column: string; to: TargetType }>; locale?: ParseLocale }
  | {
    type: 'split'
    column: string
    mode: 'delimiter' | 'chars'
    delimiter?: string
    /** delimiter: at the left-most, right-most or each occurrence. */
    at?: 'left' | 'right' | 'each'
    /** chars: characters per part. */
    chars?: number
    /** each / chars: number of new columns (ignored into rows). */
    parts?: number
    intoRows?: boolean
  }
  /** Blank values are skipped (with their separator). `keep`: the merged columns stay, the new one goes after the last of them. */
  | { type: 'mergeColumns'; columns: string[]; separator: string; name: string; keep?: boolean }
  | { type: 'unpivot'; columns: string[]; mode: 'selected' | 'other'; attribute: string; value: string }
  | { type: 'pivot'; column: string; valueColumn: string; aggregate: Aggregate; values: string[] }
  | { type: 'groupBy'; keys: string[]; aggregates: Array<{ name: string; op: Aggregate; column?: string }> }
  /** Keeps the first row of each combination; no columns means all columns. */
  | { type: 'removeDuplicates'; columns: string[] }
  | { type: 'fill'; columns: string[]; direction: 'down' | 'up' }
  | { type: 'replace'; columns: string[]; find: Scalar; replace: Scalar; match: 'exact' | 'contains'; caseSensitive?: boolean }
  | { type: 'transform'; columns: string[]; op: TextTransform }
  | { type: 'addColumn'; name: string; expression: string }
  | { type: 'sort'; keys: Array<{ column: string; descending?: boolean }> }
  | { type: 'keepRows'; mode: 'top' | 'bottom'; count: number }
  /**
   * Joins another query or table (`queryId`, a CombineRef) on key pairs. The chosen `expand`
   * columns are added directly (named `prefix.column` when the name is taken), or, with
   * `nested`, all of its matching rows go into one nested-table column of that name, for an
   * Expand step to open. Null keys match null keys, as in Power Query.
   */
  | { type: 'merge'; queryId: CombineRef; join: JoinKind; keys: Array<{ left: string; right: string }>; expand: string[]; prefix?: string; nested?: string; match?: MergeMatch }
  /** Rows of other queries or tables below, columns matched by name (or by position), missing ones blank. */
  | { type: 'append'; queryIds: CombineRef[]; byPosition?: boolean }
  /** A nested-table column (from a merge) opened into the chosen columns; a row per nested row, one blank row for an empty table. */
  | { type: 'expand'; column: string; columns: string[]; prefix?: string }
  | {
    type: 'extract'
    column: string
    mode: ExtractMode
    /** first / last / range: number of characters. */
    count?: number
    /** range: first character (1-based). */
    start?: number
    /** before / after / between (start) / token / initials (joiner). */
    delimiter?: string
    /** between: the closing delimiter. */
    endDelimiter?: string
    /** token: which part, 1-based; negative counts from the end (-1 = last). */
    index?: number
    /** before / after: at the last occurrence instead of the first. */
    fromEnd?: boolean
  }
  /** Text with a prefix and suffix, padded on the left to `padLength` with `padChar` (default "0") first. Blanks stay blank. */
  | { type: 'affix'; column: string; prefix?: string; suffix?: string; padLength?: number; padChar?: string }
  /** A number (or text read as one: "1,234.5", "$12", "12%") as text with fixed decimals. */
  | { type: 'formatNumber'; column: string; decimals: number; thousands: boolean }
  /** A date (or text read with the `from` pattern) as text in the `to` pattern. */
  | { type: 'formatDate'; column: string; from?: string; to: string }
  /** Values (compared trimmed and without case) replaced by a table; others kept or blanked. */
  | { type: 'mapValues'; column: string; pairs: Array<{ from: string; to: string }>; otherwise: 'keep' | 'blank' }
  /** The digits of the value poured into a pattern ("(###) ###-####"; # = a digit, the last ones used). Too few digits: blank. */
  | { type: 'mask'; column: string; pattern: string }
  /**
   * Bank amounts (src/query/bank-steps.ts): text such as "(1,234.56)", "12.00 DR" or "1.234,56"
   * read as a signed number, from one column or as |money in| − |money out|, optionally flipped.
   * The result (a number column named `name`) takes the place of the columns read.
   */
  | { type: 'amount'; mode: 'single' | 'inOut'; column?: string; moneyIn?: string; moneyOut?: string; decimal: '.' | ','; flip?: boolean; name: string }
  /**
   * A category per row from rules (first match in priority order): inline `rules`, or the rows of
   * the sheet table named `rulesTable` ("Category Rules"), read when the query runs.
   */
  | { type: 'categorise'; column: string; amountColumn?: string; name: string; rules?: CategoryRule[]; rulesTable?: string; otherwise?: string }

export type StepType = StepBody['type']

export type Step = StepBody & {
  /** Stable within the query; steps are referred to by it in the editor. */
  id: string
  /** The name shown in Applied Steps (default: from the type). */
  name?: string
}

export const STEP_LABELS: Record<StepType, string> = {
  filter: 'Filtered rows', keepColumns: 'Kept columns', removeColumns: 'Removed columns', reorderColumns: 'Reordered columns',
  rename: 'Renamed columns', changeType: 'Changed type', split: 'Split column', mergeColumns: 'Merged columns',
  unpivot: 'Unpivoted columns', pivot: 'Pivoted column', groupBy: 'Grouped rows', removeDuplicates: 'Removed duplicates',
  fill: 'Filled', replace: 'Replaced value', transform: 'Transformed text', addColumn: 'Added custom column',
  sort: 'Sorted rows', keepRows: 'Kept rows', merge: 'Merged queries', append: 'Appended queries', expand: 'Expanded table column',
  extract: 'Extracted text', affix: 'Added prefix/suffix', formatNumber: 'Formatted number', formatDate: 'Formatted date',
  mapValues: 'Mapped values', mask: 'Applied digit pattern', amount: 'Parsed amount', categorise: 'Categorised',
}

export const STEP_TYPES = Object.keys(STEP_LABELS) as StepType[]

// ------------------------------------------------------------------ destinations

export type QueryDestination =
  | { kind: 'sheet'; sheetId: string; row: number; column: number; table: boolean }
  | { kind: 'duckdb'; table: string }
  /** Connection only: nothing is loaded; other queries can use the result. */
  | { kind: 'none' }

export interface LoadedArea {
  sheetId: string
  row: number
  column: number
  rows: number
  columns: number
}

export interface Query {
  id: string
  name: string
  source: QuerySource
  steps: Step[]
  destination: QueryDestination
  /** Refresh options: refresh when the source connection refreshes (default true). */
  loadOptions?: { refreshWithSource?: boolean }
  lastRefreshed?: string | null
  lastError?: string | null
  rowCount?: number | null
  /** Sheet destination: the cells the last load wrote (header included). */
  area?: LoadedArea | null
  /** Sheet destination with a table: the Univer table; DuckDB destination: the data table id. */
  tableId?: string | null
}

export interface QueriesResource {
  version: 1
  queries: Query[]
}

export const emptyResource = (): QueriesResource => ({ version: 1, queries: [] })

// ------------------------------------------------------------------ reading stored JSON

const isObject = (value: unknown): value is Record<string, unknown> => typeof value === 'object' && value !== null && !Array.isArray(value)
const str = (value: unknown, max = 1000): string | null => (typeof value === 'string' ? value.slice(0, max) : null)
const names = (value: unknown, max = 1000): string[] => (Array.isArray(value) ? value.filter((v): v is string => typeof v === 'string' && v.length > 0).slice(0, max).map((v) => v.slice(0, 500)) : [])
const int = (value: unknown, fallback: number, min = 0, max = Number.MAX_SAFE_INTEGER) =>
  typeof value === 'number' && Number.isFinite(value) ? Math.min(max, Math.max(min, Math.floor(value))) : fallback
const scalar = (value: unknown): Scalar => (value === null || value === undefined ? null : typeof value === 'string' ? value.slice(0, 10_000) : typeof value === 'number' ? (Number.isFinite(value) ? value : null) : typeof value === 'boolean' ? value : String(value))
const oneOf = <T extends string>(value: unknown, list: readonly T[], fallback: T): T => (list.includes(value as T) ? value as T : fallback)

function readArea(raw: unknown): CellArea | null {
  if (!isObject(raw)) return null
  const rows = int(raw.rows, 0, 0, 1_048_576)
  const columns = int(raw.columns, 0, 0, 16_384)
  if (!rows || !columns) return null
  return { row: int(raw.row, 0), column: int(raw.column, 0), rows, columns }
}

export function readSource(raw: unknown): QuerySource | null {
  if (!isObject(raw)) return null
  switch (raw.kind) {
    case 'connection': return str(raw.connectionId) ? { kind: 'connection', connectionId: str(raw.connectionId)! } : null
    case 'sheet-table': return str(raw.tableId) ? { kind: 'sheet-table', tableId: str(raw.tableId)! } : null
    case 'data-table': return str(raw.tableId) ? { kind: 'data-table', tableId: str(raw.tableId)! } : null
    case 'query': return str(raw.queryId) ? { kind: 'query', queryId: str(raw.queryId)! } : null
    case 'range': {
      const area = readArea(raw.area)
      return area && str(raw.sheetId) ? { kind: 'range', sheetId: str(raw.sheetId)!, area } : null
    }
    default: return null
  }
}

function readCondition(raw: Record<string, unknown>): FilterCondition | null {
  const column = str(raw.column)
  if (!column || !FILTER_OPS.includes(raw.op as FilterOp)) return null
  const out: FilterCondition = { column, op: raw.op as FilterOp }
  if ('value' in raw) out.value = scalar(raw.value)
  if ('value2' in raw) out.value2 = scalar(raw.value2)
  if (raw.caseSensitive === true) out.caseSensitive = true
  return out
}

function readGroup(raw: unknown, depth = 0): FilterGroup {
  const g = isObject(raw) ? raw : {}
  const items: FilterGroup['items'] = []
  if (Array.isArray(g.items) && depth < 8) {
    for (const item of g.items.slice(0, 200)) {
      if (!isObject(item)) continue
      if (Array.isArray(item.items)) items.push(readGroup(item, depth + 1))
      else {
        const condition = readCondition(item)
        if (condition) items.push(condition)
      }
    }
  }
  return { join: g.join === 'or' ? 'or' : 'and', items }
}

function readMatch(raw: unknown): MergeMatch | null {
  if (!isObject(raw)) return null
  const out: MergeMatch = {}
  if (raw.ignoreCase === true) out.ignoreCase = true
  if (raw.trim === true) out.trim = true
  if (isObject(raw.fuzzy)) {
    const t = typeof raw.fuzzy.threshold === 'number' && Number.isFinite(raw.fuzzy.threshold) ? Math.min(1, Math.max(0, raw.fuzzy.threshold)) : 0.8
    const fuzzy: NonNullable<MergeMatch['fuzzy']> = { threshold: t }
    if (raw.fuzzy.method === 'tokens') fuzzy.method = 'tokens'
    if (raw.fuzzy.maxMatches !== undefined) fuzzy.maxMatches = int(raw.fuzzy.maxMatches, 1, 1, 1000)
    out.fuzzy = fuzzy
  }
  return Object.keys(out).length ? out : null
}

/** One step's settings from stored JSON, with anything unknown dropped. Null when it cannot be one. */
export function readStepBody(raw: Record<string, unknown>): StepBody | null {
  switch (raw.type) {
    case 'filter': return { type: 'filter', group: readGroup(raw.group) }
    case 'keepColumns':
    case 'removeColumns':
    case 'reorderColumns':
      return { type: raw.type, columns: names(raw.columns) }
    case 'rename': {
      const renames = Array.isArray(raw.renames)
        ? raw.renames.filter(isObject).map((r) => ({ from: str(r.from) ?? '', to: str(r.to, 500) ?? '' })).filter((r) => r.from && r.to)
        : []
      return { type: 'rename', renames }
    }
    case 'changeType': {
      const changes = Array.isArray(raw.changes)
        ? raw.changes.filter(isObject).filter((c) => str(c.column) && TARGET_TYPES.includes(c.to as TargetType)).map((c) => ({ column: str(c.column)!, to: c.to as TargetType }))
        : []
      const out: StepBody = { type: 'changeType', changes }
      if (isObject(raw.locale)) out.locale = { decimal: raw.locale.decimal === ',' ? ',' : '.', dateOrder: oneOf(raw.locale.dateOrder, ['ymd', 'dmy', 'mdy'] as const, 'mdy') }
      return out
    }
    case 'split': {
      const column = str(raw.column)
      if (!column) return null
      const out: Extract<StepBody, { type: 'split' }> = { type: 'split', column, mode: raw.mode === 'chars' ? 'chars' : 'delimiter' }
      if (typeof raw.delimiter === 'string') out.delimiter = raw.delimiter.slice(0, 100)
      if (raw.at === 'left' || raw.at === 'right' || raw.at === 'each') out.at = raw.at
      if (raw.chars !== undefined) out.chars = int(raw.chars, 1, 1, 10_000)
      if (raw.parts !== undefined) out.parts = int(raw.parts, 2, 1, 500)
      if (raw.intoRows === true) out.intoRows = true
      return out
    }
    case 'mergeColumns': {
      const out: StepBody = { type: 'mergeColumns', columns: names(raw.columns), separator: str(raw.separator, 100) ?? '', name: str(raw.name, 500) || 'Merged' }
      if (raw.keep === true) out.keep = true
      return out
    }
    case 'unpivot': return { type: 'unpivot', columns: names(raw.columns), mode: raw.mode === 'other' ? 'other' : 'selected', attribute: str(raw.attribute, 500) || 'Attribute', value: str(raw.value, 500) || 'Value' }
    case 'pivot': {
      const column = str(raw.column)
      const valueColumn = str(raw.valueColumn)
      if (!column || !valueColumn) return null
      return { type: 'pivot', column, valueColumn, aggregate: oneOf(raw.aggregate, AGGREGATES, 'sum'), values: Array.isArray(raw.values) ? raw.values.map((v) => String(v ?? '')).slice(0, 1000) : [] }
    }
    case 'groupBy': {
      const aggregates = Array.isArray(raw.aggregates)
        ? raw.aggregates.filter(isObject).map((a) => {
          const out: { name: string; op: Aggregate; column?: string } = { name: str(a.name, 500) || 'Count', op: oneOf(a.op, AGGREGATES, 'countRows') }
          const column = str(a.column)
          if (column) out.column = column
          return out
        }).slice(0, 200)
        : []
      return { type: 'groupBy', keys: names(raw.keys), aggregates }
    }
    case 'removeDuplicates': return { type: 'removeDuplicates', columns: names(raw.columns) }
    case 'fill': return { type: 'fill', columns: names(raw.columns), direction: raw.direction === 'up' ? 'up' : 'down' }
    case 'replace': {
      const out: StepBody = { type: 'replace', columns: names(raw.columns), find: scalar(raw.find), replace: scalar(raw.replace), match: raw.match === 'contains' ? 'contains' : 'exact' }
      if (raw.caseSensitive === true) out.caseSensitive = true
      return out
    }
    case 'transform': return { type: 'transform', columns: names(raw.columns), op: oneOf(raw.op, TEXT_TRANSFORMS, 'trim') }
    case 'addColumn': return { type: 'addColumn', name: str(raw.name, 500) || 'Custom', expression: str(raw.expression, 10_000) ?? '' }
    case 'sort': {
      const keys = Array.isArray(raw.keys) ? raw.keys.filter(isObject).filter((k) => str(k.column)).map((k) => (k.descending === true ? { column: str(k.column)!, descending: true } : { column: str(k.column)! })) : []
      return { type: 'sort', keys }
    }
    case 'keepRows': return { type: 'keepRows', mode: raw.mode === 'bottom' ? 'bottom' : 'top', count: int(raw.count, 100, 0, 1_000_000_000) }
    case 'merge': {
      const queryId = str(raw.queryId)
      if (!queryId) return null
      const keys = Array.isArray(raw.keys) ? raw.keys.filter(isObject).map((k) => ({ left: str(k.left) ?? '', right: str(k.right) ?? '' })).filter((k) => k.left && k.right) : []
      const out: Extract<StepBody, { type: 'merge' }> = { type: 'merge', queryId, join: oneOf(raw.join, JOIN_KINDS, 'left'), keys, expand: names(raw.expand) }
      const prefix = str(raw.prefix, 200)
      if (prefix) out.prefix = prefix
      const nested = str(raw.nested, 500)
      if (nested) out.nested = nested
      const match = readMatch(raw.match)
      if (match) out.match = match
      return out
    }
    case 'append': {
      const out: Extract<StepBody, { type: 'append' }> = { type: 'append', queryIds: names(raw.queryIds, 50) }
      if (raw.byPosition === true) out.byPosition = true
      return out
    }
    case 'expand': {
      const column = str(raw.column)
      if (!column) return null
      const out: Extract<StepBody, { type: 'expand' }> = { type: 'expand', column, columns: names(raw.columns) }
      const prefix = str(raw.prefix, 200)
      if (prefix) out.prefix = prefix
      return out
    }
    case 'extract': {
      const column = str(raw.column)
      if (!column) return null
      const out: Extract<StepBody, { type: 'extract' }> = { type: 'extract', column, mode: oneOf(raw.mode, EXTRACT_MODES, 'first') }
      if (raw.count !== undefined) out.count = int(raw.count, 1, 0, 100_000)
      if (raw.start !== undefined) out.start = int(raw.start, 1, 1, 100_000)
      if (typeof raw.delimiter === 'string') out.delimiter = raw.delimiter.slice(0, 100)
      if (typeof raw.endDelimiter === 'string') out.endDelimiter = raw.endDelimiter.slice(0, 100)
      if (typeof raw.index === 'number' && Number.isFinite(raw.index)) out.index = Math.max(-1000, Math.min(1000, Math.trunc(raw.index))) || 1
      if (raw.fromEnd === true) out.fromEnd = true
      return out
    }
    case 'affix': {
      const column = str(raw.column)
      if (!column) return null
      const out: Extract<StepBody, { type: 'affix' }> = { type: 'affix', column }
      const prefix = str(raw.prefix, 1000)
      const suffix = str(raw.suffix, 1000)
      if (prefix) out.prefix = prefix
      if (suffix) out.suffix = suffix
      if (raw.padLength !== undefined) out.padLength = int(raw.padLength, 0, 0, 1000)
      if (typeof raw.padChar === 'string' && raw.padChar) out.padChar = [...raw.padChar][0]
      return out
    }
    case 'formatNumber': {
      const column = str(raw.column)
      return column ? { type: 'formatNumber', column, decimals: int(raw.decimals, 2, 0, 10), thousands: raw.thousands === true } : null
    }
    case 'formatDate': {
      const column = str(raw.column)
      if (!column) return null
      const out: Extract<StepBody, { type: 'formatDate' }> = { type: 'formatDate', column, to: str(raw.to, 100) || 'yyyy-mm-dd' }
      const from = str(raw.from, 100)
      if (from) out.from = from
      return out
    }
    case 'mapValues': {
      const column = str(raw.column)
      if (!column) return null
      const pairs = Array.isArray(raw.pairs)
        ? raw.pairs.filter(isObject).map((p) => ({ from: str(p.from, 1000) ?? '', to: str(p.to, 1000) ?? '' })).slice(0, 1000)
        : []
      return { type: 'mapValues', column, pairs, otherwise: raw.otherwise === 'blank' ? 'blank' : 'keep' }
    }
    case 'mask': {
      const column = str(raw.column)
      return column ? { type: 'mask', column, pattern: str(raw.pattern, 200) ?? '' } : null
    }
    case 'amount': {
      const name = str(raw.name, 500) || 'Amount'
      const out: Extract<StepBody, { type: 'amount' }> = { type: 'amount', mode: raw.mode === 'inOut' ? 'inOut' : 'single', decimal: raw.decimal === ',' ? ',' : '.', name }
      for (const key of ['column', 'moneyIn', 'moneyOut'] as const) {
        const value = str(raw[key])
        if (value) out[key] = value
      }
      if (raw.flip === true) out.flip = true
      if (out.mode === 'single' ? !out.column : !out.moneyIn && !out.moneyOut) return null
      return out
    }
    case 'categorise': {
      const column = str(raw.column)
      if (!column) return null
      const out: Extract<StepBody, { type: 'categorise' }> = { type: 'categorise', column, name: str(raw.name, 500) || 'Category' }
      const amountColumn = str(raw.amountColumn)
      if (amountColumn) out.amountColumn = amountColumn
      if (Array.isArray(raw.rules)) out.rules = raw.rules.slice(0, MAX_RULES).map(readRule).filter((r): r is CategoryRule => !!r)
      const table = str(raw.rulesTable, 200)
      if (table) out.rulesTable = table
      const otherwise = str(raw.otherwise, 200)
      if (otherwise) out.otherwise = otherwise
      return out
    }
    default: return null
  }
}

export function readStep(raw: unknown): Step | null {
  if (!isObject(raw) || !str(raw.id)) return null
  const body = readStepBody(raw)
  if (!body) return null
  const step: Step = { ...body, id: str(raw.id, 100)! }
  const name = str(raw.name, 200)
  if (name) step.name = name
  return step
}

function readDestination(raw: unknown): QueryDestination {
  if (!isObject(raw)) return { kind: 'none' }
  if (raw.kind === 'duckdb' && typeof raw.table === 'string' && raw.table) return { kind: 'duckdb', table: raw.table.slice(0, 63) }
  if (raw.kind === 'sheet') return { kind: 'sheet', sheetId: str(raw.sheetId, 200) ?? '', row: int(raw.row, 0), column: int(raw.column, 0), table: raw.table === true }
  return { kind: 'none' }
}

function readLoadedArea(raw: unknown): LoadedArea | null {
  if (!isObject(raw) || typeof raw.sheetId !== 'string') return null
  const area = readArea(raw)
  return area ? { sheetId: raw.sheetId, ...area } : null
}

export function readQuery(raw: unknown): Query | null {
  if (!isObject(raw) || !str(raw.id)) return null
  const source = readSource(raw.source)
  if (!source) return null
  const seen = new Set<string>()
  const steps: Step[] = []
  if (Array.isArray(raw.steps)) {
    for (const entry of raw.steps.slice(0, 1000)) {
      const step = readStep(entry)
      if (!step || seen.has(step.id)) continue
      seen.add(step.id)
      steps.push(step)
    }
  }
  const query: Query = { id: str(raw.id, 100)!, name: str(raw.name, 200) || 'Query', source, steps, destination: readDestination(raw.destination) }
  if (isObject(raw.loadOptions) && raw.loadOptions.refreshWithSource === false) query.loadOptions = { refreshWithSource: false }
  if (typeof raw.lastRefreshed === 'string') query.lastRefreshed = raw.lastRefreshed
  if (typeof raw.lastError === 'string') query.lastError = raw.lastError.slice(0, 2000)
  if (typeof raw.rowCount === 'number') query.rowCount = int(raw.rowCount, 0)
  const area = readLoadedArea(raw.area)
  if (area) query.area = area
  if (typeof raw.tableId === 'string' && raw.tableId) query.tableId = raw.tableId
  return query
}

export function readResource(raw: unknown): QueriesResource {
  if (!isObject(raw) || !Array.isArray(raw.queries)) return emptyResource()
  const seen = new Set<string>()
  const queries: Query[] = []
  for (const entry of raw.queries) {
    const query = readQuery(entry)
    if (!query || seen.has(query.id)) continue
    seen.add(query.id)
    queries.push(query)
  }
  return { version: 1, queries }
}

// ------------------------------------------------------------------ helpers

export function newQueryId(): string {
  return `query-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`
}

let stepSeq = 0
export function newStepId(): string {
  return `s${Date.now().toString(36)}${(++stepSeq).toString(36)}${Math.random().toString(36).slice(2, 5)}`
}

/** `name`, or `name (2)`… when another query has it (compared without case). */
export function uniqueQueryName(wanted: string, taken: Iterable<string>): string {
  const used = new Set([...taken].map((n) => n.toLowerCase()))
  const base = wanted.trim() || 'Query'
  if (!used.has(base.toLowerCase())) return base
  for (let n = 2; ; n++) if (!used.has(`${base} (${n})`.toLowerCase())) return `${base} (${n})`
}

export function stepName(step: Step): string {
  // Merge Columns' `name` is the new column's name, not the step's (the two share the field).
  if (step.type === 'mergeColumns' || step.type === 'amount' || step.type === 'categorise') return step.type === 'mergeColumns' ? STEP_LABELS.mergeColumns : step.name?.trim() ? `${STEP_LABELS[step.type]} (${step.name.trim()})` : STEP_LABELS[step.type]
  return step.name?.trim() || STEP_LABELS[step.type]
}

/** Everything the merge and append steps of a query read (query ids and table references). */
export function combineRefs(query: Query): CombineRef[] {
  const out: string[] = []
  for (const step of query.steps) {
    if (step.type === 'merge') out.push(step.queryId)
    if (step.type === 'append') out.push(...step.queryIds)
  }
  return [...new Set(out.filter(Boolean))]
}

/** The queries a query reads (its source and merge/append steps; tables they read are not queries). */
export function referencedQueries(query: Query): string[] {
  const out: string[] = []
  if (query.source.kind === 'query') out.push(query.source.queryId)
  for (const ref of combineRefs(query)) if (!refSource(ref)) out.push(ref)
  return [...new Set(out)]
}
