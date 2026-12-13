/**
 * Excel's criteria (`"West"`, `">100"`, `"<>"`, `"a*"`, a number, TRUE…) as SQL
 * predicates over a data sheet column, and the same test in JavaScript for the
 * header row (row 1 holds the field names as text). Pure.
 *
 * What a cell holds, as Excel sees it: numbers and dates are numbers (dates as
 * serial numbers), booleans are booleans, the rest is text; NULL is an empty cell.
 */
import { ident, type Sql, sql } from '../data/db/sql'
import type { Column } from '../data/model'

export type Scalar = string | number | boolean | null

export type CompareOp = '=' | '<>' | '<' | '<=' | '>' | '>='

export type Criterion =
  | { kind: 'number'; op: CompareOp; n: number }
  | { kind: 'bool'; op: CompareOp; b: boolean }
  | { kind: 'text'; op: CompareOp; s: string; wildcard: boolean }
  | { kind: 'blank' }
  | { kind: 'nonblank' }

/** How a column's cells compare. */
export type CellKind = 'number' | 'text' | 'boolean'

export function cellKind(column: Column | undefined): CellKind {
  if (!column) return 'text'
  if (column.kind === 'number' || column.kind === 'date' || column.kind === 'datetime') return 'number'
  if (column.kind === 'boolean') return 'boolean'
  return 'text'
}

/** A column's cells as Excel values: dates become serial numbers. `null` columns (beyond the table) are empty. */
export function cellValue(column: Column | undefined, relation?: Sql): Sql {
  if (!column) return sql`NULL`
  const col = relation ? sql`${relation}.${ident(column.name)}` : ident(column.name)
  switch (column.kind) {
    case 'number': return sql`CAST(${col} AS DOUBLE)`
    case 'date': return sql`(CAST(epoch_ms(CAST(${col} AS TIMESTAMP)) AS DOUBLE) / 86400000 + 25569)`
    case 'datetime': return sql`(CAST(epoch_ms(CAST(${col} AS TIMESTAMP)) AS DOUBLE) / 86400000 + 25569)`
    case 'boolean': return col
    default: return sql`CAST(${col} AS VARCHAR)`
  }
}

const NUMBER = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?%?$/i
const ISO_DATE = /^(\d{4})-(\d{1,2})-(\d{1,2})$/
const US_DATE = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/

/** Serial number of a calendar date (1900 date system), or null. */
export function serialOfDate(year: number, month: number, day: number): number | null {
  const ms = Date.UTC(year, month - 1, day)
  const back = new Date(ms)
  if (back.getUTCFullYear() !== year || back.getUTCMonth() !== month - 1 || back.getUTCDate() !== day) return null
  return ms / 86_400_000 + 25569
}

function numberOfText(text: string): number | null {
  const t = text.trim()
  if (NUMBER.test(t)) {
    const percent = t.endsWith('%')
    const n = Number(percent ? t.slice(0, -1) : t)
    return Number.isFinite(n) ? (percent ? n / 100 : n) : null
  }
  let m = ISO_DATE.exec(t)
  if (m) return serialOfDate(Number(m[1]), Number(m[2]), Number(m[3]))
  m = US_DATE.exec(t)
  if (m) return serialOfDate(Number(m[3]), Number(m[1]), Number(m[2]))
  return null
}

const hasWildcard = (text: string) => /(^|[^~])[*?]/.test(text)

/** Reads one criterion the way COUNTIF/SUMIFS do. */
export function parseCriterion(value: Scalar): Criterion {
  if (value === null) return { kind: 'number', op: '=', n: 0 }
  if (typeof value === 'number') return { kind: 'number', op: '=', n: value }
  if (typeof value === 'boolean') return { kind: 'bool', op: '=', b: value }
  const m = /^(<=|>=|<>|=|<|>)?([\s\S]*)$/.exec(value)!
  const op = (m[1] ?? '=') as CompareOp
  const rest = m[2]
  if (rest === '') {
    if (op === '=') return { kind: 'blank' }
    if (op === '<>') return { kind: 'nonblank' }
    return { kind: 'text', op, s: '', wildcard: false }
  }
  const n = numberOfText(rest)
  if (n !== null) return { kind: 'number', op, n }
  const upper = rest.trim().toUpperCase()
  if (upper === 'TRUE' || upper === 'FALSE') return { kind: 'bool', op, b: upper === 'TRUE' }
  return { kind: 'text', op, s: rest, wildcard: (op === '=' || op === '<>') && hasWildcard(rest) }
}

/** `a*b?c` -> a LIKE pattern (lower-cased), with `~` escaping a wildcard. */
export function likePattern(text: string): string {
  let out = ''
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]
    if (ch === '~' && (text[i + 1] === '*' || text[i + 1] === '?' || text[i + 1] === '~')) {
      out += text[++i]
      continue
    }
    if (ch === '*') out += '%'
    else if (ch === '?') out += '_'
    else if (ch === '%' || ch === '_' || ch === '\\') out += `\\${ch}`
    else out += ch
  }
  return out.toLowerCase()
}

/** The same pattern as a regular expression, for the header row. */
function wildcardRegExp(text: string): RegExp {
  let out = ''
  for (let i = 0; i < text.length; i++) {
    const ch = text[i]
    if (ch === '~' && (text[i + 1] === '*' || text[i + 1] === '?' || text[i + 1] === '~')) {
      out += `\\${text[++i]}`
      continue
    }
    if (ch === '*') out += '[\\s\\S]*'
    else if (ch === '?') out += '[\\s\\S]'
    else out += ch.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&')
  }
  return new RegExp(`^${out}$`, 'i')
}

const SQL_OPS: Record<CompareOp, Sql> = { '=': sql`=`, '<>': sql`<>`, '<': sql`<`, '<=': sql`<=`, '>': sql`>`, '>=': sql`>=` }

/** A boolean expression: does a cell of `column` meet the criterion? Never NULL. */
export function criterionSql(criterion: Criterion, column: Column | undefined, relation?: Sql): Sql {
  const kind = cellKind(column)
  const v = cellValue(column, relation)
  const never = sql`FALSE`
  const always = sql`TRUE`
  switch (criterion.kind) {
    case 'blank':
      return kind === 'text' ? sql`(${v} IS NULL OR ${v} = '')` : sql`(${v} IS NULL)`
    case 'nonblank':
      return kind === 'text' ? sql`(${v} IS NOT NULL AND ${v} <> '')` : sql`(${v} IS NOT NULL)`
    case 'number': {
      const { op, n } = criterion
      if (kind === 'number') return op === '<>' ? sql`(${v} IS NULL OR ${v} <> ${n})` : sql`coalesce(${v} ${SQL_OPS[op]} ${n}, FALSE)`
      if (kind === 'text') {
        // "5" stored as text equals the number 5 for COUNTIF; ordering comparisons never match text.
        const asNumber = sql`TRY_CAST(trim(${v}) AS DOUBLE)`
        if (op === '=') return sql`coalesce(${asNumber} = ${n}, FALSE)`
        if (op === '<>') return sql`NOT coalesce(${asNumber} = ${n}, FALSE)`
        return never
      }
      return op === '<>' ? always : never
    }
    case 'bool': {
      const { op, b } = criterion
      if (kind === 'boolean') {
        if (op === '=') return sql`coalesce(${v} = ${b}, FALSE)`
        if (op === '<>') return sql`(${v} IS DISTINCT FROM ${b})`
        return sql`coalesce(CAST(${v} AS INTEGER) ${SQL_OPS[op]} ${b ? 1 : 0}, FALSE)`
      }
      return op === '<>' ? always : never
    }
    case 'text': {
      const { op, s, wildcard } = criterion
      if (kind !== 'text') return op === '<>' ? always : never
      const lower = sql`lower(${v})`
      if (op === '=' || op === '<>') {
        const match = wildcard ? sql`${lower} LIKE ${likePattern(s)} ESCAPE '\\'` : sql`${lower} = ${s.toLowerCase()}`
        return op === '=' ? sql`coalesce(${match}, FALSE)` : sql`NOT coalesce(${match}, FALSE)`
      }
      return sql`coalesce(${lower} ${SQL_OPS[op]} ${s.toLowerCase()}, FALSE)`
    }
  }
}

function compare(a: number | string, b: number | string, op: CompareOp): boolean {
  switch (op) {
    case '=': return a === b
    case '<>': return a !== b
    case '<': return a < b
    case '<=': return a <= b
    case '>': return a > b
    case '>=': return a >= b
  }
}

/** The criterion tested against one text cell (the header row's field names). */
export function matchesText(criterion: Criterion, text: string): boolean {
  switch (criterion.kind) {
    case 'blank': return text === ''
    case 'nonblank': return text !== ''
    case 'number': {
      const n = NUMBER.test(text.trim()) ? Number(text.trim()) : null
      if (criterion.op === '=') return n === criterion.n
      if (criterion.op === '<>') return n !== criterion.n
      return false
    }
    case 'bool': return criterion.op === '<>'
    case 'text': {
      const { op, s, wildcard } = criterion
      if (op === '=' || op === '<>') {
        const hit = wildcard ? wildcardRegExp(s).test(text) : text.toLowerCase() === s.toLowerCase()
        return op === '=' ? hit : !hit
      }
      return compare(text.toLowerCase(), s.toLowerCase(), op)
    }
  }
}

/**
 * Exact-match lookup (XLOOKUP, VLOOKUP/MATCH with FALSE or 0): a number finds numbers
 * (and dates), text finds text without regard to case, TRUE/FALSE find booleans.
 * `wildcards` lets `*`, `?` and `~` work as in VLOOKUP and MATCH.
 */
export function lookupCriterion(value: Scalar, wildcards: boolean): Criterion | null {
  if (value === null) return null
  if (typeof value === 'number') return { kind: 'number', op: '=', n: value }
  if (typeof value === 'boolean') return { kind: 'bool', op: '=', b: value }
  return { kind: 'text', op: '=', s: value, wildcard: wildcards && hasWildcard(value) }
}

/** An exact lookup's test on a cell: unlike COUNTIF, text that looks like a number does not match a number. */
export function lookupSql(criterion: Criterion, column: Column | undefined, relation?: Sql): Sql {
  if (criterion.kind === 'number' && cellKind(column) !== 'number') return sql`FALSE`
  return criterionSql(criterion, column, relation)
}

export function lookupMatchesText(criterion: Criterion, text: string): boolean {
  if (criterion.kind === 'number' || criterion.kind === 'bool') return false
  return matchesText(criterion, text)
}
