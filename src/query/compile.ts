/**
 * Steps -> DuckDB SQL: a chain of CTEs, one per step, over the source's rows.
 *
 *   WITH "q0_src" AS (SELECT *, rowid AS "__sa_ord" FROM <source>),
 *        "q0_1"   AS (SELECT * FROM "q0_src" WHERE ...),
 *        "q0_2"   AS (...)
 *   SELECT <columns> FROM "q0_2" ORDER BY "__sa_ord" LIMIT 1000
 *
 * Every CTE carries a hidden row-order column (`__sa_ord`), so steps that depend on
 * row order (fill down, keep top rows, remove duplicates keeping the first) behave
 * as in a sheet, and the result comes out in a stable order.
 *
 * Statement text only ever comes from the fragments written here: column names go
 * through `ident()` (quoted), values through bound parameters, numbers that cannot
 * be parameters through `int()`, and custom-column expressions through `expr.ts`.
 *
 * The column schema is tracked through the steps without running anything, so the
 * editor knows the columns after every step, and a step that names a column an
 * earlier step removed fails with "Column X not found" on that step.
 *
 * Pure: needs no database.
 */
import { and, ident, int, join, or, type Sql, type SqlValue, sql } from '../data/db/sql'
import { type Column, kindOfType } from '../data/model'
import { asNumber, asText, cleanSql, compileExpression, type ExprType, exprTypeOfKind, findColumn, properSql, sqlTypeOf } from './expr'
import { duckFormat, patternProblem } from './date-pattern'
import { amountTextSql, type CategoryRule, categoriseSql, orderedRules, signedAmountSql } from './bank-steps'
import {
  type Aggregate, DEFAULT_LOCALE, type FilterCondition, type FilterGroup, type FuzzyMethod, type ParseLocale, type Query, refSource, type Scalar, type Step, stepName, type TargetType,
} from './model'

/** The hidden row-order column every CTE carries. */
export const ORD = '__sa_ord'
const ORD_ID = ident(ORD)

/** Rows of a source: a SELECT giving the columns plus `__sa_ord`. */
export interface SourceRows {
  rows: Sql
  columns: Column[]
}

export interface CompileContext {
  /** Rows of a query's (non-query) source, or why they cannot be read. */
  source(query: Query): SourceRows | string
  /** Another query of the workbook, by id. */
  query(id: string): Query | null
  /** Rules of a categorise step's rules table (a sheet table, by name), or why they cannot be read. */
  categoryRules?(table: string): CategoryRule[] | string
  /** The name of a table a merge or append reads (`@data-table:<id>`…), for column prefixes. */
  refName?(ref: string): string | null
}

/** What a merge matched (rows as numbers), and for a fuzzy merge the key pairs matched only approximately. */
export interface MergeReport {
  leftRows: number
  leftMatched: number
  rightRows: number
  rightMatched: number
  /** Fuzzy merges: distinct pairs of keys that matched without being equal (the best 50), and how many there are. */
  fuzzy: { pairs: Array<{ left: string; right: string; score: number }>; total: number } | null
}

export interface StepResult {
  id: string
  name: string
  /** Columns after this step; null when it (or an earlier step) failed. */
  columns: Column[] | null
  error: string | null
  /** An earlier step failed: this one cannot be previewed (its own error, if any, is still shown). */
  blocked: boolean
}

export class StepError extends Error {
  constructor(message: string) {
    super(message)
    this.name = 'StepError'
  }
}

/** Rows of a table, with its row order (DuckDB's insertion-ordered `rowid`). */
export function tableRows(relation: Sql): Sql {
  return sql`SELECT *, CAST(rowid AS BIGINT) AS ${ORD_ID} FROM ${relation}`
}

const col = (name: string): Column => ({ name, type: 'VARCHAR', kind: 'text' })
const typedColumn = (name: string, type: string): Column => ({ name, type, kind: kindOfType(type) })
const list = (columns: readonly Column[]) => join(columns.map((c) => ident(c.name)))
const lower = (name: string) => name.toLowerCase()

function need(columns: readonly Column[], name: string): Column {
  const found = findColumn(columns, name)
  if (!found) throw new StepError(`Column "${name}" not found.`)
  return found
}

function assertUnique(columns: readonly Column[]): void {
  const seen = new Set<string>()
  for (const c of columns) {
    if (!c.name.trim()) throw new StepError('A column name cannot be empty.')
    if (c.name.includes('\0')) throw new StepError('A column name cannot contain a NUL character.')
    if (lower(c.name) === ORD) throw new StepError(`"${c.name}" is a reserved column name.`)
    if (seen.has(lower(c.name))) throw new StepError(`There would be two columns named "${c.name}" (names are compared without case).`)
    seen.add(lower(c.name))
  }
}

/** The fixed SQL type used when values of a column kind are cast for comparison. */
function castType(column: Column): Sql {
  return sqlTypeOf(exprTypeOfKind(column.kind) === 'other' ? 'text' : exprTypeOfKind(column.kind))
}

/** The value of a filter or replace setting, typed like the column. */
function valueFor(column: Column, value: Scalar): Sql {
  if (column.kind === 'text' || column.kind === 'other') return sql`CAST(${value as SqlValue} AS VARCHAR)`
  if (typeof value === 'string' && (column.kind === 'number')) return sql`TRY_CAST(${value.replace(/[\s,]/g, '')} AS DOUBLE)`
  return sql`TRY_CAST(${value as SqlValue} AS ${castType(column)})`
}

const textOf = (column: Column) => (column.kind === 'text' ? ident(column.name) : sql`CAST(${ident(column.name)} AS VARCHAR)`)

// ------------------------------------------------------------------ merge keys

/** One key pair of a merge, as the expressions compared on each side ("l" and "r"). */
interface MergeKey {
  l: Sql
  r: Sql
  /** Both are text (fuzzy matching applies). */
  text: boolean
}

/**
 * The compared value of each key pair. Same kinds compare as they are; text can be trimmed and
 * lower-cased (always, for fuzzy merges); a number against text compares the text read as a
 * number when it is one (" 42" = 42), the text itself otherwise; other mixes compare as text.
 */
function mergeKeys(step: Extract<Step, { type: 'merge' }>, left: readonly Column[], right: readonly Column[]): MergeKey[] {
  const m = step.match ?? {}
  const fuzzy = !!m.fuzzy
  const norm = (t: Sql) => {
    let x = t
    if (m.trim || fuzzy) x = sql`trim(${x})`
    if (m.ignoreCase || fuzzy) x = sql`lower(${x})`
    return x
  }
  const canonical = (n: Sql) => asText({ sql: n, type: 'number' })
  const numberKey = (ref: Sql) => canonical(sql`CAST(${ref} AS DOUBLE)`)
  const textAsNumber = (ref: Sql) => sql`coalesce(${canonical(sql`TRY_CAST(trim(${ref}) AS DOUBLE)`)}, ${norm(ref)})`
  return step.keys.map((k) => {
    const lc = need(left, k.left)
    const rc = need(right, k.right)
    const lr = sql`"l".${ident(lc.name)}`
    const rr = sql`"r".${ident(rc.name)}`
    if (lc.kind === 'text' && rc.kind === 'text') return { l: norm(lr), r: norm(rr), text: true }
    if (lc.kind === rc.kind && lc.kind !== 'other') return { l: lr, r: rr, text: false }
    if (lc.kind === 'number' && rc.kind === 'text') return { l: numberKey(lr), r: textAsNumber(rr), text: false }
    if (lc.kind === 'text' && rc.kind === 'number') return { l: textAsNumber(lr), r: numberKey(rr), text: false }
    return { l: norm(sql`CAST(${lr} AS VARCHAR)`), r: norm(sql`CAST(${rr} AS VARCHAR)`), text: false }
  })
}

/** Similarity of two texts from 0 to 1: Jaro-Winkler, or the share of distinct words (letters and digits) they have in common. */
function similaritySql(a: Sql, b: Sql, method: FuzzyMethod = 'jaroWinkler'): Sql {
  if (method === 'jaroWinkler') return sql`jaro_winkler_similarity(${a}, ${b})`
  const words = (t: Sql) => sql`list_distinct(regexp_extract_all(${t}, '[\\pL\\pN]+'))`
  return sql`(CAST(len(list_intersect(${words(a)}, ${words(b)})) AS DOUBLE) / greatest(len(list_distinct(list_concat(${words(a)}, ${words(b)}))), 1))`
}

// ------------------------------------------------------------------ filters

function conditionSql(c: FilterCondition, columns: readonly Column[]): Sql {
  const column = need(columns, c.column)
  const x = ident(column.name)
  const isText = column.kind === 'text' || column.kind === 'other'
  const ci = !c.caseSensitive
  const t = ci ? sql`lower(${textOf(column)})` : textOf(column)
  const v = (value: Scalar | undefined) => (ci ? sql`lower(CAST(${(value ?? '') as SqlValue} AS VARCHAR))` : sql`CAST(${(value ?? '') as SqlValue} AS VARCHAR)`)
  const needValue = () => {
    if (c.value === undefined || c.value === null || c.value === '') throw new StepError(`The filter on "${column.name}" needs a value.`)
  }
  const equals = (): Sql => {
    if (c.value === undefined || c.value === null) return sql`${x} IS NULL`
    if (isText) return sql`${t} = ${v(c.value)}`
    return sql`${x} = ${valueFor(column, c.value)}`
  }
  const compare = (op: Sql): Sql => {
    needValue()
    return isText ? sql`${x} ${op} ${valueFor(column, c.value!)}` : sql`${x} ${op} ${valueFor(column, c.value!)}`
  }
  switch (c.op) {
    case 'equals': return equals()
    case 'notEquals': return sql`NOT coalesce(${equals()}, FALSE)`
    case 'contains': needValue(); return sql`contains(${t}, ${v(c.value)})`
    case 'notContains': needValue(); return sql`NOT coalesce(contains(${t}, ${v(c.value)}), FALSE)`
    case 'beginsWith': needValue(); return sql`starts_with(${t}, ${v(c.value)})`
    case 'endsWith': needValue(); return sql`ends_with(${t}, ${v(c.value)})`
    case 'gt': return compare(sql`>`)
    case 'gte': return compare(sql`>=`)
    case 'lt': return compare(sql`<`)
    case 'lte': return compare(sql`<=`)
    case 'between': {
      if (c.value === undefined || c.value === null || c.value === '' || c.value2 === undefined || c.value2 === null || c.value2 === '') throw new StepError(`The filter on "${column.name}" needs two values.`)
      return sql`${x} BETWEEN ${valueFor(column, c.value)} AND ${valueFor(column, c.value2)}`
    }
    case 'blank': return column.kind === 'text' ? sql`(${x} IS NULL OR trim(${x}) = '')` : sql`${x} IS NULL`
    case 'notBlank': return column.kind === 'text' ? sql`(${x} IS NOT NULL AND trim(${x}) <> '')` : sql`${x} IS NOT NULL`
  }
}

export function filterSql(group: FilterGroup, columns: readonly Column[]): Sql {
  const parts = group.items.map((item) => ('items' in item ? filterSql(item, columns) : conditionSql(item, columns)))
  return group.join === 'or' ? (parts.length ? or(parts) : sql`TRUE`) : and(parts)
}

// ------------------------------------------------------------------ change type

const TARGET_SQL: Record<TargetType, Sql> = {
  text: sql`VARCHAR`, number: sql`DOUBLE`, integer: sql`BIGINT`, boolean: sql`BOOLEAN`, date: sql`DATE`, datetime: sql`TIMESTAMP`,
}

const DATE_FORMATS: Record<ParseLocale['dateOrder'], Sql> = {
  dmy: sql`['%d/%m/%Y', '%d.%m.%Y', '%d-%m-%Y', '%d/%m/%y', '%d.%m.%y', '%d %b %Y', '%d %B %Y', '%d-%b-%Y']`,
  mdy: sql`['%m/%d/%Y', '%m-%d-%Y', '%m.%d.%Y', '%m/%d/%y', '%b %d, %Y', '%B %d, %Y', '%b %d %Y', '%d-%b-%Y']`,
  ymd: sql`['%Y/%m/%d', '%Y.%m.%d', '%Y%m%d', '%y/%m/%d']`,
}
const DATETIME_FORMATS: Record<ParseLocale['dateOrder'], Sql> = {
  dmy: sql`['%d/%m/%Y %H:%M:%S', '%d/%m/%Y %H:%M', '%d.%m.%Y %H:%M:%S', '%d.%m.%Y %H:%M', '%d-%m-%Y %H:%M:%S']`,
  mdy: sql`['%m/%d/%Y %H:%M:%S', '%m/%d/%Y %H:%M', '%m/%d/%Y %I:%M %p', '%m/%d/%Y %I:%M:%S %p', '%m-%d-%Y %H:%M:%S']`,
  ymd: sql`['%Y/%m/%d %H:%M:%S', '%Y/%m/%d %H:%M', '%Y.%m.%d %H:%M:%S']`,
}

/** Text -> number with the locale's separators: spaces, currency signs and thousands separators dropped, "12%" is 0.12. */
export function parseNumberSql(text: Sql, locale: ParseLocale): Sql {
  const bare = sql`regexp_replace(trim(${text}), '[\\s\\x{00A0}\\x{202F}$€£¥]', '', 'g')`
  const normal = locale.decimal === ',' ? sql`replace(replace(${bare}, '.', ''), ',', '.')` : sql`replace(${bare}, ',', '')`
  return sql`(CASE WHEN ends_with(${normal}, '%') THEN TRY_CAST(rtrim(${normal}, '%') AS DOUBLE) / 100 ELSE TRY_CAST(${normal} AS DOUBLE) END)`
}

/**
 * Text -> date: ISO, then the locale's day order, then a five-digit serial number
 * (a date cell read as text when its column also holds text).
 */
export function parseDateSql(text: Sql, locale: ParseLocale): Sql {
  const t = sql`trim(${text})`
  const serial = sql`(CASE WHEN regexp_full_match(${t}, '[0-9]{5}(\.[0-9]+)?') THEN DATE '1899-12-30' + CAST(floor(CAST(${t} AS DOUBLE)) AS INTEGER) END)`
  return sql`coalesce(TRY_CAST(${t} AS DATE), CAST(try_strptime(${t}, ${DATE_FORMATS[locale.dateOrder]}) AS DATE), ${serial})`
}

function parseDateTimeSql(text: Sql, locale: ParseLocale): Sql {
  const t = sql`trim(${text})`
  return sql`coalesce(TRY_CAST(${t} AS TIMESTAMP), try_strptime(${t}, ${DATETIME_FORMATS[locale.dateOrder]}), CAST(try_strptime(${t}, ${DATE_FORMATS[locale.dateOrder]}) AS DATE))`
}

/** Spreadsheet serial numbers <-> dates (serial 1 = 1900-01-01, Excel's day 60 quirk not reproduced). */
const SERIAL_MAX = 2958465

export function convertSql(column: Column, to: TargetType, locale: ParseLocale): Sql {
  const x = ident(column.name)
  const from: ExprType = exprTypeOfKind(column.kind)
  const textual = from === 'text' || from === 'other'
  const text = textual ? (from === 'text' ? x : sql`CAST(${x} AS VARCHAR)`) : x
  switch (to) {
    case 'text':
      return asText({ sql: x, type: from })
    case 'number':
    case 'integer': {
      let n: Sql
      if (from === 'number') n = sql`CAST(${x} AS DOUBLE)`
      else if (from === 'boolean') n = sql`CAST(CAST(${x} AS INTEGER) AS DOUBLE)`
      else if (from === 'date') n = sql`CAST(date_diff('day', DATE '1899-12-30', ${x}) AS DOUBLE)`
      else if (from === 'datetime') n = sql`(epoch_ms(${x}) / 86400000.0 + 25569)`
      else n = parseNumberSql(text, locale)
      return to === 'integer' ? sql`TRY_CAST(round(${n}) AS BIGINT)` : n
    }
    case 'boolean':
      if (from === 'boolean') return x
      if (from === 'number') return sql`(${x} <> 0)`
      if (textual) return sql`(CASE WHEN lower(trim(${text})) IN ('true', 'yes', 'y', '1') THEN TRUE WHEN lower(trim(${text})) IN ('false', 'no', 'n', '0') THEN FALSE END)`
      return sql`CAST(NULL AS BOOLEAN)`
    case 'date':
      if (from === 'date') return x
      if (from === 'datetime') return sql`CAST(${x} AS DATE)`
      if (from === 'number') return sql`(CASE WHEN ${x} >= 1 AND ${x} <= ${int(SERIAL_MAX)} THEN DATE '1899-12-30' + CAST(floor(${x}) AS INTEGER) END)`
      if (textual) return parseDateSql(text, locale)
      return sql`CAST(NULL AS DATE)`
    case 'datetime':
      if (from === 'datetime') return x
      if (from === 'date') return sql`CAST(${x} AS TIMESTAMP)`
      if (from === 'number') return sql`(CASE WHEN ${x} >= 1 AND ${x} <= ${int(SERIAL_MAX)} THEN make_timestamp(CAST(round((${x} - 25569) * 86400000000) AS BIGINT)) END)`
      if (textual) return parseDateTimeSql(text, locale)
      return sql`CAST(NULL AS TIMESTAMP)`
  }
}

/** Rows where a value was there but did not convert (it becomes null), for "N errors" in the editor. */
function conversionFailed(column: Column, converted: Sql): Sql {
  const x = ident(column.name)
  const present = column.kind === 'text' ? sql`(${x} IS NOT NULL AND trim(${x}) <> '')` : sql`${x} IS NOT NULL`
  return sql`${present} AND (${converted}) IS NULL`
}

// ------------------------------------------------------------------ aggregates

function aggregateSql(op: Aggregate, column: Column | null, filter?: Sql): { sql: Sql; type: string } {
  const where = filter ? sql` FILTER (WHERE ${filter})` : sql``
  if (op === 'countRows') return { sql: sql`count(*)${where}`, type: 'BIGINT' }
  if (!column) throw new StepError(`${op === 'count' ? 'Count' : op} needs a column.`)
  const x = ident(column.name)
  switch (op) {
    case 'count': return { sql: sql`count(${x})${where}`, type: 'BIGINT' }
    case 'countDistinct': return { sql: sql`count(DISTINCT ${x})${where}`, type: 'BIGINT' }
    case 'sum': return { sql: sql`CAST(sum(${asNumber({ sql: x, type: exprTypeOfKind(column.kind) })})${where} AS DOUBLE)`, type: 'DOUBLE' }
    case 'avg': return { sql: sql`CAST(avg(${asNumber({ sql: x, type: exprTypeOfKind(column.kind) })})${where} AS DOUBLE)`, type: 'DOUBLE' }
    case 'min': return { sql: sql`min(${x})${where}`, type: column.type }
    case 'max': return { sql: sql`max(${x})${where}`, type: column.type }
  }
}

/** One type for values from several columns: the same type stays, numbers become DOUBLE, anything else text. */
function commonType(columns: readonly Column[]): { type: string; cast: (c: Column) => Sql } {
  const first = columns[0]
  if (columns.every((c) => c.type === first.type)) return { type: first.type, cast: (c) => ident(c.name) }
  if (columns.every((c) => c.kind === 'number')) return { type: 'DOUBLE', cast: (c) => sql`CAST(${ident(c.name)} AS DOUBLE)` }
  if (columns.every((c) => c.kind === 'date' || c.kind === 'datetime')) return { type: 'TIMESTAMP', cast: (c) => sql`CAST(${ident(c.name)} AS TIMESTAMP)` }
  return { type: 'VARCHAR', cast: (c) => asText({ sql: ident(c.name), type: exprTypeOfKind(c.kind) }) }
}

/** A regular expression matching `text` literally. */
const regexLiteral = (text: string) => text.replace(/[\\^$.*+?()[\]{}|]/g, '\\$&')

// ------------------------------------------------------------------ the compiler

interface Cte {
  name: string
  body: Sql
}

interface Compiled {
  /** Name of the last good CTE (the query's result when there is no error). */
  last: string
  columns: Column[]
  error: string | null
}

interface StepOut {
  body: Sql
  columns: Column[]
  /** Change type: rows that failed to convert, per change (SELECT list over the previous CTE). */
  errorCounts?: Sql
  /** Merge: statements (over the CTEs up to this step) reporting what it matched. */
  report?: { stats: Sql; fuzzy: Sql | null }
}

export interface CompiledQuery {
  query: Query
  sourceError: string | null
  sourceColumns: Column[] | null
  steps: StepResult[]
  /** Columns of the result; null when a step failed. */
  columns: Column[] | null
  /** The first error (source or step), with the step's name. */
  error: string | null
  /** Index of the first failed step (steps.length when none failed, -1 when the source failed). */
  firstError: number
  /**
   * The rows after step `at` (-1: the source), in order. Null when that point cannot run.
   * @param options.limit at most this many rows
   */
  select(at: number, options?: { limit?: number }): Sql | null
  /** Number of rows after step `at`. */
  count(at: number): Sql | null
  /** For a change-type step: one row with the number of values that failed to convert, per change. */
  errorCounts(at: number): Sql | null
  /** Distinct values (as text) of a column after step `at`, for pivot and filter pickers. */
  distinct(at: number, column: string, limit?: number): Sql | null
  /** For a merge step: one row (left_rows, left_matched, right_rows, right_matched), and for a fuzzy merge the approximate pairs (lk, rk, score, pairs). */
  mergeReport(at: number): { stats: Sql; fuzzy: Sql | null } | null
}

class Builder {
  readonly ctes: Cte[] = []
  private seq = 0
  private readonly done = new Map<string, Compiled>()

  constructor(private readonly ctx: CompileContext) {}

  add(prefix: string, body: Sql): string {
    const name = `${prefix}_${this.ctes.length}`
    this.ctes.push({ name, body })
    return name
  }

  prefix(): string {
    return `q${this.seq++}`
  }

  /** Another query's result, compiled into the same statement (each query once). */
  reference(id: string, stack: string[]): Compiled {
    if (stack.includes(id)) {
      const names = [...stack.slice(stack.indexOf(id)), id].map((q) => `"${this.ctx.query(q)?.name ?? q}"`)
      throw new StepError(`The queries refer to each other in a circle: ${names.join(' → ')}.`)
    }
    const known = this.done.get(id)
    if (known) {
      if (known.error) throw new StepError(known.error)
      return known
    }
    const source = refSource(id)
    const query: Query | null = source
      ? { id, name: this.ctx.refName?.(id) ?? 'Table', source, steps: [], destination: { kind: 'none' } }
      : this.ctx.query(id)
    if (!query) throw new StepError('The query it refers to was deleted.')
    const result = this.compile(query, [...stack, id], null)
    const compiled: Compiled = { last: result.last, columns: result.columns, error: result.error ? `Query "${query.name}" has an error: ${result.error}` : null }
    this.done.set(id, compiled)
    if (compiled.error) throw new StepError(compiled.error)
    return compiled
  }

  /**
   * Compiles one query. With `record`, the state after every step is recorded there
   * (the query being edited); referenced queries are compiled without it.
   */
  compile(query: Query, stack: string[], record: Recorder | null): Compiled {
    const prefix = this.prefix()
    let columns: Column[]
    let last: string
    try {
      let rows: SourceRows
      if (query.source.kind === 'query') {
        const ref = this.reference(query.source.queryId, stack)
        rows = { rows: sql`SELECT * FROM ${ident(ref.last)}`, columns: ref.columns }
      } else {
        const resolved = this.ctx.source(query)
        if (typeof resolved === 'string') throw new StepError(resolved)
        rows = resolved
        assertUnique(rows.columns)
      }
      columns = rows.columns
      last = this.add(prefix, rows.rows)
      record?.source(columns, this.ctes.length)
    } catch (error) {
      if (!(error instanceof StepError)) throw error
      record?.sourceFailed(error.message)
      for (const step of query.steps) record?.step(step, null, null, true, 0)
      return { last: '', columns: [], error: error.message }
    }

    let failed: string | null = null
    for (const step of query.steps) {
      try {
        const out = this.step(step, last, columns, stack)
        assertUnique(out.columns)
        if (failed) {
          // An earlier step failed: this one is only checked against the last good columns.
          record?.step(step, null, null, true, 0)
          continue
        }
        last = this.add(prefix, out.body)
        record?.step(step, out.columns, null, false, this.ctes.length, out.errorCounts, out.report)
        columns = out.columns
      } catch (error) {
        if (!(error instanceof StepError)) throw error
        record?.step(step, null, error.message, !!failed, 0)
        failed ??= `${stepName(step)}: ${error.message}`
      }
    }
    return { last, columns, error: failed }
  }

  private step(step: Step, prev: string, columns: Column[], stack: string[]): StepOut {
    const from = ident(prev)
    const all = list(columns)
    switch (step.type) {
      case 'filter':
        return { body: sql`SELECT * FROM ${from} WHERE ${filterSql(step.group, columns)}`, columns }

      case 'keepColumns':
      case 'removeColumns': {
        const named = new Set(step.columns.map((name) => need(columns, name).name))
        const kept = columns.filter((c) => (step.type === 'keepColumns' ? named.has(c.name) : !named.has(c.name)))
        if (!kept.length) throw new StepError('At least one column must remain.')
        return { body: sql`SELECT ${list(kept)}, ${ORD_ID} FROM ${from}`, columns: kept }
      }

      case 'reorderColumns': {
        const first = step.columns.map((name) => need(columns, name))
        const seen = new Set(first.map((c) => c.name))
        const ordered = [...first.filter((c, i) => first.indexOf(c) === i), ...columns.filter((c) => !seen.has(c.name))]
        return { body: sql`SELECT ${list(ordered)}, ${ORD_ID} FROM ${from}`, columns: ordered }
      }

      case 'rename': {
        const map = new Map<string, string>()
        for (const { from: name, to } of step.renames) {
          const column = need(columns, name)
          if (!to.trim()) throw new StepError(`The new name for "${name}" is empty.`)
          map.set(column.name, to)
        }
        const out = columns.map((c) => ({ ...c, name: map.get(c.name) ?? c.name }))
        assertUnique(out)
        const select = columns.map((c) => (map.has(c.name) ? sql`${ident(c.name)} AS ${ident(map.get(c.name)!)}` : ident(c.name)))
        return { body: sql`SELECT ${join(select)}, ${ORD_ID} FROM ${from}`, columns: out }
      }

      case 'changeType': {
        const locale = step.locale ?? DEFAULT_LOCALE
        const changes = new Map<string, TargetType>()
        for (const change of step.changes) changes.set(need(columns, change.column).name, change.to)
        if (!changes.size) throw new StepError('Choose at least one column.')
        const select: Sql[] = []
        const failures: Sql[] = []
        const out = columns.map((c) => {
          const to = changes.get(c.name)
          if (!to) {
            select.push(ident(c.name))
            return c
          }
          const converted = convertSql(c, to, locale)
          select.push(sql`CAST(${converted} AS ${TARGET_SQL[to]}) AS ${ident(c.name)}`)
          failures.push(sql`CAST(count(*) FILTER (WHERE ${conversionFailed(c, converted)}) AS DOUBLE)`)
          return typedColumn(c.name, TARGET_SQL[to].text)
        })
        return { body: sql`SELECT ${join(select)}, ${ORD_ID} FROM ${from}`, columns: out, errorCounts: join(failures) }
      }

      case 'split':
        return this.split(step, from, columns)

      case 'mergeColumns': {
        if (step.columns.length < 2) throw new StepError('Choose at least two columns to merge.')
        const merged = step.columns.map((name) => need(columns, name))
        const names = new Set(merged.map((c) => c.name))
        const value = sql`concat_ws(CAST(${step.separator} AS VARCHAR), ${join(merged.map((c) => asText({ sql: ident(c.name), type: exprTypeOfKind(c.kind) })))})`
        const at = step.keep ? columns.reduce((last, c, i) => (names.has(c.name) ? i : last), -1) : columns.findIndex((c) => names.has(c.name))
        const out: Column[] = []
        const select: Sql[] = []
        columns.forEach((c, i) => {
          if (step.keep) {
            out.push(c)
            select.push(ident(c.name))
          }
          if (i === at) {
            out.push(col(step.name))
            select.push(sql`${value} AS ${ident(step.name)}`)
          }
          if (!step.keep && !names.has(c.name)) {
            out.push(c)
            select.push(ident(c.name))
          }
        })
        assertUnique(out)
        return { body: sql`SELECT ${join(select)}, ${ORD_ID} FROM ${from}`, columns: out }
      }

      case 'unpivot': {
        const named = new Set(step.columns.map((name) => need(columns, name).name))
        const values = columns.filter((c) => (step.mode === 'selected' ? named.has(c.name) : !named.has(c.name)))
        const kept = columns.filter((c) => !values.includes(c))
        if (!values.length) throw new StepError('There are no columns to unpivot.')
        const common = commonType(values)
        const out = [...kept, col(step.attribute), typedColumn(step.value, common.type)]
        assertUnique(out)
        const keptSql = kept.length ? sql`${list(kept)}, ` : sql``
        const parts = values.map((c, i) => sql`SELECT ${keptSql}CAST(${c.name} AS VARCHAR) AS ${ident(step.attribute)}, ${common.cast(c)} AS ${ident(step.value)}, ${ORD_ID}, ${int(i)} AS "__sa_k" FROM ${from} WHERE ${ident(c.name)} IS NOT NULL`)
        return {
          body: sql`SELECT ${list(out)}, row_number() OVER (ORDER BY ${ORD_ID}, "__sa_k") AS ${ORD_ID} FROM (${join(parts, sql` UNION ALL `)}) AS u`,
          columns: out,
        }
      }

      case 'pivot': {
        const pivot = need(columns, step.column)
        const value = need(columns, step.valueColumn)
        if (pivot.name === value.name) throw new StepError('The column to pivot and the values column must differ.')
        const values = [...new Set(step.values.map((v) => String(v)))].filter((v) => v !== '')
        if (!values.length) throw new StepError(`There are no values of "${pivot.name}" to make columns from.`)
        const kept = columns.filter((c) => c.name !== pivot.name && c.name !== value.name)
        const aggregates = values.map((v) => aggregateSql(step.aggregate, value, sql`CAST(${ident(pivot.name)} AS VARCHAR) = CAST(${v} AS VARCHAR)`))
        const out = [...kept, ...values.map((v, i) => typedColumn(v, aggregates[i].type))]
        assertUnique(out)
        const select = [...kept.map((c) => ident(c.name)), ...aggregates.map((a, i) => sql`${a.sql} AS ${ident(values[i])}`), sql`min(${ORD_ID}) AS ${ORD_ID}`]
        return { body: sql`SELECT ${join(select)} FROM ${from}${kept.length ? sql` GROUP BY ${list(kept)}` : sql``}`, columns: out }
      }

      case 'groupBy': {
        const keys = step.keys.map((name) => need(columns, name))
        if (!keys.length && !step.aggregates.length) throw new StepError('Choose a column to group by or an aggregation.')
        const aggregates = step.aggregates.map((a) => {
          if (!a.name.trim()) throw new StepError('Every aggregation needs a column name.')
          const result = aggregateSql(a.op, a.op === 'countRows' ? null : need(columns, a.column ?? ''))
          return { name: a.name, ...result }
        })
        const out = [...keys, ...aggregates.map((a) => typedColumn(a.name, a.type))]
        assertUnique(out)
        const select = [...keys.map((c) => ident(c.name)), ...aggregates.map((a) => sql`${a.sql} AS ${ident(a.name)}`), sql`min(${ORD_ID}) AS ${ORD_ID}`]
        return { body: sql`SELECT ${join(select)} FROM ${from}${keys.length ? sql` GROUP BY ${list(keys)}` : sql``}`, columns: out }
      }

      case 'removeDuplicates': {
        const by = step.columns.length ? step.columns.map((name) => need(columns, name)) : columns
        return { body: sql`SELECT * FROM ${from} QUALIFY row_number() OVER (PARTITION BY ${list(by)} ORDER BY ${ORD_ID}) = 1`, columns }
      }

      case 'fill': {
        const filled = new Set(step.columns.map((name) => need(columns, name).name))
        if (!filled.size) throw new StepError('Choose at least one column to fill.')
        const window = step.direction === 'down'
          ? sql`OVER (ORDER BY ${ORD_ID} ROWS BETWEEN UNBOUNDED PRECEDING AND CURRENT ROW)`
          : sql`OVER (ORDER BY ${ORD_ID} ROWS BETWEEN CURRENT ROW AND UNBOUNDED FOLLOWING)`
        const fn = step.direction === 'down' ? sql`last_value` : sql`first_value`
        const select = columns.map((c) => (filled.has(c.name) ? sql`${fn}(${ident(c.name)} IGNORE NULLS) ${window} AS ${ident(c.name)}` : ident(c.name)))
        return { body: sql`SELECT ${join(select)}, ${ORD_ID} FROM ${from}`, columns }
      }

      case 'replace': {
        const targets = new Set(step.columns.map((name) => need(columns, name).name))
        if (!targets.size) throw new StepError('Choose at least one column.')
        const select = columns.map((c) => (targets.has(c.name) ? sql`${this.replaced(step, c)} AS ${ident(c.name)}` : ident(c.name)))
        return { body: sql`SELECT ${join(select)}, ${ORD_ID} FROM ${from}`, columns }
      }

      case 'transform': {
        const targets = new Set(step.columns.map((name) => need(columns, name).name))
        if (!targets.size) throw new StepError('Choose at least one column.')
        const select = columns.map((c) => {
          if (!targets.has(c.name)) return ident(c.name)
          if (c.kind !== 'text') throw new StepError(`"${c.name}" is not a text column; change its type to Text first.`)
          const x = ident(c.name)
          const value = step.op === 'trim' ? sql`regexp_replace(${x}, '^\\s+|\\s+$', '', 'g')`
            : step.op === 'collapse' ? sql`regexp_replace(regexp_replace(${x}, '\\s+', ' ', 'g'), '^ | $', '', 'g')`
              : step.op === 'clean' ? cleanSql(x)
                : step.op === 'upper' ? sql`upper(${x})`
                  : step.op === 'lower' ? sql`lower(${x})`
                    : properSql(x)
          return sql`${value} AS ${x}`
        })
        return { body: sql`SELECT ${join(select)}, ${ORD_ID} FROM ${from}`, columns }
      }

      case 'addColumn': {
        if (!step.name.trim()) throw new StepError('The new column needs a name.')
        const compiled = compileExpression(step.expression, columns)
        if (!compiled.ok) throw new StepError(compiled.error)
        const out = [...columns, typedColumn(step.name, sqlTypeOf(compiled.type).text)]
        assertUnique(out)
        return { body: sql`SELECT ${all}, ${compiled.sql} AS ${ident(step.name)}, ${ORD_ID} FROM ${from}`, columns: out }
      }

      case 'sort': {
        if (!step.keys.length) throw new StepError('Choose a column to sort by.')
        const keys = step.keys.map((k) => sql`${ident(need(columns, k.column).name)} ${k.descending ? sql`DESC` : sql`ASC`}`)
        return { body: sql`SELECT ${all}, row_number() OVER (ORDER BY ${join(keys)}, ${ORD_ID}) AS ${ORD_ID} FROM ${from}`, columns }
      }

      case 'keepRows': {
        if (!Number.isSafeInteger(step.count) || step.count < 0) throw new StepError('The number of rows must be a whole number.')
        return { body: sql`SELECT * FROM ${from} ORDER BY ${ORD_ID} ${step.mode === 'top' ? sql`ASC` : sql`DESC`} LIMIT ${int(step.count)}`, columns }
      }

      case 'merge': return this.merge(step, from, columns, this.reference(step.queryId, stack))

      case 'expand': {
        const target = need(columns, step.column)
        if (!target.fields) throw new StepError(`"${target.name}" is not a table column: Expand opens the column a merge adds.`)
        if (!step.columns.length) throw new StepError('Choose at least one column to expand.')
        const picked = step.columns.map((name) => need(target.fields!, name))
        const taken = new Set(columns.filter((c) => c !== target).map((c) => lower(c.name)))
        const prefix = step.prefix?.trim()
        const named = picked.map((f) => {
          let as = prefix ? `${prefix}.${f.name}` : f.name
          if (taken.has(lower(as))) as = `${target.name}.${f.name}`
          taken.add(lower(as))
          return { f, as }
        })
        const out = columns.flatMap((c) => (c === target ? named.map(({ f, as }) => ({ ...f, name: as })) : [c]))
        const x = ident(target.name)
        // An empty (or missing) table still gives its row once, with blanks, like Power Query's expand.
        const rows = sql`(CASE WHEN ${x} IS NULL OR len(${x}) = 0 THEN [NULL] ELSE ${x} END)`
        const select = columns.flatMap((c) => (c === target
          ? named.map(({ f, as }) => sql`"__sa_x"."__sa_e".${ident(f.name)} AS ${ident(as)}`)
          : [sql`"__sa_x".${ident(c.name)}`]))
        return {
          body: sql`SELECT ${join(select)}, row_number() OVER (ORDER BY "__sa_x".${ORD_ID}, "__sa_x"."__sa_i") AS ${ORD_ID} FROM (SELECT *, unnest(${rows}) AS "__sa_e", generate_subscripts(${rows}, 1) AS "__sa_i" FROM ${from}) AS "__sa_x"`,
          columns: out,
        }
      }

      case 'extract':
      case 'affix':
      case 'formatNumber':
      case 'formatDate':
      case 'mapValues':
      case 'mask': {
        const target = need(columns, step.column)
        const value = valueStepSql(step, target)
        const out = columns.map((c) => (c.name === target.name ? col(c.name) : c))
        const select = columns.map((c) => (c.name === target.name ? sql`${value} AS ${ident(c.name)}` : ident(c.name)))
        return { body: sql`SELECT ${join(select)}, ${ORD_ID} FROM ${from}`, columns: out }
      }

      case 'amount': {
        const pick = (name: string | undefined) => (name ? need(columns, name) : null)
        const single = step.mode === 'single' ? pick(step.column) : null
        const moneyIn = step.mode === 'inOut' ? pick(step.moneyIn) : null
        const moneyOut = step.mode === 'inOut' ? pick(step.moneyOut) : null
        if (step.mode === 'single' && !single) throw new StepError('Choose the amount column.')
        if (step.mode === 'inOut' && !moneyIn && !moneyOut) throw new StepError('Choose the money in or money out column.')
        if (!step.name.trim()) throw new StepError('The amount column needs a name.')
        const read = (c: Column | null) => (!c ? null : c.kind === 'number' ? sql`CAST(${ident(c.name)} AS DOUBLE)` : amountTextSql(textOf(c), step.decimal))
        const value = signedAmountSql(read(single), read(moneyIn), read(moneyOut), !!step.flip)
        const used = new Set([single, moneyIn, moneyOut].filter((c): c is Column => !!c).map((c) => c.name))
        const at = columns.findIndex((c) => used.has(c.name))
        const out: Column[] = []
        const select: Sql[] = []
        columns.forEach((c, i) => {
          if (i === at) {
            out.push(typedColumn(step.name, 'DOUBLE'))
            select.push(sql`${value} AS ${ident(step.name)}`)
          }
          if (!used.has(c.name)) {
            out.push(c)
            select.push(ident(c.name))
          }
        })
        assertUnique(out)
        return { body: sql`SELECT ${join(select)}, ${ORD_ID} FROM ${from}`, columns: out }
      }

      case 'categorise': {
        const source = need(columns, step.column)
        const amount = step.amountColumn ? need(columns, step.amountColumn) : null
        if (!step.name.trim()) throw new StepError('The category column needs a name.')
        let rules: CategoryRule[]
        if (step.rulesTable) {
          const found = this.ctx.categoryRules ? this.ctx.categoryRules(step.rulesTable) : `There is no rules table "${step.rulesTable}".`
          if (typeof found === 'string') throw new StepError(found)
          rules = found
        } else rules = step.rules ?? []
        const amountSql = !amount ? null : amount.kind === 'number' ? sql`CAST(${ident(amount.name)} AS DOUBLE)` : amountTextSql(textOf(amount), '.')
        const value = categoriseSql(orderedRules(rules), textOf(source), amountSql, step.otherwise ?? null)
        const existing = findColumn(columns, step.name)
        if (existing) {
          const out = columns.map((c) => (c.name === existing.name ? col(step.name) : c))
          const select = columns.map((c) => (c.name === existing.name ? sql`${value} AS ${ident(step.name)}` : ident(c.name)))
          return { body: sql`SELECT ${join(select)}, ${ORD_ID} FROM ${from}`, columns: out }
        }
        const out = [...columns, col(step.name)]
        assertUnique(out)
        return { body: sql`SELECT ${all}, ${value} AS ${ident(step.name)}, ${ORD_ID} FROM ${from}`, columns: out }
      }

      case 'append': {
        if (!step.queryIds.length) throw new StepError('Choose a query or table to append.')
        const parts = [{ last: prev, columns }, ...step.queryIds.map((id) => this.reference(id, stack))]
        // By name: every name once, in order of first appearance. By position: the first table's names (later ones for extra columns).
        const at = (part: { columns: Column[] }, t: Column, i: number) => (step.byPosition ? part.columns[i] : part.columns.find((x) => lower(x.name) === lower(t.name)))
        const target: Column[] = []
        if (step.byPosition) {
          const width = Math.max(...parts.map((p) => p.columns.length))
          for (let i = 0; i < width; i++) {
            const name = parts.find((p) => p.columns[i])!.columns[i].name
            target.push({ ...parts.find((p) => p.columns[i])!.columns[i], name: target.some((t) => lower(t.name) === lower(name)) ? `Column${i + 1}` : name })
          }
        } else {
          for (const part of parts) for (const c of part.columns) if (!target.some((t) => lower(t.name) === lower(c.name))) target.push(c)
        }
        const out = target.map((t, i) => {
          const present = parts.map((p) => at(p, t, i)).filter((c): c is Column => !!c)
          const type = commonType(present).type
          return { name: t.name, type, kind: kindOfType(type) }
        })
        const selects = parts.map((part, i) => {
          const fields = out.map((t, k) => {
            const c = at(part, t, k)
            if (!c) return sql`CAST(NULL AS ${castTypeOf(t)}) AS ${ident(t.name)}`
            if (c.type === t.type) return sql`${ident(c.name)} AS ${ident(t.name)}`
            return sql`${commonType([t, c]).cast(c)} AS ${ident(t.name)}`
          })
          return sql`SELECT ${join(fields)}, ${ORD_ID}, ${int(i)} AS "__sa_src" FROM ${ident(part.last)}`
        })
        return { body: sql`SELECT ${list(out)}, row_number() OVER (ORDER BY "__sa_src", ${ORD_ID}) AS ${ORD_ID} FROM (${join(selects, sql` UNION ALL `)}) AS a`, columns: out }
      }
    }
  }

  /**
   * Merge: a join of the rows so far ("l") with another query or table ("r") on key pairs,
   * compared null-safely: a null key matches a null key (IS NOT DISTINCT FROM), as Power Query's
   * merges do, so blank keys pair up rather than dropping out. Fuzzy merges keep that rule (an
   * exact match, nulls included, scores 1). The chosen columns are added directly, or every matching row goes into a nested-table
   * column (a list of structs) for an Expand step. Also builds the match report the editor shows.
   */
  private merge(step: Extract<Step, { type: 'merge' }>, from: Sql, columns: Column[], other: Compiled): StepOut {
    if (!step.keys.length) throw new StepError('Choose at least one pair of matching columns.')
    const keys = mergeKeys(step, columns, other.columns)
    const right = ident(other.last)
    const l = (c: Column) => sql`"l".${ident(c.name)}`
    const fuzzy = step.match?.fuzzy
    const textPairs = keys.filter((k) => k.text)
    if (fuzzy && !textPairs.length) throw new StepError('Fuzzy matching compares text: choose at least one pair of text columns.')
    const exact = (k: MergeKey) => sql`${k.l} IS NOT DISTINCT FROM ${k.r}`
    const scores = fuzzy ? textPairs.map((k) => sql`(CASE WHEN ${exact(k)} THEN 1.0 ELSE coalesce(${similaritySql(k.l, k.r, fuzzy.method)}, 0.0) END)`) : []
    const score = scores.length === 1 ? scores[0] : scores.length ? sql`least(${join(scores)})` : sql`1.0`
    const exactCond = and(keys.map(exact))
    const cond = fuzzy
      ? and([...keys.filter((k) => !k.text).map(exact), sql`${score} >= CAST(${fuzzy.threshold} AS DOUBLE)`])
      : exactCond

    const anti = step.join === 'anti' || step.join === 'rightAnti'
    const kind = step.join === 'left' || step.join === 'anti' ? sql`LEFT JOIN`
      : step.join === 'right' || step.join === 'rightAnti' ? sql`RIGHT JOIN`
        : step.join === 'full' ? sql`FULL JOIN` : sql`JOIN`
    const where = step.join === 'anti' ? sql` WHERE "r".${ORD_ID} IS NULL` : step.join === 'rightAnti' ? sql` WHERE "l".${ORD_ID} IS NULL` : sql``
    const qualify = fuzzy?.maxMatches && !anti
      ? sql` QUALIFY "l".${ORD_ID} IS NULL OR "r".${ORD_ID} IS NULL OR row_number() OVER (PARTITION BY "l".${ORD_ID} ORDER BY ${score} DESC, "r".${ORD_ID}) <= ${int(fuzzy.maxMatches)}`
      : sql``
    const joined = sql`${from} AS "l" ${kind} ${right} AS "r" ON ${cond}${where}${qualify}`
    const leftSelect = columns.map((c) => sql`${l(c)} AS ${ident(c.name)}`)
    const order = sql`ORDER BY "l".${ORD_ID} NULLS LAST, "r".${ORD_ID}`

    // What it matched: rows of each side with a match, and for fuzzy merges the pairs that matched only approximately.
    const rawKeys = (side: 'l' | 'r') => join(step.keys.map((k) => {
      const c = side === 'l' ? need(columns, k.left) : need(other.columns, k.right)
      return sql`CAST(${side === 'l' ? sql`"l"` : sql`"r"`}.${ident(c.name)} AS VARCHAR)`
    }))
    const report = {
      stats: sql`SELECT CAST((SELECT count(*) FROM ${from}) AS DOUBLE) AS left_rows,
        CAST((SELECT count(*) FROM ${from} AS "l" WHERE EXISTS (SELECT 1 FROM ${right} AS "r" WHERE ${cond})) AS DOUBLE) AS left_matched,
        CAST((SELECT count(*) FROM ${right}) AS DOUBLE) AS right_rows,
        CAST((SELECT count(*) FROM ${right} AS "r" WHERE EXISTS (SELECT 1 FROM ${from} AS "l" WHERE ${cond})) AS DOUBLE) AS right_matched`,
      fuzzy: fuzzy
        ? sql`SELECT lk, rk, score, CAST(count(*) OVER () AS DOUBLE) AS pairs FROM (SELECT DISTINCT concat_ws(' | ', ${rawKeys('l')}) AS lk, concat_ws(' | ', ${rawKeys('r')}) AS rk, round(${score}, 3) AS score FROM ${from} AS "l" JOIN ${right} AS "r" ON ${cond} WHERE NOT coalesce(${exactCond}, FALSE)) AS p ORDER BY score DESC, lk, rk LIMIT 50`
        : null,
    }

    if (step.join === 'anti' && !step.nested) {
      // Left anti, columns added directly: only the first table's columns (the second's would all be blank).
      return { body: sql`SELECT ${join(leftSelect)}, row_number() OVER (ORDER BY "l".${ORD_ID}) AS ${ORD_ID} FROM ${joined}`, columns, report }
    }

    const name = this.ctx.query(step.queryId)?.name ?? this.ctx.refName?.(step.queryId) ?? (refSource(step.queryId) ? 'Table' : 'Merged')
    if (step.nested) {
      // One row per row of the first table (and per unmatched row of the second for right and full
      // joins), with the matching rows of the second as a list of structs, in their order.
      const fields = other.columns
      const hidden = fields.map((_, i) => ident(`__sa_m${i}`))
      const inner = sql`SELECT ${join([...leftSelect, ...fields.map((f, i) => sql`"r".${ident(f.name)} AS ${hidden[i]}`)])}, "l".${ORD_ID} AS "__sa_l", "r".${ORD_ID} AS "__sa_r" FROM ${joined}`
      const struct = sql`struct_pack(${join(fields.map((f, i) => sql`${ident(f.name)} := ${hidden[i]}`))})`
      const nested: Column = { name: step.nested, type: 'TABLE', kind: 'other', fields: fields.map((f) => ({ ...f })) }
      const out = [...columns, nested]
      assertUnique(out)
      return {
        body: sql`SELECT ${join(columns.map((c) => sql`any_value(${ident(c.name)}) AS ${ident(c.name)}`))}, coalesce(list(${struct} ORDER BY "__sa_r") FILTER (WHERE "__sa_r" IS NOT NULL), []) AS ${ident(step.nested)}, row_number() OVER (ORDER BY "__sa_l" NULLS LAST, min("__sa_r")) AS ${ORD_ID} FROM (${inner}) AS j GROUP BY "__sa_l", CASE WHEN "__sa_l" IS NULL THEN "__sa_r" END`,
        columns: out,
        report,
      }
    }

    const taken = new Set(columns.map((c) => lower(c.name)))
    const prefix = step.prefix?.trim() || name
    const expanded = step.expand.map((field) => {
      const c = need(other.columns, field)
      let as = c.name
      if (taken.has(lower(as))) as = `${prefix}.${c.name}`
      taken.add(lower(as))
      return { c, as }
    })
    const out = [...columns, ...expanded.map(({ c, as }) => ({ ...c, name: as }))]
    const select = [...leftSelect, ...expanded.map(({ c, as }) => sql`"r".${ident(c.name)} AS ${ident(as)}`)]
    return { body: sql`SELECT ${join(select)}, row_number() OVER (${order}) AS ${ORD_ID} FROM ${joined}`, columns: out, report }
  }

  private replaced(step: Extract<Step, { type: 'replace' }>, c: Column): Sql {
    const x = ident(c.name)
    const isText = c.kind === 'text'
    if (step.match === 'contains') {
      if (!isText) throw new StepError(`Replacing part of a value works on text columns; "${c.name}" is not text.`)
      const find = step.find === null ? '' : String(step.find)
      if (!find) throw new StepError('Enter the text to find.')
      const replacement = step.replace === null ? '' : String(step.replace)
      if (step.caseSensitive) return sql`replace(${x}, CAST(${find} AS VARCHAR), CAST(${replacement} AS VARCHAR))`
      return sql`regexp_replace(${x}, CAST(${regexLiteral(find)} AS VARCHAR), CAST(${replacement.replace(/\\/g, '\\\\')} AS VARCHAR), 'gi')`
    }
    const replacement = step.replace === null || step.replace === '' ? sql`NULL` : valueFor(c, step.replace)
    const cast = sql`CAST(${replacement} AS ${castTypeOf(c)})`
    let match: Sql
    if (step.find === null || step.find === '') match = isText ? sql`(${x} IS NULL OR ${x} = '')` : sql`${x} IS NULL`
    else if (isText && !step.caseSensitive) match = sql`lower(${x}) = lower(CAST(${step.find as SqlValue} AS VARCHAR))`
    else match = sql`${x} = ${valueFor(c, step.find)}`
    // A column of an unusual type keeps its own type; the replacement must fit it.
    return c.kind === 'other' ? sql`(CASE WHEN ${match} THEN TRY_CAST(${replacement} AS VARCHAR) ELSE CAST(${x} AS VARCHAR) END)` : sql`(CASE WHEN ${match} THEN ${cast} ELSE ${x} END)`
  }

  private split(step: Extract<Step, { type: 'split' }>, from: Sql, columns: Column[]): StepOut {
    const source = need(columns, step.column)
    const s = textOf(source)
    const at = columns.findIndex((c) => c.name === source.name)
    let parts: Sql[]
    let rowsList: Sql | null = null
    if (step.mode === 'delimiter') {
      const delimiter = step.delimiter ?? ''
      if (!delimiter) throw new StepError('Enter a delimiter.')
      const d = sql`CAST(${delimiter} AS VARCHAR)`
      const mode = step.at ?? 'each'
      if (mode === 'each') {
        const n = step.parts ?? 2
        if (step.intoRows) rowsList = sql`string_split(${s}, ${d})`
        parts = Array.from({ length: n }, (_, i) => sql`nullif(string_split(${s}, ${d})[${int(i + 1)}], '')`)
      } else {
        const pos = mode === 'left'
          ? sql`nullif(strpos(${s}, ${d}), 0)`
          : sql`(CASE WHEN strpos(${s}, ${d}) > 0 THEN length(${s}) - strpos(reverse(${s}), reverse(${d})) - length(${d}) + 2 END)`
        const first = sql`(CASE WHEN ${pos} IS NULL THEN ${s} ELSE left(${s}, CAST(${pos} AS BIGINT) - 1) END)`
        const second = sql`(CASE WHEN ${pos} IS NOT NULL THEN substr(${s}, CAST(${pos} AS BIGINT) + length(${d})) END)`
        parts = [first, second]
        if (step.intoRows) rowsList = sql`(CASE WHEN ${pos} IS NULL THEN [${s}] ELSE [${first}, ${second}] END)`
      }
    } else {
      const size = step.chars ?? 1
      if (!Number.isSafeInteger(size) || size < 1) throw new StepError('The number of characters must be a whole number of at least 1.')
      const n = step.parts ?? 2
      if (step.intoRows) rowsList = sql`regexp_extract_all(${s}, CAST(${`(?s).{1,${size}}`} AS VARCHAR))`
      parts = Array.from({ length: n }, (_, i) => sql`nullif(substr(${s}, ${int(1 + i * size)}, ${int(size)}), '')`)
    }

    if (rowsList) {
      const list0 = sql`coalesce(nullif(${rowsList}, []), [CAST(NULL AS VARCHAR)])`
      const out = columns.map((c) => (c.name === source.name ? col(c.name) : c))
      const others = columns.filter((c) => c.name !== source.name)
      const inner = sql`SELECT ${others.length ? sql`${list(others)}, ` : sql``}unnest(${list0}) AS ${ident(source.name)}, unnest(range(1, len(${list0}) + 1)) AS "__sa_k", ${ORD_ID} FROM ${from}`
      return { body: sql`SELECT ${list(out)}, row_number() OVER (ORDER BY ${ORD_ID}, "__sa_k") AS ${ORD_ID} FROM (${inner}) AS s`, columns: out }
    }
    if (parts.length < 1) throw new StepError('Split into at least one column.')
    const newNames = parts.map((_, i) => `${source.name}.${i + 1}`)
    const out: Column[] = []
    const select: Sql[] = []
    columns.forEach((c, i) => {
      if (i === at) {
        newNames.forEach((name, k) => {
          out.push(col(name))
          select.push(sql`${parts[k]} AS ${ident(name)}`)
        })
        return
      }
      out.push(c)
      select.push(ident(c.name))
    })
    return { body: sql`SELECT ${join(select)}, ${ORD_ID} FROM ${from}`, columns: out }
  }
}

// ------------------------------------------------------------------ text steps (one column in place, result text)

/** A number read from text: spaces, currency signs and thousands commas dropped; "12%" is 0.12. Anything else is null. */
const NUMBER_TEXT = '[+-]?([0-9]+[.]?[0-9]*|[.][0-9]+)([eE][+-]?[0-9]+)?'
/** Largest magnitude formatted (beyond it, fixed notation is not meaningful). */
export const FORMAT_NUMBER_MAX = 1e15

type ValueStep = Extract<Step, { type: 'extract' | 'affix' | 'formatNumber' | 'formatDate' | 'mapValues' | 'mask' }>

function valueStepSql(step: ValueStep, column: Column): Sql {
  const t = asText({ sql: ident(column.name), type: exprTypeOfKind(column.kind) })
  const nonEmpty = (s: Sql) => sql`nullif(${s}, '')`
  switch (step.type) {
    case 'extract': {
      const count = () => {
        if (!Number.isSafeInteger(step.count) || (step.count ?? 0) < 1) throw new StepError('Enter the number of characters (1 or more).')
        return int(step.count!)
      }
      const delimiter = (value = step.delimiter) => {
        if (!value) throw new StepError('Enter a delimiter.')
        return regexLiteral(value)
      }
      switch (step.mode) {
        case 'first': return nonEmpty(sql`left(${t}, ${count()})`)
        case 'last': return nonEmpty(sql`right(${t}, ${count()})`)
        case 'range': {
          const start = step.start ?? 1
          if (!Number.isSafeInteger(start) || start < 1) throw new StepError('The first character is 1 or more.')
          return nonEmpty(sql`substr(${t}, ${int(start)}, ${count()})`)
        }
        case 'before': return nonEmpty(sql`regexp_extract(${t}, ${`(?s)^(.*${step.fromEnd ? '' : '?'})${delimiter()}`}, 1)`)
        case 'after': return nonEmpty(sql`regexp_extract(${t}, ${`(?s)^.*${step.fromEnd ? '' : '?'}${delimiter()}(.*)$`}, 1)`)
        case 'between': {
          if (!step.endDelimiter) throw new StepError('Enter the closing delimiter.')
          return nonEmpty(sql`regexp_extract(${t}, ${`(?s)^.*?${delimiter()}(.*?)${delimiter(step.endDelimiter)}`}, 1)`)
        }
        case 'token': {
          delimiter()
          const index = step.index ?? 1
          if (!Number.isSafeInteger(index) || index === 0) throw new StepError('Choose which part: 1 is the first, -1 the last.')
          const at = index > 0 ? int(index) : sql`-${int(-index)}`
          return nonEmpty(sql`string_split(${t}, CAST(${step.delimiter!} AS VARCHAR))[${at}]`)
        }
        case 'digits': return nonEmpty(sql`regexp_replace(${t}, '[^0-9]', '', 'g')`)
        case 'initials': return nonEmpty(sql`array_to_string(list_transform(list_filter(regexp_split_to_array(${t}, ${'[\\t\\n\\f\\r -]+'}), lambda w: w <> ''), lambda w: left(w, 1)), CAST(${step.delimiter ?? ''} AS VARCHAR))`)
      }
      break
    }
    case 'affix': {
      let value = t
      if (step.padLength) {
        if (!Number.isSafeInteger(step.padLength) || step.padLength < 0) throw new StepError('The padded length must be a whole number.')
        const ch = step.padChar || '0'
        value = sql`(CASE WHEN length(${t}) < ${int(step.padLength)} THEN lpad(${t}, ${int(step.padLength)}, CAST(${ch} AS VARCHAR)) ELSE ${t} END)`
      }
      return sql`(CASE WHEN ${t} IS NOT NULL THEN concat(CAST(${step.prefix ?? ''} AS VARCHAR), ${value}, CAST(${step.suffix ?? ''} AS VARCHAR)) END)`
    }
    case 'formatNumber': {
      if (!Number.isSafeInteger(step.decimals) || step.decimals < 0 || step.decimals > 10) throw new StepError('Decimals must be a whole number from 0 to 10.')
      let n: Sql
      if (column.kind === 'number') n = sql`CAST(${ident(column.name)} AS DOUBLE)`
      else {
        const bare = sql`regexp_replace(${t}, ${'[\\t\\n\\f\\r \\x{00A0}\\x{202F}$€£¥,]'}, '', 'g')`
        n = sql`(CASE WHEN regexp_full_match(${bare}, ${NUMBER_TEXT}) THEN CAST(${bare} AS DOUBLE) WHEN regexp_full_match(${bare}, ${`${NUMBER_TEXT}%`}) THEN CAST(rtrim(${bare}, '%') AS DOUBLE) / 100 END)`
      }
      const format = `{:${step.thousands ? ',' : ''}.${step.decimals}f}`
      return sql`(CASE WHEN abs(${n}) < ${FORMAT_NUMBER_MAX} THEN regexp_replace(format(CAST(${format} AS VARCHAR), ${n}), '^-(0([.]0*)?)$', '\\1') END)`
    }
    case 'formatDate': {
      const outProblem = patternProblem(step.to, false)
      if (outProblem) throw new StepError(outProblem)
      let date: Sql
      if (column.kind === 'date') date = ident(column.name)
      else if (column.kind === 'datetime') date = sql`CAST(${ident(column.name)} AS DATE)`
      else {
        if (!step.from) throw new StepError('Enter the pattern of the dates to read, e.g. dd/mm/yyyy.')
        const inProblem = patternProblem(step.from, true)
        if (inProblem) throw new StepError(inProblem)
        date = sql`CAST(try_strptime(trim(${t}), CAST(${duckFormat(step.from, true)} AS VARCHAR)) AS DATE)`
      }
      return sql`strftime(${date}, CAST(${duckFormat(step.to, false)} AS VARCHAR))`
    }
    case 'mapValues': {
      const seen = new Set<string>()
      const pairs = step.pairs.filter((p) => {
        const key = p.from.trim().toLowerCase()
        if (seen.has(key)) return false
        seen.add(key)
        return true
      })
      if (!pairs.length) throw new StepError('Add at least one value to replace.')
      const key = sql`lower(trim(${t}))`
      const whens = pairs.map((p) => sql`WHEN ${key} = CAST(${p.from.trim().toLowerCase()} AS VARCHAR) THEN CAST(${p.to} AS VARCHAR)`)
      return sql`(CASE ${join(whens, sql` `)} ELSE ${step.otherwise === 'blank' ? sql`CAST(NULL AS VARCHAR)` : t} END)`
    }
    case 'mask': {
      const slots = [...step.pattern].filter((ch) => ch === '#').length
      if (!slots) throw new StepError('The pattern needs at least one # for a digit.')
      const digits = sql`right(regexp_replace(${t}, '[^0-9]', '', 'g'), ${int(slots)})`
      const pieces: Sql[] = []
      let slot = 0
      let literal = ''
      for (const ch of step.pattern) {
        if (ch !== '#') {
          literal += ch
          continue
        }
        if (literal) pieces.push(sql`CAST(${literal} AS VARCHAR)`)
        literal = ''
        pieces.push(sql`substr(${digits}, ${int(++slot)}, 1)`)
      }
      if (literal) pieces.push(sql`CAST(${literal} AS VARCHAR)`)
      return sql`(CASE WHEN length(regexp_replace(${t}, '[^0-9]', '', 'g')) >= ${int(slots)} THEN concat(${join(pieces)}) END)`
    }
  }
  throw new StepError('Unknown step.')
}

function castTypeOf(column: Column): Sql {
  return castType(column)
}

/** Records what the compiler learns about the query being edited. */
class Recorder {
  sourceError: string | null = null
  sourceColumns: Column[] | null = null
  sourceCtes = 0
  readonly steps: Array<StepResult & { ctes: number; errorCounts?: Sql; report?: StepOut['report'] }> = []

  source(columns: Column[], ctes: number): void {
    this.sourceColumns = columns
    this.sourceCtes = ctes
  }

  sourceFailed(message: string): void {
    this.sourceError = message
  }

  step(step: Step, columns: Column[] | null, error: string | null, blocked: boolean, ctes: number, errorCounts?: Sql, report?: StepOut['report']): void {
    this.steps.push({ id: step.id, name: stepName(step), columns, error, blocked, ctes, ...(errorCounts ? { errorCounts } : {}), ...(report ? { report } : {}) })
  }
}

/** A result column as rows are read: a nested-table column shows as "Table (n rows)", as Power Query shows "Table". */
function shown(c: Column): Sql {
  const x = ident(c.name)
  if (!c.fields) return x
  return sql`(CASE WHEN ${x} IS NULL THEN NULL WHEN len(${x}) = 1 THEN 'Table (1 row)' ELSE 'Table (' || len(${x}) || ' rows)' END) AS ${x}`
}

/** Compiles a query (and the queries it uses) into statements. Never throws for a bad step: errors are reported per step. */
export function compileQuery(query: Query, ctx: CompileContext): CompiledQuery {
  const builder = new Builder(ctx)
  const record = new Recorder()
  const result = builder.compile(query, [query.id], record)
  const ctes = builder.ctes
  const firstError = record.sourceError ? -1 : (() => {
    const i = record.steps.findIndex((s) => s.error || s.blocked)
    return i === -1 ? query.steps.length : i
  })()

  /** The CTE list and the name holding the rows after step `at`. */
  const point = (at: number): { with: Sql; name: string; columns: Column[] } | null => {
    if (at < -1 || at >= query.steps.length || at >= firstError) return null
    const count = at === -1 ? record.sourceCtes : record.steps[at].ctes
    const columns = at === -1 ? record.sourceColumns : record.steps[at].columns
    if (!count || !columns) return null
    const used = ctes.slice(0, count)
    return { with: join(used.map((c) => sql`${ident(c.name)} AS (${c.body})`)), name: used[used.length - 1].name, columns }
  }

  return {
    query,
    sourceError: record.sourceError,
    sourceColumns: record.sourceColumns,
    steps: record.steps.map(({ ctes: _c, errorCounts: _e, report: _r, ...rest }) => rest),
    columns: result.error ? null : result.columns,
    error: record.sourceError ? `Source: ${record.sourceError}` : result.error,
    firstError,
    select(at, options = {}) {
      const p = point(at)
      if (!p) return null
      const limit = options.limit !== undefined ? sql` LIMIT ${int(options.limit)}` : sql``
      return sql`WITH ${p.with} SELECT ${join(p.columns.map(shown))} FROM ${ident(p.name)} ORDER BY ${ORD_ID}${limit}`
    },
    count(at) {
      const p = point(at)
      return p ? sql`WITH ${p.with} SELECT CAST(count(*) AS DOUBLE) AS n FROM ${ident(p.name)}` : null
    },
    errorCounts(at) {
      const counts = record.steps[at]?.errorCounts
      if (!counts) return null
      const p = point(at - 1)
      return p ? sql`WITH ${p.with} SELECT ${counts} FROM ${ident(p.name)}` : null
    },
    distinct(at, column, limit = 1000) {
      const p = point(at)
      if (!p) return null
      const c = findColumn(p.columns, column)
      if (!c) return null
      return sql`WITH ${p.with} SELECT DISTINCT CAST(${ident(c.name)} AS VARCHAR) AS v FROM ${ident(p.name)} WHERE ${ident(c.name)} IS NOT NULL ORDER BY v LIMIT ${int(limit)}`
    },
    mergeReport(at) {
      const report = record.steps[at]?.report
      const p = point(at)
      if (!report || !p) return null
      return { stats: sql`WITH ${p.with} ${report.stats}`, fuzzy: report.fuzzy ? sql`WITH ${p.with} ${report.fuzzy}` : null }
    },
  }
}
