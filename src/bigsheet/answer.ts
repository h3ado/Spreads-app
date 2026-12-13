/**
 * Answers the `__BIGSHEET` calls that formulas over data sheets become
 * (rewrite.ts): SUM/COUNT/…/SUMIFS/COUNTIFS/XLOOKUP/VLOOKUP/MATCH and plain
 * references, run as SQL over the table behind the sheet.
 *
 * Results follow Excel on the same cells: row 1 holds the field names as text, so
 * COUNTA counts it and a criterion or lookup that matches a field name finds it;
 * numbers and dates (as serial numbers) are numbers; text is ignored by SUM.
 *
 * Summary formulas tend to come in families (`=SUMIFS(D:D, B:B, $A2, C:C, B$1)`
 * down and across a report). The second time a formula of the same shape with
 * equality criteria is asked, the whole family is computed with one GROUP BY and
 * later members are answered from it. Pure apart from the injected `run`.
 */
import { ident, int, join, type Sql, sql } from '../data/db/sql'
import type { Column } from '../data/model'
import type { QueryResult } from '../data/db/rows'
import {
  cellKind, cellValue, type Criterion, criterionSql, lookupCriterion, lookupMatchesText, lookupSql, matchesText, parseCriterion, type Scalar,
} from './criteria'
import { columnIndexOf, RANGE_MAX_CELLS } from './model'
import { allColumns, RID, rowsRelation, type SheetSource } from './queries'

export type ErrorCode = 'value' | 'na' | 'num' | 'ref' | 'div0'

export interface BigsheetRequest {
  unitId: string
  /** The data sheet's name as written in the formula. */
  sheet: string
  op: string
  /** Canonical A1 ranges without the sheet, `;`-separated (`D:D;B:B`). */
  ranges: string
  /** Value arguments as the engine evaluated them; `undefined` for an omitted one. */
  args: Array<Scalar | undefined>
}

export type BigsheetResponse =
  | { ok: true; value: Scalar }
  | { ok: true; rows: Scalar[][] }
  | { ok: false; error: ErrorCode; message: string }

export interface FormulaTable {
  source: SheetSource
  rowCount: number
  /** Changes when the rows change; memoised answers are keyed by it. */
  key: string
}

export type Runner = (statement: Sql) => Promise<QueryResult>

/** A range on the sheet: zero-based sheet rows (row 0 = field names), `endRow` -1 for "to the last row". */
export interface SheetRange {
  startColumn: number
  endColumn: number
  startRow: number
  endRow: number
}

export function parseSheetRange(text: string): SheetRange | null {
  const whole = /^([A-Za-z]{1,3}):([A-Za-z]{1,3})$/.exec(text)
  if (whole) {
    const a = columnIndexOf(whole[1])
    const b = columnIndexOf(whole[2])
    return { startColumn: Math.min(a, b), endColumn: Math.max(a, b), startRow: 0, endRow: -1 }
  }
  const cells = /^([A-Za-z]{1,3})(\d+)(?::([A-Za-z]{1,3})(\d+))?$/.exec(text)
  if (!cells) return null
  const a = columnIndexOf(cells[1])
  const b = cells[3] ? columnIndexOf(cells[3]) : a
  const r0 = Number(cells[2]) - 1
  const r1 = cells[4] ? Number(cells[4]) - 1 : r0
  if (r0 < 0 || r1 < 0) return null
  return { startColumn: Math.min(a, b), endColumn: Math.max(a, b), startRow: Math.min(r0, r1), endRow: Math.max(r0, r1) }
}

interface Window {
  header: boolean
  /** Inclusive row ids; `to < from` when no data row is covered. */
  from: number
  to: number
  /** Sheet rows covered (for shapes and RANGE). */
  rows: number
}

function windowOf(range: SheetRange, rowCount: number): Window {
  const header = range.startRow === 0
  const from = Math.max(range.startRow - 1, 0)
  const lastSheetRow = range.endRow < 0 ? rowCount : range.endRow
  const to = Math.min(lastSheetRow - 1, rowCount - 1)
  return { header, from, to, rows: lastSheetRow - range.startRow + 1 }
}

function windowSql(window: Window, rowCount: number): Sql {
  if (window.to < window.from) return sql`FALSE`
  if (window.from === 0 && window.to >= rowCount - 1) return sql`TRUE`
  return sql`${ident(RID)} BETWEEN ${int(window.from)} AND ${int(window.to)}`
}

const fail = (error: ErrorCode, message: string): BigsheetResponse => ({ ok: false, error, message })
const value = (v: Scalar): BigsheetResponse => ({ ok: true, value: v })
const num = (row: QueryResult['rows'][number] | undefined, i: number): number => (typeof row?.[i] === 'number' ? (row[i] as number) : 0)

const AGGREGATES = new Set(['SUM', 'COUNT', 'COUNTA', 'AVERAGE', 'MIN', 'MAX'])
const IFS = new Set(['SUMIF', 'COUNTIF', 'AVERAGEIF', 'SUMIFS', 'COUNTIFS', 'AVERAGEIFS', 'MAXIFS', 'MINIFS'])
/** Families with more distinct keys than this are answered one query at a time. */
const MEMO_MAX_GROUPS = 200_000
const MEMO_MAX_SHAPES = 64

interface Memo {
  groups: Map<string, number[]> | null
}

export class FormulaAnswerer {
  private readonly seen = new Map<string, number>()
  private readonly memos = new Map<string, Promise<Memo>>()
  /** Queries run, for tests and the benchmark. */
  queries = 0

  constructor(private readonly runner: Runner) {}

  private run(statement: Sql): Promise<QueryResult> {
    this.queries++
    return this.runner(statement)
  }

  /** Forgets memoised families (the next answers query again). */
  clear(): void {
    this.seen.clear()
    this.memos.clear()
  }

  async answer(request: BigsheetRequest, table: FormulaTable): Promise<BigsheetResponse> {
    const ranges = request.ranges.split(';').map(parseSheetRange)
    if (!ranges.length || ranges.some((range) => !range)) return fail('ref', `"${request.ranges}" is not a range.`)
    const list = ranges as SheetRange[]
    const op = request.op.toUpperCase()
    if (AGGREGATES.has(op)) return this.aggregate(op, list, table)
    if (IFS.has(op)) return this.ifs(op, list, request.args, table)
    if (op === 'XLOOKUP') return this.xlookup(list, request.args, table)
    if (op === 'VLOOKUP') return this.vlookup(list, request.args, table)
    if (op === 'MATCH') return this.match(list, request.args, table)
    if (op === 'RANGE') return this.range(list[0], table)
    return fail('value', `${request.op} is not supported on a data sheet.`)
  }

  // ------------------------------------------------------------- SUM and co.

  private async aggregate(op: string, ranges: SheetRange[], table: FormulaTable): Promise<BigsheetResponse> {
    const columns = allColumns(table.source)
    let sum = 0
    let numbers = 0
    let filled = 0
    let min: number | null = null
    let max: number | null = null
    for (const range of ranges) {
      const window = windowOf(range, table.rowCount)
      const parts: Sql[] = []
      for (let c = range.startColumn; c <= range.endColumn; c++) {
        const column = columns[c]
        if (!column) continue
        if (window.header) filled++
        const v = cellValue(column)
        const numeric = cellKind(column) === 'number'
        const present = cellKind(column) === 'text' ? sql`NULLIF(${v}, '')` : v
        parts.push(sql`CAST(count(${present}) AS DOUBLE)`)
        parts.push(numeric ? sql`CAST(count(${v}) AS DOUBLE)` : sql`CAST(0 AS DOUBLE)`)
        parts.push(numeric ? sql`CAST(sum(${v}) AS DOUBLE)` : sql`CAST(NULL AS DOUBLE)`)
        parts.push(numeric ? sql`CAST(min(${v}) AS DOUBLE)` : sql`CAST(NULL AS DOUBLE)`)
        parts.push(numeric ? sql`CAST(max(${v}) AS DOUBLE)` : sql`CAST(NULL AS DOUBLE)`)
      }
      if (!parts.length || window.to < window.from) continue
      const result = await this.run(sql`SELECT ${join(parts)} FROM ${rowsRelation(table.source)} AS s WHERE ${windowSql(window, table.rowCount)}`)
      const row = result.rows[0] ?? []
      for (let i = 0; i + 4 < row.length; i += 5) {
        filled += num(row, i)
        numbers += num(row, i + 1)
        sum += num(row, i + 2)
        if (typeof row[i + 3] === 'number') min = min === null ? (row[i + 3] as number) : Math.min(min, row[i + 3] as number)
        if (typeof row[i + 4] === 'number') max = max === null ? (row[i + 4] as number) : Math.max(max, row[i + 4] as number)
      }
    }
    switch (op) {
      case 'SUM': return value(sum)
      case 'COUNT': return value(numbers)
      case 'COUNTA': return value(filled)
      case 'AVERAGE': return numbers ? value(sum / numbers) : fail('div0', 'There are no numbers to average.')
      case 'MIN': return value(min ?? 0)
      default: return value(max ?? 0)
    }
  }

  // ---------------------------------------------------------- SUMIFS and co.

  private async ifs(op: string, ranges: SheetRange[], args: Array<Scalar | undefined>, table: FormulaTable): Promise<BigsheetResponse> {
    // Everything as (target, [criterion range, criterion]…).
    let target: SheetRange | null
    let pairs: Array<[SheetRange, Scalar | undefined]>
    if (op === 'SUMIF' || op === 'AVERAGEIF') {
      target = ranges[1] ?? ranges[0]
      pairs = [[ranges[0], args[0]]]
    } else if (op === 'COUNTIF') {
      target = null
      pairs = [[ranges[0], args[0]]]
    } else if (op === 'COUNTIFS') {
      target = null
      pairs = ranges.map((range, i) => [range, args[i]])
    } else {
      target = ranges[0]
      pairs = ranges.slice(1).map((range, i) => [range, args[i]])
    }
    if (pairs.length === 0 || pairs.some(([, arg]) => arg === undefined)) return fail('value', `${op} needs a criterion for each range.`)
    const shapeOf = (range: SheetRange) => `${range.startRow}:${range.endRow}:${range.endColumn - range.startColumn}`
    const shape = shapeOf(pairs[0][0])
    if ([...pairs.map(([range]) => range), ...(target ? [target] : [])].some((range) => shapeOf(range) !== shape || range.endColumn !== range.startColumn)) {
      return fail('value', `The ranges of ${op} on a data sheet must be single columns over the same rows.`)
    }
    const columns = allColumns(table.source)
    const window = windowOf(pairs[0][0], table.rowCount)
    const criteria = pairs.map(([range, arg]) => ({ column: columns[range.startColumn], index: range.startColumn, criterion: parseCriterion(arg as Scalar) }))
    const targetColumn = target ? columns[target.startColumn] : undefined
    const numericTarget = !!targetColumn && cellKind(targetColumn) === 'number'

    // [matching rows, sum, numeric count, min, max]
    let stats = await this.familyStats(op, criteria, targetColumn, window, table)
    if (!stats) {
      const t = numericTarget ? cellValue(targetColumn) : sql`CAST(NULL AS DOUBLE)`
      const where = join([windowSql(window, table.rowCount), ...criteria.map(({ column, criterion }) => criterionSql(criterion, column))], sql` AND `)
      const result = window.to < window.from ? null : await this.run(sql`SELECT CAST(count(*) AS DOUBLE), CAST(sum(${t}) AS DOUBLE), CAST(count(${t}) AS DOUBLE), CAST(min(${t}) AS DOUBLE), CAST(max(${t}) AS DOUBLE) FROM ${rowsRelation(table.source)} AS s WHERE ${where}`)
      const row = result?.rows[0]
      stats = [num(row, 0), num(row, 1), num(row, 2), typeof row?.[3] === 'number' ? row[3] as number : NaN, typeof row?.[4] === 'number' ? row[4] as number : NaN]
    }
    let [count] = stats
    const [, sum, numbers, min, max] = stats
    // The field names in row 1 are text: they can meet a criterion (COUNTIFS counts them) but never add a number.
    if (window.header && criteria.every(({ column, criterion }) => column && matchesText(criterion, column.name))) count += 1
    switch (op) {
      case 'COUNTIF': case 'COUNTIFS': return value(count)
      case 'SUMIF': case 'SUMIFS': return value(sum)
      case 'AVERAGEIF': case 'AVERAGEIFS': return numbers ? value(sum / numbers) : fail('div0', 'No numbers meet the criteria.')
      case 'MAXIFS': return value(Number.isNaN(max) ? 0 : max)
      default: return value(Number.isNaN(min) ? 0 : min)
    }
  }

  /**
   * The family answer for equality criteria, once a second formula of the same shape
   * asked; null when the criteria cannot be grouped or this is the first of its shape.
   */
  private async familyStats(op: string, criteria: Array<{ column: Column | undefined; index: number; criterion: Criterion }>, target: Column | undefined, window: Window, table: FormulaTable): Promise<number[] | null> {
    const keys: Array<string | number | boolean> = []
    for (const { column, criterion } of criteria) {
      if (!column) return null
      const kind = cellKind(column)
      if (criterion.kind === 'number' && criterion.op === '=' && kind === 'number') keys.push(criterion.n)
      else if (criterion.kind === 'text' && criterion.op === '=' && !criterion.wildcard && kind === 'text') keys.push(criterion.s.toLowerCase())
      else if (criterion.kind === 'bool' && criterion.op === '=' && kind === 'boolean') keys.push(criterion.b)
      else return null
    }
    const shape = `${table.key}|${op === 'COUNTIF' || op === 'COUNTIFS' ? 'count' : target?.name ?? ''}|${criteria.map(({ column }) => column!.name).join('\u0001')}|${window.from}:${window.to}`
    let memo = this.memos.get(shape)
    if (!memo) {
      const seen = (this.seen.get(shape) ?? 0) + 1
      this.seen.set(shape, seen)
      if (seen < 2) return null
      if (this.memos.size >= MEMO_MAX_SHAPES) this.memos.clear()
      memo = this.buildFamily(criteria.map(({ column }) => column!), target, window, table)
      this.memos.set(shape, memo)
    }
    const { groups } = await memo
    if (!groups) return null
    return groups.get(JSON.stringify(keys)) ?? [0, 0, 0, NaN, NaN]
  }

  private async buildFamily(columns: Column[], target: Column | undefined, window: Window, table: FormulaTable): Promise<Memo> {
    const keyOf = (column: Column) => (cellKind(column) === 'text' ? sql`lower(${cellValue(column)})` : cellValue(column))
    const t = target && cellKind(target) === 'number' ? cellValue(target) : sql`CAST(NULL AS DOUBLE)`
    const keys = columns.map(keyOf)
    const result = await this.run(sql`SELECT ${join(keys)}, CAST(count(*) AS DOUBLE), CAST(sum(${t}) AS DOUBLE), CAST(count(${t}) AS DOUBLE), CAST(min(${t}) AS DOUBLE), CAST(max(${t}) AS DOUBLE) FROM ${rowsRelation(table.source)} AS s WHERE ${windowSql(window, table.rowCount)} GROUP BY ALL LIMIT ${int(MEMO_MAX_GROUPS + 1)}`)
    if (result.rows.length > MEMO_MAX_GROUPS) return { groups: null }
    const groups = new Map<string, number[]>()
    const n = columns.length
    for (const row of result.rows) {
      if (row.slice(0, n).some((key) => key === null)) continue
      const stats = row.slice(n).map((cell, i) => (typeof cell === 'number' ? cell : i >= 3 ? NaN : 0))
      groups.set(JSON.stringify(row.slice(0, n)), stats)
    }
    return { groups }
  }

  // ---------------------------------------------------------------- lookups

  /** First (or last) matching row's values in `returns`, or undefined when nothing matches. */
  private async find(criterion: Criterion, lookup: SheetRange, returns: SheetRange, last: boolean, table: FormulaTable): Promise<Scalar[] | undefined> {
    const columns = allColumns(table.source)
    const window = windowOf(lookup, table.rowCount)
    const lookupColumn = columns[lookup.startColumn]
    const headerHit = window.header && !!lookupColumn && lookupMatchesText(criterion, lookupColumn.name)
    const headers = () => {
      const out: Scalar[] = []
      for (let c = returns.startColumn; c <= returns.endColumn; c++) out.push(columns[c]?.name ?? null)
      return out
    }
    if (headerHit && !last) return headers()
    if (lookupColumn && window.to >= window.from) {
      const picks: Sql[] = []
      for (let c = returns.startColumn; c <= returns.endColumn; c++) picks.push(columns[c] ? cellValue(columns[c]) : sql`NULL`)
      const result = await this.run(sql`SELECT ${join(picks)} FROM ${rowsRelation(table.source)} AS s WHERE ${windowSql(window, table.rowCount)} AND ${lookupSql(criterion, lookupColumn)} ORDER BY ${ident(RID)} ${last ? sql`DESC` : sql`ASC`} LIMIT 1`)
      if (result.rows.length) return result.rows[0] as Scalar[]
    }
    return headerHit ? headers() : undefined
  }

  private reply(values: Scalar[]): BigsheetResponse {
    return values.length === 1 ? value(values[0]) : { ok: true, rows: [values] }
  }

  private async xlookup(ranges: SheetRange[], args: Array<Scalar | undefined>, table: FormulaTable): Promise<BigsheetResponse> {
    const [key, notFound, matchMode, searchMode] = args
    const [lookup, returns] = ranges
    if (!lookup || !returns) return fail('value', 'XLOOKUP needs a lookup range and a return range.')
    if (lookup.startColumn !== lookup.endColumn) return fail('value', 'The lookup range of XLOOKUP on a data sheet must be one column.')
    if (lookup.startRow !== returns.startRow || lookup.endRow !== returns.endRow) return fail('value', 'The lookup and return ranges must cover the same rows.')
    const mode = matchMode === undefined || matchMode === null ? 0 : Number(matchMode)
    if (mode !== 0 && mode !== 2) return fail('na', 'XLOOKUP on a data sheet supports exact (0) and wildcard (2) matches.')
    const search = searchMode === undefined || searchMode === null ? 1 : Number(searchMode)
    const criterion = lookupCriterion(key ?? null, mode === 2)
    const found = criterion ? await this.find(criterion, lookup, returns, search < 0, table) : undefined
    if (found) return this.reply(found)
    if (notFound !== undefined) return value(notFound)
    return fail('na', 'No match.')
  }

  private async vlookup(ranges: SheetRange[], args: Array<Scalar | undefined>, table: FormulaTable): Promise<BigsheetResponse> {
    const [key, index, approximate] = args
    const range = ranges[0]
    if (approximate === undefined || approximate === null || approximate === true || (typeof approximate === 'number' && approximate !== 0)) {
      return fail('na', 'VLOOKUP on a data sheet needs FALSE as its last argument (exact match).')
    }
    const n = Math.trunc(Number(index))
    if (!Number.isFinite(n) || n < 1) return fail('value', 'The column number must be 1 or more.')
    if (n > range.endColumn - range.startColumn + 1) return fail('ref', 'The column number is beyond the range.')
    const returns: SheetRange = { ...range, startColumn: range.startColumn + n - 1, endColumn: range.startColumn + n - 1 }
    const criterion = lookupCriterion(key ?? null, true)
    const found = criterion ? await this.find(criterion, { ...range, endColumn: range.startColumn }, returns, false, table) : undefined
    return found ? this.reply(found) : fail('na', 'No match.')
  }

  private async match(ranges: SheetRange[], args: Array<Scalar | undefined>, table: FormulaTable): Promise<BigsheetResponse> {
    const [key, type] = args
    const range = ranges[0]
    if (type === undefined || type === null || Number(type) !== 0) return fail('na', 'MATCH on a data sheet needs 0 as its last argument (exact match).')
    if (range.startColumn !== range.endColumn) return fail('na', 'MATCH on a data sheet looks in one column.')
    const criterion = lookupCriterion(key ?? null, true)
    if (!criterion) return fail('na', 'No match.')
    const columns = allColumns(table.source)
    const window = windowOf(range, table.rowCount)
    const column = columns[range.startColumn]
    if (window.header && column && lookupMatchesText(criterion, column.name)) return value(1)
    if (!column || window.to < window.from) return fail('na', 'No match.')
    const result = await this.run(sql`SELECT CAST(min(${ident(RID)}) AS DOUBLE) FROM ${rowsRelation(table.source)} AS s WHERE ${windowSql(window, table.rowCount)} AND ${lookupSql(criterion, column)}`)
    const rid = result.rows[0]?.[0]
    if (typeof rid !== 'number') return fail('na', 'No match.')
    // Row id r is sheet row r + 1 (zero-based); positions count from the range's first row.
    return value(rid + 1 - range.startRow + 1)
  }

  // ------------------------------------------------------------ plain cells

  private async range(range: SheetRange, table: FormulaTable): Promise<BigsheetResponse> {
    const columns = allColumns(table.source)
    const window = windowOf(range, table.rowCount)
    const width = range.endColumn - range.startColumn + 1
    if (window.rows * width > RANGE_MAX_CELLS) {
      return fail('num', `That range of the data sheet has ${(window.rows * width).toLocaleString('en-US')} cells; formulas can read at most ${RANGE_MAX_CELLS.toLocaleString('en-US')} of them directly. Use SUM, COUNTIFS, XLOOKUP… on whole columns, which run in the database.`)
    }
    const rows: Scalar[][] = []
    if (window.header) {
      const names: Scalar[] = []
      for (let c = range.startColumn; c <= range.endColumn; c++) names.push(columns[c]?.name ?? null)
      rows.push(names)
    }
    if (window.to >= window.from) {
      const picks: Sql[] = []
      for (let c = range.startColumn; c <= range.endColumn; c++) picks.push(columns[c] ? cellValue(columns[c]) : sql`NULL`)
      const result = await this.run(sql`SELECT ${join(picks)} FROM ${rowsRelation(table.source)} AS s WHERE ${windowSql(window, table.rowCount)} ORDER BY ${ident(RID)}`)
      for (const row of result.rows) rows.push(row as Scalar[])
    }
    // Rows past the end of the table are empty cells.
    while (rows.length < window.rows && range.endRow >= 0) rows.push(new Array<Scalar>(width).fill(null))
    if (rows.length === 1 && width === 1) return value(rows[0][0])
    if (rows.length === 0) return value(null)
    return { ok: true, rows }
  }
}
