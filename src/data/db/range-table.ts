/**
 * Cell values -> a database table. Used when a pivot reads a sheet range and when
 * `=SQL()` is given a range argument. The first row holds the column names.
 *
 * The rows travel as CSV text registered with the database: that needs no Arrow
 * builder on this side and loads a few hundred thousand cells in milliseconds.
 * Pure except for nothing: this file only prepares text and statements.
 */
import type { CellScalar, Column } from '../model'
import { isoDate, kindOfType } from '../model'
import { ident, int, join, type Sql, sql } from './sql'

export type RangeColumnType = 'DOUBLE' | 'VARCHAR' | 'BOOLEAN' | 'DATE'

export interface RangeTable {
  columns: Column[]
  types: RangeColumnType[]
  /** Data rows as CSV without a header line; empty fields are NULL. */
  csv: string
  rowCount: number
}

const MS_PER_DAY = 86_400_000
const EPOCH_OFFSET_DAYS = 25569

/** Column names from a header row: text as typed, blanks named `column_N`, repeats numbered. */
export function headerNames(header: readonly CellScalar[]): string[] {
  const used = new Set<string>()
  return header.map((cell, i) => {
    let name = cell === null ? '' : String(cell).replace(/\0/g, '').trim()
    if (!name) name = `column_${i + 1}`
    let candidate = name
    for (let n = 2; used.has(candidate.toLowerCase()); n++) candidate = `${name}_${n}`
    used.add(candidate.toLowerCase())
    return candidate
  })
}

function csvField(value: string): string {
  return `"${value.replace(/"/g, '""')}"`
}

/**
 * @param rows the range's values; row 0 is the header
 * @param isDate per column, whether its cells are formatted as dates (serial numbers become DATE)
 */
export function rangeTable(rows: readonly CellScalar[][], isDate: readonly boolean[] = []): RangeTable {
  const width = rows.reduce((max, row) => Math.max(max, row.length), 0)
  const header = Array.from({ length: width }, (_, i) => rows[0]?.[i] ?? null)
  const names = headerNames(header)
  const body = rows.slice(1)

  const types: RangeColumnType[] = names.map((_, c) => {
    let numbers = 0
    let booleans = 0
    let texts = 0
    for (const row of body) {
      const value = row[c] ?? null
      if (value === null || value === '') continue
      if (typeof value === 'number') numbers++
      else if (typeof value === 'boolean') booleans++
      else texts++
    }
    if (texts === 0 && booleans === 0 && numbers > 0) return isDate[c] ? 'DATE' : 'DOUBLE'
    if (texts === 0 && numbers === 0 && booleans > 0) return 'BOOLEAN'
    return 'VARCHAR'
  })

  const lines: string[] = new Array(body.length)
  for (let r = 0; r < body.length; r++) {
    const row = body[r]
    const fields: string[] = new Array(width)
    for (let c = 0; c < width; c++) {
      const value = row[c] ?? null
      if (value === null || value === '') fields[c] = ''
      else if (types[c] === 'DOUBLE') fields[c] = Number.isFinite(value as number) ? String(value) : ''
      else if (types[c] === 'DATE') fields[c] = isoDate(Math.round(((value as number) - EPOCH_OFFSET_DAYS) * MS_PER_DAY))
      else if (types[c] === 'BOOLEAN') fields[c] = value ? 'true' : 'false'
      else fields[c] = csvField(typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : String(value).replace(/\0/g, ''))
    }
    lines[r] = fields.join(',')
  }

  return {
    columns: names.map((name, c) => ({ name, type: types[c], kind: kindOfType(types[c]) })),
    types,
    csv: lines.length ? `${lines.join('\n')}\n` : '',
    rowCount: body.length,
  }
}

const TYPE_SQL: Record<RangeColumnType, Sql> = {
  DOUBLE: sql`DOUBLE`,
  VARCHAR: sql`VARCHAR`,
  BOOLEAN: sql`BOOLEAN`,
  DATE: sql`DATE`,
}

/**
 * The statement that creates `target` from a range table whose CSV was registered as
 * `fileName`. A table without data rows is created empty, since there is nothing to read.
 */
export function createRangeTableSql(target: Sql, table: RangeTable, fileName: string, temporary: boolean): Sql {
  const create = temporary ? sql`CREATE OR REPLACE TEMP TABLE` : sql`CREATE OR REPLACE TABLE`
  if (table.columns.length === 0) return sql`${create} ${target} (${ident('column_1')} VARCHAR)`
  if (table.rowCount === 0) {
    return sql`${create} ${target} (${join(table.columns.map((column, i) => sql`${ident(column.name)} ${TYPE_SQL[table.types[i]]}`))})`
  }
  // Positional names inside the reader; the user's names are applied as quoted aliases.
  const spec = join(table.types.map((type, i) => sql`'c${int(i)}': '${TYPE_SQL[type]}'`))
  const select = join(table.columns.map((column, i) => sql`c${int(i)} AS ${ident(column.name)}`))
  return sql`${create} ${target} AS SELECT ${select} FROM read_csv(${fileName}, header = false, auto_detect = false, delim = ',', quote = '"', escape = '"', new_line = '\\n', nullstr = '', columns = {${spec}})`
}
