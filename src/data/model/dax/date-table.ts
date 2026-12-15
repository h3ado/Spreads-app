/**
 * Date tables for time intelligence. Pure SQL builders.
 *
 * - "Mark as Date Table" needs a date column with one row per day and no gaps or
 *   blanks: `dateContinuitySql` counts what is needed to tell (`continuityProblem`).
 * - "Create Date Table" builds every day of the whole calendar years that a chosen
 *   date column spans (so year-to-date and same-period-last-year have complete
 *   years to work on), with Year, Quarter, Month, MonthName and Day columns.
 */
import { ident, type Sql, sql } from '../../db/sql'
import type { Column } from '../../model'

/** Rows, distinct days, blanks, first and last day (as ISO text) of a date column. */
export function dateContinuitySql(relation: Sql, column: string): Sql {
  const d = sql`CAST(${ident(column)} AS DATE)`
  return sql`SELECT CAST(count(*) AS DOUBLE) AS n, CAST(count(DISTINCT ${d}) AS DOUBLE) AS distinct_days, CAST(count(*) - count(${d}) AS DOUBLE) AS blanks,
    strftime(min(${d}), '%Y-%m-%d') AS first_day, strftime(max(${d}), '%Y-%m-%d') AS last_day,
    CAST(coalesce(date_diff('day', min(${d}), max(${d})) + 1, 0) AS DOUBLE) AS span FROM ${relation}`
}

export interface Continuity {
  n: number
  distinctDays: number
  blanks: number
  firstDay: string | null
  lastDay: string | null
  span: number
}

export function readContinuity(row: readonly unknown[]): Continuity {
  return {
    n: Number(row[0] ?? 0),
    distinctDays: Number(row[1] ?? 0),
    blanks: Number(row[2] ?? 0),
    firstDay: (row[3] as string | null) ?? null,
    lastDay: (row[4] as string | null) ?? null,
    span: Number(row[5] ?? 0),
  }
}

/** Why a column cannot be a date table's date column, or null. */
export function continuityProblem(c: Continuity, column: string): string | null {
  if (c.n === 0) return 'The table has no rows.'
  if (c.blanks > 0) return `"${column}" has ${c.blanks} blank ${c.blanks === 1 ? 'value' : 'values'}; a date table needs a date on every row.`
  if (c.distinctDays < c.n) return `"${column}" has repeated dates (${c.n - c.distinctDays} extra ${c.n - c.distinctDays === 1 ? 'row' : 'rows'}); a date table needs one row per day.`
  if (c.distinctDays < c.span) return `"${column}" is not continuous: ${c.span - c.distinctDays} of the days from ${c.firstDay} to ${c.lastDay} are missing.`
  return null
}

/** Columns of a created date table. */
export const DATE_TABLE_COLUMNS: Column[] = [
  { name: 'Date', type: 'DATE', kind: 'date' },
  { name: 'Year', type: 'INTEGER', kind: 'number' },
  { name: 'Quarter', type: 'INTEGER', kind: 'number' },
  { name: 'Month', type: 'INTEGER', kind: 'number' },
  { name: 'MonthName', type: 'VARCHAR', kind: 'text' },
  { name: 'Day', type: 'INTEGER', kind: 'number' },
]

/** Every day of the whole years from the first to the last value of `column`, with its parts. */
export function dateTableSelect(relation: Sql, column: string): Sql {
  const d = sql`CAST(${ident(column)} AS DATE)`
  return sql`SELECT CAST(t.d AS DATE) AS "Date", CAST(year(t.d) AS INTEGER) AS "Year", CAST(quarter(t.d) AS INTEGER) AS "Quarter",
    CAST(month(t.d) AS INTEGER) AS "Month", monthname(t.d) AS "MonthName", CAST(day(t.d) AS INTEGER) AS "Day"
    FROM (SELECT unnest(generate_series(CAST(date_trunc('year', min(${d})) AS DATE), CAST(date_trunc('year', max(${d})) + INTERVAL 1 YEAR - INTERVAL 1 DAY AS DATE), INTERVAL 1 DAY)) AS d
      FROM ${relation} HAVING min(${d}) IS NOT NULL) AS t ORDER BY 1`
}
