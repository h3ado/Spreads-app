/**
 * Analysis of variance as the ToolPak reports it: single factor, two factors
 * with replication (equal-sized cells) and two factors without replication.
 */
import { devsq, mean, sum, variance } from './basic'
import { fInvRight, fRight } from './distributions'

export interface GroupSummary {
  count: number
  sum: number
  average: number
  /** Sample variance; null for a group of one. */
  variance: number | null
}

export interface AnovaRow {
  ss: number
  df: number
  ms: number
  f: number
  p: number
  fCrit: number
}

export const summarise = (values: readonly number[]): GroupSummary => ({
  count: values.length,
  sum: sum(values),
  average: mean(values),
  variance: values.length > 1 ? variance(values) : null,
})

const row = (ss: number, df: number, errorMs: number, errorDf: number, alpha: number): AnovaRow => {
  const ms = ss / df
  const f = ms / errorMs
  return { ss, df, ms, f, p: fRight(f, df, errorDf), fCrit: fInvRight(alpha, df, errorDf) }
}

export interface SingleFactorResult {
  groups: GroupSummary[]
  between: AnovaRow
  within: { ss: number; df: number; ms: number }
  total: { ss: number; df: number }
}

export function anovaSingleFactor(groups: readonly (readonly number[])[], alpha = 0.05): SingleFactorResult {
  const all = groups.flat()
  const grand = mean(all)
  const within = sum(groups.map((group) => devsq(group)))
  const between = sum(groups.map((group) => group.length * (mean(group) - grand) ** 2))
  const dfWithin = all.length - groups.length
  const msWithin = within / dfWithin
  return {
    groups: groups.map(summarise),
    between: row(between, groups.length - 1, msWithin, dfWithin, alpha),
    within: { ss: within, df: dfWithin, ms: msWithin },
    total: { ss: devsq(all), df: all.length - 1 },
  }
}

export interface TwoFactorReplicationResult {
  /** cells[sample][column]: the summary of each cell; then the totals per sample and per column. */
  cells: GroupSummary[][]
  sampleTotals: GroupSummary[]
  columnTotals: GroupSummary[]
  sample: AnovaRow
  columns: AnovaRow
  interaction: AnovaRow
  within: { ss: number; df: number; ms: number }
  total: { ss: number; df: number }
}

/** `data[sample][column]` holds the replicates of one cell; every cell must have the same number. */
export function anovaTwoFactorReplication(data: readonly (readonly (readonly number[])[])[], alpha = 0.05): TwoFactorReplicationResult {
  const a = data.length
  const b = data[0].length
  const r = data[0][0].length
  const all = data.flat(2)
  const grand = mean(all)
  const sampleValues = data.map((sample) => sample.flat())
  const columnValues = Array.from({ length: b }, (_, j) => data.flatMap((sample) => sample[j]))
  const ssSample = sum(sampleValues.map((values) => b * r * (mean(values) - grand) ** 2))
  const ssColumns = sum(columnValues.map((values) => a * r * (mean(values) - grand) ** 2))
  const ssWithin = sum(data.flatMap((sample) => sample.map((cell) => devsq(cell))))
  const ssTotal = devsq(all)
  const ssInteraction = ssTotal - ssSample - ssColumns - ssWithin
  const dfWithin = a * b * (r - 1)
  const msWithin = ssWithin / dfWithin
  return {
    cells: data.map((sample) => sample.map(summarise)),
    sampleTotals: sampleValues.map(summarise),
    columnTotals: columnValues.map(summarise),
    sample: row(ssSample, a - 1, msWithin, dfWithin, alpha),
    columns: row(ssColumns, b - 1, msWithin, dfWithin, alpha),
    interaction: row(ssInteraction, (a - 1) * (b - 1), msWithin, dfWithin, alpha),
    within: { ss: ssWithin, df: dfWithin, ms: msWithin },
    total: { ss: ssTotal, df: a * b * r - 1 },
  }
}

export interface TwoFactorResult {
  rows: GroupSummary[]
  columns: GroupSummary[]
  rowEffect: AnovaRow
  columnEffect: AnovaRow
  error: { ss: number; df: number; ms: number }
  total: { ss: number; df: number }
}

/** `data[row][column]`, one observation per cell. */
export function anovaTwoFactor(data: readonly (readonly number[])[], alpha = 0.05): TwoFactorResult {
  const a = data.length
  const b = data[0].length
  const all = data.flat()
  const grand = mean(all)
  const columns = Array.from({ length: b }, (_, j) => data.map((line) => line[j]))
  const ssRows = sum(data.map((line) => b * (mean(line) - grand) ** 2))
  const ssColumns = sum(columns.map((column) => a * (mean(column) - grand) ** 2))
  const ssTotal = devsq(all)
  const ssError = ssTotal - ssRows - ssColumns
  const dfError = (a - 1) * (b - 1)
  const msError = ssError / dfError
  return {
    rows: data.map(summarise),
    columns: columns.map(summarise),
    rowEffect: row(ssRows, a - 1, msError, dfError, alpha),
    columnEffect: row(ssColumns, b - 1, msError, dfError, alpha),
    error: { ss: ssError, df: dfError, ms: msError },
    total: { ss: ssTotal, df: a * b - 1 },
  }
}
