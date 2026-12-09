/**
 * The Analysis ToolPak's tools as pure functions: input grids and options in,
 * Excel's output layout (labels, row order, table lines) out. Writing the grid
 * into a sheet and drawing its charts is service.ts's job.
 */
import {
  anovaSingleFactor, anovaTwoFactor, anovaTwoFactorReplication, type AnovaRow, type GroupSummary,
} from '../stats/anova'
import {
  confidenceHalfWidth, correlation, covariancePopulation, kurtosis, large, mean, median, mode, skewness, small, stdev, sum, variance,
} from '../stats/basic'
import { type RegressionResult, regression, RegressionError } from '../stats/regression'
import { createRandom, type Distribution, distributionProblem, generate } from '../stats/random'
import {
  defaultBins, exponentialSmoothing, fft, formatComplex, histogramCounts, movingAverage, paretoOrder, parseComplex, rankAndPercentile,
  samplePeriodic, sampleRandom,
} from '../stats/series'
import { fTest, tTestEqualVariance, tTestPaired, tTestUnequalVariance, zTest } from '../stats/tests'
import { Grid, ToolError } from './grid'
import { columnName, columnNameTight, type GroupedBy, type Raw, readGroups, readSeries, readValues, transpose } from './input'

export type ToolId =
  | 'anova-single' | 'anova-two-replication' | 'anova-two' | 'correlation' | 'covariance' | 'descriptive'
  | 'exponential-smoothing' | 'f-test' | 'fourier' | 'histogram' | 'moving-average' | 'random' | 'rank-percentile'
  | 'regression' | 'sampling' | 't-test-paired' | 't-test-equal' | 't-test-unequal' | 'z-test'

/** Excel's list, in Excel's order. */
export const TOOL_LIST: Array<{ id: ToolId; label: string }> = [
  { id: 'anova-single', label: 'Anova: Single Factor' },
  { id: 'anova-two-replication', label: 'Anova: Two-Factor With Replication' },
  { id: 'anova-two', label: 'Anova: Two-Factor Without Replication' },
  { id: 'correlation', label: 'Correlation' },
  { id: 'covariance', label: 'Covariance' },
  { id: 'descriptive', label: 'Descriptive Statistics' },
  { id: 'exponential-smoothing', label: 'Exponential Smoothing' },
  { id: 'f-test', label: 'F-Test Two-Sample for Variances' },
  { id: 'fourier', label: 'Fourier Analysis' },
  { id: 'histogram', label: 'Histogram' },
  { id: 'moving-average', label: 'Moving Average' },
  { id: 'random', label: 'Random Number Generation' },
  { id: 'rank-percentile', label: 'Rank and Percentile' },
  { id: 'regression', label: 'Regression' },
  { id: 'sampling', label: 'Sampling' },
  { id: 't-test-paired', label: 't-Test: Paired Two Sample for Means' },
  { id: 't-test-equal', label: 't-Test: Two-Sample Assuming Equal Variances' },
  { id: 't-test-unequal', label: 't-Test: Two-Sample Assuming Unequal Variances' },
  { id: 'z-test', label: 'z-Test: Two Sample for Means' },
]

const PERCENT = '0.00%'

/** Options of every tool. Range inputs are the raw cell values of the range the user gave. */
export interface ToolOptions {
  'anova-single': { input: Raw; groupedBy?: GroupedBy; labels?: boolean; alpha?: number }
  'anova-two-replication': { input: Raw; rowsPerSample: number; alpha?: number }
  'anova-two': { input: Raw; labels?: boolean; alpha?: number }
  correlation: { input: Raw; groupedBy?: GroupedBy; labels?: boolean }
  covariance: { input: Raw; groupedBy?: GroupedBy; labels?: boolean }
  descriptive: {
    input: Raw; groupedBy?: GroupedBy; labels?: boolean; summary?: boolean
    /** Confidence level as a percentage (95), or null for none. */
    confidence?: number | null; kthLargest?: number | null; kthSmallest?: number | null
  }
  'exponential-smoothing': { input: Raw; damping?: number; labels?: boolean; chart?: boolean; standardErrors?: boolean }
  'f-test': { input1: Raw; input2: Raw; labels?: boolean; alpha?: number }
  fourier: { input: Raw; labels?: boolean; inverse?: boolean }
  histogram: { input: Raw; bins?: Raw | null; labels?: boolean; pareto?: boolean; cumulative?: boolean; chart?: boolean }
  'moving-average': { input: Raw; interval?: number; labels?: boolean; chart?: boolean; standardErrors?: boolean }
  random: { variables?: number; count: number; distribution: Distribution; seed?: number | null }
  'rank-percentile': { input: Raw; groupedBy?: GroupedBy; labels?: boolean }
  regression: {
    inputY: Raw; inputX: Raw; labels?: boolean; constantZero?: boolean
    /** Confidence level as a percentage (95), or null for only the 95% columns. */
    confidence?: number | null
    residuals?: boolean; standardizedResiduals?: boolean; residualPlots?: boolean; lineFitPlots?: boolean; normalProbabilityPlots?: boolean
  }
  sampling: { input: Raw; labels?: boolean; method: 'periodic' | 'random'; period?: number; count?: number; seed?: number | null }
  't-test-paired': { input1: Raw; input2: Raw; hypothesized?: number; labels?: boolean; alpha?: number }
  't-test-equal': { input1: Raw; input2: Raw; hypothesized?: number; labels?: boolean; alpha?: number }
  't-test-unequal': { input1: Raw; input2: Raw; hypothesized?: number; labels?: boolean; alpha?: number }
  'z-test': { input1: Raw; input2: Raw; variance1: number; variance2: number; hypothesized?: number; labels?: boolean; alpha?: number }
}

/** The option keys of each tool that are cell ranges. */
export const RANGE_OPTIONS: Record<ToolId, string[]> = {
  'anova-single': ['input'],
  'anova-two-replication': ['input'],
  'anova-two': ['input'],
  correlation: ['input'],
  covariance: ['input'],
  descriptive: ['input'],
  'exponential-smoothing': ['input'],
  'f-test': ['input1', 'input2'],
  fourier: ['input'],
  histogram: ['input', 'bins'],
  'moving-average': ['input'],
  random: [],
  'rank-percentile': ['input'],
  regression: ['inputY', 'inputX'],
  sampling: ['input'],
  't-test-paired': ['input1', 'input2'],
  't-test-equal': ['input1', 'input2'],
  't-test-unequal': ['input1', 'input2'],
  'z-test': ['input1', 'input2'],
}

function checkAlpha(alpha: number | undefined): number {
  const value = alpha ?? 0.05
  if (!(value > 0 && value < 1)) throw new ToolError('Alpha must be greater than 0 and less than 1.')
  return value
}

// --------------------------------------------------------- descriptive stats

function descriptive(o: ToolOptions['descriptive']): Grid {
  const { names, data } = readGroups(o.input, o.groupedBy ?? 'columns', !!o.labels, columnNameTight)
  const summary = o.summary ?? true
  const confidence = o.confidence ?? null
  const kLarge = o.kthLargest ?? null
  const kSmall = o.kthSmallest ?? null
  if (!summary && confidence === null && kLarge === null && kSmall === null) {
    throw new ToolError('Please select at least one of: Summary statistics, Confidence Level for Mean, Kth Largest, Kth Smallest.')
  }
  if (confidence !== null && !(confidence > 0 && confidence < 100)) throw new ToolError('Confidence Level must be greater than 0 and less than 100.')
  for (const k of [kLarge, kSmall]) if (k !== null && !(Number.isInteger(k) && k >= 1)) throw new ToolError('Kth Largest and Kth Smallest must be whole numbers of 1 or more.')
  const grid = new Grid()
  data.forEach((values, g) => {
    const c = 2 * g
    grid.set(0, c, names[g], { italic: true, center: true, top: true, bottom: true })
    grid.mark(0, c + 1, { top: true, bottom: true })
    let r = 1
    const put = (label: string, value: number | null, error: '#N/A' | '#DIV/0!' | '#NUM!' = '#DIV/0!') => {
      grid.set(r, c, label)
      grid.number(r, c + 1, value, error)
      r++
    }
    if (summary) {
      const n = values.length
      put('Mean', mean(values))
      put('Standard Error', n > 1 ? stdev(values) / Math.sqrt(n) : null)
      put('Median', median(values), '#NUM!')
      put('Mode', mode(values), '#N/A')
      put('Standard Deviation', n > 1 ? stdev(values) : null)
      put('Sample Variance', n > 1 ? variance(values) : null)
      put('Kurtosis', kurtosis(values))
      put('Skewness', skewness(values))
      put('Range', Math.max(...values) - Math.min(...values))
      put('Minimum', Math.min(...values))
      put('Maximum', Math.max(...values))
      put('Sum', sum(values))
      put('Count', n)
    }
    if (kLarge !== null) put(`Largest(${kLarge})`, large(values, kLarge), '#NUM!')
    if (kSmall !== null) put(`Smallest(${kSmall})`, small(values, kSmall), '#NUM!')
    if (confidence !== null) put(`Confidence Level(${confidence.toFixed(1)}%)`, confidenceHalfWidth(values, confidence / 100), '#NUM!')
    grid.mark(r - 1, c, { bottom: true })
    grid.mark(r - 1, c + 1, { bottom: true })
  })
  return grid
}

// ------------------------------------------------------------------ histogram

function histogram(o: ToolOptions['histogram']): Grid {
  const labels = !!o.labels
  const { values } = readValues(o.input, labels)
  let binLabel = 'Bin'
  let bins: number[]
  if (o.bins && o.bins.length) {
    const read = readValues(o.bins, labels, 'Bin range')
    bins = read.values
    if (read.label) binLabel = read.label
  } else bins = defaultBins(values)
  const rows = histogramCounts(values, bins)
  const cumulative = !!o.cumulative
  const grid = new Grid()
  const block = (column: number, list: typeof rows) => {
    const headers = [binLabel, 'Frequency', ...(cumulative ? ['Cumulative %'] : [])]
    headers.forEach((header, i) => grid.set(0, column + i, header))
    list.forEach((row, i) => {
      grid.set(i + 1, column, row.bin ?? 'More')
      grid.set(i + 1, column + 1, row.frequency)
      if (cumulative) grid.set(i + 1, column + 2, row.cumulative, { format: PERCENT })
    })
    grid.table(0, list.length, column, column + headers.length - 1)
  }
  block(0, rows)
  const width = cumulative ? 3 : 2
  const sorted = o.pareto ? paretoOrder(rows, values.length) : null
  if (sorted) block(width, sorted)
  if (o.chart) {
    const column = sorted ? width : 0
    grid.charts.push({
      type: cumulative ? 'combo' : 'column',
      title: 'Histogram',
      range: { startRow: 0, endRow: rows.length, startColumn: column, endColumn: column + width - 1 },
      xTitle: binLabel,
      yTitle: 'Frequency',
      ...(cumulative ? { secondaryLine: 1 } : {}),
    })
  }
  return grid
}

// ------------------------------------------------------ correlation, covariance

function matrix(o: ToolOptions['correlation'], measure: (x: number[], y: number[]) => number): Grid {
  const { names, cells } = readGroups(o.input, o.groupedBy ?? 'columns', !!o.labels, columnName)
  // Pairs use the rows where both variables have a value.
  const pairs = (a: number, b: number) => {
    const x: number[] = []
    const y: number[] = []
    const length = Math.max(cells[a].length, cells[b].length)
    for (let i = 0; i < length; i++) {
      const u = cells[a][i]
      const v = cells[b][i]
      if (u !== null && u !== undefined && v !== null && v !== undefined) {
        x.push(u)
        y.push(v)
      }
    }
    return [x, y] as const
  }
  const grid = new Grid()
  grid.set(0, 0, null)
  names.forEach((name, i) => {
    grid.set(0, i + 1, name)
    grid.set(i + 1, 0, name)
    for (let j = 0; j <= i; j++) {
      const [x, y] = pairs(i, j)
      grid.number(i + 1, j + 1, x.length > 1 ? measure(x, y) : null, '#DIV/0!')
    }
  })
  grid.table(0, names.length, 0, names.length)
  return grid
}

// ---------------------------------------------------------- rank and percentile

function rankPercentile(o: ToolOptions['rank-percentile']): Grid {
  const { names, data } = readGroups(o.input, o.groupedBy ?? 'columns', !!o.labels, columnNameTight)
  const grid = new Grid()
  data.forEach((values, g) => {
    const c = 4 * g
    ;['Point', names[g], 'Rank', 'Percent'].forEach((header, i) => grid.set(0, c + i, header))
    const rows = rankAndPercentile(values)
    rows.forEach((row, i) => {
      grid.set(i + 1, c, row.point)
      grid.set(i + 1, c + 1, row.value)
      grid.set(i + 1, c + 2, row.rank)
      grid.set(i + 1, c + 3, row.percent, { format: PERCENT })
    })
    grid.table(0, rows.length, c, c + 3)
  })
  return grid
}

// ------------------------------------------------- moving average, smoothing

function smoothing(
  values: number[],
  result: { forecast: Array<number | null>; standardErrors: Array<number | null> },
  options: { chart?: boolean; standardErrors?: boolean },
  title: string,
): Grid {
  const grid = new Grid()
  values.forEach((_, i) => {
    grid.number(i, 0, result.forecast[i])
    if (options.standardErrors) grid.number(i, 1, result.standardErrors[i])
  })
  if (options.chart) {
    // The chart's own data: Excel charts the input and output columns; here they sit side by side.
    const column = options.standardErrors ? 3 : 2
    grid.set(0, column, 'Data Point', { italic: true })
    grid.set(0, column + 1, 'Actual', { italic: true })
    grid.set(0, column + 2, 'Forecast', { italic: true })
    values.forEach((value, i) => {
      grid.set(i + 1, column, i + 1)
      grid.set(i + 1, column + 1, value)
      grid.number(i + 1, column + 2, result.forecast[i])
    })
    grid.charts.push({
      type: 'line', title, range: { startRow: 0, endRow: values.length, startColumn: column, endColumn: column + 2 }, xTitle: 'Data Point', yTitle: 'Value',
    })
  }
  return grid
}

function movingAverageTool(o: ToolOptions['moving-average']): Grid {
  const interval = o.interval ?? 3
  if (!(Number.isInteger(interval) && interval >= 2)) throw new ToolError('Interval must be a whole number of 2 or more.')
  const { values } = readSeries(o.input, !!o.labels)
  if (interval > values.length) throw new ToolError('Interval must not be larger than the number of input values.')
  return smoothing(values, movingAverage(values, interval), o, 'Moving Average')
}

function exponentialTool(o: ToolOptions['exponential-smoothing']): Grid {
  const damping = o.damping ?? 0.3
  if (!(damping >= 0 && damping <= 1)) throw new ToolError('Damping factor must be between 0 and 1.')
  const { values } = readSeries(o.input, !!o.labels)
  return smoothing(values, exponentialSmoothing(values, damping), o, 'Exponential Smoothing')
}

// ------------------------------------------------------------ sampling, random

function samplingTool(o: ToolOptions['sampling']): Grid {
  const { values } = readValues(o.input, !!o.labels)
  let sample: number[]
  if (o.method === 'periodic') {
    const period = o.period ?? 0
    if (!(Number.isInteger(period) && period >= 1)) throw new ToolError('Period must be a whole number of 1 or more.')
    if (period > values.length) throw new ToolError('Period must not be larger than the number of input values.')
    sample = samplePeriodic(values, period)
  } else {
    const count = o.count ?? 0
    if (!(Number.isInteger(count) && count >= 1)) throw new ToolError('Number of Samples must be a whole number of 1 or more.')
    sample = sampleRandom(values, count, createRandom(o.seed))
  }
  const grid = new Grid()
  sample.forEach((value, i) => grid.set(i, 0, value))
  return grid
}

function randomTool(o: ToolOptions['random']): Grid {
  const count = o.count
  const variables = o.variables ?? 1
  if (!(Number.isInteger(count) && count >= 1)) throw new ToolError('Number of Random Numbers must be a whole number of 1 or more.')
  if (!(Number.isInteger(variables) && variables >= 1)) throw new ToolError('Number of Variables must be a whole number of 1 or more.')
  if (count * variables > 1_000_000) throw new ToolError('That is more than a million numbers; ask for fewer.')
  const problem = distributionProblem(o.distribution)
  if (problem) throw new ToolError(problem)
  const grid = new Grid()
  generate(o.distribution, count, variables, o.seed).forEach((row, r) => row.forEach((value, c) => grid.set(r, c, value)))
  return grid
}

// ------------------------------------------------------------------- Fourier

function fourierTool(o: ToolOptions['fourier']): Grid {
  const labels = !!o.labels
  const vertical = o.input.length >= (o.input[0]?.length ?? 0)
  const flat = vertical ? transpose(o.input).flat() : o.input.flat()
  const label = labels ? flat[0] : null
  const values = (labels ? flat.slice(1) : flat).filter((value) => value !== null && value !== '')
  const numbers = values.map((value) => (typeof value === 'number' || typeof value === 'string' ? parseComplex(value) : null))
  if (numbers.some((value) => value === null)) throw new ToolError('Input range contains non-numeric data.')
  const n = numbers.length
  if (n < 2 || n > 4096 || (n & (n - 1)) !== 0) throw new ToolError('Fourier Analysis - Input range must have 2^N data points (2, 4, 8, ... 4096).')
  const out = fft(numbers as Array<{ re: number; im: number }>, !!o.inverse)
  const grid = new Grid()
  let r = 0
  if (labels) grid.set(r++, 0, label ?? '', { italic: true })
  for (const value of out) grid.set(r++, 0, formatComplex(value))
  return grid
}

// ---------------------------------------------------------------- regression

function regressionTool(o: ToolOptions['regression']): Grid {
  const labels = !!o.labels
  const level = o.confidence ?? null
  if (level !== null && !(level > 0 && level < 100)) throw new ToolError('Confidence Level must be greater than 0 and less than 100.')
  const yRead = readSeries(o.inputY, labels, 'Input Y Range')
  if (o.inputY.length > 1 && (o.inputY[0]?.length ?? 0) > 1) throw new ToolError('Input Y Range must be a single column.')
  // X columns, one per variable; rows are observations.
  const xColumns = transpose(o.inputX)
  const xNames: string[] = []
  const xs: number[][] = []
  xColumns.forEach((column, j) => {
    const cells = labels ? column.slice(1) : column
    xNames.push(labels && column[0] !== null && column[0] !== '' ? String(column[0]) : `X Variable ${j + 1}`)
    xs.push(cells.map((value) => {
      if (typeof value !== 'number') throw new ToolError('Input X Range contains non-numeric data.')
      return value
    }))
  })
  const y = (labels ? transpose(o.inputY).flat().slice(1) : transpose(o.inputY).flat()).map((value) => {
    if (typeof value !== 'number') throw new ToolError('Input Y Range contains non-numeric data.')
    return value
  })
  if (xs.some((column) => column.length !== y.length)) throw new ToolError('Input Y Range and Input X Range must have the same number of rows.')
  const yName = labels && yRead.label ? yRead.label : 'Y'
  let result: RegressionResult
  try {
    result = regression(y, y.map((_, i) => xs.map((column) => column[i])), { zeroConstant: o.constantZero, confidence: (level ?? 95) / 100 })
  } catch (error) {
    if (error instanceof RegressionError) throw new ToolError(error.message)
    throw error
  }
  const grid = new Grid()
  grid.set(0, 0, 'SUMMARY OUTPUT')
  grid.set(2, 0, 'Regression Statistics', { italic: true, center: true })
  grid.table(2, 7, 0, 1)
  ;[
    ['Multiple R', result.multipleR], ['R Square', result.rSquare], ['Adjusted R Square', result.adjustedRSquare],
    ['Standard Error', result.standardError], ['Observations', result.n],
  ].forEach(([label, value], i) => {
    grid.set(3 + i, 0, label as string)
    grid.number(3 + i, 1, value as number, '#NUM!')
  })
  grid.set(9, 0, 'ANOVA')
  ;['', 'df', 'SS', 'MS', 'F', 'Significance F'].forEach((header, i) => grid.set(10, i, header || null))
  const { regression: reg, residual, total } = result.anova
  grid.set(11, 0, 'Regression')
  ;[reg.df, reg.ss, reg.ms, reg.f, reg.significanceF].forEach((value, i) => grid.number(11, 1 + i, value, '#NUM!'))
  grid.set(12, 0, 'Residual')
  ;[residual.df, residual.ss, residual.ms].forEach((value, i) => grid.number(12, 1 + i, value, '#NUM!'))
  grid.set(13, 0, 'Total')
  ;[total.df, total.ss].forEach((value, i) => grid.number(13, 1 + i, value, '#NUM!'))
  grid.table(10, 13, 0, 5)

  const percent = (level ?? 95).toFixed(1)
  const headers = ['', 'Coefficients', 'Standard Error', 't Stat', 'P-value', 'Lower 95%', 'Upper 95%', `Lower ${percent}%`, `Upper ${percent}%`]
  headers.forEach((header, i) => grid.set(15, i, header || null))
  grid.set(16, 0, 'Intercept')
  if (result.intercept) {
    const c = result.intercept
    ;[c.value, c.standardError, c.t, c.p, c.lower95, c.upper95, c.lower, c.upper].forEach((value, i) => grid.number(16, 1 + i, value, '#NUM!'))
  } else {
    grid.set(16, 1, 0)
    for (let i = 2; i <= 8; i++) grid.number(16, i, null, '#N/A')
  }
  result.slopes.forEach((c, j) => {
    grid.set(17 + j, 0, xNames[j])
    ;[c.value, c.standardError, c.t, c.p, c.lower95, c.upper95, c.lower, c.upper].forEach((value, i) => grid.number(17 + j, 1 + i, value, '#NUM!'))
  })
  const lastCoefficient = 16 + result.slopes.length
  grid.table(15, lastCoefficient, 0, 8)

  const wantResiduals = !!(o.residuals || o.standardizedResiduals || o.residualPlots || o.lineFitPlots)
  const top = lastCoefficient + 4
  let nextColumn = 0
  if (wantResiduals) {
    grid.set(top, 0, 'RESIDUAL OUTPUT')
    const columns = ['Observation', `Predicted ${yName}`, 'Residuals', ...(o.standardizedResiduals ? ['Standard Residuals'] : [])]
    columns.forEach((header, i) => grid.set(top + 2, i, header))
    result.predicted.forEach((value, i) => {
      grid.set(top + 3 + i, 0, i + 1)
      grid.set(top + 3 + i, 1, value)
      grid.set(top + 3 + i, 2, result.residuals[i])
      if (o.standardizedResiduals) grid.number(top + 3 + i, 3, result.standardResiduals[i], '#DIV/0!')
    })
    grid.table(top + 2, top + 2 + result.n, 0, columns.length - 1)
    nextColumn = columns.length + 1
  }
  if (o.normalProbabilityPlots) {
    const c = nextColumn
    grid.set(top, c, 'PROBABILITY OUTPUT')
    grid.set(top + 2, c, 'Percentile')
    grid.set(top + 2, c + 1, yName)
    result.probability.percentile.forEach((p, i) => {
      grid.set(top + 3 + i, c, p)
      grid.set(top + 3 + i, c + 1, result.probability.y[i])
    })
    grid.table(top + 2, top + 2 + result.n, c, c + 1)
    grid.charts.push({
      type: 'scatter', title: 'Normal Probability Plot',
      range: { startRow: top + 2, endRow: top + 2 + result.n, startColumn: c, endColumn: c + 1 }, xTitle: 'Sample Percentile', yTitle: yName,
    })
    nextColumn = c + 3
  }
  if (o.residualPlots || o.lineFitPlots) {
    // Chart data: each X beside what is plotted against it (Excel charts the input range directly).
    let c = nextColumn
    grid.set(top, c, 'CHART DATA')
    xs.forEach((column, j) => {
      if (o.residualPlots) {
        grid.set(top + 2, c, xNames[j])
        grid.set(top + 2, c + 1, 'Residuals')
        column.forEach((value, i) => {
          grid.set(top + 3 + i, c, value)
          grid.set(top + 3 + i, c + 1, result.residuals[i])
        })
        grid.table(top + 2, top + 2 + result.n, c, c + 1)
        grid.charts.push({
          type: 'scatter', title: `${xNames[j]} Residual Plot`,
          range: { startRow: top + 2, endRow: top + 2 + result.n, startColumn: c, endColumn: c + 1 }, xTitle: xNames[j], yTitle: 'Residuals',
        })
        c += 3
      }
      if (o.lineFitPlots) {
        grid.set(top + 2, c, xNames[j])
        grid.set(top + 2, c + 1, yName)
        grid.set(top + 2, c + 2, `Predicted ${yName}`)
        column.forEach((value, i) => {
          grid.set(top + 3 + i, c, value)
          grid.set(top + 3 + i, c + 1, y[i])
          grid.set(top + 3 + i, c + 2, result.predicted[i])
        })
        grid.table(top + 2, top + 2 + result.n, c, c + 2)
        grid.charts.push({
          type: 'scatter', title: `${xNames[j]} Line Fit Plot`,
          range: { startRow: top + 2, endRow: top + 2 + result.n, startColumn: c, endColumn: c + 2 }, xTitle: xNames[j], yTitle: yName,
        })
        c += 4
      }
    })
  }
  return grid
}

// --------------------------------------------------------------------- ANOVA

function anovaTable(grid: Grid, top: number, rows: Array<[string, AnovaRow | { ss: number; df: number; ms?: number } | null]>): void {
  grid.set(top, 0, 'ANOVA')
  ;['Source of Variation', 'SS', 'df', 'MS', 'F', 'P-value', 'F crit'].forEach((header, i) => grid.set(top + 1, i, header))
  rows.forEach(([label, row], i) => {
    const r = top + 2 + i
    if (!row) return
    grid.set(r, 0, label)
    grid.number(r, 1, row.ss, '#NUM!')
    grid.number(r, 2, row.df, '#NUM!')
    if ('ms' in row && row.ms !== undefined) grid.number(r, 3, row.ms, '#DIV/0!')
    if ('f' in row) {
      grid.number(r, 4, row.f, '#DIV/0!')
      grid.number(r, 5, row.p, '#DIV/0!')
      grid.number(r, 6, row.fCrit, '#NUM!')
    }
  })
  grid.table(top + 1, top + 1 + rows.length, 0, 6)
}

function summaryRow(grid: Grid, r: number, label: string, s: GroupSummary): void {
  grid.set(r, 0, label)
  grid.set(r, 1, s.count)
  grid.set(r, 2, s.sum)
  grid.set(r, 3, s.average)
  grid.number(r, 4, s.variance, '#DIV/0!')
}

function anovaSingle(o: ToolOptions['anova-single']): Grid {
  const alpha = checkAlpha(o.alpha)
  const { names, data } = readGroups(o.input, o.groupedBy ?? 'columns', !!o.labels, columnName)
  const groups = data.map((values, i) => ({ name: names[i], values })).filter((group) => group.values.length)
  if (groups.length < 2) throw new ToolError('Input range must contain at least two groups of numbers.')
  if (groups.every((group) => group.values.length < 2)) throw new ToolError('Each group needs at least two values.')
  const result = anovaSingleFactor(groups.map((group) => group.values), alpha)
  const grid = new Grid()
  grid.set(0, 0, 'Anova: Single Factor')
  grid.set(2, 0, 'SUMMARY')
  ;['Groups', 'Count', 'Sum', 'Average', 'Variance'].forEach((header, i) => grid.set(3, i, header))
  groups.forEach((group, i) => summaryRow(grid, 4 + i, group.name, result.groups[i]))
  grid.table(3, 3 + groups.length, 0, 4)
  anovaTable(grid, 4 + groups.length + 2, [['Between Groups', result.between], ['Within Groups', result.within], ['', null], ['Total', result.total]])
  return grid
}

function anovaTwoReplication(o: ToolOptions['anova-two-replication']): Grid {
  const alpha = checkAlpha(o.alpha)
  const r = o.rowsPerSample
  const raw = o.input
  if (!(Number.isInteger(r) && r >= 2)) throw new ToolError('Rows per sample must be a whole number of 2 or more.')
  if (raw.length < 1 + 2 * r || (raw[0]?.length ?? 0) < 3) throw new ToolError('Input range must include labels and at least two samples and two columns.')
  if ((raw.length - 1) % r !== 0) throw new ToolError('Input range must be a contiguous range with the same number of rows per sample.')
  const columnLabels = raw[0].slice(1).map((value, j) => (value === null || value === '' ? `Column ${j + 1}` : String(value)))
  const samples: Array<{ label: string; cells: number[][] }> = []
  for (let start = 1; start < raw.length; start += r) {
    const label = raw[start][0]
    const cells = columnLabels.map((_, j) => Array.from({ length: r }, (_, k) => {
      const value = raw[start + k][j + 1]
      if (typeof value !== 'number') throw new ToolError('Input range contains non-numeric data.')
      return value
    }))
    samples.push({ label: label === null || label === '' ? `Sample ${samples.length + 1}` : String(label), cells })
  }
  const result = anovaTwoFactorReplication(samples.map((sample) => sample.cells), alpha)
  const grid = new Grid()
  grid.set(0, 0, 'Anova: Two-Factor With Replication')
  ;['SUMMARY', ...columnLabels, 'Total'].forEach((header, i) => grid.set(2, i, header))
  grid.table(2, 2, 0, columnLabels.length + 1)
  let row = 3
  const block = (label: string, cells: GroupSummary[], total: GroupSummary | null) => {
    grid.set(row++, 0, label, { italic: true })
    const stats: Array<[string, (s: GroupSummary) => number | null]> = [
      ['Count', (s) => s.count], ['Sum', (s) => s.sum], ['Average', (s) => s.average], ['Variance', (s) => s.variance],
    ]
    for (const [name, pick] of stats) {
      grid.set(row, 0, name)
      cells.forEach((cell, j) => grid.number(row, 1 + j, pick(cell), '#DIV/0!'))
      if (total) grid.number(row, 1 + cells.length, pick(total), '#DIV/0!')
      row++
    }
    row++
  }
  samples.forEach((sample, i) => block(sample.label, result.cells[i], result.sampleTotals[i]))
  block('Total', result.columnTotals, null)
  for (let c = 0; c <= columnLabels.length + 1; c++) grid.mark(row - 2, c, { bottom: true })
  anovaTable(grid, row + 1, [
    ['Sample', result.sample], ['Columns', result.columns], ['Interaction', result.interaction], ['Within', result.within], ['', null], ['Total', result.total],
  ])
  return grid
}

function anovaTwoTool(o: ToolOptions['anova-two']): Grid {
  const alpha = checkAlpha(o.alpha)
  const labels = !!o.labels
  let raw = o.input
  let rowNames: string[]
  let columnNames: string[]
  if (labels) {
    columnNames = raw[0].slice(1).map((value, j) => (value === null || value === '' ? `Column ${j + 1}` : String(value)))
    rowNames = raw.slice(1).map((line, i) => (line[0] === null || line[0] === '' ? `Row ${i + 1}` : String(line[0])))
    raw = raw.slice(1).map((line) => line.slice(1))
  } else {
    rowNames = raw.map((_, i) => `Row ${i + 1}`)
    columnNames = (raw[0] ?? []).map((_, j) => `Column ${j + 1}`)
  }
  if (raw.length < 2 || (raw[0]?.length ?? 0) < 2) throw new ToolError('Input range must have at least two rows and two columns of numbers.')
  const data = raw.map((line) => line.map((value) => {
    if (typeof value !== 'number') throw new ToolError('Input range contains non-numeric data.')
    return value
  }))
  const result = anovaTwoFactor(data, alpha)
  const grid = new Grid()
  grid.set(0, 0, 'Anova: Two-Factor Without Replication')
  ;['SUMMARY', 'Count', 'Sum', 'Average', 'Variance'].forEach((header, i) => grid.set(2, i, header))
  let row = 3
  result.rows.forEach((s, i) => summaryRow(grid, row++, rowNames[i], s))
  row++
  result.columns.forEach((s, i) => summaryRow(grid, row++, columnNames[i], s))
  grid.table(2, row - 1, 0, 4)
  anovaTable(grid, row + 2, [['Rows', result.rowEffect], ['Columns', result.columnEffect], ['Error', result.error], ['', null], ['Total', result.total]])
  return grid
}

// ------------------------------------------------------------- two-sample tests

function twoSamples(o: { input1: Raw; input2: Raw; labels?: boolean }, paired: boolean) {
  const labels = !!o.labels
  const a = readValues(o.input1, labels, 'Input Variable 1 Range')
  const b = readValues(o.input2, labels, 'Input Variable 2 Range')
  if (paired && a.values.length !== b.values.length) throw new ToolError('Input ranges must have the same number of data points.')
  if (a.values.length < 2 || b.values.length < 2) throw new ToolError('Each input range needs at least two values.')
  return { a: a.values, b: b.values, names: [a.label ?? 'Variable 1', b.label ?? 'Variable 2'] }
}

function testLayout(title: string, names: string[], rows: Array<[string, number | null, number | null | undefined] | [string, number | null]>): Grid {
  const grid = new Grid()
  grid.set(0, 0, title)
  grid.set(2, 0, null)
  grid.set(2, 1, names[0])
  grid.set(2, 2, names[1])
  rows.forEach(([label, first, second], i) => {
    grid.set(3 + i, 0, label)
    grid.number(3 + i, 1, first, '#DIV/0!')
    if (second !== undefined) grid.number(3 + i, 2, second, '#DIV/0!')
  })
  grid.table(2, 2 + rows.length, 0, 2)
  return grid
}

function tPaired(o: ToolOptions['t-test-paired']): Grid {
  const alpha = checkAlpha(o.alpha)
  const { a, b, names } = twoSamples(o, true)
  const r = tTestPaired(a, b, o.hypothesized ?? 0, alpha)
  return testLayout('t-Test: Paired Two Sample for Means', names, [
    ['Mean', r.samples[0].mean, r.samples[1].mean],
    ['Variance', r.samples[0].variance, r.samples[1].variance],
    ['Observations', r.samples[0].observations, r.samples[1].observations],
    ['Pearson Correlation', r.pearson],
    ['Hypothesized Mean Difference', r.hypothesized],
    ['df', r.df],
    ['t Stat', r.t],
    ['P(T<=t) one-tail', r.pOneTail],
    ['t Critical one-tail', r.criticalOneTail],
    ['P(T<=t) two-tail', r.pTwoTail],
    ['t Critical two-tail', r.criticalTwoTail],
  ])
}

function tEqual(o: ToolOptions['t-test-equal']): Grid {
  const alpha = checkAlpha(o.alpha)
  const { a, b, names } = twoSamples(o, false)
  const r = tTestEqualVariance(a, b, o.hypothesized ?? 0, alpha)
  return testLayout('t-Test: Two-Sample Assuming Equal Variances', names, [
    ['Mean', r.samples[0].mean, r.samples[1].mean],
    ['Variance', r.samples[0].variance, r.samples[1].variance],
    ['Observations', r.samples[0].observations, r.samples[1].observations],
    ['Pooled Variance', r.pooledVariance],
    ['Hypothesized Mean Difference', r.hypothesized],
    ['df', r.df],
    ['t Stat', r.t],
    ['P(T<=t) one-tail', r.pOneTail],
    ['t Critical one-tail', r.criticalOneTail],
    ['P(T<=t) two-tail', r.pTwoTail],
    ['t Critical two-tail', r.criticalTwoTail],
  ])
}

function tUnequal(o: ToolOptions['t-test-unequal']): Grid {
  const alpha = checkAlpha(o.alpha)
  const { a, b, names } = twoSamples(o, false)
  const r = tTestUnequalVariance(a, b, o.hypothesized ?? 0, alpha)
  return testLayout('t-Test: Two-Sample Assuming Unequal Variances', names, [
    ['Mean', r.samples[0].mean, r.samples[1].mean],
    ['Variance', r.samples[0].variance, r.samples[1].variance],
    ['Observations', r.samples[0].observations, r.samples[1].observations],
    ['Hypothesized Mean Difference', r.hypothesized],
    ['df', r.df],
    ['t Stat', r.t],
    ['P(T<=t) one-tail', r.pOneTail],
    ['t Critical one-tail', r.criticalOneTail],
    ['P(T<=t) two-tail', r.pTwoTail],
    ['t Critical two-tail', r.criticalTwoTail],
  ])
}

function zTool(o: ToolOptions['z-test']): Grid {
  const alpha = checkAlpha(o.alpha)
  if (!(o.variance1 >= 0 && o.variance2 >= 0)) throw new ToolError('Variable 1 and Variable 2 Variance (known) must be numbers of 0 or more.')
  const { a, b, names } = twoSamples(o, false)
  const r = zTest(a, b, o.variance1, o.variance2, o.hypothesized ?? 0, alpha)
  return testLayout('z-Test: Two Sample for Means', names, [
    ['Mean', r.samples[0].mean, r.samples[1].mean],
    ['Known Variance', r.samples[0].knownVariance, r.samples[1].knownVariance],
    ['Observations', r.samples[0].observations, r.samples[1].observations],
    ['Hypothesized Mean Difference', r.hypothesized],
    ['z', r.z],
    ['P(Z<=z) one-tail', r.pOneTail],
    ['z Critical one-tail', r.criticalOneTail],
    ['P(Z<=z) two-tail', r.pTwoTail],
    ['z Critical two-tail', r.criticalTwoTail],
  ])
}

function fTool(o: ToolOptions['f-test']): Grid {
  const alpha = checkAlpha(o.alpha)
  const { a, b, names } = twoSamples(o, false)
  const r = fTest(a, b, alpha)
  return testLayout('F-Test Two-Sample for Variances', names, [
    ['Mean', r.samples[0].mean, r.samples[1].mean],
    ['Variance', r.samples[0].variance, r.samples[1].variance],
    ['Observations', r.samples[0].observations, r.samples[1].observations],
    ['df', r.samples[0].df, r.samples[1].df],
    ['F', r.f],
    ['P(F<=f) one-tail', r.pOneTail],
    ['F Critical one-tail', r.criticalOneTail],
  ])
}

// ------------------------------------------------------------------ registry

const RUNNERS: { [K in ToolId]: (options: ToolOptions[K]) => Grid } = {
  'anova-single': anovaSingle,
  'anova-two-replication': anovaTwoReplication,
  'anova-two': anovaTwoTool,
  correlation: (o) => matrix(o, correlation),
  covariance: (o) => matrix(o, covariancePopulation),
  descriptive,
  'exponential-smoothing': exponentialTool,
  'f-test': fTool,
  fourier: fourierTool,
  histogram,
  'moving-average': movingAverageTool,
  random: randomTool,
  'rank-percentile': rankPercentile,
  regression: regressionTool,
  sampling: samplingTool,
  't-test-paired': tPaired,
  't-test-equal': tEqual,
  't-test-unequal': tUnequal,
  'z-test': zTool,
}

/** Runs a tool. Throws a `ToolError` with Excel-style wording when the input does not fit. */
export function runTool<K extends ToolId>(id: K, options: ToolOptions[K]): Grid {
  const run = RUNNERS[id] as (options: ToolOptions[K]) => Grid
  if (!run) throw new ToolError(`There is no analysis tool "${id}".`)
  return run(options)
}

export const toolLabel = (id: ToolId): string => TOOL_LIST.find((tool) => tool.id === id)?.label ?? id
