/**
 * The sheets risk analysis writes: tornado and spider tables, the Monte Carlo
 * summary with histogram and cumulative tables, the raw trials, and the charts
 * to draw over them. Pure: a `Grid` (the ToolPak's output model) plus chart
 * requests anchored to cells of that grid.
 */
import { Grid, type Style } from '../analysis/toolpak/grid'
import { altNumber } from '../charts/alt-text'
import type { ChartType } from '../charts/catalog'
import type { CellRange } from '../whatif/refs'
import { describeDistribution, type Distribution, type Truncation } from './distributions'
import type { TornadoRow } from './sensitivity'
import { type Bin, cumulativeCurve, histogram, type OutputSummary, SUMMARY_PERCENTILES } from './stats'

/** A chart to draw over part of a report. Ranges and anchors are cells of the report's sheet. */
export interface ReportChart {
  type: ChartType
  subtype?: string
  title: string
  range: CellRange
  /** Top-left cell of the chart. */
  anchor: { row: number; column: number }
  width?: number
  height?: number
  xTitle?: string
  yTitle?: string
  /** Bars: Excel's gap width and overlap (a tornado overlaps its two series fully). */
  gapWidth?: number
  overlap?: number
  /**
   * Reverse the category axis. Not used for bars: this app's bar charts already list the first
   * category at the top (src/charts/options/common.ts), which is the order the tables are in.
   */
  reverseCategories?: boolean
  legend?: boolean
  /** Number format of the value axis. */
  valueFormat?: string | null
  /** Where the category axis crosses the value axis: drawn as a line there (a tornado's base). */
  valueCrossesAt?: number
  /** Number format of the category / X axis. */
  categoryFormat?: string | null
  /** Alt text for the accessibility checker (the drawing's description); a plain one from the type and title if left out. */
  altText?: string
}

export interface Report {
  name: string
  grid: Grid
  charts: ReportChart[]
  widths?: number[]
}

type Value = number | string | boolean | null

const TITLE: Style = { bold: true }
const NOTE: Style = { italic: true }

function put(grid: Grid, row: number, column: number, value: Value, style?: Style): void {
  if (typeof value === 'number' && !Number.isFinite(value)) grid.set(row, column, { value: null, error: '#N/A' }, style)
  else grid.set(row, column, value, style)
}

const withFormat = (format: string | null | undefined, style: Style = {}): Style | undefined => (format ? { ...style, format } : Object.keys(style).length ? style : undefined)

// ------------------------------------------------------------------ tornado

export interface TornadoReportInput {
  outputLabel: string
  outputFormat?: string | null
  base: Value
  rows: Array<TornadoRow & { format?: string | null }>
  /** Spider plot: percentage steps and, per input (same order as `rows` before sorting: `spiderInputs`), the outputs. */
  spider?: { steps: number[]; inputs: string[]; values: Value[][] }
}

export function tornadoReport({ outputLabel, outputFormat, base, rows, spider }: TornadoReportInput): Report {
  const grid = new Grid()
  const charts: ReportChart[] = []
  put(grid, 0, 0, 'Sensitivity analysis', TITLE)
  put(grid, 1, 0, `Output: ${outputLabel}`)
  put(grid, 2, 0, 'Base value')
  put(grid, 2, 1, base, withFormat(outputFormat, { bold: true }))
  put(grid, 3, 0, 'Each input is moved to its low and its high value with the other inputs at their base values. Sorted by swing.', NOTE)

  const header = ['Input', 'Base', 'Low', 'High', 'Output at low', 'Output at high', 'Swing', 'Change at low', 'Change at high']
  const top = 5
  header.forEach((text, c) => put(grid, top, c, text))
  rows.forEach((row, i) => {
    const r = top + 1 + i
    put(grid, r, 0, row.label)
    put(grid, r, 1, row.base, withFormat(row.format))
    put(grid, r, 2, row.low, withFormat(row.format))
    put(grid, r, 3, row.high, withFormat(row.format))
    put(grid, r, 4, row.outputLow, withFormat(outputFormat))
    put(grid, r, 5, row.outputHigh, withFormat(outputFormat))
    put(grid, r, 6, row.swing, withFormat(outputFormat))
    const delta = (value: Value) => (typeof value === 'number' && typeof base === 'number' ? value - base : Number.NaN)
    put(grid, r, 7, delta(row.outputLow), withFormat(outputFormat))
    put(grid, r, 8, delta(row.outputHigh), withFormat(outputFormat))
  })
  const last = top + Math.max(rows.length, 1)
  grid.table(top, last, 0, header.length - 1)

  if (rows.length) {
    // Columns H:I against the labels in A would be two areas; the chart reads a copy laid out next to each other.
    const chartTop = top
    const c0 = header.length + 1
    put(grid, chartTop, c0, 'Input')
    put(grid, chartTop, c0 + 1, 'Input low')
    put(grid, chartTop, c0 + 2, 'Input high')
    rows.forEach((row, i) => {
      put(grid, chartTop + 1 + i, c0, row.label)
      put(grid, chartTop + 1 + i, c0 + 1, grid.get(top + 1 + i, 7)?.value ?? null, withFormat(outputFormat))
      put(grid, chartTop + 1 + i, c0 + 2, grid.get(top + 1 + i, 8)?.value ?? null, withFormat(outputFormat))
    })
    grid.table(chartTop, chartTop + rows.length, c0, c0 + 2)
    charts.push({
      type: 'bar',
      subtype: 'clustered',
      title: `Tornado: ${outputLabel}`,
      range: { startRow: chartTop, endRow: chartTop + rows.length, startColumn: c0, endColumn: c0 + 2 },
      anchor: { row: last + 2, column: 0 },
      width: 560,
      height: Math.max(240, 90 + rows.length * 34),
      yTitle: `Change in ${outputLabel} from the base value${typeof base === 'number' ? ` (${Number(base.toPrecision(6))})` : ''}`,
      gapWidth: 40,
      overlap: 100,
      legend: true,
      valueFormat: outputFormat ?? null,
      altText: `Tornado chart of ${outputLabel}: for each of ${rows.length} input${rows.length === 1 ? '' : 's'}, the change in ${outputLabel} from the base value${typeof base === 'number' ? ` ${altNumber(base)}` : ''} with the input at its low and at its high, largest swing first.`,
    })
  }

  if (spider && spider.inputs.length) {
    const r0 = last + 2 + Math.ceil(Math.max(240, 90 + rows.length * 34) / 24) + 2
    put(grid, r0, 0, 'Spider: output as each input changes by the same percentage (the others at base)', TITLE)
    put(grid, r0 + 1, 0, 'Change')
    spider.inputs.forEach((label, j) => put(grid, r0 + 1, 1 + j, label))
    spider.steps.forEach((step, i) => {
      put(grid, r0 + 2 + i, 0, step, { format: '0%' })
      spider.inputs.forEach((_, j) => put(grid, r0 + 2 + i, 1 + j, spider.values[j]?.[i] ?? null, withFormat(outputFormat)))
    })
    const end = r0 + 1 + spider.steps.length
    grid.table(r0 + 1, end, 0, spider.inputs.length)
    charts.push({
      type: 'line',
      subtype: 'markers',
      title: `Spider: ${outputLabel}`,
      range: { startRow: r0 + 1, endRow: end, startColumn: 0, endColumn: spider.inputs.length },
      anchor: { row: end + 2, column: 0 },
      width: 680,
      height: 340,
      xTitle: 'Change in input',
      yTitle: outputLabel,
      legend: true,
      valueFormat: outputFormat ?? null,
      categoryFormat: '0%',
      altText: `Spider chart of ${outputLabel}: one line per input (${spider.inputs.join(', ')}) showing ${outputLabel} as that input changes by the same percentage, the others at their base values.`,
    })
  }
  return { name: 'Sensitivity', grid, charts, widths: [220, 90, 90, 90, 110, 110, 90, 110, 110, 30, 220, 100, 100] }
}

// --------------------------------------------------------------- Monte Carlo

export interface SimulationReportInput {
  trials: number
  completed: number
  cancelled: boolean
  seed: number
  seconds: number
  inputs: Array<{ label: string; distribution: Distribution; truncation?: Truncation; correlated?: boolean }>
  riskCells: string[]
  correlations: Array<{ a: string; b: string; r: number; achieved: number | null }>
  outputs: Array<{ label: string; format?: string | null; base: Value; threshold?: number | null; summary: OutputSummary & { sorted: Float64Array } }>
}

export function simulationReport(input: SimulationReportInput): Report {
  const grid = new Grid()
  const charts: ReportChart[] = []
  const rate = input.seconds > 0 ? Math.round(input.completed / input.seconds) : null
  put(grid, 0, 0, 'Monte Carlo simulation', TITLE)
  put(grid, 1, 0, `${input.completed.toLocaleString('en-US')} trials${input.cancelled ? ` (stopped early; ${input.trials.toLocaleString('en-US')} asked for)` : ''}, seed ${input.seed}, ${input.seconds.toFixed(1)} s${rate ? ` (${rate.toLocaleString('en-US')} trials/s)` : ''}.`)
  let row = 3
  put(grid, row, 0, 'Uncertain inputs', TITLE)
  row++
  put(grid, row, 0, 'Input')
  put(grid, row, 1, 'Distribution')
  grid.table(row, row + Math.max(1, input.inputs.length + input.riskCells.length), 0, 1)
  row++
  for (const item of input.inputs) {
    put(grid, row, 0, item.label)
    put(grid, row, 1, describeDistribution(item.distribution, item.truncation) + (item.correlated ? ', correlated' : ''))
    row++
  }
  for (const cell of input.riskCells) {
    put(grid, row, 0, cell)
    put(grid, row, 1, 'RISK.* function in the cell')
    row++
  }
  if (!input.inputs.length && !input.riskCells.length) row++
  if (input.correlations.length) {
    row++
    put(grid, row, 0, 'Correlations', TITLE)
    row++
    ;['Input', 'Input', 'Asked', 'In the samples (Spearman)'].forEach((text, c) => put(grid, row, c, text))
    grid.table(row, row + input.correlations.length, 0, 3)
    row++
    for (const c of input.correlations) {
      put(grid, row, 0, c.a)
      put(grid, row, 1, c.b)
      put(grid, row, 2, c.r, { format: '0.00' })
      put(grid, row, 3, c.achieved, { format: '0.000' })
      row++
    }
  }

  row++
  put(grid, row, 0, 'Summary statistics', TITLE)
  row++
  const statsTop = row
  put(grid, row, 0, 'Statistic')
  input.outputs.forEach((output, j) => put(grid, row, 1 + j, output.label))
  row++
  const line = (label: string, values: Array<Value>, formats: Array<string | null | undefined>) => {
    put(grid, row, 0, label)
    values.forEach((value, j) => put(grid, row, 1 + j, value, withFormat(formats[j])))
    row++
  }
  const formats = input.outputs.map((o) => o.format)
  const percentFormats = input.outputs.map(() => '0.0%')
  line('Base value (now)', input.outputs.map((o) => o.base), formats)
  line('Mean', input.outputs.map((o) => o.summary.mean), formats)
  line('Standard deviation', input.outputs.map((o) => o.summary.sd), formats)
  line('Minimum', input.outputs.map((o) => o.summary.min), formats)
  for (const p of SUMMARY_PERCENTILES) line(`P${Math.round(p * 100)}`, input.outputs.map((o) => o.summary.percentiles[String(p)]), formats)
  line('Maximum', input.outputs.map((o) => o.summary.max), formats)
  if (input.outputs.some((o) => o.threshold !== null && o.threshold !== undefined)) {
    line('Threshold', input.outputs.map((o) => o.threshold ?? null), formats)
    line('P(above threshold)', input.outputs.map((o) => o.summary.above), percentFormats)
    line('P(below threshold)', input.outputs.map((o) => o.summary.below), percentFormats)
  }
  line('Trials with a number', input.outputs.map((o) => o.summary.count), input.outputs.map(() => '#,##0'))
  line('Trials with an error', input.outputs.map((o) => o.summary.errors), input.outputs.map(() => '#,##0'))
  grid.table(statsTop, row - 1, 0, input.outputs.length)
  put(grid, row, 0, 'Percentiles as PERCENTILE.INC. Standard deviation of the sample (STDEV.S).', NOTE)
  row += 2

  // One block per output: histogram table, cumulative table, and their two charts to the right.
  const chartColumn = 5
  input.outputs.forEach((output) => {
    const sorted = output.summary.sorted
    const bins: Bin[] = histogram(sorted)
    const curve = cumulativeCurve(sorted, 5)
    const blockTop = row
    put(grid, row, 0, output.label, TITLE)
    row++
    const hTop = row
    ;['Bin from', 'Bin to', 'Bin middle', 'Frequency'].forEach((text, c) => put(grid, row, c, text))
    row++
    for (const bin of bins) {
      put(grid, row, 0, bin.from, withFormat(output.format))
      put(grid, row, 1, bin.to, withFormat(output.format))
      put(grid, row, 2, (bin.from + bin.to) / 2, withFormat(output.format))
      put(grid, row, 3, sorted.length ? bin.count / sorted.length : 0, { format: '0.0%' })
      row++
    }
    grid.table(hTop, row - 1, 0, 3)
    row++
    const cTop = row
    put(grid, row, 0, output.label)
    put(grid, row, 1, 'Cumulative probability')
    row++
    for (const point of curve) {
      put(grid, row, 0, point.value, withFormat(output.format))
      put(grid, row, 1, point.p, { format: '0%' })
      row++
    }
    grid.table(cTop, row - 1, 0, 1)
    charts.push({
      type: 'column',
      subtype: 'clustered',
      title: `Distribution of ${output.label}`,
      // Bin middles as categories, frequencies as the one series.
      range: { startRow: hTop, endRow: hTop + bins.length, startColumn: 2, endColumn: 3 },
      anchor: { row: blockTop, column: chartColumn },
      width: 480,
      height: 280,
      xTitle: output.label,
      yTitle: 'Frequency',
      gapWidth: 5,
      legend: false,
      valueFormat: '0%',
      categoryFormat: output.format ?? null,
      altText: `Histogram of ${output.label} over ${sorted.length.toLocaleString('en-US')} Monte Carlo trials: the share of trials in each of ${bins.length} ranges of value${sorted.length ? `, from ${altNumber(sorted[0])} to ${altNumber(sorted[sorted.length - 1])}` : ''}.`,
    })
    charts.push({
      type: 'scatter',
      subtype: 'lines',
      title: `Cumulative distribution of ${output.label}`,
      range: { startRow: cTop, endRow: cTop + curve.length, startColumn: 0, endColumn: 1 },
      anchor: { row: blockTop + 13, column: chartColumn },
      width: 480,
      height: 280,
      xTitle: output.label,
      yTitle: 'Probability of a value at or below',
      legend: false,
      valueFormat: '0%',
      categoryFormat: output.format ?? null,
      altText: `Cumulative distribution of ${output.label} over ${sorted.length.toLocaleString('en-US')} Monte Carlo trials: the probability of a value at or below each value of ${output.label}.`,
    })
    // Leave room for both charts before the next block.
    row = Math.max(row, blockTop + 27) + 1
  })
  return { name: 'Monte Carlo', grid, charts, widths: [220, ...Array.from({ length: Math.max(3, input.outputs.length) }, () => 130)] }
}

/** The raw-trials sheet: one row per trial, inputs then outputs. */
export function trialsReport(columns: Array<{ label: string; format?: string | null; values: ArrayLike<Value> }>, rows: number): Report {
  const grid = new Grid()
  put(grid, 0, 0, 'Trial', { bold: true })
  columns.forEach((column, c) => put(grid, 0, 1 + c, column.label, { bold: true }))
  for (let t = 0; t < rows; t++) {
    put(grid, 1 + t, 0, t + 1)
    columns.forEach((column, c) => put(grid, 1 + t, 1 + c, column.values[t] ?? null, withFormat(column.format)))
  }
  return { name: 'MC Trials', grid, charts: [], widths: [70, ...columns.map(() => 120)] }
}

// ---------------------------------------------------------------- scenarios

/** Chart data for a scenario comparison: one row per scenario, one column per result cell. */
export function scenarioChartBlock(top: number, scenarios: string[], results: Array<{ label: string; values: Value[]; format?: string | null }>): {
  cells: Array<{ row: number; column: number; value: Value; format?: string | null; header?: boolean }>
  chart: ReportChart
} {
  const cells: Array<{ row: number; column: number; value: Value; format?: string | null; header?: boolean }> = []
  cells.push({ row: top, column: 1, value: 'Chart data', header: true })
  cells.push({ row: top + 1, column: 1, value: 'Scenario', header: true })
  results.forEach((result, j) => cells.push({ row: top + 1, column: 2 + j, value: result.label, header: true }))
  scenarios.forEach((name, i) => {
    cells.push({ row: top + 2 + i, column: 1, value: name })
    results.forEach((result, j) => cells.push({ row: top + 2 + i, column: 2 + j, value: result.values[i] ?? null, format: result.format }))
  })
  const end = top + 1 + scenarios.length
  return {
    cells,
    chart: {
      type: 'bar',
      subtype: 'clustered',
      title: 'Result cells by scenario',
      range: { startRow: top + 1, endRow: end, startColumn: 1, endColumn: 1 + results.length },
      anchor: { row: end + 2, column: 1 },
      width: 520,
      height: Math.max(260, 100 + scenarios.length * results.length * 22),
      legend: true,
      valueFormat: results[0]?.format ?? null,
      altText: `Bar chart comparing ${results.map((r) => r.label).join(', ') || 'the result cells'} across ${scenarios.length} scenario${scenarios.length === 1 ? '' : 's'}: ${scenarios.join(', ')}.`,
    },
  }
}
