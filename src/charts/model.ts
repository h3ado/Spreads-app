/**
 * The chart document model. A `ChartSpec` is everything needed to redraw a chart
 * from a cell range: it is plain JSON, stored inside the workbook snapshot, and
 * carries a version so older files keep opening as the model grows.
 */

import { CHART_LABELS, CHART_TYPES, type ChartType } from './catalog'

export const CHART_SPEC_VERSION = 1

export { CHART_COMPONENT_KEY, CHART_LABELS, CHART_TYPES, type ChartType } from './catalog'

/** Variants of each chart type. The first entry is the default. */
export const CHART_SUBTYPES: Record<ChartType, readonly string[]> = {
  column: ['clustered', 'stacked', 'percent'],
  bar: ['clustered', 'stacked', 'percent'],
  line: ['plain', 'markers', 'smooth', 'stacked', 'step'],
  area: ['plain', 'stacked', 'percent'],
  pie: ['pie', 'doughnut'],
  scatter: ['markers', 'lines'],
  bubble: ['default'],
  radar: ['line', 'filled'],
  stock: ['ohlc', 'hlc'],
  waterfall: ['default'],
  funnel: ['default'],
  treemap: ['default'],
  sunburst: ['default'],
  histogram: ['histogram', 'pareto'],
  boxplot: ['default'],
  combo: ['default'],
  heatmap: ['default'],
  gauge: ['default'],
}

export interface CellRange {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

export type LegendPosition = 'top' | 'bottom' | 'left' | 'right'
export type SeriesKind = 'column' | 'line' | 'area'
export type PaletteId = 'default' | 'aqua' | 'sunset' | 'violet' | 'forest'
export type BinRule = 'auto' | 'scott' | 'count' | 'width'

export interface AxisSpec {
  title: string
  /** `null` lets the chart pick the bound from the data. */
  min: number | null
  max: number | null
  log: boolean
  /** Number format pattern (Excel syntax). `null` reuses the format of the first data cell. */
  format: string | null
  gridlines: boolean
}

/** Per-series settings. Only what the user changed is stored. */
export interface SeriesOverride {
  name?: string
  color?: string
  /** Drawing style in a combo chart. */
  kind?: SeriesKind
  smooth?: boolean
  /** Series sharing a stack group are stacked on each other. */
  stack?: string
  labels?: boolean
  secondary?: boolean
  hidden?: boolean
}

export interface ChartOptions {
  /** Doughnut hole, as a percentage of the radius (10–90). */
  holeSize: number
  binRule: BinRule
  binCount: number
  binWidth: number
  /** Quartile method for box plots: inclusive (QUARTILE.INC) or exclusive (QUARTILE.EXC) median. */
  quartiles: 'inclusive' | 'exclusive'
  outliers: boolean
  /** Category indexes drawn as totals (from zero) in a waterfall. */
  totals: number[]
  trendline: boolean
  /** Volume bars under a stock chart, when the data has a volume column. */
  volume: boolean
  gaugeMin: number
  /** `null` picks a round maximum above the value. */
  gaugeMax: number | null
}

export interface ChartSpec {
  version: number
  id: string
  type: ChartType
  subtype: string
  source: { sheetId: string; range: CellRange }
  /** Whether each series is a column or a row of the range. */
  orientation: 'auto' | 'columns' | 'rows'
  /** First row (of the oriented data) names the series. */
  headers: 'auto' | boolean
  /** First column (of the oriented data) holds the categories / X values. */
  categories: 'auto' | boolean
  /** `null` is automatic: the series name when there is exactly one series. */
  title: string | null
  subtitle: string
  legend: { show: 'auto' | boolean; position: LegendPosition }
  axes: { x: AxisSpec; y: AxisSpec; y2: AxisSpec }
  /** Keyed by series index (as a string, because this is JSON). */
  series: Record<string, SeriesOverride>
  dataLabels: boolean
  /** Number format for data labels and tooltips; `null` follows the value axis. */
  labelFormat: string | null
  palette: PaletteId
  options: ChartOptions
}

/**
 * How a chart reads its source range. Scatter and bubble charts take their X
 * values from the first column unless told otherwise, so that column is read
 * as the category column rather than as a series of its own.
 */
export function tableOptionsOf(spec: ChartSpec): Pick<ChartSpec, 'orientation' | 'headers' | 'categories'> {
  const xy = spec.type === 'scatter' || spec.type === 'bubble'
  return {
    orientation: spec.orientation,
    headers: spec.headers,
    categories: spec.categories === 'auto' && xy ? true : spec.categories,
  }
}

export function defaultAxis(): AxisSpec {
  return { title: '', min: null, max: null, log: false, format: null, gridlines: true }
}

export function defaultOptions(): ChartOptions {
  return {
    holeSize: 55,
    binRule: 'auto',
    binCount: 10,
    binWidth: 1,
    quartiles: 'exclusive',
    outliers: true,
    totals: [],
    trendline: false,
    volume: true,
    gaugeMin: 0,
    gaugeMax: null,
  }
}

export function createSpec(init: Pick<ChartSpec, 'id' | 'type' | 'source'> & Partial<ChartSpec>): ChartSpec {
  const type = init.type
  return {
    version: CHART_SPEC_VERSION,
    subtype: CHART_SUBTYPES[type][0],
    orientation: 'auto',
    headers: 'auto',
    categories: 'auto',
    title: null,
    subtitle: '',
    legend: { show: 'auto', position: 'bottom' },
    // Only the value axis draws gridlines by default: a full mesh is chart junk.
    axes: { x: { ...defaultAxis(), gridlines: false }, y: defaultAxis(), y2: { ...defaultAxis(), gridlines: false } },
    series: {},
    dataLabels: false,
    labelFormat: null,
    palette: 'default',
    options: defaultOptions(),
    ...init,
  }
}

/**
 * Switches the chart type and keeps everything that still applies: data source,
 * titles, legend, axes, palette and per-series colours all carry over.
 */
export function changeType(spec: ChartSpec, type: ChartType, subtype?: string): ChartSpec {
  const subtypes = CHART_SUBTYPES[type]
  const nextSubtype = subtype && subtypes.includes(subtype)
    ? subtype
    : type === spec.type && subtypes.includes(spec.subtype) ? spec.subtype : subtypes[0]
  const series: Record<string, SeriesOverride> = {}
  for (const [key, override] of Object.entries(spec.series)) {
    const kept = { ...override }
    // Combo-only settings would silently change other chart types if they lingered.
    if (type !== 'combo') {
      delete kept.kind
      delete kept.secondary
      delete kept.stack
    }
    if (Object.keys(kept).length) series[key] = kept
  }
  return { ...spec, type, subtype: nextSubtype, series }
}

type Json = Record<string, unknown>

const isObject = (value: unknown): value is Json => typeof value === 'object' && value !== null && !Array.isArray(value)
const finite = (value: unknown): value is number => typeof value === 'number' && Number.isFinite(value)

function pick<T>(value: unknown, allowed: readonly T[], fallback: T): T {
  return allowed.includes(value as T) ? value as T : fallback
}

function migrateAxis(raw: unknown, fallback: AxisSpec): AxisSpec {
  if (!isObject(raw)) return fallback
  return {
    title: typeof raw.title === 'string' ? raw.title : fallback.title,
    min: finite(raw.min) ? raw.min : null,
    max: finite(raw.max) ? raw.max : null,
    log: raw.log === true,
    format: typeof raw.format === 'string' && raw.format ? raw.format : null,
    gridlines: typeof raw.gridlines === 'boolean' ? raw.gridlines : fallback.gridlines,
  }
}

function migrateSeries(raw: unknown): Record<string, SeriesOverride> {
  if (!isObject(raw)) return {}
  const series: Record<string, SeriesOverride> = {}
  for (const [key, value] of Object.entries(raw)) {
    if (!/^\d+$/.test(key) || !isObject(value)) continue
    const override: SeriesOverride = {}
    if (typeof value.name === 'string') override.name = value.name
    if (typeof value.color === 'string') override.color = value.color
    if (value.kind === 'column' || value.kind === 'line' || value.kind === 'area') override.kind = value.kind
    if (typeof value.smooth === 'boolean') override.smooth = value.smooth
    if (typeof value.stack === 'string' && value.stack) override.stack = value.stack
    if (typeof value.labels === 'boolean') override.labels = value.labels
    if (typeof value.secondary === 'boolean') override.secondary = value.secondary
    if (typeof value.hidden === 'boolean') override.hidden = value.hidden
    if (Object.keys(override).length) series[key] = override
  }
  return series
}

function migrateRange(raw: unknown): CellRange | null {
  if (!isObject(raw)) return null
  const { startRow, endRow, startColumn, endColumn } = raw
  if (![startRow, endRow, startColumn, endColumn].every((n) => Number.isInteger(n) && (n as number) >= 0)) return null
  return {
    startRow: Math.min(startRow as number, endRow as number),
    endRow: Math.max(startRow as number, endRow as number),
    startColumn: Math.min(startColumn as number, endColumn as number),
    endColumn: Math.max(startColumn as number, endColumn as number),
  }
}

/**
 * Step-by-step upgrades from one stored version to the next, applied before the
 * tolerant read below. Version 0 is the unversioned draft shape (`kind`, flat
 * `sheetId`/`range`, `stacked` flag) and is kept readable.
 */
const UPGRADES: Record<number, (raw: Json) => Json> = {
  0: (raw) => {
    const next: Json = { ...raw, version: 1 }
    if (next.type === undefined && typeof raw.kind === 'string') next.type = raw.kind
    if (next.source === undefined && typeof raw.sheetId === 'string') next.source = { sheetId: raw.sheetId, range: raw.range }
    if (next.subtype === undefined && raw.stacked === true) next.subtype = 'stacked'
    delete next.kind
    delete next.sheetId
    delete next.range
    delete next.stacked
    return next
  },
}

/**
 * Reads a stored chart spec of any version and returns the current shape, or
 * `null` when it cannot be a chart at all (no type or no source). Unknown fields
 * are dropped and missing or invalid ones take their defaults, so a file written
 * by a newer build still opens with everything this build understands.
 */
export function migrateSpec(input: unknown): ChartSpec | null {
  if (!isObject(input)) return null
  let raw = input
  let version = Number.isInteger(raw.version) && (raw.version as number) >= 0 ? raw.version as number : 0
  while (version < CHART_SPEC_VERSION) {
    raw = UPGRADES[version]?.(raw) ?? raw
    version += 1
  }

  const type = pick<ChartType | null>(raw.type, CHART_TYPES, null)
  if (!type || !isObject(raw.source) || typeof raw.source.sheetId !== 'string') return null
  const range = migrateRange(raw.source.range)
  if (!range) return null

  const base = createSpec({ id: typeof raw.id === 'string' ? raw.id : '', type, source: { sheetId: raw.source.sheetId, range } })
  const legend = isObject(raw.legend) ? raw.legend : {}
  const axes = isObject(raw.axes) ? raw.axes : {}
  const options = isObject(raw.options) ? raw.options : {}
  const defaults = base.options
  const tri = (value: unknown): 'auto' | boolean => (typeof value === 'boolean' ? value : 'auto')

  return {
    ...base,
    subtype: pick(raw.subtype, CHART_SUBTYPES[type], CHART_SUBTYPES[type][0]),
    orientation: pick(raw.orientation, ['auto', 'columns', 'rows'] as const, 'auto'),
    headers: tri(raw.headers),
    categories: tri(raw.categories),
    title: typeof raw.title === 'string' ? raw.title : null,
    subtitle: typeof raw.subtitle === 'string' ? raw.subtitle : '',
    legend: {
      show: tri(legend.show),
      position: pick(legend.position, ['top', 'bottom', 'left', 'right'] as const, 'bottom'),
    },
    axes: {
      x: migrateAxis(axes.x, base.axes.x),
      y: migrateAxis(axes.y, base.axes.y),
      y2: migrateAxis(axes.y2, base.axes.y2),
    },
    series: migrateSeries(raw.series),
    dataLabels: raw.dataLabels === true,
    labelFormat: typeof raw.labelFormat === 'string' && raw.labelFormat ? raw.labelFormat : null,
    palette: pick(raw.palette, ['default', 'aqua', 'sunset', 'violet', 'forest'] as const, 'default'),
    options: {
      holeSize: finite(options.holeSize) ? Math.min(90, Math.max(10, options.holeSize)) : defaults.holeSize,
      binRule: pick(options.binRule, ['auto', 'scott', 'count', 'width'] as const, defaults.binRule),
      binCount: finite(options.binCount) && options.binCount >= 1 ? Math.round(options.binCount) : defaults.binCount,
      binWidth: finite(options.binWidth) && options.binWidth > 0 ? options.binWidth : defaults.binWidth,
      quartiles: pick(options.quartiles, ['inclusive', 'exclusive'] as const, defaults.quartiles),
      outliers: typeof options.outliers === 'boolean' ? options.outliers : defaults.outliers,
      totals: Array.isArray(options.totals) ? options.totals.filter((n): n is number => Number.isInteger(n) && n >= 0) : [],
      trendline: options.trendline === true,
      volume: typeof options.volume === 'boolean' ? options.volume : defaults.volume,
      gaugeMin: finite(options.gaugeMin) ? options.gaugeMin : defaults.gaugeMin,
      gaugeMax: finite(options.gaugeMax) ? options.gaugeMax : null,
    },
  }
}

export const SUBTYPE_LABELS: Record<string, string> = {
  'column/clustered': 'Clustered column',
  'column/stacked': 'Stacked column',
  'column/percent': '100% stacked column',
  'bar/clustered': 'Clustered bar',
  'bar/stacked': 'Stacked bar',
  'bar/percent': '100% stacked bar',
  'line/plain': 'Line',
  'line/markers': 'Line with markers',
  'line/smooth': 'Smooth line',
  'line/stacked': 'Stacked line',
  'line/step': 'Step line',
  'area/plain': 'Area',
  'area/stacked': 'Stacked area',
  'area/percent': '100% stacked area',
  'pie/pie': 'Pie',
  'pie/doughnut': 'Doughnut',
  'scatter/markers': 'Scatter',
  'scatter/lines': 'Scatter with straight lines',
  'bubble/default': 'Bubble',
  'radar/line': 'Radar',
  'radar/filled': 'Filled radar',
  'stock/ohlc': 'Open-high-low-close',
  'stock/hlc': 'High-low-close',
  'waterfall/default': 'Waterfall',
  'funnel/default': 'Funnel',
  'treemap/default': 'Treemap',
  'sunburst/default': 'Sunburst',
  'histogram/histogram': 'Histogram',
  'histogram/pareto': 'Pareto',
  'boxplot/default': 'Box and whisker',
  'combo/default': 'Combo',
  'heatmap/default': 'Heatmap',
  'gauge/default': 'Gauge',
}

export function subtypeLabel(type: ChartType, subtype: string): string {
  return SUBTYPE_LABELS[`${type}/${subtype}`] ?? CHART_LABELS[type]
}
