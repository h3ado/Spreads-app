/**
 * The chart document model. A `ChartSpec` is everything needed to redraw a chart
 * from a cell range: it is plain JSON, stored inside the workbook snapshot, and
 * carries a version so older files keep opening as the model grows.
 */

import { CHART_LABELS, CHART_TYPES, type ChartType } from './catalog'
import type { ErrorBarType, ErrorDirection, TrendType } from './trend'
import { safeCssColor } from '../security/css-color'
import { type ChartStyleRef, classicWithPalette, readStyleRef } from './styles/model'

/**
 * 1: first release. 2: per-series trendlines, error bars, labels, markers and
 * lines, per-point overrides, axis and layout extras, theme-free fills.
 * 3: chart styles (`style`, src/charts/styles); a version-2 `palette` becomes Classic with that palette.
 */
export const CHART_SPEC_VERSION = 3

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
  stock: ['ohlc', 'hlc', 'vhlc', 'vohlc'],
  waterfall: ['default'],
  funnel: ['default'],
  treemap: ['default'],
  sunburst: ['default'],
  histogram: ['histogram', 'pareto'],
  boxplot: ['default'],
  combo: ['default'],
  heatmap: ['default'],
  gauge: ['default'],
  map: ['world', 'us'],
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
const PALETTE_IDS = ['default', 'aqua', 'sunset', 'violet', 'forest'] as const

/**
 * Colours of the original palettes (also exported as PALETTES from options/common.ts).
 * Every one is the same eight hues in an order checked with the palette validator.
 */
export const PALETTE_COLORS: Record<PaletteId, readonly string[]> = {
  default: ['#257de0', '#f47230', '#00b894', '#f2a600', '#ee7fac', '#008a17', '#6a4ce2', '#ec4647'],
  aqua: ['#00b894', '#008a17', '#ee7fac', '#f2a600', '#257de0', '#f47230', '#6a4ce2', '#ec4647'],
  sunset: ['#f47230', '#257de0', '#f2a600', '#ee7fac', '#008a17', '#00b894', '#6a4ce2', '#ec4647'],
  violet: ['#6a4ce2', '#f47230', '#257de0', '#00b894', '#008a17', '#ee7fac', '#f2a600', '#ec4647'],
  forest: ['#008a17', '#00b894', '#257de0', '#f47230', '#6a4ce2', '#ee7fac', '#f2a600', '#ec4647'],
}
export type BinRule = 'auto' | 'scott' | 'count' | 'width'

export type DisplayUnits = 'none' | 'hundreds' | 'thousands' | 'millions' | 'billions'
export type TickMark = 'none' | 'out' | 'in' | 'cross'
export type MarkerSymbol = 'auto' | 'none' | 'circle' | 'square' | 'diamond' | 'triangle' | 'x' | 'plus' | 'dash'
export type LineDash = 'solid' | 'dash' | 'dot' | 'dashDot' | 'longDash'
export type LabelPosition = 'auto' | 'center' | 'insideEnd' | 'insideBase' | 'outsideEnd' | 'above' | 'below' | 'left' | 'right' | 'bestFit'

export const DISPLAY_UNIT_FACTORS: Record<DisplayUnits, number> = { none: 1, hundreds: 100, thousands: 1e3, millions: 1e6, billions: 1e9 }
export const DISPLAY_UNIT_LABELS: Record<DisplayUnits, string> = { none: 'None', hundreds: 'Hundreds', thousands: 'Thousands', millions: 'Millions', billions: 'Billions' }

export interface AxisSpec {
  title: string
  /** `null` lets the chart pick the bound from the data. */
  min: number | null
  max: number | null
  log: boolean
  /** Number format pattern (Excel syntax). `null` reuses the format of the first data cell. */
  format: string | null
  gridlines: boolean
  minorGridlines: boolean
  /** Where the other axis crosses this one, in this axis's values; `null` is automatic. */
  crossesAt: number | null
  reverse: boolean
  displayUnits: DisplayUnits
  majorTicks: TickMark
  minorTicks: TickMark
  logBase: number
  /** Label angle in degrees (−90…90); `null` is automatic. */
  labelRotation: number | null
  /** Category axis only: `auto` uses a time scale when the categories are dates. */
  kind: 'auto' | 'date' | 'text'
}

export interface TrendlineSpec {
  type: TrendType
  order: number
  period: number
  forward: number
  backward: number
  /** `null` fits the intercept. */
  intercept: number | null
  showEquation: boolean
  showR2: boolean
  /** Legend text; empty uses Excel's default ("Linear (Sales)"). */
  name: string
}

export interface ErrorBarSpec {
  type: ErrorBarType
  value: number
  direction: ErrorDirection
  cap: boolean
  /** Custom: `Sheet!A1:A9` references for the plus and minus amounts. */
  plus: string
  minus: string
}

export interface LabelSpec {
  value: boolean
  category: boolean
  series: boolean
  percent: boolean
  position: LabelPosition
  /** `null` follows the chart's label format. */
  format: string | null
}

/** A per-point override (Excel's c:dPt). */
export interface PointOverride {
  color?: string
  /** Pie slice pulled out, as a percentage of the radius. */
  explode?: number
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
  /** Per-series label settings; `labels` stays the on/off switch. */
  label?: LabelSpec
  marker?: { symbol: MarkerSymbol; size: number }
  lineWidth?: number
  dash?: LineDash
  /** Keyed by point index. */
  points?: Record<string, PointOverride>
  invertIfNegative?: boolean
  trendline?: TrendlineSpec
  errorBars?: { x?: ErrorBarSpec; y?: ErrorBarSpec }
  /** Shown in the chart but not listed in the legend. */
  legendHidden?: boolean
}

export interface FillSpec {
  /** `null` keeps the default. */
  fill: string | null
  border: string | null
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
  /**
   * Stock charts saved before the volume subtypes: also draw a trailing Volume column (in a panel
   * under the prices). New charts and charts whose type is changed have it off; the volume
   * subtypes (vhlc, vohlc) draw volume whatever it says.
   */
  volume: boolean
  /** Stock charts: candle colours (absent: Excel's hollow up / filled down in the theme's ink) and where volume goes. */
  stock?: StockOptions
  gaugeMin: number
  /** `null` picks a round maximum above the value. */
  gaugeMax: number | null
  /** Histogram bins: Excel's `(a, b]` (right-closed) or `[a, b)`. */
  binClosed: 'right' | 'left'
  /** Bars and columns: space between categories, % of a bar (Excel 0–500). */
  gapWidth: number
  /** Bars and columns: overlap of the series in a category, % (−100…100). */
  overlap: number
  /** Box plots: show the mean marker. */
  meanMarker: boolean
  /** Category names of waterfall totals; follow the data when rows move. */
  totalLabels: string[]
  /** Map charts: one-hue scale for magnitudes, or two hues around a midpoint. */
  mapScale: 'sequential' | 'diverging'
  /** Diverging midpoint; `null` is zero. */
  mapMid: number | null
  /**
   * Waterfall: colours and legend names of rises, falls and totals (a variance bridge says
   * Favourable / Unfavourable in blue / orange). Absent: the theme's colours and Increase / Decrease / Total.
   */
  waterfallSteps?: WaterfallSteps
}

export interface StockOptions {
  up?: string
  down?: string
  /** Volume columns on a secondary axis behind the prices (Excel), or in a panel under them. */
  volumeAxis?: 'secondary' | 'panel'
}

export type WaterfallStepKind = 'increase' | 'decrease' | 'total'
export type WaterfallSteps = Partial<Record<WaterfallStepKind, { color?: string; label?: string }>>

/** Excel's chart data table (c:dTable): the plotted values in a grid under the plot. */
export interface DataTableSpec {
  show: boolean
  horizontalBorders: boolean
  verticalBorders: boolean
  outline: boolean
  /** Legend-key swatch beside each series name; the table then stands in for the legend. */
  showLegendKeys: boolean
}

/** Chart types that can show a data table (Excel: column, bar, line, area and their combos). */
export const DATA_TABLE_TYPES: readonly ChartType[] = ['column', 'bar', 'line', 'area', 'combo']

export function supportsDataTable(type: ChartType): boolean {
  return DATA_TABLE_TYPES.includes(type)
}

/** Off, with Excel's "Data Table with Legend Keys" settings ready for when it is turned on. */
export function defaultDataTable(): DataTableSpec {
  return { show: false, horizontalBorders: true, verticalBorders: true, outline: true, showLegendKeys: true }
}

/** Whether a chart draws its data table: turned on, and a type that has one. */
export function dataTableShown(spec: Pick<ChartSpec, 'type' | 'dataTable'>): boolean {
  return spec.dataTable?.show === true && supportsDataTable(spec.type)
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
  /** `=Sheet1!A1`: the title follows that cell. Takes precedence over `title`. */
  titleRef: string | null
  chartArea: FillSpec
  plotArea: FillSpec
  /** Excel's data table under the plot; ignored by chart types that have none. */
  dataTable: DataTableSpec
  /** Further source ranges (Ctrl-selected), each adding its series to the first. */
  extraRanges: CellRange[]
  /**
   * Excel's "Show data in hidden rows and columns" (c:plotVisOnly="0"). Absent or
   * false: rows hidden by hand, by a filter or by a slicer are left out, as in Excel.
   */
  includeHidden?: boolean
  /**
   * The chart's style, with its values resolved (src/charts/styles/model.ts), so the chart looks
   * the same where the style is not installed. Absent: Classic with `palette`, following the app theme.
   */
  style?: ChartStyleRef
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
  return {
    title: '', min: null, max: null, log: false, format: null, gridlines: true, minorGridlines: false, crossesAt: null, reverse: false,
    displayUnits: 'none', majorTicks: 'none', minorTicks: 'none', logBase: 10, labelRotation: null, kind: 'auto',
  }
}

export function defaultTrendline(type: TrendType = 'linear'): TrendlineSpec {
  return { type, order: 2, period: 2, forward: 0, backward: 0, intercept: null, showEquation: false, showR2: false, name: '' }
}

export function defaultErrorBars(type: ErrorBarType = 'fixed'): ErrorBarSpec {
  return { type, value: type === 'percent' ? 5 : 1, direction: 'both', cap: true, plus: '', minus: '' }
}

export function defaultLabel(): LabelSpec {
  return { value: true, category: false, series: false, percent: false, position: 'auto', format: null }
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
    volume: false,
    gaugeMin: 0,
    gaugeMax: null,
    binClosed: 'right',
    gapWidth: 150,
    overlap: 0,
    meanMarker: true,
    totalLabels: [],
    mapScale: 'sequential',
    mapMid: null,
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
    titleRef: null,
    chartArea: { fill: null, border: null },
    plotArea: { fill: null, border: null },
    dataTable: defaultDataTable(),
    extraRanges: [],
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
    }
    // Stack groups only mean something on category charts.
    if (!['column', 'bar', 'line', 'area', 'combo'].includes(type)) delete kept.stack
    if (Object.keys(kept).length) series[key] = kept
  }
  // A stock subtype chosen now says whether there is volume; the old "volume if present" switch goes.
  const options = type === 'stock' && spec.options.volume ? { ...spec.options, volume: false } : spec.options
  return { ...spec, type, subtype: nextSubtype, series, options }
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
    minorGridlines: raw.minorGridlines === true,
    crossesAt: finite(raw.crossesAt) ? raw.crossesAt : null,
    reverse: raw.reverse === true,
    displayUnits: pick(raw.displayUnits, ['none', 'hundreds', 'thousands', 'millions', 'billions'] as const, 'none'),
    majorTicks: pick(raw.majorTicks, ['none', 'out', 'in', 'cross'] as const, fallback.majorTicks),
    minorTicks: pick(raw.minorTicks, ['none', 'out', 'in', 'cross'] as const, fallback.minorTicks),
    logBase: finite(raw.logBase) && raw.logBase >= 2 && raw.logBase <= 1000 ? raw.logBase : 10,
    labelRotation: finite(raw.labelRotation) ? Math.max(-90, Math.min(90, raw.labelRotation)) : null,
    kind: pick(raw.kind, ['auto', 'date', 'text'] as const, 'auto'),
  }
}

const TREND_TYPES = ['linear', 'exponential', 'logarithmic', 'polynomial', 'power', 'movingAverage'] as const
const ERROR_TYPES = ['fixed', 'percent', 'stddev', 'stderr', 'custom'] as const
const COLOR = /^#[0-9a-f]{6}$/i

export function migrateTrendline(raw: unknown): TrendlineSpec | undefined {
  if (!isObject(raw)) return undefined
  const type = pick<TrendType | null>(raw.type, TREND_TYPES, null)
  if (!type) return undefined
  const base = defaultTrendline(type)
  const int = (value: unknown, min: number, max: number, fallback: number) => (finite(value) ? Math.min(max, Math.max(min, Math.round(value))) : fallback)
  return {
    type,
    order: int(raw.order, 2, 6, base.order),
    period: int(raw.period, 2, 255, base.period),
    forward: finite(raw.forward) && raw.forward >= 0 ? raw.forward : 0,
    backward: finite(raw.backward) && raw.backward >= 0 ? raw.backward : 0,
    intercept: finite(raw.intercept) ? raw.intercept : null,
    showEquation: raw.showEquation === true,
    showR2: raw.showR2 === true,
    name: typeof raw.name === 'string' ? raw.name : '',
  }
}

export function migrateErrorBars(raw: unknown): ErrorBarSpec | undefined {
  if (!isObject(raw)) return undefined
  const type = pick<ErrorBarType | null>(raw.type, ERROR_TYPES, null)
  if (!type) return undefined
  return {
    type,
    value: finite(raw.value) ? Math.abs(raw.value) : defaultErrorBars(type).value,
    direction: pick(raw.direction, ['both', 'plus', 'minus'] as const, 'both'),
    cap: raw.cap !== false,
    plus: typeof raw.plus === 'string' ? raw.plus : '',
    minus: typeof raw.minus === 'string' ? raw.minus : '',
  }
}

function migrateLabel(raw: unknown): LabelSpec | undefined {
  if (!isObject(raw)) return undefined
  return {
    value: raw.value !== false,
    category: raw.category === true,
    series: raw.series === true,
    percent: raw.percent === true,
    position: pick(raw.position, ['auto', 'center', 'insideEnd', 'insideBase', 'outsideEnd', 'above', 'below', 'left', 'right', 'bestFit'] as const, 'auto'),
    format: typeof raw.format === 'string' && raw.format ? raw.format : null,
  }
}

function migrateFill(raw: unknown): FillSpec {
  const fill = isObject(raw) && typeof raw.fill === 'string' && COLOR.test(raw.fill) ? raw.fill : null
  const border = isObject(raw) && typeof raw.border === 'string' && COLOR.test(raw.border) ? raw.border : null
  return { fill, border }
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
    const label = migrateLabel(value.label)
    if (label) override.label = label
    if (isObject(value.marker)) {
      override.marker = {
        symbol: pick(value.marker.symbol, ['auto', 'none', 'circle', 'square', 'diamond', 'triangle', 'x', 'plus', 'dash'] as const, 'auto'),
        size: finite(value.marker.size) ? Math.min(72, Math.max(2, value.marker.size)) : 7,
      }
    }
    if (finite(value.lineWidth) && value.lineWidth > 0) override.lineWidth = Math.min(20, value.lineWidth)
    if (value.dash === 'solid' || value.dash === 'dash' || value.dash === 'dot' || value.dash === 'dashDot' || value.dash === 'longDash') override.dash = value.dash
    if (isObject(value.points)) {
      const points: Record<string, PointOverride> = {}
      for (const [index, point] of Object.entries(value.points)) {
        if (!/^\d+$/.test(index) || !isObject(point)) continue
        const next: PointOverride = {}
        if (typeof point.color === 'string' && COLOR.test(point.color)) next.color = point.color
        if (finite(point.explode) && point.explode > 0) next.explode = Math.min(400, point.explode)
        if (Object.keys(next).length) points[index] = next
      }
      if (Object.keys(points).length) override.points = points
    }
    if (typeof value.invertIfNegative === 'boolean') override.invertIfNegative = value.invertIfNegative
    const trendline = migrateTrendline(value.trendline)
    if (trendline) override.trendline = trendline
    if (isObject(value.errorBars)) {
      const x = migrateErrorBars(value.errorBars.x)
      const y = migrateErrorBars(value.errorBars.y)
      if (x || y) override.errorBars = { ...(x ? { x } : {}), ...(y ? { y } : {}) }
    }
    if (value.legendHidden === true) override.legendHidden = true
    if (Object.keys(override).length) series[key] = override
  }
  return series
}

/** The data table: an object, or the bare `true` of early version-2 files (off and unused then). */
function migrateDataTable(raw: unknown): DataTableSpec {
  const base = defaultDataTable()
  if (raw === true) return { ...base, show: true }
  if (!isObject(raw)) return base
  const flag = (value: unknown, fallback: boolean) => (typeof value === 'boolean' ? value : fallback)
  return {
    show: raw.show === true,
    horizontalBorders: flag(raw.horizontalBorders, base.horizontalBorders),
    verticalBorders: flag(raw.verticalBorders, base.verticalBorders),
    outline: flag(raw.outline, base.outline),
    showLegendKeys: flag(raw.showLegendKeys, base.showLegendKeys),
  }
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
  // The chart-wide linear trendline of scatter charts became a per-series trendline showing equation and R².
  1: (raw) => {
    const next: Json = { ...raw, version: 2 }
    const options = isObject(raw.options) ? { ...raw.options } : {}
    if (options.trendline === true && raw.type === 'scatter') {
      const series: Json = isObject(raw.series) ? { ...raw.series } : {}
      // Series count is not known here; 32 covers any chart (unknown indexes are ignored when drawing).
      for (let i = 0; i < 32; i++) {
        const key = String(i)
        series[key] = { ...(isObject(series[key]) ? series[key] as Json : {}), trendline: { ...defaultTrendline('linear'), showEquation: true, showR2: true } }
      }
      next.series = series
    }
    delete options.trendline
    next.options = options
    return next
  },
  // Chart styles: the palette picked before becomes the built-in Classic style with that palette.
  2: (raw) => {
    const next: Json = { ...raw, version: 3 }
    if (raw.style === undefined) {
      const id = pick(raw.palette, PALETTE_IDS, 'default')
      next.style = classicWithPalette(PALETTE_COLORS[id])
    }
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
      volume: typeof options.volume === 'boolean' ? options.volume : defaults.volume,
      gaugeMin: finite(options.gaugeMin) ? options.gaugeMin : defaults.gaugeMin,
      gaugeMax: finite(options.gaugeMax) ? options.gaugeMax : null,
      binClosed: options.binClosed === 'left' ? 'left' : 'right',
      gapWidth: finite(options.gapWidth) ? Math.min(500, Math.max(0, options.gapWidth)) : defaults.gapWidth,
      overlap: finite(options.overlap) ? Math.min(100, Math.max(-100, options.overlap)) : defaults.overlap,
      meanMarker: typeof options.meanMarker === 'boolean' ? options.meanMarker : defaults.meanMarker,
      totalLabels: Array.isArray(options.totalLabels) ? options.totalLabels.filter((v): v is string => typeof v === 'string') : [],
      mapScale: options.mapScale === 'diverging' ? 'diverging' : 'sequential',
      mapMid: finite(options.mapMid) ? options.mapMid : null,
      ...migrateWaterfallSteps(options.waterfallSteps),
      ...migrateStockOptions(options.stock),
    },
    titleRef: typeof raw.titleRef === 'string' && raw.titleRef.trim() ? raw.titleRef.trim() : null,
    chartArea: migrateFill(raw.chartArea),
    plotArea: migrateFill(raw.plotArea),
    dataTable: migrateDataTable(raw.dataTable),
    extraRanges: Array.isArray(raw.extraRanges) ? raw.extraRanges.map(migrateRange).filter((r): r is CellRange => r !== null) : [],
    ...(raw.includeHidden === true ? { includeHidden: true } : {}),
    ...styleOf(raw.style),
  }
}

function styleOf(raw: unknown): { style?: ChartStyleRef } {
  const style = readStyleRef(raw)
  return style ? { style } : {}
}

/** Stored stock chart options: safe CSS colours only. */
function migrateStockOptions(raw: unknown): { stock?: StockOptions } {
  if (!isObject(raw)) return {}
  const out: StockOptions = {}
  const up = safeCssColor(raw.up)
  const down = safeCssColor(raw.down)
  if (up) out.up = up
  if (down) out.down = down
  if (raw.volumeAxis === 'secondary' || raw.volumeAxis === 'panel') out.volumeAxis = raw.volumeAxis
  return Object.keys(out).length ? { stock: out } : {}
}

/** Stored waterfall step styles: safe CSS colours and short labels only. */
function migrateWaterfallSteps(raw: unknown): { waterfallSteps?: WaterfallSteps } {
  if (!isObject(raw)) return {}
  const out: WaterfallSteps = {}
  for (const kind of ['increase', 'decrease', 'total'] as const) {
    const step = raw[kind]
    if (!isObject(step)) continue
    const color = safeCssColor(step.color)
    const label = typeof step.label === 'string' && step.label.trim() ? step.label.trim().slice(0, 40) : null
    if (color || label) out[kind] = { ...(color ? { color } : {}), ...(label ? { label } : {}) }
  }
  return Object.keys(out).length ? { waterfallSteps: out } : {}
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
  'stock/vhlc': 'Volume-high-low-close',
  'stock/vohlc': 'Volume-open-high-low-close',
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
  'map/world': 'Filled map (countries)',
  'map/us': 'Filled map (US states)',
}

export function subtypeLabel(type: ChartType, subtype: string): string {
  return SUBTYPE_LABELS[`${type}/${subtype}`] ?? CHART_LABELS[type]
}
