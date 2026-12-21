/**
 * Shared pieces of every chart option: the colour system, chrome (title,
 * legend, tooltip, axes) and layout arithmetic. Builders are pure functions
 * from a spec and a table to a plain ECharts option object.
 */
import type { ChartTable, TableSeries } from '../data'
import { pointCount } from '../data'
import { axisFormatter, formatValue } from '../format'
import {
  type Appearance, type AppVariant, CHART_FONTS, type ChartStyleValues, isDarkColor, resolveStyle, type ResolvedStyle,
} from '../styles/model'
import { type AxisSpec, type ChartSpec, DISPLAY_UNIT_FACTORS, DISPLAY_UNIT_LABELS, PALETTE_COLORS, type PaletteId, type SeriesOverride } from '../model'

export type Dict = Record<string, unknown>

export interface SeriesOption extends Dict {
  type: string
  name?: string
  data?: unknown[]
}

export interface ChartOption extends Dict {
  series: SeriesOption[]
}

/**
 * Categorical palettes. Every one is the same eight hues in an order that was
 * checked with the palette validator: adjacent slots stay apart under protan and
 * deutan simulation (worst pair ΔE ≥ 11.8) and in normal vision (ΔE ≥ 20).
 * The order is the colour-blind safety mechanism, so slots are assigned in
 * sequence and never shuffled.
 */
export const PALETTES: Record<PaletteId, readonly string[]> = PALETTE_COLORS

export const PALETTE_LABELS: Record<PaletteId, string> = {
  default: 'Classic',
  aqua: 'Aqua',
  sunset: 'Sunset',
  violet: 'Violet',
  forest: 'Forest',
}

/** One-hue ramp, light to dark, for magnitude (heatmaps) and ordered stages (funnels). */
export const SEQUENTIAL = ['#cce3fd', '#b6d5f8', '#9dc8f7', '#84b9f3', '#6aabf1', '#519ced', '#338ced', '#257de0', '#2370cd', '#1b64be', '#1757ac', '#0f4a96', '#0e3d7e']

export type ChartTheme = 'light' | 'dark'

interface ThemeTokens {
  mode: ChartTheme
  surface: string
  ink: string
  inkSecondary: string
  grid: string
  axis: string
  /** Hairline ring of a tooltip or popover. */
  border: string
  /** Hover band behind a category. */
  wash: string
  /** Rise and fall: a warm/cool pair that stays distinct for colour-blind readers (ΔE 23 under protan). */
  increase: string
  decrease: string
  total: string
  font: string
}

const FONT = 'system-ui, -apple-system, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif'

/** Chrome and ink per mode (the dataviz reference palette: light and dark are each selected, not flipped). */
export const THEMES: Record<ChartTheme, ThemeTokens> = {
  light: {
    mode: 'light', surface: '#ffffff', ink: '#191919', inkSecondary: '#666666', grid: '#e7e7e7', axis: '#c2c2c2',
    border: 'rgba(11,11,11,0.10)', wash: 'rgba(11,11,11,0.04)', increase: '#257de0', decrease: '#ec4647', total: '#7d848f', font: FONT,
  },
  dark: {
    mode: 'dark', surface: '#191919', ink: '#efefef', inkSecondary: '#9c9c9c', grid: '#303030', axis: '#474747',
    border: 'rgba(255,255,255,0.10)', wash: 'rgba(255,255,255,0.06)', increase: '#338ced', decrease: '#eb6263', total: '#8f96a1', font: FONT,
  },
}

/**
 * The tokens charts are built with. One object for the whole app, switched in
 * place by `setChartTheme`, so every builder reads the current mode.
 */
export const THEME: ThemeTokens = { ...THEMES.light }

/** Each light palette hue and its step for the dark surface (same hue, validated against #191919). */
export const DARK_STEPS: Record<string, string> = {
  '#257de0': '#338ced', '#f47230': '#e76624', '#00b894': '#00a888', '#f2a600': '#d28e05',
  '#ee7fac': '#e24d8b', '#008a17': '#0aac23', '#6a4ce2': '#9887ef', '#ec4647': '#eb6263',
}

export function setChartTheme(mode: ChartTheme): void {
  Object.assign(THEME, THEMES[mode])
}

/** The app's theme variant (Terminal, Blackout…), for charts that follow the app theme. */
let appVariant: AppVariant = null

export function setChartVariant(variant: AppVariant): void {
  appVariant = variant
}

/** What "Follow app theme" follows: the chart mode set by the controller and the app's variant. */
export function currentAppearance(): Appearance {
  return { scheme: THEME.mode, variant: appVariant }
}

/**
 * Style settings the builders read while a chart is built (see withStyle). Outside a
 * build they hold Classic's values, so a builder called on its own draws as before.
 */
export interface StyleTokens {
  id: string
  palette: readonly string[] | null
  titleColor: string
  titleSize: number
  titleWeight: number
  axisLabelSize: number
  lineWidth: number
  markers: boolean
  barRadius: number
  /** Stock candles in the style's up/down colours (otherwise Excel's hollow/filled in ink). */
  candles: boolean
  values: ChartStyleValues | null
}

const CLASSIC_TOKENS: StyleTokens = {
  id: 'classic', palette: null, titleColor: '', titleSize: 14, titleWeight: 600, axisLabelSize: 11, lineWidth: 2, markers: false, barRadius: 2, candles: false, values: null,
}

export const STYLE: StyleTokens = { ...CLASSIC_TOKENS }

/** A colour part-way to another (both `#rrggbb`). */
function blend(from: string, to: string, amount: number): string {
  const channel = (offset: number) => {
    const a = parseInt(from.slice(offset, offset + 2), 16)
    const b = parseInt(to.slice(offset, offset + 2), 16)
    return Math.round(a + (b - a) * amount).toString(16).padStart(2, '0')
  }
  return `#${channel(1)}${channel(3)}${channel(5)}`
}

/**
 * Runs `build` with the theme tokens and style settings of a chart style, then puts
 * the previous ones back. Builders are synchronous, so the swap is invisible outside.
 */
export function withStyle<T>(style: ResolvedStyle, build: () => T): T {
  const savedTheme = { ...THEME }
  const savedStyle = { ...STYLE }
  const v = style.values
  const mode: ChartTheme = isDarkColor(v.background) ? 'dark' : 'light'
  const base = THEMES[mode]
  Object.assign(THEME, {
    mode,
    surface: v.background,
    ink: v.title,
    inkSecondary: v.text,
    grid: v.gridColor,
    axis: blend(v.gridColor, v.text, mode === 'dark' ? 0.21 : 0.29),
    border: base.border,
    wash: base.wash,
    increase: v.up,
    decrease: v.down,
    total: base.total,
    font: CHART_FONTS[v.font]?.css ?? FONT,
  })
  Object.assign(STYLE, {
    id: style.id,
    palette: v.palette,
    titleColor: v.title,
    titleSize: v.titleSize,
    titleWeight: v.titleWeight === 'bold' ? 600 : 400,
    axisLabelSize: v.axisLabelSize,
    lineWidth: v.lineWidth,
    markers: v.markers,
    barRadius: v.barRadius,
    candles: style.id !== 'classic' && style.id !== 'night',
    values: v,
  } satisfies StyleTokens)
  try {
    return build()
  } finally {
    Object.assign(THEME, savedTheme)
    Object.assign(STYLE, savedStyle)
  }
}

/** The style a spec is drawn with now (its own, or Night/Terminal when it follows the app theme). */
export function styleOfSpec(spec: Pick<ChartSpec, 'style' | 'palette'>, appearance: Appearance = currentAppearance()): ResolvedStyle {
  return resolveStyle(spec.style, PALETTES[spec.palette] ?? PALETTES.default, appearance)
}

/** The style a spec is exported with: its own values, whatever the app theme. */
export function exportStyleOf(spec: Pick<ChartSpec, 'style' | 'palette'>): ResolvedStyle {
  return resolveStyle(spec.style, PALETTES[spec.palette] ?? PALETTES.default, { scheme: 'light', variant: null })
}

/** A palette hue as drawn in the current mode. User-picked colours are kept as they are. */
export function themed(color: string): string {
  return THEME.mode === 'dark' ? DARK_STEPS[color.toLowerCase()] ?? color : color
}

/** Above this many points charts turn off animation and symbols and let ECharts sample. */
export const LARGE_THRESHOLD = 5000

/** Blends a colour toward white (`target` 255) or black (0). */
export function mix(hex: string, target: number, amount: number): string {
  const channel = (offset: number) => {
    const value = parseInt(hex.slice(offset, offset + 2), 16)
    return Math.round(value + (target - value) * amount).toString(16).padStart(2, '0')
  }
  return `#${channel(1)}${channel(3)}${channel(5)}`
}

/**
 * Colour of a palette slot. Past the eighth slot the hues repeat, lighter on the
 * first lap and darker on the second, so a ninth series is still distinguishable
 * from the first in the legend.
 */
export function paletteColor(palette: PaletteId, index: number): string {
  // Inside a styled build the style's palette is used as it is (it is already right for its background).
  if (STYLE.palette) return lapColor(STYLE.palette, index, false)
  return lapColor(PALETTES[palette] ?? PALETTES.default, index, true)
}

function lapColor(colors: readonly string[], index: number, theme: boolean): string {
  const base = colors[index % colors.length]
  const lap = Math.floor(index / colors.length) % 3
  const hue = theme ? themed(base) : base
  return lap === 0 ? hue : lap === 1 ? mix(hue, 255, 0.45) : mix(hue, 0, 0.35)
}

export function seriesOverride(spec: ChartSpec, index: number): SeriesOverride {
  return spec.series[String(index)] ?? {}
}

export function seriesColor(spec: ChartSpec, index: number): string {
  const own = seriesOverride(spec, index).color
  if (own) return own
  // Outside a build (editor swatches, Excel export) a styled chart's colours are its style's palette.
  if (!STYLE.palette && spec.style) return lapColor(spec.style.values.palette, index, false)
  return paletteColor(spec.palette, index)
}

export function seriesName(spec: ChartSpec, series: TableSeries): string {
  return seriesOverride(spec, series.index).name || series.name
}

/** Series the user has not hidden. */
export function visibleSeries(spec: ChartSpec, table: ChartTable): TableSeries[] {
  return table.series.filter((series) => !seriesOverride(spec, series.index).hidden)
}

/** Black or white, whichever reads better on the fill. */
export function inkOn(fill: string): string {
  const channel = (offset: number) => {
    const value = parseInt(fill.slice(offset, offset + 2), 16) / 255
    return value <= 0.03928 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4
  }
  const luminance = 0.2126 * channel(1) + 0.7152 * channel(3) + 0.0722 * channel(5)
  return luminance > 0.45 ? '#0b0b0b' : '#ffffff'
}

export function isLarge(table: ChartTable): boolean {
  return pointCount(table) > LARGE_THRESHOLD
}

/** The chart's title: the user's text, or the series name when there is exactly one series. */
export function resolveTitle(spec: ChartSpec, table: ChartTable): string {
  if (spec.title !== null) return spec.title
  const shown = visibleSeries(spec, table)
  if (shown.length !== 1 || !table.hasHeaders) return ''
  const name = seriesName(spec, shown[0])
  return /^Series \d+$/.test(name) ? '' : name
}

/** Pixel size of the chart box. Builders use it for layout decisions that depend on room. */
export interface Env {
  width: number
  height: number
  /** Numbers of the ranges the spec refers to (custom error bars), read by the controller. */
  refs?: Record<string, Array<number | null>>
  /** Text of the title cell when the title is linked to one (`titleRef`). */
  linkedTitle?: string
  /** Map charts: region lookup of the loaded map, or why it could not load. */
  regions?: ReadonlyMap<string, string>
  mapError?: string
  /** Draw with this style instead of the spec's own (previews, export pictures). */
  style?: ResolvedStyle
}

export const DEFAULT_ENV: Env = { width: 480, height: 300 }

export interface Frame {
  title: Dict | undefined
  legend: Dict | undefined
  /** Space left for the plot, in pixels from each edge of the chart. */
  box: { top: number; right: number; bottom: number; left: number }
}

/**
 * Title and legend, and the room they leave for the plot. Layout is done in
 * pixels here so the plot never slides under the title or a legend.
 */
export function frame(spec: ChartSpec, table: ChartTable, legendItems: string[], showLegendByDefault: boolean, env: Env = DEFAULT_ENV): Frame {
  const text = resolveTitle(spec, table)
  const box = { top: 16, right: 20, bottom: 14, left: 16 }
  let title: Dict | undefined
  if (text || spec.subtitle) {
    title = {
      text,
      subtext: spec.subtitle,
      left: 16,
      top: 10,
      itemGap: 4,
      textStyle: { color: STYLE.titleColor || THEME.ink, fontSize: STYLE.titleSize, fontWeight: STYLE.titleWeight, fontFamily: THEME.font, overflow: 'truncate', width: Math.max(80, env.width - 32) },
      subtextStyle: { color: THEME.inkSecondary, fontSize: 12, fontFamily: THEME.font },
    }
    box.top = 14 + (text ? STYLE.titleSize + 8 : 0) + (spec.subtitle ? 18 : 0) + 8
  }

  const show = spec.legend.show === 'auto' ? showLegendByDefault : spec.legend.show
  let legend: Dict | undefined
  if (show && legendItems.length) {
    const { position } = spec.legend
    const vertical = position === 'left' || position === 'right'
    legend = {
      // A scrolling legend pages instead of spilling over the plot when there are many entries.
      type: 'scroll',
      orient: vertical ? 'vertical' : 'horizontal',
      icon: 'roundRect',
      itemWidth: 10,
      itemHeight: 10,
      itemGap: vertical ? 8 : 14,
      textStyle: { color: THEME.inkSecondary, fontSize: 12, fontFamily: THEME.font, overflow: 'truncate', width: vertical ? 96 : 160 },
      pageIconSize: 10,
      pageTextStyle: { color: THEME.inkSecondary, fontSize: 11 },
      data: legendItems,
    }
    if (position === 'bottom') {
      Object.assign(legend, { bottom: 8, left: 'center' })
      box.bottom = 40
    } else if (position === 'top') {
      Object.assign(legend, { top: box.top - 4, left: 16 })
      box.top += 26
    } else if (position === 'left') {
      Object.assign(legend, { left: 12, top: 'middle' })
      box.left = 136
    } else {
      Object.assign(legend, { right: 12, top: 'middle' })
      box.right = 136
    }
  }
  return { title, legend, box }
}

export function baseOption(table: ChartTable): Dict {
  const large = isLarge(table)
  return {
    backgroundColor: 'transparent',
    textStyle: { fontFamily: THEME.font, color: THEME.inkSecondary },
    // Drawing tens of thousands of points frame by frame is what makes big charts feel slow.
    animation: !large,
    animationDuration: 300,
    animationDurationUpdate: 200,
  }
}

export function tooltipBase(trigger: 'axis' | 'item'): Dict {
  return {
    trigger,
    // The chart is a small floating box: keep the tooltip inside it instead of clipping at its edge.
    confine: true,
    backgroundColor: THEME.surface,
    borderColor: THEME.border,
    borderWidth: 1,
    padding: [8, 10],
    textStyle: { color: THEME.ink, fontSize: 12, fontFamily: THEME.font },
    extraCssText: 'box-shadow: 0 4px 16px rgba(11,11,11,0.12); border-radius: 6px;',
  }
}

/** Width left for a horizontal category axis once the value-axis labels have taken their share. */
export function axisRoom(env: Env, box: Frame['box']): number {
  return env.width - box.left - box.right - 44
}

export function gridOf(box: Frame['box']): Dict {
  // Axis labels and names are measured into the box, so long labels never fall off the edge.
  return { ...box, outerBoundsMode: 'same', outerBoundsContain: 'all' }
}

// Functions, not constants: the theme can change between builds (dark mode).
const axisLabelStyle = () => ({ color: THEME.inkSecondary, fontSize: STYLE.axisLabelSize, fontFamily: THEME.font })
const axisNameStyle = () => ({ color: THEME.inkSecondary, fontSize: 12, fontFamily: THEME.font })

export interface CategoryAxisInit {
  labels: string[]
  axis: AxisSpec
  /** Horizontal bars list categories top to bottom. */
  vertical?: boolean
  boundaryGap?: boolean
  /** Pixels available along the axis. With it, labels too long for their slot are slanted instead of dropped. */
  room?: number
}

/** Rough width of axis label text at 11px. */
const CHAR_WIDTH = 6.2

/**
 * Long labels on a short axis: slant them so every category keeps its name.
 * When even slanted labels would collide (too many categories) the axis thins
 * them instead, which it does on its own.
 */
export function shouldSlant(labels: ReadonlyArray<string>, room: number | undefined): boolean {
  if (!room || labels.length < 2 || labels.length > 60) return false
  const slot = room / labels.length
  const longest = labels.reduce((max, label) => Math.max(max, label.length), 0)
  return longest * CHAR_WIDTH > slot - 6 && slot >= 18
}

export function categoryAxis({ labels, axis, vertical = false, boundaryGap = true, room }: CategoryAxisInit): Dict {
  const slant = !vertical && axis.labelRotation === null && shouldSlant(labels, room)
  const rotate = axis.labelRotation ?? (slant ? 35 : 0)
  const ticks = axisTicks(axis)
  return {
    type: 'category',
    data: labels,
    boundaryGap,
    // Bars list top to bottom; "categories in reverse order" flips that, as in Excel.
    inverse: vertical !== axis.reverse,
    name: axis.title || undefined,
    nameLocation: 'middle',
    nameGap: vertical ? 12 : rotate ? 12 : 30,
    nameTextStyle: axisNameStyle(),
    axisLine: { lineStyle: { color: THEME.axis } },
    axisTick: { ...ticks.axisTick, alignWithLabel: true },
    // Labels that would collide are thinned by the axis rather than drawn on top of each other.
    axisLabel: {
      ...axisLabelStyle(),
      hideOverlap: true,
      interval: rotate ? 0 : 'auto',
      rotate,
      width: vertical ? 120 : rotate ? 96 : undefined,
      overflow: 'truncate',
    },
    splitLine: { show: axis.gridlines, lineStyle: { color: THEME.grid } },
  }
}

/** Tick marks and minor gridlines of an axis (all off unless asked for). */
export function axisTicks(axis: AxisSpec): Dict & { axisTick: Dict } {
  const major = axis.majorTicks ?? 'none'
  const minor = axis.minorTicks ?? 'none'
  return {
    axisTick: { show: major !== 'none', inside: major === 'in', length: major === 'cross' ? 8 : 4, lineStyle: { color: THEME.axis } },
    minorTick: { show: minor !== 'none' || axis.minorGridlines === true, splitNumber: 5, length: minor === 'none' ? 0 : 3, lineStyle: { color: THEME.axis } },
    minorSplitLine: { show: axis.minorGridlines === true, lineStyle: { color: THEME.grid, opacity: 0.6 } },
  }
}

export interface ValueAxisInit {
  axis: AxisSpec
  /** Number format of the plotted series, used when the axis has none of its own. */
  format: string | null
  maxAbs: number
  horizontal?: boolean
  secondary?: boolean
  percent?: boolean
  /** Fit the axis to the data instead of always including zero (lines and scatters). */
  fit?: boolean
}

export function valueAxis({ axis, format, maxAbs, horizontal = false, secondary = false, percent = false, fit = false }: ValueAxisInit): Dict {
  const factor = DISPLAY_UNIT_FACTORS[axis.displayUnits ?? 'none'] ?? 1
  const base = percent ? (value: number) => `${value}%` : axisFormatter(axis.format ?? format, maxAbs / factor)
  // Display units divide the labels only; the data keeps its own values.
  const formatter = factor === 1 ? base : (value: number) => base(value / factor)
  const unitLabel = factor === 1 ? '' : DISPLAY_UNIT_LABELS[axis.displayUnits]
  const name = [axis.title, unitLabel && (axis.title ? `(${unitLabel})` : unitLabel)].filter(Boolean).join(' ')
  return {
    type: axis.log ? 'log' : 'value',
    logBase: axis.log ? axis.logBase ?? 10 : undefined,
    // A log axis cannot start at zero or below; let it pick its own floor unless told otherwise.
    min: axis.min ?? (percent ? 0 : undefined),
    max: axis.max ?? (percent ? 100 : undefined),
    inverse: axis.reverse === true || undefined,
    scale: fit,
    name: name || undefined,
    nameLocation: 'middle',
    nameGap: horizontal ? 30 : 12,
    nameRotate: horizontal ? 0 : secondary ? -90 : 90,
    nameTextStyle: axisNameStyle(),
    position: secondary ? (horizontal ? 'top' : 'right') : undefined,
    axisLine: { show: false },
    ...axisTicks(axis),
    axisLabel: { ...axisLabelStyle(), hideOverlap: true, formatter, rotate: axis.labelRotation ?? 0 },
    splitLine: { show: axis.gridlines, lineStyle: { color: THEME.grid } },
  }
}

export function maxAbsOf(series: ReadonlyArray<{ values: ReadonlyArray<number | null> }>): number {
  let max = 0
  for (const { values } of series) {
    for (const value of values) {
      if (value !== null && Math.abs(value) > max) max = Math.abs(value)
    }
  }
  return max
}

/** Format used for values in labels and tooltips: the chart's label format, the axis format, then the cell format. */
export function valueFormat(spec: ChartSpec, series: TableSeries | undefined, axis: AxisSpec = spec.axes.y): string | null {
  return spec.labelFormat ?? axis.format ?? series?.format ?? null
}

export function formatWith(pattern: string | null): (value: unknown) => string {
  return (value) => (typeof value === 'number' ? formatValue(value, pattern) : value === null || value === undefined ? '' : String(value))
}

export function escapeHtml(text: string): string {
  return text.replace(/[&<>"']/g, (char) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[char] as string))
}

/** A coloured dot for tooltip rows: identity comes from the mark beside the text, never coloured text. */
export function swatch(color: string): string {
  return `<span style="display:inline-block;width:8px;height:8px;border-radius:50%;background:${color};margin-right:6px;"></span>`
}

export function tooltipRow(color: string | null, label: string, value: string): string {
  return `<div style="display:flex;align-items:center;justify-content:space-between;gap:16px;">`
    + `<span>${color ? swatch(color) : ''}${escapeHtml(label)}</span>`
    + `<span style="font-weight:600;font-variant-numeric:tabular-nums;">${escapeHtml(value)}</span></div>`
}

export function tooltipTitle(text: string): string {
  return text ? `<div style="color:${THEME.inkSecondary};margin-bottom:4px;">${escapeHtml(text)}</div>` : ''
}

/** Shown in place of a plot when the data cannot make this kind of chart. */
export function emptyOption(message: string): ChartOption {
  return {
    backgroundColor: 'transparent',
    title: {
      text: message,
      left: 'center',
      top: 'middle',
      textStyle: { color: THEME.inkSecondary, fontSize: 13, fontWeight: 400, fontFamily: THEME.font, overflow: 'break', width: 260 },
    },
    series: [],
  }
}

export function dataLabel(show: boolean, pattern: string | null, extra: Dict = {}): Dict {
  return {
    show,
    color: THEME.inkSecondary,
    fontSize: 11,
    fontFamily: THEME.font,
    formatter: (params: { value: unknown }) => {
      const value = Array.isArray(params.value) ? params.value[params.value.length - 1] : params.value
      return typeof value === 'number' ? formatValue(value, pattern) : ''
    },
    ...extra,
  }
}
