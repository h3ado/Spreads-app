/**
 * Chart styles: the look of a chart, apart from its type and data. A style is a
 * palette, up/down colours, background, text colours, fonts, gridlines, line and
 * bar settings, legend position and an optional border.
 *
 * A chart stores the RESOLVED values of its style (`ChartSpec.style.values`), not
 * just a name, so a workbook looks the same on a computer that does not have the
 * user's own styles. This module is pure (no DOM, no chart library): built-in
 * styles, validation of stored or imported values, resolution against the app
 * theme ("Follow app theme") and applying a style to a spec.
 */

export type GridStyle = 'solid' | 'dashed' | 'none'
export type StyleLegend = 'top' | 'bottom' | 'right' | 'none'
export type TitleWeight = 'normal' | 'bold'

/** Fonts a chart can use: families every system already has (nothing is downloaded). */
export const CHART_FONTS = {
  system: { label: 'System', css: 'system-ui, -apple-system, "Segoe UI", Roboto, "Helvetica Neue", Arial, sans-serif', excel: 'Calibri' },
  arial: { label: 'Arial', css: 'Arial, "Helvetica Neue", Helvetica, sans-serif', excel: 'Arial' },
  helvetica: { label: 'Helvetica', css: '"Helvetica Neue", Helvetica, Arial, sans-serif', excel: 'Helvetica' },
  verdana: { label: 'Verdana', css: 'Verdana, Geneva, sans-serif', excel: 'Verdana' },
  tahoma: { label: 'Tahoma', css: 'Tahoma, Verdana, sans-serif', excel: 'Tahoma' },
  georgia: { label: 'Georgia', css: 'Georgia, "Times New Roman", serif', excel: 'Georgia' },
  times: { label: 'Times New Roman', css: '"Times New Roman", Times, serif', excel: 'Times New Roman' },
  mono: { label: 'Monospace', css: 'ui-monospace, Menlo, Consolas, "Courier New", monospace', excel: 'Consolas' },
} as const

export type ChartFont = keyof typeof CHART_FONTS
export const FONT_KEYS = Object.keys(CHART_FONTS) as ChartFont[]

export interface ChartStyleValues {
  /** Series colours in order: 6 to 10 `#rrggbb`. */
  palette: string[]
  /** Rises and falls: waterfall steps, stock candles, variance bridges. */
  up: string
  down: string
  background: string
  /** `null`: the plot area takes the background. */
  plotFill: string | null
  text: string
  title: string
  font: ChartFont
  titleSize: number
  titleWeight: TitleWeight
  axisLabelSize: number
  gridColor: string
  gridStyle: GridStyle
  axisLine: boolean
  lineWidth: number
  markers: boolean
  barRadius: number
  legend: StyleLegend
  border: boolean
}

/** What a chart stores. `followApp`: Night in the dark app themes, Terminal in Terminal. */
export interface ChartStyleRef {
  id: string
  values: ChartStyleValues
  followApp: boolean
}

export interface NamedStyle {
  id: string
  name: string
  values: ChartStyleValues
}

export const PALETTE_MIN = 6
export const PALETTE_MAX = 10
export const LIMITS = {
  titleSize: [9, 32],
  axisLabelSize: [7, 18],
  lineWidth: [0.5, 8],
  barRadius: [0, 16],
} as const

const CLASSIC: ChartStyleValues = {
  palette: ['#257de0', '#f47230', '#00b894', '#f2a600', '#ee7fac', '#008a17', '#6a4ce2', '#ec4647'],
  up: '#257de0',
  down: '#ec4647',
  background: '#ffffff',
  plotFill: null,
  text: '#666666',
  title: '#191919',
  font: 'system',
  titleSize: 14,
  titleWeight: 'bold',
  axisLabelSize: 11,
  gridColor: '#e7e7e7',
  gridStyle: 'solid',
  axisLine: true,
  lineWidth: 2,
  markers: false,
  barRadius: 2,
  legend: 'bottom',
  border: false,
}

/** Each Classic hue's step for a dark background (same hue, checked against #191919). */
const DARK_STEP: Record<string, string> = {
  '#257de0': '#338ced', '#f47230': '#e76624', '#00b894': '#00a888', '#f2a600': '#d28e05',
  '#ee7fac': '#e24d8b', '#008a17': '#0aac23', '#6a4ce2': '#9887ef', '#ec4647': '#eb6263',
}

export function darkStep(color: string): string {
  return DARK_STEP[color.toLowerCase()] ?? color
}

export const BUILT_IN_STYLES: readonly NamedStyle[] = [
  { id: 'classic', name: 'Classic', values: CLASSIC },
  {
    id: 'clean',
    name: 'Clean',
    values: {
      ...CLASSIC,
      palette: ['#3d6fb6', '#e3873b', '#4aa58c', '#c9a227', '#9b6bc2', '#d05b6b', '#5b9bd5', '#8a8f98'],
      up: '#4aa58c', down: '#d05b6b',
      text: '#7a7a7a', title: '#2b2b2b', titleWeight: 'normal', titleSize: 15,
      gridColor: '#efefef', axisLine: false, lineWidth: 2, barRadius: 3, legend: 'top',
    },
  },
  {
    id: 'ink',
    name: 'Ink',
    values: {
      ...CLASSIC,
      palette: ['#111111', '#6b6b6b', '#a3a3a3', '#3a3a3a', '#8a8a8a', '#c4c4c4', '#262626', '#555555'],
      up: '#111111', down: '#9a9a9a',
      text: '#333333', title: '#000000', font: 'georgia',
      gridColor: '#cfcfcf', gridStyle: 'dashed', lineWidth: 1.5, markers: true, barRadius: 0, border: true,
    },
  },
  {
    id: 'ocean',
    name: 'Ocean',
    values: {
      ...CLASSIC,
      palette: ['#0b5f8a', '#22a6b3', '#4f8fd6', '#0f8a7e', '#7cc6de', '#173f6b', '#5ec2a8', '#2e6fa8'],
      up: '#0f8a7e', down: '#d9534f',
      background: '#f7fbfd', text: '#4a6273', title: '#0f2f4a',
      gridColor: '#dde9f0', barRadius: 3,
    },
  },
  {
    id: 'earth',
    name: 'Earth',
    values: {
      ...CLASSIC,
      palette: ['#9c5b33', '#6f7f3a', '#c49a5a', '#7d4e57', '#4f6d6a', '#d1a06b', '#8a6d3b', '#b5704a'],
      up: '#6f7f3a', down: '#a8432f',
      background: '#fbf8f3', text: '#6b5a4a', title: '#3d2f22', font: 'georgia',
      gridColor: '#e9e0d3', barRadius: 1,
    },
  },
  {
    id: 'contrast',
    name: 'High contrast',
    values: {
      ...CLASSIC,
      palette: ['#0046ad', '#d55e00', '#000000', '#007a5a', '#b3006b', '#6a3d9a', '#8a6100', '#005f87'],
      up: '#006b1f', down: '#b00020',
      text: '#000000', title: '#000000', titleSize: 16, axisLabelSize: 13,
      gridColor: '#8c8c8c', lineWidth: 3, markers: true, barRadius: 0, border: true,
    },
  },
  {
    id: 'night',
    name: 'Night',
    values: {
      ...CLASSIC,
      palette: CLASSIC.palette.map(darkStep),
      up: '#338ced', down: '#eb6263',
      background: '#191919', text: '#9c9c9c', title: '#efefef',
      gridColor: '#303030',
    },
  },
  {
    id: 'terminal',
    name: 'Terminal',
    values: {
      ...CLASSIC,
      palette: ['#ff8c1a', '#f2f2f2', '#8c8c8c', '#ffb866', '#c7c7c7', '#cc6a00', '#5e5e5e', '#ffd6a3'],
      up: '#21c45d', down: '#ff4136',
      background: '#000000', text: '#b0b0b0', title: '#ffffff', font: 'mono',
      titleSize: 13, gridColor: '#262626', gridStyle: 'dashed', lineWidth: 1.5, barRadius: 0, legend: 'top',
    },
  },
]

export function builtInStyle(id: string): NamedStyle | undefined {
  return BUILT_IN_STYLES.find((style) => style.id === id)
}

export function isBuiltInId(id: string): boolean {
  return BUILT_IN_STYLES.some((style) => style.id === id)
}

export function cloneValues(values: ChartStyleValues): ChartStyleValues {
  return { ...values, palette: [...values.palette] }
}

/** Classic with one of the original palettes (how version-2 charts are read). */
export function classicWithPalette(palette: readonly string[]): ChartStyleRef {
  return { id: 'classic', values: { ...cloneValues(CLASSIC), palette: [...palette] }, followApp: true }
}

// ------------------------------------------------------------------ validation

type Json = Record<string, unknown>
const isObject = (value: unknown): value is Json => typeof value === 'object' && value !== null && !Array.isArray(value)
const HEX = /^#[0-9a-f]{6}$/i

export function isHex(value: unknown): value is string {
  return typeof value === 'string' && HEX.test(value)
}

/**
 * Reads style values. `strict` (imported files): every field present must be valid,
 * or the whole style is refused (`null`); missing fields take Classic's value.
 * Not strict (stored in a workbook): an invalid field takes Classic's value.
 * Unknown fields are dropped either way.
 */
export function readStyleValues(raw: unknown, strict = false): ChartStyleValues | null {
  if (!isObject(raw)) return null
  const base = CLASSIC
  let bad = false
  const field = <T>(key: keyof ChartStyleValues, ok: (value: unknown) => boolean, fallback: T): T => {
    const value = raw[key]
    if (value === undefined) return fallback
    if (ok(value)) return value as T
    bad = true
    return fallback
  }
  const color = (key: keyof ChartStyleValues) => field<string>(key, isHex, base[key] as string).toLowerCase()
  const number = (key: keyof typeof LIMITS) => {
    const [min, max] = LIMITS[key]
    return field<number>(key, (v) => typeof v === 'number' && Number.isFinite(v) && v >= min && v <= max, base[key])
  }
  const oneOf = <T extends string>(key: keyof ChartStyleValues, allowed: readonly T[]) => field<T>(key, (v) => allowed.includes(v as T), base[key] as T)
  const flag = (key: keyof ChartStyleValues) => field<boolean>(key, (v) => typeof v === 'boolean', base[key] as boolean)

  let palette = [...base.palette]
  if (raw.palette !== undefined) {
    const list = raw.palette
    if (Array.isArray(list) && list.length >= PALETTE_MIN && list.length <= PALETTE_MAX && list.every(isHex)) palette = list.map((c) => (c as string).toLowerCase())
    else bad = true
  }
  let plotFill: string | null = base.plotFill
  if (raw.plotFill !== undefined) {
    if (raw.plotFill === null) plotFill = null
    else if (isHex(raw.plotFill)) plotFill = raw.plotFill.toLowerCase()
    else bad = true
  }
  const values: ChartStyleValues = {
    palette,
    up: color('up'),
    down: color('down'),
    background: color('background'),
    plotFill,
    text: color('text'),
    title: color('title'),
    font: oneOf('font', FONT_KEYS),
    titleSize: number('titleSize'),
    titleWeight: oneOf('titleWeight', ['normal', 'bold'] as const),
    axisLabelSize: number('axisLabelSize'),
    gridColor: color('gridColor'),
    gridStyle: oneOf('gridStyle', ['solid', 'dashed', 'none'] as const),
    axisLine: flag('axisLine'),
    lineWidth: number('lineWidth'),
    markers: flag('markers'),
    barRadius: number('barRadius'),
    legend: oneOf('legend', ['top', 'bottom', 'right', 'none'] as const),
    border: flag('border'),
  }
  return strict && bad ? null : values
}

const STYLE_ID = /^[a-z0-9][a-z0-9_-]{0,63}$/i

/** A chart's stored style; `undefined` when absent or unreadable (the chart then draws Classic). */
export function readStyleRef(raw: unknown): ChartStyleRef | undefined {
  if (!isObject(raw)) return undefined
  const values = readStyleValues(raw.values)
  if (!values) return undefined
  const id = typeof raw.id === 'string' && STYLE_ID.test(raw.id) ? raw.id : 'custom'
  return { id, values, followApp: raw.followApp === true }
}

/** A style name as typed or imported: no control characters, trimmed, at most 60 characters. */
export function cleanName(raw: unknown): string {
  if (typeof raw !== 'string') return ''
  // eslint-disable-next-line no-control-regex
  return raw.replace(/[\u0000-\u001f\u007f]/g, '').trim().slice(0, 60)
}

// ------------------------------------------------------------------ resolution

export type AppVariant = 'blackout' | 'paper' | 'stealth' | 'terminal' | null

export interface Appearance {
  scheme: 'light' | 'dark'
  variant: AppVariant
}

export interface ResolvedStyle {
  id: string
  values: ChartStyleValues
}

/** The style a chart is drawn with now. Absent style: Classic (with the spec's palette) following the app. */
export function resolveStyle(style: ChartStyleRef | undefined, fallbackPalette: readonly string[], appearance: Appearance): ResolvedStyle {
  const own = style ?? classicWithPalette(fallbackPalette)
  if (own.followApp) {
    if (appearance.variant === 'terminal') return { id: 'terminal', values: builtInStyle('terminal')!.values }
    if (appearance.scheme === 'dark') {
      const night = builtInStyle('night')!.values
      // The chart keeps its own colours, stepped for the dark background.
      return { id: 'night', values: { ...night, palette: own.values.palette.map(darkStep) } }
    }
  }
  return { id: own.id, values: own.values }
}

/** Relative luminance of `#rrggbb` (0 black … 1 white). */
export function luminance(hex: string): number {
  const channel = (offset: number) => {
    const value = parseInt(hex.slice(offset, offset + 2), 16) / 255
    return value <= 0.03928 ? value / 12.92 : ((value + 0.055) / 1.055) ** 2.4
  }
  return 0.2126 * channel(1) + 0.7152 * channel(3) + 0.0722 * channel(5)
}

export function isDarkColor(hex: string): boolean {
  return luminance(hex) < 0.2
}

// ------------------------------------------------------------------ applying

/** The look parts of a chart spec a style touches. */
export interface StyleTarget {
  style?: ChartStyleRef
  legend: { show: 'auto' | boolean; position: 'top' | 'bottom' | 'left' | 'right' }
  chartArea: { fill: string | null; border: string | null }
  plotArea: { fill: string | null; border: string | null }
}

/**
 * A spec with a style applied: the style's values are copied in, the legend takes
 * the style's position, and chart/plot fills picked by hand give way to the
 * style. Data, type, titles, axes and series settings are left alone.
 */
export function applyStyle<T extends StyleTarget>(spec: T, style: { id: string; values: ChartStyleValues }, followApp = false): T {
  const legend = style.values.legend === 'none'
    ? { ...spec.legend, show: false as const }
    : { show: spec.legend.show === false ? 'auto' as const : spec.legend.show, position: style.values.legend }
  return {
    ...spec,
    style: { id: style.id, values: cloneValues(style.values), followApp },
    legend,
    chartArea: { fill: null, border: null },
    plotArea: { fill: null, border: null },
  }
}
