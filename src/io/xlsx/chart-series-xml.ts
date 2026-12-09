/**
 * Per-series and per-point chart details in DrawingML chart XML, both ways:
 * trendlines (`c:trendline`), error bars (`c:errBars`), data points (`c:dPt`),
 * per-series data labels (`c:dLbls`), markers (`c:marker`) and line width and
 * dash (`a:ln`), plus the axis extras (tick marks, display units, crossing,
 * reverse order, log base, label rotation). Used by charts-export.ts and
 * charts-import.ts; pure string building and DOM reading.
 */
import {
  type AxisSpec, defaultLabel, type DisplayUnits, type ErrorBarSpec, type LabelPosition, type LabelSpec, type LineDash,
  type MarkerSymbol, type PointOverride, type SeriesOverride, type TickMark, type TrendlineSpec,
} from '../../charts/model'
import type { TrendType } from '../../charts/trend'
import { colorOut } from './styles'
import { attr, boolAttr, child, children, numAttr, text, val } from './xml'

/** One pixel at 96 dpi in EMU (DrawingML line widths). */
export const EMU_PER_PX = 9525

function hex(color: string): string {
  return (colorOut(color)?.argb ?? 'FF257DE0').slice(2)
}

const escape = (value: string) => value.replace(/[&<>"]/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c] as string))

// ------------------------------------------------------------------- lines

const DASH_OUT: Record<LineDash, string> = { solid: 'solid', dash: 'dash', dot: 'sysDot', dashDot: 'dashDot', longDash: 'lgDash' }

export function lineXml(color: string, widthPx: number, dash: LineDash | undefined): string {
  const prst = dash && dash !== 'solid' ? `<a:prstDash val="${DASH_OUT[dash]}"/>` : ''
  return `<a:ln w="${Math.round(widthPx * EMU_PER_PX)}" cap="rnd"><a:solidFill><a:srgbClr val="${hex(color)}"/></a:solidFill>${prst}<a:round/></a:ln>`
}

export function readLine(spPr: Element | null): { widthPx?: number; dash?: LineDash } {
  const ln = child(spPr, 'ln')
  if (!ln) return {}
  const out: { widthPx?: number; dash?: LineDash } = {}
  const w = numAttr(ln, 'w')
  if (w) out.widthPx = Math.round((w / EMU_PER_PX) * 100) / 100
  const prst = val(child(ln, 'prstDash'))
  const dash = Object.entries(DASH_OUT).find(([, v]) => v === prst)?.[0] as LineDash | undefined
  if (dash && dash !== 'solid') out.dash = dash
  else if (prst === 'sysDash' || prst === 'lgDashDot' || prst === 'sysDashDot') out.dash = prst === 'sysDash' ? 'dash' : 'dashDot'
  return out
}

// ----------------------------------------------------------------- markers

const SYMBOL_OUT: Record<Exclude<MarkerSymbol, 'auto'>, string> = {
  none: 'none', circle: 'circle', square: 'square', diamond: 'diamond', triangle: 'triangle', x: 'x', plus: 'plus', dash: 'dash',
}

export function markerXml(marker: SeriesOverride['marker'], color: string, fallback: 'none' | 'circle'): string {
  const symbol = marker && marker.symbol !== 'auto' ? SYMBOL_OUT[marker.symbol] : fallback
  if (symbol === 'none') return '<c:marker><c:symbol val="none"/></c:marker>'
  const size = Math.max(2, Math.min(72, Math.round(marker?.size ?? 5)))
  return `<c:marker><c:symbol val="${symbol}"/><c:size val="${size}"/><c:spPr><a:solidFill><a:srgbClr val="${hex(color)}"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="${hex(color)}"/></a:solidFill></a:ln></c:spPr></c:marker>`
}

export function readMarker(el: Element | null): SeriesOverride['marker'] | undefined {
  if (!el) return undefined
  const symbol = val(child(el, 'symbol'))
  const found = Object.entries(SYMBOL_OUT).find(([, v]) => v === symbol)?.[0] as MarkerSymbol | undefined
  const size = numAttr(child(el, 'size'), 'val')
  if (!found && size === null) return undefined
  // Excel's star, picture and auto markers have no counterpart: a circle.
  return { symbol: found ?? 'circle', size: size ?? 5 }
}

// ------------------------------------------------------------------ points

export function dPtXml(points: Record<string, PointOverride> | undefined, kind: 'bar' | 'line' | 'pie' | 'scatter' | 'area' | 'bubble', invert = false): string {
  if (!points) return ''
  return Object.entries(points)
    .filter(([idx]) => /^\d+$/.test(idx))
    .sort((a, b) => Number(a[0]) - Number(b[0]))
    .map(([idx, point]) => {
      const fill = point.color ? `<a:solidFill><a:srgbClr val="${hex(point.color)}"/></a:solidFill>` : ''
      const lineLike = kind === 'line' || kind === 'scatter'
      const spPr = !point.color ? '' : lineLike
        ? `<c:spPr>${fill}<a:ln><a:solidFill><a:srgbClr val="${hex(point.color)}"/></a:solidFill></a:ln></c:spPr>`
        : kind === 'pie' ? `<c:spPr>${fill}<a:ln w="12700"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr>` : `<c:spPr>${fill}</c:spPr>`
      const marker = lineLike && point.color ? `<c:marker><c:symbol val="circle"/><c:size val="6"/><c:spPr>${fill}</c:spPr></c:marker>` : ''
      const invertXml = kind === 'bar' || kind === 'bubble' ? `<c:invertIfNegative val="${invert ? 1 : 0}"/>` : ''
      const bubble = kind === 'pie' || kind === 'bubble' ? '<c:bubble3D val="0"/>' : ''
      const explosion = kind === 'pie' && point.explode ? `<c:explosion val="${Math.round(point.explode)}"/>` : ''
      return `<c:dPt><c:idx val="${idx}"/>${invertXml}${marker}${bubble}${explosion}${spPr}</c:dPt>`
    })
    .join('')
}

/** Per-point overrides from the c:dPt children of a series. */
export function readPoints(ser: Element, readColor: (fill: Element | null) => string | null): Record<string, PointOverride> | undefined {
  const out: Record<string, PointOverride> = {}
  for (const el of children(ser, 'dPt')) {
    const idx = numAttr(child(el, 'idx'), 'val')
    if (idx === null) continue
    const point: PointOverride = {}
    const spPr = child(el, 'spPr')
    const color = readColor(child(spPr, 'solidFill')) ?? readColor(child(child(child(el, 'marker'), 'spPr'), 'solidFill'))
    if (color) point.color = color.toLowerCase()
    const explosion = numAttr(child(el, 'explosion'), 'val')
    if (explosion) point.explode = explosion
    if (Object.keys(point).length) out[String(idx)] = point
  }
  return Object.keys(out).length ? out : undefined
}

// ------------------------------------------------------------------ labels

type LabelHost = 'bar' | 'stackedBar' | 'line' | 'pie' | 'area' | 'scatter' | 'radar'

/** Excel accepts only some label positions per chart type (others make it repair the file). */
const ALLOWED: Record<LabelHost, string[]> = {
  bar: ['ctr', 'inBase', 'inEnd', 'outEnd'],
  stackedBar: ['ctr', 'inBase', 'inEnd'],
  line: ['ctr', 'l', 'r', 't', 'b'],
  scatter: ['ctr', 'l', 'r', 't', 'b'],
  pie: ['bestFit', 'ctr', 'inEnd', 'outEnd'],
  area: [],
  radar: [],
}

const POSITION_OUT: Record<LabelPosition, string | null> = {
  auto: null, center: 'ctr', insideEnd: 'inEnd', insideBase: 'inBase', outsideEnd: 'outEnd', above: 't', below: 'b', left: 'l', right: 'r', bestFit: 'bestFit',
}

export function dLblsXml(label: LabelSpec, show: boolean, host: LabelHost, fallbackFormat: string | null): string {
  if (!show) return ''
  const format = label.format ?? fallbackFormat
  const numFmt = format ? `<c:numFmt formatCode="${escape(format)}" sourceLinked="0"/>` : ''
  const pos = POSITION_OUT[label.position]
  const posXml = pos && ALLOWED[host].includes(pos) ? `<c:dLblPos val="${pos}"/>` : ''
  const percent = host === 'pie' && label.percent
  return `<c:dLbls>${numFmt}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>${posXml}<c:showLegendKey val="0"/><c:showVal val="${label.value ? 1 : 0}"/><c:showCatName val="${label.category ? 1 : 0}"/><c:showSerName val="${label.series ? 1 : 0}"/><c:showPercent val="${percent ? 1 : 0}"/><c:showBubbleSize val="0"/><c:separator>, </c:separator></c:dLbls>`
}

export function readLabels(dLbls: Element | null): { show: boolean; label: LabelSpec } | null {
  if (!dLbls) return null
  if (boolAttr(child(dLbls, 'delete'), 'val')) return { show: false, label: defaultLabel() }
  const on = (name: string) => boolAttr(child(dLbls, name), 'val')
  const label: LabelSpec = { value: on('showVal'), category: on('showCatName'), series: on('showSerName'), percent: on('showPercent'), position: 'auto', format: null }
  const pos = val(child(dLbls, 'dLblPos'))
  const position = Object.entries(POSITION_OUT).find(([, v]) => v === pos)?.[0] as LabelPosition | undefined
  if (position) label.position = position
  const numFmt = child(dLbls, 'numFmt')
  if (numFmt && !boolAttr(numFmt, 'sourceLinked')) label.format = attr(numFmt, 'formatCode')
  return { show: label.value || label.category || label.series || label.percent, label }
}

// -------------------------------------------------------------- trendlines

const TREND_OUT: Record<TrendType, string> = { linear: 'linear', exponential: 'exp', logarithmic: 'log', polynomial: 'poly', power: 'power', movingAverage: 'movingAvg' }

export function trendlineXml(trend: TrendlineSpec, color: string): string {
  const name = trend.name ? `<c:name>${escape(trend.name)}</c:name>` : ''
  const spPr = `<c:spPr><a:ln w="19050" cap="rnd"><a:solidFill><a:srgbClr val="${hex(color)}"/></a:solidFill><a:prstDash val="sysDot"/></a:ln></c:spPr>`
  const order = trend.type === 'polynomial' ? `<c:order val="${Math.min(6, Math.max(2, trend.order))}"/>` : ''
  const period = trend.type === 'movingAverage' ? `<c:period val="${Math.max(2, trend.period)}"/>` : ''
  const fitted = trend.type !== 'movingAverage'
  const forward = fitted && trend.forward ? `<c:forward val="${trend.forward}"/>` : ''
  const backward = fitted && trend.backward ? `<c:backward val="${trend.backward}"/>` : ''
  const intercept = fitted && trend.intercept !== null && ['linear', 'polynomial', 'exponential'].includes(trend.type) ? `<c:intercept val="${trend.intercept}"/>` : ''
  const shows = fitted ? `<c:dispRSqr val="${trend.showR2 ? 1 : 0}"/><c:dispEq val="${trend.showEquation ? 1 : 0}"/>` : ''
  const lbl = fitted && (trend.showR2 || trend.showEquation) ? '<c:trendlineLbl><c:numFmt formatCode="General" sourceLinked="0"/></c:trendlineLbl>' : ''
  return `<c:trendline>${name}${spPr}<c:trendlineType val="${TREND_OUT[trend.type]}"/>${order}${period}${forward}${backward}${intercept}${shows}${lbl}</c:trendline>`
}

export function readTrendline(el: Element | null): TrendlineSpec | undefined {
  if (!el) return undefined
  const kind = val(child(el, 'trendlineType'))
  const type = Object.entries(TREND_OUT).find(([, v]) => v === kind)?.[0] as TrendType | undefined
  if (!type) return undefined
  return {
    type,
    order: numAttr(child(el, 'order'), 'val') ?? 2,
    period: numAttr(child(el, 'period'), 'val') ?? 2,
    forward: numAttr(child(el, 'forward'), 'val') ?? 0,
    backward: numAttr(child(el, 'backward'), 'val') ?? 0,
    intercept: numAttr(child(el, 'intercept'), 'val'),
    showEquation: boolAttr(child(el, 'dispEq'), 'val'),
    showR2: boolAttr(child(el, 'dispRSqr'), 'val'),
    name: text(child(el, 'name')),
  }
}

// -------------------------------------------------------------- error bars

const ERR_OUT: Record<ErrorBarSpec['type'], string> = { fixed: 'fixedVal', percent: 'percentage', stddev: 'stdDev', stderr: 'stdErr', custom: 'cust' }

/** `resolve` turns a reference typed in the app into an absolute sheet-qualified one for Excel. */
export function errBarsXml(bars: ErrorBarSpec, dir: 'x' | 'y' | null, resolve: (ref: string) => string | null): string {
  const errDir = dir ? `<c:errDir val="${dir}"/>` : ''
  const type = `<c:errBarType val="${bars.direction}"/><c:errValType val="${ERR_OUT[bars.type]}"/><c:noEndCap val="${bars.cap ? 0 : 1}"/>`
  let amounts = ''
  if (bars.type === 'custom') {
    const ref = (tag: 'plus' | 'minus', source: string) => {
      const f = source ? resolve(source) : null
      return f ? `<c:${tag}><c:numRef><c:f>${escape(f)}</c:f></c:numRef></c:${tag}>` : `<c:${tag}><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="1"/><c:pt idx="0"><c:v>0</c:v></c:pt></c:numLit></c:${tag}>`
    }
    amounts = `${ref('plus', bars.plus)}${ref('minus', bars.minus)}`
  } else if (bars.type !== 'stderr') {
    amounts = `<c:val val="${bars.value}"/>`
  }
  return `<c:errBars>${errDir}${type}${amounts}<c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="191919"/></a:solidFill></a:ln></c:spPr></c:errBars>`
}

export function readErrBars(el: Element): { dir: 'x' | 'y' | null; bars: ErrorBarSpec } | null {
  const kind = val(child(el, 'errValType'))
  const type = Object.entries(ERR_OUT).find(([, v]) => v === kind)?.[0] as ErrorBarSpec['type'] | undefined
  if (!type) return null
  const dirValue = val(child(el, 'errDir'))
  const direction = val(child(el, 'errBarType'))
  const ref = (tag: string) => text(child(child(child(el, tag), 'numRef'), 'f')).trim()
  return {
    dir: dirValue === 'x' || dirValue === 'y' ? dirValue : null,
    bars: {
      type,
      value: numAttr(child(el, 'val'), 'val') ?? (type === 'percent' ? 5 : 1),
      direction: direction === 'plus' || direction === 'minus' ? direction : 'both',
      cap: !boolAttr(child(el, 'noEndCap'), 'val'),
      plus: type === 'custom' ? ref('plus') : '',
      minus: type === 'custom' ? ref('minus') : '',
    },
  }
}

// ------------------------------------------------------------------- axes

const UNITS_OUT: Partial<Record<DisplayUnits, string>> = { hundreds: 'hundreds', thousands: 'thousands', millions: 'millions', billions: 'billions' }

export function scalingXml(axis: AxisSpec, numeric: boolean): string {
  const log = numeric && axis.log ? `<c:logBase val="${axis.logBase ?? 10}"/>` : ''
  const max = numeric && axis.max !== null ? `<c:max val="${axis.max}"/>` : ''
  const min = numeric && axis.min !== null ? `<c:min val="${axis.min}"/>` : ''
  return `<c:scaling>${log}<c:orientation val="${axis.reverse ? 'maxMin' : 'minMax'}"/>${max}${min}</c:scaling>`
}

export function gridlinesXml(axis: AxisSpec): string {
  return `${axis.gridlines ? '<c:majorGridlines/>' : ''}${axis.minorGridlines ? '<c:minorGridlines/>' : ''}`
}

export function ticksXml(axis: AxisSpec): string {
  return `<c:majorTickMark val="${axis.majorTicks ?? 'none'}"/><c:minorTickMark val="${axis.minorTicks ?? 'none'}"/><c:tickLblPos val="nextTo"/>`
}

/** Label rotation as a text-properties block; empty when automatic. */
export function rotationXml(axis: AxisSpec): string {
  if (axis.labelRotation === null || axis.labelRotation === undefined) return ''
  return `<c:txPr><a:bodyPr rot="${Math.round(-axis.labelRotation * 60000)}" vert="horz"/><a:lstStyle/><a:p><a:pPr><a:defRPr/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`
}

/** `c:crosses` or `c:crossesAt` for an axis that crosses its partner at `at` (in the partner's values). */
export function crossesXml(at: number | null, fallback: 'autoZero' | 'max' = 'autoZero'): string {
  return at === null || at === undefined ? `<c:crosses val="${fallback}"/>` : `<c:crossesAt val="${at}"/>`
}

export function dispUnitsXml(axis: AxisSpec): string {
  const unit = UNITS_OUT[axis.displayUnits]
  return unit ? `<c:dispUnits><c:builtInUnit val="${unit}"/><c:dispUnitsLbl/></c:dispUnits>` : ''
}

export interface AxisExtrasIn {
  minorGridlines: boolean
  reverse: boolean
  logBase: number
  majorTicks: TickMark
  minorTicks: TickMark
  labelRotation: number | null
  displayUnits: DisplayUnits
  crossesAt: number | null
}

export function readAxisExtras(el: Element): AxisExtrasIn {
  const tick = (name: string): TickMark => {
    const v = val(child(el, name))
    return v === 'in' || v === 'out' || v === 'cross' ? v : 'none'
  }
  const rot = numAttr(child(child(el, 'txPr'), 'bodyPr'), 'rot')
  const unit = val(child(child(el, 'dispUnits'), 'builtInUnit'))
  const units: DisplayUnits = unit === 'hundreds' || unit === 'thousands' || unit === 'millions' || unit === 'billions' ? unit : unit === 'tenThousands' || unit === 'hundredThousands' ? 'thousands' : unit === 'tenMillions' || unit === 'hundredMillions' ? 'millions' : 'none'
  return {
    minorGridlines: child(el, 'minorGridlines') !== null,
    reverse: val(child(child(el, 'scaling'), 'orientation')) === 'maxMin',
    logBase: numAttr(child(child(el, 'scaling'), 'logBase'), 'val') ?? 10,
    majorTicks: tick('majorTickMark'),
    minorTicks: tick('minorTickMark'),
    labelRotation: rot !== null && rot !== 0 ? Math.round(-rot / 60000) : null,
    displayUnits: units,
    crossesAt: numAttr(child(el, 'crossesAt'), 'val'),
  }
}

// ------------------------------------------------------------- fills

export function fillXml(fill: string | null, border: string | null): string {
  if (!fill && !border) return ''
  const fillPart = fill ? `<a:solidFill><a:srgbClr val="${hex(fill)}"/></a:solidFill>` : ''
  const borderPart = border ? `<a:ln w="9525"><a:solidFill><a:srgbClr val="${hex(border)}"/></a:solidFill></a:ln>` : ''
  return `<c:spPr>${fillPart}${borderPart}</c:spPr>`
}

export function readFill(spPr: Element | null, readColor: (fill: Element | null) => string | null): { fill: string | null; border: string | null } {
  const fill = readColor(child(spPr, 'solidFill'))
  const border = readColor(child(child(spPr, 'ln'), 'solidFill'))
  return { fill: fill ? fill.toLowerCase() : null, border: border ? border.toLowerCase() : null }
}
