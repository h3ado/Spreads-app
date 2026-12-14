/**
 * Sparkline geometry: from a sparkline's values, its group settings and the
 * cell's box to the shapes to paint. Pure arithmetic so it can be tested; the
 * canvas code in `render.ts` only strokes and fills what comes out of here.
 * Coordinates are sheet pixels at 100% zoom, y growing downwards.
 */
import type { EmptyCells, SparklineColors, SparklineGroup, SparklineType } from './model'

export interface Box {
  x: number
  y: number
  width: number
  height: number
}

export interface Bounds {
  min: number
  max: number
}

export interface Marker {
  x: number
  y: number
  color: string
}

export interface Bar {
  x: number
  y: number
  width: number
  height: number
  color: string
}

export interface SparklineShapes {
  /** Polylines of a line sparkline; a gap in the data starts a new one. */
  lines: Array<Array<[number, number]>>
  lineColor: string
  lineWidth: number
  bars: Bar[]
  markers: Marker[]
  markerRadius: number
  /** Y of the horizontal axis, when it is shown and inside the box. */
  axisY: number | null
  axisColor: string
}

/** Space kept free inside the cell border, in pixels. */
export const PADDING = 2

/** Values as plotted: empty cells become zero when the group says so. */
export function prepareValues(values: ReadonlyArray<number | null>, empty: EmptyCells): Array<number | null> {
  return empty === 'zero' ? values.map((v) => v ?? 0) : values.slice()
}

/** Lowest and highest plotted value, or `null` when there is none. */
export function extent(values: ReadonlyArray<number | null>): Bounds | null {
  let min = Infinity
  let max = -Infinity
  for (const v of values) {
    if (v === null) continue
    if (v < min) min = v
    if (v > max) max = v
  }
  return Number.isFinite(min) ? { min, max } : null
}

/**
 * The vertical range of one sparkline: its own extent, the group's, or the
 * fixed value, chosen separately for the minimum and the maximum like Excel.
 */
export function axisBounds(
  group: Pick<SparklineGroup, 'minAxis' | 'maxAxis' | 'manualMin' | 'manualMax'>,
  own: Bounds | null,
  shared: Bounds | null,
): Bounds | null {
  if (!own && group.minAxis !== 'custom' && group.maxAxis !== 'custom') return null
  const pickBound = (rule: string, manual: number | null, ownValue: number | undefined, sharedValue: number | undefined) =>
    rule === 'custom' && manual !== null ? manual : rule === 'group' && sharedValue !== undefined ? sharedValue : ownValue
  const min = pickBound(group.minAxis, group.manualMin, own?.min, shared?.min)
  const max = pickBound(group.maxAxis, group.manualMax, own?.max, shared?.max)
  if (min === undefined || max === undefined) return null
  return { min, max }
}

/** Points to pixels (Excel stores line weights in points). */
export const ptToPx = (pt: number): number => (pt * 4) / 3

/**
 * Which point gets which emphasis colour. Later rules win: negative, then
 * first and last, then low and high (the extremes are what a sparkline is read for).
 */
export function emphasis(values: ReadonlyArray<number | null>, group: Pick<SparklineGroup, 'high' | 'low' | 'first' | 'last' | 'negative' | 'markers' | 'type'>, colors: SparklineColors): Array<string | null> {
  const out: Array<string | null> = values.map(() => null)
  const present = values.map((v, i) => (v === null ? -1 : i)).filter((i) => i >= 0)
  if (!present.length) return out
  if (group.markers && group.type === 'line') present.forEach((i) => { out[i] = colors.markers })
  if (group.negative) present.forEach((i) => { if ((values[i] as number) < 0) out[i] = colors.negative })
  if (group.first) out[present[0]] = colors.first
  if (group.last) out[present[present.length - 1]] = colors.last
  let lo = present[0]
  let hi = present[0]
  for (const i of present) {
    if ((values[i] as number) < (values[lo] as number)) lo = i
    if ((values[i] as number) > (values[hi] as number)) hi = i
  }
  if (group.low) out[lo] = colors.low
  if (group.high) out[hi] = colors.high
  return out
}

/**
 * Where each point sits along a date axis, from 0 (earliest date) to 1 (latest); `null` for a
 * point without a date (Excel leaves it out). Returns null when the dates cannot space the
 * points (missing, too short, or all the same), so they are spaced evenly.
 */
export function dateFractions(dates: ReadonlyArray<number | null> | null | undefined, n: number): Array<number | null> | null {
  if (!dates || dates.length < n || n < 2) return null
  let min = Infinity
  let max = -Infinity
  for (let i = 0; i < n; i++) {
    const d = dates[i]
    if (d === null || !Number.isFinite(d)) continue
    min = Math.min(min, d)
    max = Math.max(max, d)
  }
  if (!(max > min)) return null
  return Array.from({ length: n }, (_, i) => (dates[i] === null || !Number.isFinite(dates[i]) ? null : ((dates[i] as number) - min) / (max - min)))
}

/** X centre of point `i` of `n` across the inner box; line points run edge to edge, columns sit in slots. */
function slotX(type: SparklineType, inner: Box, i: number, n: number, rtl: boolean, fraction?: number | null): { center: number; slot: number } {
  if (fraction !== undefined && fraction !== null) {
    const f = rtl ? 1 - fraction : fraction
    if (type === 'line') return { center: inner.x + f * inner.width, slot: n > 1 ? inner.width / (n - 1) : 0 }
    const slot = inner.width / n
    return { center: inner.x + slot / 2 + f * (inner.width - slot), slot }
  }
  const position = rtl ? n - 1 - i : i
  if (type === 'line') {
    const step = n > 1 ? inner.width / (n - 1) : 0
    return { center: n > 1 ? inner.x + position * step : inner.x + inner.width / 2, slot: step }
  }
  const slot = inner.width / n
  return { center: inner.x + slot * (position + 0.5), slot }
}

/**
 * Shapes of one sparkline in a cell box. `bounds` is the vertical range from
 * {@link axisBounds}; win/loss sparklines ignore it (every bar is the same size).
 */
export function layoutSparkline(
  raw: ReadonlyArray<number | null>,
  group: SparklineGroup,
  box: Box,
  bounds: Bounds | null,
  /** Dates of the group's date axis, one per value (see {@link dateFractions}). */
  dates?: ReadonlyArray<number | null> | null,
): SparklineShapes {
  const lineWidth = Math.max(0.5, ptToPx(group.lineWeight))
  const markerRadius = Math.max(1.5, Math.min(3, lineWidth + 0.75))
  const shapes: SparklineShapes = {
    lines: [],
    lineColor: group.colors.series,
    lineWidth,
    bars: [],
    markers: [],
    markerRadius,
    axisY: null,
    axisColor: group.colors.axis,
  }
  const values = prepareValues(raw, group.emptyCells)
  const n = values.length
  if (!n || box.width <= 2 * PADDING || box.height <= 2 * PADDING) return shapes
  const pad = group.type === 'line' && (group.markers || group.high || group.low || group.first || group.last || group.negative) ? PADDING + markerRadius : PADDING
  const inner: Box = { x: box.x + pad, y: box.y + pad, width: box.width - 2 * pad, height: box.height - 2 * pad }
  if (inner.width <= 0 || inner.height <= 0) return shapes
  const colors = emphasis(values, group, group.colors)
  const fractions = group.dateAxis ? dateFractions(dates, n) : null
  // On a date axis a point without a date is not drawn.
  const skip = (i: number) => fractions !== null && fractions[i] === null
  const at = (i: number) => fractions?.[i]

  if (group.type === 'winloss') {
    const mid = inner.y + inner.height / 2
    const gap = Math.max(1, Math.min(2, inner.width / n * 0.2))
    values.forEach((v, i) => {
      if (v === null || v === 0 || skip(i)) return
      const { center, slot } = slotX('column', inner, i, n, group.rightToLeft, at(i))
      const width = Math.max(1, slot - gap)
      const height = inner.height / 2
      shapes.bars.push({
        x: center - width / 2,
        y: v > 0 ? inner.y : mid,
        width,
        height,
        color: colors[i] ?? (v < 0 && group.negative ? group.colors.negative : group.colors.series),
      })
    })
    if (group.axis) shapes.axisY = mid
    return shapes
  }

  if (!bounds) return shapes
  let { min, max } = bounds
  if (min > max) [min, max] = [max, min]
  const flat = max === min
  // A flat series sits in the middle of the cell instead of on an edge.
  const toY = (v: number) => (flat ? inner.y + inner.height / 2 : inner.y + inner.height - ((v - min) / (max - min)) * inner.height)
  const clampY = (y: number) => Math.min(inner.y + inner.height, Math.max(inner.y, y))
  const zeroInside = min <= 0 && max >= 0 && !flat

  if (group.type === 'column') {
    // Columns grow from zero when it is in range, otherwise from the edge nearest to zero.
    const base = zeroInside ? toY(0) : min > 0 ? inner.y + inner.height : inner.y
    const gap = Math.max(1, Math.min(2, inner.width / n * 0.2))
    values.forEach((v, i) => {
      if (v === null || skip(i)) return
      const { center, slot } = slotX('column', inner, i, n, group.rightToLeft, at(i))
      const width = Math.max(1, slot - gap)
      const top = clampY(toY(v))
      // The smallest bar keeps one pixel so it still reads as a value, not a gap.
      let y = Math.min(top, base)
      let height = Math.abs(base - top)
      if (height < 1) {
        height = 1
        y = v < 0 || (!zeroInside && min <= 0 && max <= 0) ? base : base - 1
      }
      shapes.bars.push({ x: center - width / 2, y, width, height, color: colors[i] ?? group.colors.series })
    })
  } else {
    let current: Array<[number, number]> = []
    values.forEach((v, i) => {
      if (skip(i)) return
      if (v === null) {
        // `span` joins across empty cells; `gap` breaks the line there.
        if (group.emptyCells === 'gap' && current.length) {
          shapes.lines.push(current)
          current = []
        }
        return
      }
      const { center } = slotX('line', inner, i, n, group.rightToLeft, at(i))
      const point: [number, number] = [center, clampY(toY(v))]
      current.push(point)
      if (colors[i]) shapes.markers.push({ x: point[0], y: point[1], color: colors[i] as string })
    })
    if (current.length) shapes.lines.push(current)
  }
  if (group.axis && zeroInside) shapes.axisY = toY(0)
  return shapes
}
