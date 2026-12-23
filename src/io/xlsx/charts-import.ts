import type { ICellData } from '@univerjs/presets'
import { type ChartSpec, type ChartType, createSpec, type LegendPosition, type SeriesOverride, supportsDataTable } from '../../charts/model'
import { paletteColor } from '../../charts/options/common'
import { guessMap } from '../../charts/maps/regions'
import type { ImportContext, ImportSheet } from './context'
import { splitSheetRef } from './context'
import { DRAWING_TYPE_DOM, drawingPosition, type FrameImport, type UniverDrawing } from './drawings'
import { parseArea, type SheetRange, splitAreas } from './ranges'
import { schemeColorHex } from './theme'
import { applyTint } from './styles'
import { attr, attrNS, boolAttr, child, children, descendants, NS, numAttr, path, text, val } from './xml'
import {
  type AxisExtrasIn, readAxisExtras, readErrBars, readFill, readLabels, readLine, readMarker, readPoints, readTrendline,
} from './chart-series-xml'

/**
 * Excel charts (xl/charts/chartN.xml, and chartEx parts for the Office 2016 chart
 * types) into this app's ChartSpec.
 *
 * A ChartSpec charts one block of cells: series run down columns (or along rows),
 * optionally with a header row naming them and leading category columns. Excel
 * charts list a reference per series instead. The import finds the block that holds
 * every series and its categories; columns inside the block that the Excel chart
 * did not plot are hidden through per-series overrides. Charts whose references
 * cannot be expressed that way (several sheets, ragged ranges) are approximated and
 * reported.
 */

const PART = 'Charts'

interface SeriesIn {
  group: string
  secondary: boolean
  order: number
  name: string | null
  nameRef: string | null
  cat: string | null
  val: string | null
  size: string | null
  color: string | null
  smooth: boolean
  labels: boolean | null
  noLine: boolean
  markerNone: boolean
  /** The c:ser element, for per-series details (trendline, error bars, points, labels). */
  el?: Element
}

interface Ref { sheet: string; range: SheetRange }

function refOf(formula: string | null, fallbackSheet: string): Ref | null {
  if (!formula) return null
  const areas = splitAreas(formula)
  if (areas.length !== 1) return null
  const { sheet, ref } = splitSheetRef(areas[0])
  const range = parseArea(ref)
  return range ? { sheet: sheet ?? fallbackSheet, range } : null
}

/** Text of a rich-text element (<c:rich>, <cx:rich>) or of a cached string reference. */
function richText(el: Element | null): string | null {
  if (!el) return null
  const paragraphs = descendants(el, 'p').map((p) => descendants(p, 't').map((t) => text(t)).join(''))
  if (paragraphs.length) return paragraphs.join('\n')
  const cached = descendants(el, 'v')[0]
  return cached ? text(cached) : null
}

/** A DrawingML colour (srgbClr / schemeClr with lumMod/lumOff) as #RRGGBB. */
export function drawingColor(fill: Element | null, theme: readonly string[]): string | null {
  if (!fill) return null
  const srgb = child(fill, 'srgbClr')
  const scheme = child(fill, 'schemeClr')
  const sys = child(fill, 'sysClr')
  const colour = srgb ?? scheme ?? sys
  let hex = srgb ? val(srgb) : scheme ? schemeColorHex(theme, val(scheme) ?? '') : sys ? attr(sys, 'lastClr') : null
  if (!hex || !/^[0-9a-f]{6}$/i.test(hex)) return null
  const lumMod = numAttr(child(colour, 'lumMod'), 'val')
  const lumOff = numAttr(child(colour, 'lumOff'), 'val')
  // lumMod 60000 + lumOff 40000 is "40% lighter": the same as a tint of 0.4.
  if (lumOff) hex = applyTint(hex, lumOff / 100000)
  else if (lumMod && lumMod < 100000) hex = applyTint(hex, lumMod / 100000 - 1)
  return `#${hex.toUpperCase()}`
}

function seriesColor(ser: Element, lineLike: boolean, theme: readonly string[]): string | null {
  const spPr = child(ser, 'spPr')
  const fill = lineLike ? child(child(spPr, 'ln'), 'solidFill') ?? child(spPr, 'solidFill') : child(spPr, 'solidFill') ?? child(child(spPr, 'ln'), 'solidFill')
  return drawingColor(fill, theme)
}

function refText(el: Element | null): string | null {
  const ref = child(el, 'strRef') ?? child(el, 'numRef') ?? child(el, 'multiLvlStrRef')
  return ref ? text(child(ref, 'f')).trim() || null : null
}

const GROUPS = ['barChart', 'bar3DChart', 'lineChart', 'line3DChart', 'areaChart', 'area3DChart', 'pieChart', 'pie3DChart', 'doughnutChart', 'ofPieChart', 'scatterChart', 'bubbleChart', 'radarChart', 'stockChart', 'surfaceChart', 'surface3DChart']

interface AxisIn { id: string; kind: string; title: string | null; min: number | null; max: number | null; log: boolean; format: string | null; gridlines: boolean; position: string | null; deleted: boolean; extras: AxisExtrasIn }

function axesOf(plotArea: Element | null): Map<string, AxisIn> {
  const out = new Map<string, AxisIn>()
  for (const el of children(plotArea)) {
    if (!['catAx', 'valAx', 'dateAx', 'serAx'].includes(el.localName)) continue
    const numFmt = child(el, 'numFmt')
    out.set(val(child(el, 'axId')) ?? '', {
      id: val(child(el, 'axId')) ?? '',
      kind: el.localName,
      title: richText(path(el, 'title', 'tx')),
      min: numAttr(path(el, 'scaling', 'min'), 'val'),
      max: numAttr(path(el, 'scaling', 'max'), 'val'),
      log: child(child(el, 'scaling'), 'logBase') !== null,
      format: numFmt && !boolAttr(numFmt, 'sourceLinked') ? attr(numFmt, 'formatCode') : null,
      gridlines: child(el, 'majorGridlines') !== null,
      position: val(child(el, 'axPos')),
      deleted: boolAttr(child(el, 'delete'), 'val'),
      extras: readAxisExtras(el),
    })
  }
  return out
}

function legendOf(chart: Element | null): ChartSpec['legend'] {
  const legend = child(chart, 'legend')
  if (!legend) return { show: false, position: 'bottom' }
  const pos = val(child(legend, 'legendPos')) ?? 'r'
  const position: LegendPosition = pos === 't' ? 'top' : pos === 'b' ? 'bottom' : pos === 'l' ? 'left' : 'right'
  return { show: true, position }
}

/** Numbers and texts in a column (or row) of cells, to tell series columns from label columns as the chart does. */
function isSeriesColumn(cells: Record<number, Record<number, ICellData>> | undefined, byRows: boolean, line: number, from: number, to: number): boolean {
  let numbers = 0
  let texts = 0
  for (let i = from; i <= to; i++) {
    const cell = byRows ? cells?.[line]?.[i] : cells?.[i]?.[line]
    if (!cell) continue
    if (typeof cell.v === 'number' || (cell.t === 2 && cell.v !== '' && cell.v !== null && cell.v !== undefined)) numbers++
    else if (typeof cell.v === 'string' && cell.v !== '') texts++
  }
  return numbers + texts > 0 && texts <= numbers
}

interface Layout {
  sheetId: string
  range: SheetRange
  orientation: 'columns' | 'rows'
  headers: boolean
  categories: boolean
  /** Override per spec series index. */
  series: Record<string, SeriesOverride>
  approximations: string[]
  /** Further areas of a source with gaps, in the same columns (or rows). */
  extraRanges?: SheetRange[]
}

/**
 * The layout of a chart's series. A source with gaps, `(Sheet1!$B$2:$B$4,Sheet1!$B$7:$B$9)`, is
 * read from its first area, and the others become the chart's further areas when every series has
 * the same ones; null when they differ.
 */
function layoutOf(ctx: ImportContext, home: ImportSheet, list: SeriesIn[], xy: boolean): Layout | null {
  const count = splitAreas(list[0].val ?? '').length
  if (count < 2) return blockLayout(ctx, home, list, xy)
  const nth = (formula: string | null, k: number) => (formula ? splitAreas(formula)[k] ?? null : null)
  const layout = blockLayout(ctx, home, list.map((s) => ({ ...s, val: nth(s.val, 0), cat: nth(s.cat, 0), size: nth(s.size, 0) })), xy)
  if (!layout) return null
  const byRows = layout.orientation === 'rows'
  const extraRanges: SheetRange[] = []
  for (let k = 1; k < count; k++) {
    const areas = list.map((s) => refOf(nth(s.val, k), home.name))
    const first = areas[0]
    if (!first) return null
    for (const [i, area] of areas.entries()) {
      const start = refOf(nth(list[i].val, 0), home.name)
      if (!area || !start || area.sheet !== start.sheet || splitAreas(list[i].val ?? '').length !== count) return null
      const same = byRows
        ? area.range.startColumn === first.range.startColumn && area.range.endColumn === first.range.endColumn && area.range.startRow === start.range.startRow
        : area.range.startRow === first.range.startRow && area.range.endRow === first.range.endRow && area.range.startColumn === start.range.startColumn
      if (!same) return null
    }
    extraRanges.push(byRows
      ? { ...layout.range, startColumn: first.range.startColumn, endColumn: first.range.endColumn }
      : { ...layout.range, startRow: first.range.startRow, endRow: first.range.endRow })
  }
  return { ...layout, extraRanges }
}

/**
 * The block of cells holding every series, and what each column of it is. `refs` are
 * in plotting order: for XY charts the first is X.
 */
function blockLayout(ctx: ImportContext, home: ImportSheet, list: SeriesIn[], xy: boolean): Layout | null {
  const approximations: string[] = []
  const vals = list.map((s) => refOf(s.val, home.name))
  if (vals.some((ref) => !ref)) return null
  const first = vals[0]!
  const sheet = ctx.sheets.find((candidate) => candidate.name === first.sheet)
  if (!sheet) return null
  if (vals.some((ref) => ref!.sheet !== first.sheet)) approximations.push('its series come from several sheets; only the first sheet\'s data is charted')
  const vertical = first.range.endRow > first.range.startRow || first.range.startColumn === first.range.endColumn
  const byRows = !vertical
  // Lines: columns (or rows) of the sheet holding each series; span: the cells along them.
  const lineOf = (ref: Ref) => (byRows ? ref.range.startRow : ref.range.startColumn)
  const spanOf = (ref: Ref) => (byRows ? [ref.range.startColumn, ref.range.endColumn] : [ref.range.startRow, ref.range.endRow])
  const [spanStart, spanEnd] = spanOf(first)
  if (vals.some((ref) => ref!.sheet === first.sheet && (spanOf(ref!)[0] !== spanStart || spanOf(ref!)[1] !== spanEnd))) approximations.push('its series have different lengths; they are charted over the first series\' rows')

  const sameSheet = (ref: Ref | null) => ref && ref.sheet === first.sheet
  const lines = new Set<number>()
  for (const [i, ref] of vals.entries()) {
    if (!sameSheet(ref)) continue
    lines.add(lineOf(ref!))
    if (list[i].size) {
      const size = refOf(list[i].size, home.name)
      if (sameSheet(size)) lines.add(lineOf(size!))
    }
  }
  // Categories (or X values).
  const cat = list.map((s) => refOf(s.cat, home.name)).find((ref) => ref && sameSheet(ref)) ?? null
  let catStart: number | null = null
  let catEnd: number | null = null
  if (cat && (byRows ? cat.range.startColumn === spanStart : cat.range.startRow === spanStart)) {
    catStart = byRows ? cat.range.startRow : cat.range.startColumn
    catEnd = byRows ? cat.range.endRow : cat.range.endColumn
  } else if (cat) approximations.push('its category labels are not beside the data; points are labelled by position')
  const minLine = Math.min(...lines)
  let left = minLine
  let categories = false
  if (catStart !== null && catEnd !== null && catEnd < minLine) {
    left = catStart
    categories = true
    if (catEnd + 1 < minLine) {
      // Columns between labels and data: harmless when the chart ignores them (they become hidden series).
    }
  } else if (catStart !== null && catStart >= minLine) {
    approximations.push('its category labels are to the right of the data; points are labelled by position')
  }
  const right = Math.max(...lines)
  // Header row: every series name refers to the cell just above (left of) its data.
  const names = list.map((s) => refOf(s.nameRef, home.name))
  const headers = names.length > 0 && names.every((ref, i) => {
    const valRef = vals[i]!
    if (!ref || !sameSheet(ref) || !sameSheet(valRef)) return false
    return byRows
      ? ref.range.startRow === valRef.range.startRow && ref.range.startColumn === spanStart - 1
      : ref.range.startColumn === valRef.range.startColumn && ref.range.startRow === spanStart - 1
  })
  const range: SheetRange = byRows
    ? { startRow: left, endRow: right, startColumn: headers ? spanStart - 1 : spanStart, endColumn: spanEnd }
    : { startRow: headers ? spanStart - 1 : spanStart, endRow: spanEnd, startColumn: left, endColumn: right }

  // Series index of each data column, counted the way the chart counts them (label columns skipped).
  const cells = sheet.data.cellData as Record<number, Record<number, ICellData>> | undefined
  const dataStart = categories ? (catEnd! + 1) : left
  const series: Record<string, SeriesOverride> = {}
  let index = 0
  const plotted = new Map<number, number>() // line -> spec index
  for (let line = dataStart; line <= right; line++) {
    if (!isSeriesColumn(cells, byRows, line, spanStart, spanEnd)) continue
    plotted.set(line, index)
    if (!lines.has(line)) series[String(index)] = { hidden: true }
    index++
  }
  // Series order in Excel vs. column order here.
  const order = vals.map((ref) => (ref && sameSheet(ref) ? plotted.get(lineOf(ref)) ?? -1 : -1))
  if (!xy && order.some((value, i) => i > 0 && value < order[i - 1])) approximations.push('its series are drawn in column order rather than Excel\'s series order')
  return { sheetId: sheet.id, range, orientation: byRows ? 'rows' : 'columns', headers, categories, series, approximations }
}

function seriesOf(group: Element, secondary: boolean, theme: readonly string[]): SeriesIn[] {
  const lineLike = /line|scatter|radar|stock/i.test(group.localName)
  return children(group, 'ser').map((ser) => {
    const tx = child(ser, 'tx')
    const marker = child(ser, 'marker')
    const dLbls = child(ser, 'dLbls')
    return {
      group: group.localName,
      secondary,
      order: numAttr(child(ser, 'order'), 'val') ?? 0,
      name: tx ? richText(tx) ?? text(child(tx, 'v')) : null,
      nameRef: refText(tx),
      cat: refText(child(ser, 'cat') ?? child(ser, 'xVal')),
      val: refText(child(ser, 'val') ?? child(ser, 'yVal')),
      size: refText(child(ser, 'bubbleSize')),
      color: seriesColor(ser, lineLike, theme),
      smooth: boolAttr(child(ser, 'smooth'), 'val'),
      labels: dLbls ? boolAttr(child(dLbls, 'showVal'), 'val') : null,
      noLine: child(child(child(ser, 'spPr'), 'ln'), 'noFill') !== null,
      markerNone: val(child(marker, 'symbol')) === 'none',
      el: ser,
    }
  }).sort((a, b) => a.order - b.order)
}

/** Type and subtype from the chart groups of a classic chart. */
function kindOf(groups: Element[], list: SeriesIn[], ctx: ImportContext, name: string): { type: ChartType; subtype: string; legacyVolume?: boolean } {
  const main = groups[0]
  const kinds = new Set(groups.map((g) => g.localName.replace('3D', '')))
  const grouping = val(child(main, 'grouping'))
  if (groups.some((g) => g.localName.includes('3D'))) ctx.report.approximated(PART, `Chart "${name}": 3-D effects are drawn as a flat chart`)
  if (kinds.has('stockChart')) {
    // Excel's volume stock charts are a bar chart (the volume) plus the stock chart (the prices).
    const volume = kinds.has('barChart') && list.filter((s) => s.group === 'barChart').length === 1
    if (kinds.size > (volume ? 2 : 1)) ctx.report.approximated(PART, `Chart "${name}": only the stock chart and its volume columns are drawn`)
    const open = list.filter((s) => s.group === 'stockChart').length >= 4
    // Volume after the prices in the sheet (how this app wrote volume panels before the volume
    // subtypes): Excel's order puts it first, so the chart keeps its prices subtype with the volume panel.
    const at = (s: SeriesIn | undefined) => {
      const ref = s ? refOf(s.val, '') : null
      // The column (or, for series in rows, the row) holding the series.
      return !ref ? -1 : ref.range.startColumn === ref.range.endColumn ? ref.range.startColumn : ref.range.startRow
    }
    const prices = list.filter((s) => s.group === 'stockChart')
    if (volume && at(list.find((s) => s.group === 'barChart')) > at(prices[prices.length - 1])) return { type: 'stock', subtype: open ? 'ohlc' : 'hlc', legacyVolume: true }
    return { type: 'stock', subtype: volume ? (open ? 'vohlc' : 'vhlc') : open ? 'ohlc' : 'hlc' }
  }
  if (kinds.size > 1 || list.some((s) => s.secondary)) return { type: 'combo', subtype: 'default' }
  switch (main.localName.replace('3D', '')) {
    case 'barChart': {
      const type: ChartType = val(child(main, 'barDir')) === 'bar' ? 'bar' : 'column'
      return { type, subtype: grouping === 'stacked' ? 'stacked' : grouping === 'percentStacked' ? 'percent' : 'clustered' }
    }
    case 'lineChart': {
      if (grouping === 'percentStacked') ctx.report.approximated(PART, `Chart "${name}": a 100% stacked line chart is drawn as a stacked line chart`)
      if (grouping === 'stacked' || grouping === 'percentStacked') return { type: 'line', subtype: 'stacked' }
      if (list.length && list.every((s) => s.smooth)) return { type: 'line', subtype: 'smooth' }
      const markers = boolAttr(child(main, 'marker'), 'val', true) && list.some((s) => !s.markerNone)
      return { type: 'line', subtype: markers ? 'markers' : 'plain' }
    }
    case 'areaChart':
      return { type: 'area', subtype: grouping === 'stacked' ? 'stacked' : grouping === 'percentStacked' ? 'percent' : 'plain' }
    case 'pieChart':
      return { type: 'pie', subtype: 'pie' }
    case 'ofPieChart':
      ctx.report.approximated(PART, `Chart "${name}": pie-of-pie / bar-of-pie is drawn as a plain pie`)
      return { type: 'pie', subtype: 'pie' }
    case 'doughnutChart':
      return { type: 'pie', subtype: 'doughnut' }
    case 'scatterChart':
      return { type: 'scatter', subtype: list.length && list.every((s) => s.noLine) ? 'markers' : 'lines' }
    case 'bubbleChart':
      return { type: 'bubble', subtype: 'default' }
    case 'radarChart':
      return { type: 'radar', subtype: val(child(main, 'radarStyle')) === 'filled' ? 'filled' : 'line' }
    case 'surfaceChart':
      ctx.report.approximated(PART, `Chart "${name}": surface charts are drawn as a heatmap`)
      return { type: 'heatmap', subtype: 'default' }
    default:
      return { type: 'column', subtype: 'clustered' }
  }
}

/**
 * Trendline, error bars, per-point fills, per-series labels, marker and line
 * style of one c:ser, as series settings. Settings that only repeat what the app
 * draws anyway are left out, so a round trip adds nothing.
 */
function seriesDetails(ser: Element, type: ChartType, index: number, seriesFill: string | null, theme: readonly string[]): SeriesOverride {
  const out: SeriesOverride = {}
  const readColor = (fill: Element | null) => drawingColor(fill, theme)
  const trend = readTrendline(child(ser, 'trendline'))
  if (trend) out.trendline = trend
  for (const el of children(ser, 'errBars')) {
    const read = readErrBars(el)
    if (!read) continue
    const axis = read.dir ?? 'y'
    out.errorBars = { ...out.errorBars, [axis]: read.bars }
  }
  const points = readPoints(ser, readColor)
  if (points) {
    if (type === 'pie') {
      // Excel writes a fill for every slice; keep only those that differ from the palette, and explosions.
      for (const [key, point] of Object.entries(points)) {
        if (point.color && point.color.toLowerCase() === paletteColor('default', Number(key)).toLowerCase()) delete point.color
        if (!Object.keys(point).length) delete points[key]
      }
    } else {
      const own = (seriesFill ?? paletteColor('default', index)).toLowerCase()
      for (const [key, point] of Object.entries(points)) {
        if (point.color && point.color.toLowerCase() === own) delete point.color
        if (!Object.keys(point).length) delete points[key]
      }
    }
    if (Object.keys(points).length) out.points = points
  }
  const labels = readLabels(child(ser, 'dLbls'))
  if (labels && (labels.label.category || labels.label.series || labels.label.percent || labels.label.position !== 'auto' || !labels.label.value)) {
    out.label = labels.label
    out.labels = labels.show
  }
  const marker = readMarker(child(ser, 'marker'))
  if (marker && marker.symbol !== 'none' && (marker.symbol !== 'circle' || marker.size !== 5)) out.marker = marker
  const lineLike = type === 'line' || type === 'scatter' || type === 'combo'
  if (lineLike) {
    const line = readLine(child(ser, 'spPr'))
    if (line.widthPx && Math.abs(line.widthPx - 3) > 0.01 && Math.abs(line.widthPx - 2) > 0.01) out.lineWidth = line.widthPx
    if (line.dash) out.dash = line.dash
  }
  if (boolAttr(child(ser, 'invertIfNegative'), 'val')) out.invertIfNegative = true
  return out
}

function axisSpec(axis: AxisIn | undefined, base: ChartSpec['axes']['x']): ChartSpec['axes']['x'] {
  if (!axis) return base
  const { minorGridlines, reverse, logBase, majorTicks, minorTicks, labelRotation, displayUnits } = axis.extras
  return {
    ...base, title: axis.title ?? '', min: axis.min, max: axis.max, log: axis.log, format: axis.format, gridlines: axis.gridlines,
    minorGridlines, reverse, logBase, majorTicks, minorTicks, labelRotation, displayUnits,
    // Excel's date axis spaces dates by time, as the app does by default; a text axis keeps them even.
    kind: axis.kind === 'dateAx' ? 'date' : base.kind,
  }
}

async function classicChart(input: FrameImport, doc: Document): Promise<ChartSpec | null> {
  const { ctx, sheet, name } = input
  const chartEl = path(doc.documentElement, 'chart')
  const plotArea = child(chartEl, 'plotArea')
  const groups = children(plotArea).filter((el) => GROUPS.includes(el.localName))
  if (!groups.length) return null
  const axes = axesOf(plotArea)
  const primaryAxes = children(groups[0], 'axId').map((el) => val(el))
  const list = groups.flatMap((group) => {
    const ids = children(group, 'axId').map((el) => val(el))
    const secondary = group !== groups[0] && ids.join() !== primaryAxes.join()
    return seriesOf(group, secondary, ctx.theme)
  })
  if (!list.length) return null
  const { type, subtype, legacyVolume } = kindOf(groups, list, ctx, name)
  const xy = type === 'scatter' || type === 'bubble'
  const layout = layoutOf(ctx, sheet, list, xy)
  if (!layout) {
    ctx.report.dropped(PART, `Chart "${name}" on ${sheet.name} uses data this app cannot chart (literal values or several areas) and was left out`)
    return null
  }
  for (const note of layout.approximations) ctx.report.approximated(PART, `Chart "${name}": ${note}`)

  const spec = createSpec({ id: '', type, subtype, source: { sheetId: layout.sheetId, range: layout.range }, extraRanges: layout.extraRanges ?? [] })
  if (legacyVolume) spec.options.volume = true
  spec.orientation = layout.orientation
  spec.headers = layout.headers
  spec.categories = layout.categories
  spec.series = layout.series
  // "Show data in hidden rows and columns".
  if (attr(child(chartEl, 'plotVisOnly'), 'val') === '0') spec.includeHidden = true

  // Titles, legend, labels. Without a title the app shows none for several series (as
  // Excel does once the automatic title is deleted) and the series name for one.
  const titleEl = child(chartEl, 'title')
  if (titleEl) spec.title = richText(child(titleEl, 'tx'))
  else if (boolAttr(child(chartEl, 'autoTitleDeleted'), 'val') && list.length === 1) spec.title = ''
  spec.legend = legendOf(chartEl)
  const groupLabels = groups.some((g) => boolAttr(child(child(g, 'dLbls'), 'showVal'), 'val'))
  spec.dataLabels = groupLabels || (list.length > 0 && list.every((s) => s.labels === true))

  // Per-series settings, by the series' position among the plotted columns.
  const shown = Object.keys(layout.series).length
    ? Array.from({ length: 64 }, (_, i) => i).filter((i) => !layout.series[String(i)]?.hidden)
    : list.map((_, i) => i)
  list.forEach((s, k) => {
    // Bubble series take two columns each (Y and size).
    const index = shown[type === 'bubble' ? 2 * k : k]
    if (index === undefined) return
    const override: SeriesOverride = { ...(spec.series[String(index)] ?? {}) }
    // The app's own palette colour needs no override (keeps a round trip unchanged).
    if (s.color && s.color.toUpperCase() !== paletteColor('default', index).toUpperCase()) override.color = s.color
    if (!layout.headers && s.name) override.name = s.name
    if (type === 'combo') {
      override.kind = /line/i.test(s.group) ? 'line' : /area/i.test(s.group) ? 'area' : 'column'
      if (s.secondary) override.secondary = true
      if (s.smooth) override.smooth = true
    }
    if (s.labels !== null && s.labels !== spec.dataLabels) override.labels = s.labels
    if (s.el) Object.assign(override, seriesDetails(s.el, type, index, s.color, ctx.theme))
    // A stock chart draws its own marks (the close tick of high-low-close is a dash marker in Excel).
    if (type === 'stock') delete override.marker
    if (Object.keys(override).length) spec.series[String(index)] = override
  })
  // Legend entries deleted in Excel: the series stay drawn but leave the legend.
  for (const entry of children(child(chartEl, 'legend'), 'legendEntry')) {
    const at = numAttr(child(entry, 'idx'), 'val')
    if (at === null || !boolAttr(child(entry, 'delete'), 'val')) continue
    const index = shown[at]
    if (index !== undefined && at < list.length && type !== 'pie') spec.series[String(index)] = { ...(spec.series[String(index)] ?? {}), legendHidden: true }
  }

  // Titles, legend, labels.
  const labelFormat = descendants(plotArea, 'dLbls').map((el) => child(el, 'numFmt')).find((el) => el && !boolAttr(el, 'sourceLinked'))
  if (labelFormat) spec.labelFormat = attr(labelFormat, 'formatCode')

  // Axes: category (x) and value (y, y2) of the primary and secondary groups.
  const groupAxes = (group: Element) => children(group, 'axId').map((el) => axes.get(val(el) ?? ''))
  const [firstA, firstB] = groupAxes(groups[0])
  const isValue = (axis: AxisIn | undefined) => axis?.kind === 'valAx'
  let xAxis = firstA && !isValue(firstA) ? firstA : firstB && !isValue(firstB) ? firstB : undefined
  let yAxis = isValue(firstB) ? firstB : isValue(firstA) ? firstA : undefined
  if (xy) {
    // Scatter: two value axes; the horizontal one is X.
    xAxis = [firstA, firstB].find((axis) => axis?.position === 'b' || axis?.position === 't') ?? firstA
    yAxis = [firstA, firstB].find((axis) => axis !== xAxis)
  }
  spec.axes.x = axisSpec(xAxis, spec.axes.x)
  spec.axes.y = axisSpec(yAxis, spec.axes.y)
  // Horizontal bars: Excel's normal order puts the first category at the bottom, the app's at the
  // top. Excel's "Categories in reverse order" (maxMin) is therefore the app's normal order.
  if (spec.type === 'bar') spec.axes.x.reverse = !spec.axes.x.reverse
  // Where each axis crosses the other: on the category (or X) axis it is a value of the value axis.
  spec.axes.y.crossesAt = xAxis?.extras.crossesAt ?? null
  if (xy) spec.axes.x.crossesAt = yAxis?.extras.crossesAt ?? null
  const bar = groups.find((g) => g.localName === 'barChart')
  if (bar) {
    const gap = numAttr(child(bar, 'gapWidth'), 'val')
    const overlap = numAttr(child(bar, 'overlap'), 'val')
    if (gap !== null) spec.options.gapWidth = gap
    if (overlap !== null && subtype !== 'stacked' && subtype !== 'percent') spec.options.overlap = overlap
  }
  const readColor = (fill: Element | null) => drawingColor(fill, ctx.theme)
  spec.plotArea = readFill(child(plotArea, 'spPr'), readColor)
  spec.chartArea = readFill(child(doc.documentElement, 'spPr'), readColor)
  const titleRef = text(path(chartEl, 'title', 'tx', 'strRef', 'f')).trim()
  if (titleRef) spec.titleRef = titleRef.startsWith('=') ? titleRef : `=${titleRef}`
  // Excel's data table under the plot. Each flag defaults to off when its element is missing (CT_DTable).
  const dTable = child(plotArea, 'dTable')
  if (dTable) {
    // CT_Boolean: a present element without `val` means true.
    const flag = (name: string) => { const el = child(dTable, name); return el ? boolAttr(el, 'val', true) : false }
    spec.dataTable = { show: true, horizontalBorders: flag('showHorzBorder'), verticalBorders: flag('showVertBorder'), outline: flag('showOutline'), showLegendKeys: flag('showKeys') }
    if (!supportsDataTable(type)) ctx.report.approximated(PART, `Chart "${name}": the data table is not drawn on this chart type`)
  }
  const secondaryGroup = groups.find((g, i) => i > 0 && children(g, 'axId').map((el) => val(el)).join() !== primaryAxes.join())
  if (secondaryGroup) spec.axes.y2 = axisSpec(groupAxes(secondaryGroup).find(isValue), spec.axes.y2)
  if ([xAxis, yAxis].some((axis) => axis?.deleted)) ctx.report.approximated(PART, `Chart "${name}": hidden axes are shown`)

  const hole = numAttr(child(groups[0], 'holeSize'), 'val')
  if (type === 'pie' && subtype === 'doughnut' && hole) spec.options.holeSize = Math.min(90, Math.max(10, hole))
  if ((subtype === 'stacked' || subtype === 'percent') && descendants(plotArea, 'errBars').length) ctx.report.approximated(PART, `Chart "${name}": error bars on a stacked chart are not drawn`)
  if (type === 'stock') {
    if (descendants(plotArea, 'upDownBars').length === 0 && (subtype === 'ohlc' || subtype === 'vohlc')) ctx.report.approximated(PART, `Chart "${name}": drawn as candlesticks`)
    // Volume charts keep the volume on Excel's primary axis and the prices on the secondary one; the app's y is the price axis.
    if (subtype === 'vhlc' || subtype === 'vohlc' || legacyVolume) [spec.axes.y, spec.axes.y2] = [{ ...spec.axes.y2, crossesAt: null }, { ...spec.axes.y, crossesAt: null }]
    // Candle colours other than Excel's white up / black down bars.
    const barColor = (tag: string) => readColor(child(path(plotArea, 'stockChart', 'upDownBars', tag, 'spPr'), 'solidFill'))
    const up = barColor('upBars')
    const down = barColor('downBars')
    const stock: NonNullable<typeof spec.options.stock> = {}
    if (up && up.toUpperCase() !== '#FFFFFF') stock.up = up
    if (down && down.toUpperCase() !== '#000000') stock.down = down
    if (subtype === 'hlc' || subtype === 'vhlc') {
      const lineColor = readColor(path(plotArea, 'stockChart', 'hiLowLines', 'spPr', 'ln', 'solidFill'))
      if (lineColor && lineColor.toUpperCase() !== '#000000') stock.up = lineColor
    }
    if (Object.keys(stock).length) spec.options.stock = stock
  }
  return spec
}

// ------------------------------------------------------------------ chartEx

const CHARTEX_TYPES: Record<string, ChartType> = {
  waterfall: 'waterfall', funnel: 'funnel', treemap: 'treemap', sunburst: 'sunburst', clusteredColumn: 'histogram', paretoLine: 'histogram', boxWhisker: 'boxplot',
  regionMap: 'map',
}

async function chartExChart(input: FrameImport, doc: Document): Promise<ChartSpec | null> {
  const { ctx, sheet, name } = input
  const root = doc.documentElement
  const data = new Map<string, Element>()
  for (const el of children(child(root, 'chartData'), 'data')) data.set(attr(el, 'id') ?? '', el)
  const seriesEls = descendants(child(root, 'chart'), 'series')
  const layouts = seriesEls.map((el) => attr(el, 'layoutId') ?? '')
  const main = layouts.find((id) => id !== 'paretoLine') ?? layouts[0]
  const type = CHARTEX_TYPES[main ?? '']
  if (!type) {
    ctx.report.dropped(PART, `Chart "${name}" on ${sheet.name} is a ${main || 'new'} chart, which this app cannot draw; it was left out`)
    return null
  }
  // Each series points at a data block holding its category and value references.
  const list: SeriesIn[] = []
  for (const el of seriesEls) {
    if (attr(el, 'layoutId') === 'paretoLine') continue
    const block = data.get(val(child(el, 'dataId')) ?? '')
    const dim = (kind: string) => children(block).find((d) => attr(d, 'type') === kind)
    const txData = path(el, 'tx', 'txData')
    list.push({
      group: type,
      secondary: false,
      order: list.length,
      name: text(child(txData, 'v')) || null,
      nameRef: text(child(txData, 'f')).trim() || null,
      cat: text(child(dim('cat') ?? null, 'f')).trim() || null,
      val: text(child(dim('val') ?? dim('size') ?? null, 'f')).trim() || null,
      size: null,
      color: null,
      smooth: false,
      labels: null,
      noLine: false,
      markerNone: false,
    })
  }
  const layout = list.length ? layoutOf(ctx, sheet, list, false) : null
  if (!layout) {
    ctx.report.dropped(PART, `Chart "${name}" on ${sheet.name}: its data could not be read; it was left out`)
    return null
  }
  for (const note of layout.approximations) ctx.report.approximated(PART, `Chart "${name}": ${note}`)
  let subtype = layouts.includes('paretoLine') ? 'pareto' : type === 'histogram' ? 'histogram' : 'default'
  if (type === 'map') {
    // Excel's filled map: the region names cached in the chart tell a US-states map from a world map.
    const names = descendants(child(root, 'chartData'), 'strDim').flatMap((dim) => descendants(dim, 'pt').map((pt) => text(pt)))
    subtype = guessMap(names)
    ctx.report.info(PART, `Chart "${name}": Excel's filled map was imported as a map chart`)
  }
  const spec = createSpec({ id: '', type, subtype, source: { sheetId: layout.sheetId, range: layout.range }, extraRanges: layout.extraRanges ?? [] })
  spec.orientation = layout.orientation
  spec.headers = layout.headers
  spec.categories = layout.categories
  spec.series = layout.series
  list.forEach((s, i) => {
    if (!layout.headers && s.name) spec.series[String(i)] = { ...(spec.series[String(i)] ?? {}), name: s.name }
  })
  const chart = child(root, 'chart')
  const title = child(chart, 'title')
  spec.title = title ? richText(child(title, 'tx')) : null
  const legend = path(chart, 'legend')
  const pos = attr(legend, 'pos')
  spec.legend = legend ? { show: true, position: pos === 't' ? 'top' : pos === 'l' ? 'left' : pos === 'r' ? 'right' : 'bottom' } : { show: false, position: 'bottom' }
  spec.dataLabels = descendants(chart, 'dataLabels').some((el) => attr(child(el, 'visibility'), 'value') !== '0')
  const first = seriesEls.find((el) => attr(el, 'layoutId') !== 'paretoLine')
  const layoutPr = child(first ?? null, 'layoutPr')
  if (type === 'waterfall') spec.options.totals = descendants(layoutPr, 'idx').map((el) => Number(val(el))).filter(Number.isInteger)
  if (type === 'histogram') {
    const binning = child(layoutPr, 'binning')
    const count = numAttr(child(binning, 'binCount'), 'val')
    const size = numAttr(child(binning, 'binSize'), 'val')
    if (count) { spec.options.binRule = 'count'; spec.options.binCount = count }
    else if (size) { spec.options.binRule = 'width'; spec.options.binWidth = size }
    spec.options.binClosed = attr(binning, 'intervalClosed') === 'l' ? 'left' : 'right'
    if (child(binning, 'underflow') || child(binning, 'overflow')) ctx.report.approximated(PART, `Chart "${name}": histogram overflow/underflow bins are not drawn`)
  }
  if (type === 'boxplot') {
    spec.options.quartiles = attr(child(layoutPr, 'statistics'), 'quartileMethod') === 'inclusive' ? 'inclusive' : 'exclusive'
    spec.options.outliers = attr(child(layoutPr, 'visibility'), 'outliers') !== '0'
  }
  return spec
}

/** Reads the chart behind a drawing's graphic frame into a chart drawing. */
export async function importChart(input: FrameImport): Promise<UniverDrawing | null> {
  const { ctx, drawingPath, frame, placement, sheet, name } = input
  const ref = descendants(frame, 'chart')[0]
  const rel = await ctx.pkg.rel(drawingPath, attrNS(ref, NS.r, 'id'))
  const doc = rel ? await ctx.pkg.xml(rel.target) : null
  if (!rel || !doc) return null
  const isChartEx = doc.documentElement.namespaceURI === NS.cx
  const spec = isChartEx ? await chartExChart(input, doc) : await classicChart(input, doc)
  if (!spec) return null
  const id = `chart-x${sheet.index + 1}-${Math.random().toString(36).slice(2, 10)}`
  spec.id = id
  ctx.report.info(PART, 'Excel charts were imported as editable charts that follow their cell ranges')
  return {
    subUnitId: sheet.id,
    drawingId: id,
    drawingType: DRAWING_TYPE_DOM,
    componentKey: 'sheet-chart',
    data: { spec },
    allowTransform: true,
    ...drawingPosition(placement),
  }
}
