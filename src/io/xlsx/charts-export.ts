import type { ICellData, IStyleData } from '@univerjs/presets'
import { columnName } from '../a1'
import { buildTable, type CellValue, type ChartTable, combineAreas, toNumber } from '../../charts/data'
import { type AxisSpec, type ChartSpec, dataTableShown, migrateSpec, tableOptionsOf } from '../../charts/model'
import { boxData } from '../../charts/options/boxplot'
import { exportStyleOf, seriesColor, THEME } from '../../charts/options/common'
import { BUILT_IN_STYLES, CHART_FONTS, type ChartStyleValues } from '../../charts/styles/model'
import { histogramBins, paretoItems } from '../../charts/options/histogram'
import { waterfall } from '../../charts/stats'
import { totalIndexes } from '../../charts/options/waterfall'
import { type ExportContext, type ExportSheet, quoteSheetName } from './context'
import type { AnchorOut, SheetGeometry, UniverDrawing } from './drawings'
import { altTextAttrs, decorativeXml, placementForExport } from './drawings'
import { chartColorsXml, chartStyleXml } from './chart-style'
import { CONTENT_TYPE, REL } from './package'
import { splitAreas } from './ranges'
import { colorOut } from './styles'
import { escapeXml, NS, xmlText } from './xml'
import {
  crossesXml, dispUnitsXml, dLblsXml, dPtXml, errBarsXml, fillXml, gridlinesXml, lineXml, markerXml, rotationXml,
  scalingXml as scalingOf, ticksXml, trendlineXml,
} from './chart-series-xml'
import { usesDateAxis } from '../../charts/options/cartesian'
import { stockLayout } from '../../charts/options/stock'
import { parseSourceRef } from '../../charts/ranges'

/**
 * This app's charts (ChartSpec) as real Excel charts that reference the sheet
 * ranges, so they stay live in Excel: classic chart parts (c:chartSpace) for the
 * families Excel has always had, chartEx parts (cx:chartSpace, Excel 2016) for
 * waterfall, funnel, treemap, sunburst, histogram/Pareto and box & whisker.
 * Heatmaps and gauges have no Excel chart type and are reported.
 *
 * The data layout is worked out with the chart feature's own table builder
 * (src/charts/data.ts), so the series Excel draws are the ones the app draws.
 */

const PART = 'Charts'
const CX1 = 'http://schemas.microsoft.com/office/drawing/2015/9/8/chartex'

interface SeriesRef {
  index: number
  name: string
  /** Header cell, when the range has a header row. */
  nameRef: string | null
  valRef: string
  values: Array<number | null>
  format: string | null
}

interface DataRefs {
  table: ChartTable
  /** Category labels: one reference per level (outermost first). */
  catRefs: string[]
  /** All the levels as one reference. */
  catSpan: string
  categories: string[]
  series: SeriesRef[]
}

function absolute(column: number, row: number): string {
  return `$${columnName(column)}$${row + 1}`
}

/** Columns a sheet can have in Excel; packs a cell's row and column into one number. */
const COLUMNS = 16384

/** One reference over neighbouring label columns: from the first one's start to the last one's end, area by area. */
function spanOf(refs: string[]): string {
  if (refs.length < 2) return refs[0] ?? ''
  const last = splitAreas(refs[refs.length - 1])
  const spans = splitAreas(refs[0]).map((area, i) => `${area.slice(0, area.lastIndexOf(':'))}:${last[i].slice(last[i].lastIndexOf(':') + 1)}`)
  return spans.length > 1 ? `(${spans.join(',')})` : spans[0]
}

/** Works out which cells hold each series, mirroring buildTable's reading of the range. */
function dataRefs(ctx: ExportContext, spec: ChartSpec): DataRefs | null {
  const sheet = ctx.data.sheets[spec.source.sheetId]
  const exported = ctx.sheets.find((candidate) => candidate.id === spec.source.sheetId)
  if (!sheet || !exported) return null
  const cells = (sheet.cellData ?? {}) as Record<number, Record<number, ICellData>>
  const styles = (ctx.data.styles ?? {}) as Record<string, IStyleData | null | undefined>
  const value = (r: number, c: number): CellValue => {
    const cell = cells[r]?.[c]
    if (!cell) return null
    if (cell.p?.body?.dataStream) return cell.p.body.dataStream.replace(/\r\n$/, '')
    if (cell.t === 3) return cell.v === 1 || cell.v === true
    return (cell.v ?? null) as CellValue
  }
  const format = (r: number, c: number) => {
    const s = cells[r]?.[c]?.s
    return (typeof s === 'string' ? styles[s] : (s as IStyleData | undefined))?.n?.pattern ?? null
  }
  // Every area of a multi-area source, joined the way the chart joins them, and the same join over the
  // cells' own positions, which says which sheet cell each joined cell is.
  const areas = [spec.source.range, ...(spec.extraRanges ?? [])]
  const inputOf = (cell: (r: number, c: number) => CellValue) => combineAreas(areas.map((range) => {
    const rows = Array.from({ length: range.endRow - range.startRow + 1 }, (_, i) => range.startRow + i)
    const columns = Array.from({ length: range.endColumn - range.startColumn + 1 }, (_, i) => range.startColumn + i)
    return {
      values: rows.map((r) => columns.map((c) => cell(r, c))),
      formatAt: (r: number, c: number) => format(r + range.startRow, c + range.startColumn),
      hiddenRows: new Set(rows.flatMap((r, i) => (sheet.rowData?.[r]?.hd ? [i] : []))),
      hiddenColumns: new Set(columns.flatMap((c, i) => (sheet.columnData?.[c]?.hd ? [i] : []))),
      at: { row: range.startRow, column: range.startColumn },
    }
  }))
  const { input, combined } = inputOf(value)
  const { values } = input
  const hiddenRows = input.hiddenRows ?? new Set<number>()
  const hiddenColumns = input.hiddenColumns ?? new Set<number>()
  const positions = inputOf((r, c) => r * COLUMNS + c).input.values
  const position = (r: number, c: number): [number, number] => {
    const cell = Number(positions[r][c])
    return [Math.floor(cell / COLUMNS), cell % COLUMNS]
  }
  const table = buildTable(input, tableOptionsOf(spec))
  if (!table.series.length) return null

  // The same trimming buildTable does: visible rows/columns with empty edges removed.
  const blank = (v: CellValue) => v === null || v === undefined || v === ''
  let rows = values.map((_, r) => r).filter((r) => !hiddenRows.has(r))
  let columns = (values[0] ?? []).map((_, c) => c).filter((c) => !hiddenColumns.has(c))
  const rowUsed = (r: number) => columns.some((c) => !blank(values[r][c]))
  while (rows.length && !rowUsed(rows[rows.length - 1])) rows.pop()
  while (rows.length && !rowUsed(rows[0])) rows.shift()
  const columnUsed = (c: number) => rows.some((r) => !blank(values[r][c]))
  while (columns.length && !columnUsed(columns[columns.length - 1])) columns.pop()
  while (columns.length && !columnUsed(columns[0])) columns.shift()
  const byRows = table.orientation === 'rows'
  const top = table.hasHeaders ? 1 : 0
  const lines = byRows ? rows : columns // what a series runs along the other way
  const along = byRows ? columns : rows
  const first = along[top]
  const last = along[along.length - 1]
  if (first === undefined) return null
  const sheetName = quoteSheetName(exported.name)
  /** A reference to oriented column `c`, over the data rows: one area, or `(A,B)` when the source has gaps. */
  const lineRef = (c: number) => {
    const runs: Array<{ from: [number, number]; to: [number, number] }> = []
    for (let i = first; i <= last; i++) {
      const [row, column] = byRows ? position(lines[c], i) : position(i, lines[c])
      const run = runs[runs.length - 1]
      if (run && (byRows ? row === run.to[0] && column === run.to[1] + 1 : column === run.to[1] && row === run.to[0] + 1)) run.to = [row, column]
      else runs.push({ from: [row, column], to: [row, column] })
    }
    const refs = runs.map(({ from, to }) => `${sheetName}!${absolute(from[1], from[0])}:${absolute(to[1], to[0])}`)
    return refs.length > 1 ? `(${refs.join(',')})` : refs[0]
  }
  /** The header cell of oriented column `c`. */
  const headerRef = (c: number) => {
    const [row, column] = byRows ? position(lines[c], along[0]) : position(along[0], lines[c])
    return `${sheetName}!${absolute(column, row)}`
  }
  const at = (r: number, c: number): CellValue => (byRows ? values[lines[c]]?.[along[r]] : values[along[r]]?.[lines[c]])
  const categoryColumns = table.levels.length || (table.hasCategories ? 1 : 0)
  const out: SeriesRef[] = []
  let next = 0
  for (let c = categoryColumns; c < lines.length && next < table.series.length; c++) {
    const numbers = Array.from({ length: table.rowCount }, (_, r) => toNumber(at(r + top, c)))
    const target = table.series[next]
    if (JSON.stringify(numbers) !== JSON.stringify(target.values)) continue
    out.push({ index: target.index, name: target.name, nameRef: table.hasHeaders ? headerRef(c) : null, valRef: lineRef(c), values: target.values, format: target.format })
    next++
  }
  if (out.length !== table.series.length) return null
  const catRefs = Array.from({ length: categoryColumns }, (_, c) => lineRef(c))
  if (areas.length > 1 && !combined) ctx.report.approximated(PART, `Chart "${spec.title || `${spec.type} chart`}": only the first area of its source was exported (its areas do not line up, so only that one is drawn)`)
  return { table, catRefs, catSpan: spanOf(catRefs), categories: table.categories, series: out }
}

// ------------------------------------------------------------------ classic charts

/**
 * The chart style being exported (src/charts/styles), set by chartAnchor for one chart at
 * a time. Null for Classic, whose charts are written exactly as before (Excel's own text
 * and gridline colours); otherwise its text, title and gridline colours and font are written.
 */
let LOOK: ChartStyleValues | null = null
const CLASSIC_LOOK = BUILT_IN_STYLES[0].values

function lookOf(spec: ChartSpec): ChartStyleValues | null {
  if (!spec.style) return null
  const values = exportStyleOf(spec).values
  const keys: Array<keyof ChartStyleValues> = ['background', 'plotFill', 'text', 'title', 'gridColor', 'gridStyle', 'font', 'titleSize', 'titleWeight', 'axisLabelSize', 'axisLine', 'border', 'lineWidth', 'markers']
  return keys.some((key) => values[key] !== CLASSIC_LOOK[key]) ? values : null
}

/** Run properties of styled text: colour, size, bold and the style's font. */
function runProps(color: string, size?: number, bold?: boolean): string {
  const font = CHART_FONTS[LOOK?.font ?? 'system']?.excel ?? 'Calibri'
  return `${size ? ` sz="${size}"` : ''}${bold === undefined ? '' : ` b="${bold ? 1 : 0}"`}><a:solidFill>${colorXml(color)}</a:solidFill><a:latin typeface="${escapeXml(font)}"/>`
}

function rich(textValue: string, size?: number, role: 'title' | 'text' = 'text'): string {
  const look = LOOK
  const props = look
    ? role === 'title' ? runProps(look.title, size ?? look.titleSize * 100, look.titleWeight === 'bold') : runProps(look.text, size)
    : null
  const paragraphs = textValue.split('\n').map((line) => props
    ? `<a:p><a:pPr><a:defRPr${props}</a:defRPr></a:pPr><a:r><a:rPr lang="en-US"${props}</a:rPr>${xmlText('a:t', line)}</a:r></a:p>`
    : `<a:p><a:pPr><a:defRPr${size ? ` sz="${size}"` : ''}/></a:pPr><a:r><a:rPr lang="en-US"${size ? ` sz="${size}"` : ''}/>${xmlText('a:t', line)}</a:r></a:p>`)
  return `<c:rich><a:bodyPr/><a:lstStyle/>${paragraphs.join('')}</c:rich>`
}

/** Text properties (c:txPr) for axis labels, the legend or an automatic title, in the style's colours. */
function lookTxPr(role: 'title' | 'text', rotation?: number | null): string {
  if (!LOOK && (rotation === null || rotation === undefined)) return ''
  const rot = rotation === null || rotation === undefined ? '' : ` rot="${Math.round(-rotation * 60000)}" vert="horz"`
  const props = LOOK
    ? `<a:defRPr${role === 'title' ? runProps(LOOK.title, LOOK.titleSize * 100, LOOK.titleWeight === 'bold') : runProps(LOOK.text, LOOK.axisLabelSize * 100)}</a:defRPr>`
    : '<a:defRPr/>'
  return `<c:txPr><a:bodyPr${rot}/><a:lstStyle/><a:p><a:pPr>${props}</a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>`
}

function titleXml(textValue: string): string {
  return `<c:title><c:tx>${rich(textValue, undefined, 'title')}</c:tx><c:overlay val="0"/></c:title>`
}

/** Gridlines in the style's colour and dash (none when the style has none). */
function styledGridlines(axis: AxisSpec): string {
  if (!LOOK) return gridlinesXml(axis)
  if (LOOK.gridStyle === 'none') return ''
  const line = `<c:spPr><a:ln w="9525"><a:solidFill>${colorXml(LOOK.gridColor)}</a:solidFill>${LOOK.gridStyle === 'dashed' ? '<a:prstDash val="dash"/>' : ''}</a:ln></c:spPr>`
  return `${axis.gridlines ? `<c:majorGridlines>${line}</c:majorGridlines>` : ''}${axis.minorGridlines ? `<c:minorGridlines>${line}</c:minorGridlines>` : ''}`
}

/** An axis's line (c:spPr) and label text (c:txPr), in CT_CatAx/CT_ValAx order after tickLblPos. */
function axisLookXml(axis: AxisSpec): string {
  if (!LOOK) return rotationXml(axis)
  const line = LOOK.axisLine ? `<c:spPr><a:ln w="9525"><a:solidFill>${colorXml(LOOK.text)}</a:solidFill></a:ln></c:spPr>` : '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>'
  return `${line}${lookTxPr('text', axis.labelRotation)}`
}

function strCache(values: string[]): string {
  return `<c:strCache><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${escapeXml(v)}</c:v></c:pt>`).join('')}</c:strCache>`
}

function numCache(values: Array<number | null>, format: string | null): string {
  return `<c:numCache><c:formatCode>${escapeXml(format ?? 'General')}</c:formatCode><c:ptCount val="${values.length}"/>${values.map((v, i) => (v === null ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join('')}</c:numCache>`
}

function colorXml(hex: string): string {
  return `<a:srgbClr val="${(colorOut(hex)?.argb ?? 'FF257DE0').slice(2)}"/>`
}

interface SerOptions {
  idx: number
  spec: ChartSpec
  ref: SeriesRef
  refs: DataRefs
  kind: 'bar' | 'line' | 'area' | 'pie' | 'scatter' | 'bubble' | 'radar' | 'stock'
  size?: SeriesRef
  markers?: boolean
  smooth?: boolean
  scatterLines?: boolean
  stacked?: boolean
  /** Turns a reference typed in the app (`Sheet1!E2:E9`, `E2:E9`) into an absolute Excel one. */
  resolve?: (ref: string) => string | null
}

function txXml(spec: ChartSpec, ref: SeriesRef): string {
  const name = spec.series[String(ref.index)]?.name
  if (name || !ref.nameRef) return `<c:tx><c:v>${escapeXml(name || ref.name)}</c:v></c:tx>`
  return `<c:tx><c:strRef><c:f>${escapeXml(ref.nameRef)}</c:f>${strCache([ref.name])}</c:strRef></c:tx>`
}

function catXml(refs: DataRefs, tag: 'cat' | 'xVal'): string {
  if (!refs.catRefs.length) return ''
  const table = refs.table
  if (table.categoryValues && refs.catRefs.length === 1) {
    return `<c:${tag}><c:numRef><c:f>${escapeXml(refs.catRefs[0])}</c:f>${numCache(table.categoryValues, table.categoryFormat)}</c:numRef></c:${tag}>`
  }
  if (refs.catRefs.length > 1) {
    // Several label columns: a multi-level category reference over all of them.
    return `<c:${tag}><c:multiLvlStrRef><c:f>${escapeXml(refs.catSpan)}</c:f></c:multiLvlStrRef></c:${tag}>`
  }
  return `<c:${tag}><c:strRef><c:f>${escapeXml(refs.catRefs[0])}</c:f>${strCache(refs.categories)}</c:strRef></c:${tag}>`
}

function valXml(ref: SeriesRef, tag: 'val' | 'yVal' | 'bubbleSize'): string {
  return `<c:${tag}><c:numRef><c:f>${escapeXml(ref.valRef)}</c:f>${numCache(ref.values, ref.format)}</c:numRef></c:${tag}>`
}

function labelsXml(spec: ChartSpec, show: boolean): string {
  if (!show) return ''
  const format = spec.labelFormat ? `<c:numFmt formatCode="${escapeXml(spec.labelFormat)}" sourceLinked="0"/>` : ''
  return `<c:dLbls>${format}<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>`
}

function serXml(o: SerOptions): string {
  const { spec, ref, refs, idx, kind } = o
  const color = seriesColor(spec, ref.index)
  const override = spec.series[String(ref.index)] ?? {}
  const labels = override.labels ?? spec.dataLabels
  const lineLike = kind === 'line' || kind === 'scatter' || kind === 'radar' || kind === 'stock'
  const width = override.lineWidth ?? (LOOK ? LOOK.lineWidth * 1.5 : 3)
  let spPr: string
  if (kind === 'stock') spPr = '<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>'
  else if (kind === 'scatter' && !o.scatterLines) spPr = '<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>'
  else if (lineLike) spPr = `<c:spPr>${lineXml(color, width, override.dash)}</c:spPr>`
  else if (kind === 'pie') spPr = ''
  else spPr = `<c:spPr><a:solidFill>${colorXml(color)}</a:solidFill></c:spPr>`
  const markerFallback = (o.markers === false && !LOOK?.markers) || kind === 'stock' ? 'none' : 'circle'
  const marker = lineLike ? (kind === 'stock' ? '<c:marker><c:symbol val="none"/></c:marker>' : markerXml(override.marker, color, markerFallback)) : ''
  const head = `<c:idx val="${idx}"/><c:order val="${idx}"/>${txXml(spec, ref)}${spPr}`
  const host = kind === 'bar' ? (o.stacked ? 'stackedBar' : 'bar') : kind === 'pie' ? 'pie' : kind === 'area' ? 'area' : kind === 'radar' ? 'radar' : kind === 'scatter' || kind === 'bubble' ? 'scatter' : 'line'
  const lbl = override.label ? dLblsXml(override.label, labels, host, spec.labelFormat) : labelsXml(spec, labels)
  const trend = override.trendline && !o.stacked && (kind === 'bar' || kind === 'line' || kind === 'area' || kind === 'scatter' || kind === 'bubble') ? trendlineXml(override.trendline, color) : ''
  const resolve = o.resolve ?? (() => null)
  const xy = kind === 'scatter' || kind === 'bubble'
  const errors = o.stacked || kind === 'pie' || kind === 'radar' || kind === 'stock' ? '' : [
    override.errorBars?.x && xy ? errBarsXml(override.errorBars.x, 'x', resolve) : '',
    override.errorBars?.y ? errBarsXml(override.errorBars.y, xy ? 'y' : null, resolve) : '',
  ].join('')
  const points = kind === 'pie' ? '' : dPtXml(override.points, kind === 'stock' || kind === 'radar' ? 'line' : kind, override.invertIfNegative === true)
  const invert = `<c:invertIfNegative val="${override.invertIfNegative ? 1 : 0}"/>`
  switch (kind) {
    case 'bar': return `<c:ser>${head}${invert}${points}${lbl}${trend}${errors}${catXml(refs, 'cat')}${valXml(ref, 'val')}</c:ser>`
    case 'line': return `<c:ser>${head}${marker}${points}${lbl}${trend}${errors}${catXml(refs, 'cat')}${valXml(ref, 'val')}<c:smooth val="${o.smooth || override.smooth ? 1 : 0}"/></c:ser>`
    case 'stock': return `<c:ser>${head}${marker}${catXml(refs, 'cat')}${valXml(ref, 'val')}<c:smooth val="0"/></c:ser>`
    case 'area': return `<c:ser>${head}${points}${lbl}${trend}${errors}${catXml(refs, 'cat')}${valXml(ref, 'val')}</c:ser>`
    case 'pie': {
      const slices = refs.categories.map((_, i) => {
        const point = override.points?.[String(i)]
        const fill = point?.color ?? seriesColor(spec, i)
        const explosion = point?.explode ? `<c:explosion val="${Math.round(point.explode)}"/>` : ''
        return `<c:dPt><c:idx val="${i}"/><c:bubble3D val="0"/>${explosion}<c:spPr><a:solidFill>${colorXml(fill)}</a:solidFill><a:ln w="12700"><a:solidFill>${LOOK ? colorXml(LOOK.background) : '<a:srgbClr val="FFFFFF"/>'}</a:solidFill></a:ln></c:spPr></c:dPt>`
      }).join('')
      return `<c:ser>${head}${slices}${lbl}${catXml(refs, 'cat')}${valXml(ref, 'val')}</c:ser>`
    }
    case 'radar': return `<c:ser>${head}${marker}${lbl}${catXml(refs, 'cat')}${valXml(ref, 'val')}</c:ser>`
    case 'scatter': return `<c:ser>${head}${marker}${points}${lbl}${trend}${errors}${catXml(refs, 'xVal')}${valXml(ref, 'yVal')}<c:smooth val="${override.smooth ? 1 : 0}"/></c:ser>`
    case 'bubble': return `<c:ser>${head}${invert}${points}${lbl}${trend}${errors}${catXml(refs, 'xVal')}${valXml(ref, 'yVal')}${o.size ? valXml(o.size, 'bubbleSize') : ''}<c:bubble3D val="0"/></c:ser>`
  }
}

/**
 * A stock chart's groups (Excel's c:stockChart, with c:hiLowLines and, with an open price,
 * c:upDownBars in the candle colours), and for the volume subtypes the volume as a c:barChart
 * before it. Series go in Excel's order: volume, open, high, low, close. Null (reported) when the
 * columns are not in the order the subtype needs: Excel would refuse that chart too.
 */
function stockGroupsXml(spec: ChartSpec, refs: DataRefs, shown: SeriesRef[], ctx: ExportContext, name: string): { groups: string[]; volume: boolean } | null {
  const layout = stockLayout(spec, refs.table)
  if ('error' in layout) {
    ctx.report.approximated(PART, `Chart "${name}" was not exported: ${layout.error}`)
    return null
  }
  const refOf = (index: number) => shown.find((r) => r.index === index) ?? null
  const { open, high, low, close, volume } = layout.columns
  const prices = [open, high, low, close].flatMap((s) => (s ? [refOf(s.index)!] : []))
  const volumeRef = volume ? refOf(volume.index) : null
  if (layout.legacyVolume) ctx.report.approximated(PART, `Chart "${name}": the volume panel was exported as Excel's volume stock chart (volume behind the prices)`)
  const stock = spec.options.stock ?? {}
  const line = `<c:spPr><a:ln w="9525">${stock.up && !open ? `<a:solidFill>${colorXml(stock.up)}</a:solidFill>` : '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>'}</a:ln></c:spPr>`
  const fill = (color: string | undefined, fallback: string) => `<a:solidFill>${color ? colorXml(color) : `<a:srgbClr val="${fallback}"/>`}</a:solidFill>`
  const border = '<a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>'
  const bars = open
    ? `<c:upDownBars><c:gapWidth val="150"/><c:upBars><c:spPr>${fill(stock.up, 'FFFFFF')}${border}</c:spPr></c:upBars><c:downBars><c:spPr>${fill(stock.down, '000000')}${border}</c:spPr></c:downBars></c:upDownBars>`
    : ''
  const first = volumeRef ? 1 : 0
  const sers = prices.map((ref, i) => {
    // High-low-close: the close is a short dash marker beside the high-low line, as Excel draws it.
    const closeTick = !open && i === prices.length - 1
    const marker = closeTick ? '<c:marker><c:symbol val="dash"/><c:size val="5"/><c:spPr><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:marker>' : '<c:marker><c:symbol val="none"/></c:marker>'
    return `<c:ser><c:idx val="${first + i}"/><c:order val="${first + i}"/>${txXml(spec, ref)}<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>${marker}${catXml(refs, 'cat')}${valXml(ref, 'val')}<c:smooth val="0"/></c:ser>`
  }).join('')
  const groups: string[] = []
  if (volumeRef) {
    groups.push(`<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${serXml({ idx: 0, spec, ref: volumeRef, refs, kind: 'bar' })}<c:gapWidth val="150"/><c:axId val="111"/><c:axId val="222"/></c:barChart>`)
  }
  const axes = volumeRef ? '<c:axId val="333"/><c:axId val="444"/>' : '<c:axId val="111"/><c:axId val="222"/>'
  groups.push(`<c:stockChart>${sers}<c:hiLowLines>${line}</c:hiLowLines>${bars}${axes}</c:stockChart>`)
  return { groups, volume: !!volumeRef }
}

function axisTitle(axis: AxisSpec): string {
  return axis.title ? `<c:title><c:tx>${rich(axis.title, LOOK ? LOOK.axisLabelSize * 100 : 1000)}</c:tx><c:overlay val="0"/></c:title>` : ''
}

/**
 * A category axis (or, for dates, Excel's date axis, which spaces points by
 * time). `crossesAt` is where it crosses the value axis, in value-axis units.
 */
function catAxXml(id: number, cross: number, position: string, axis: AxisSpec, deleted = false, crossesAt: number | null = null, date = false): string {
  const tag = date ? 'c:dateAx' : 'c:catAx'
  const tail = date
    ? '<c:auto val="1"/><c:lblOffset val="100"/><c:baseTimeUnit val="days"/>'
    : '<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>'
  const format = date && axis.format ? `<c:numFmt formatCode="${escapeXml(axis.format)}" sourceLinked="0"/>` : '<c:numFmt formatCode="General" sourceLinked="1"/>'
  return `<${tag}><c:axId val="${id}"/>${scalingOf(axis, false)}<c:delete val="${deleted ? 1 : 0}"/><c:axPos val="${position}"/>${styledGridlines(axis)}${axisTitle(axis)}${format}${ticksXml(axis)}${axisLookXml(axis)}<c:crossAx val="${cross}"/>${crossesXml(crossesAt)}${tail}</${tag}>`
}

function valAxXml(id: number, cross: number, position: string, axis: AxisSpec, crosses: 'autoZero' | 'max' = 'autoZero', between: 'between' | 'midCat' = 'between', crossesAt: number | null = null): string {
  const format = axis.format ? `<c:numFmt formatCode="${escapeXml(axis.format)}" sourceLinked="0"/>` : '<c:numFmt formatCode="General" sourceLinked="1"/>'
  return `<c:valAx><c:axId val="${id}"/>${scalingOf(axis, true)}<c:delete val="0"/><c:axPos val="${position}"/>${styledGridlines(axis)}${axisTitle(axis)}${format}${ticksXml(axis)}${axisLookXml(axis)}<c:crossAx val="${cross}"/>${crossesXml(crossesAt, crosses)}<c:crossBetween val="${between}"/>${dispUnitsXml(axis)}</c:valAx>`
}

function legendXml(spec: ChartSpec, seriesCount: number, hiddenEntries: number[] = []): string {
  const show = spec.legend.show === 'auto' ? seriesCount > 1 || spec.type === 'pie' : spec.legend.show
  // A data table with legend keys stands in for the legend, as drawn in the app.
  if (!show || (dataTableShown(spec) && spec.dataTable.showLegendKeys)) return ''
  const pos = { top: 't', bottom: 'b', left: 'l', right: 'r' }[spec.legend.position]
  // Series left out of the legend (Excel: select the legend entry and delete it).
  const entries = hiddenEntries.map((i) => `<c:legendEntry><c:idx val="${i}"/><c:delete val="1"/></c:legendEntry>`).join('')
  return `<c:legend><c:legendPos val="${pos}"/>${entries}<c:overlay val="0"/>${lookTxPr('text')}</c:legend>`
}

/**
 * Excel's data table under the plot (CT_DTable). In CT_PlotArea it follows the
 * axes and comes before the plot area's spPr.
 */
export function dataTableXml(spec: ChartSpec): string {
  if (!dataTableShown(spec)) return ''
  const { horizontalBorders, verticalBorders, outline, showLegendKeys } = spec.dataTable
  const flag = (on: boolean) => (on ? '1' : '0')
  return `<c:dTable><c:showHorzBorder val="${flag(horizontalBorders)}"/><c:showVertBorder val="${flag(verticalBorders)}"/><c:showOutline val="${flag(outline)}"/><c:showKeys val="${flag(showLegendKeys)}"/></c:dTable>`
}

/** The title Excel shows: none for an automatic title over several series, the series name for one. */
function titlePart(spec: ChartSpec, seriesCount: number, linked: { ref: string; text: string } | null = null): string {
  // A title linked to a cell: Excel keeps the reference and shows the cell's text.
  if (linked) return `<c:title><c:tx><c:strRef><c:f>${escapeXml(linked.ref)}</c:f>${strCache([linked.text])}</c:strRef></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`
  const subtitle = spec.subtitle ? `\n${spec.subtitle}` : ''
  if (spec.title === null) {
    // An automatic title (the series name) has no text of its own; a styled one still gets the style's colours.
    const auto = LOOK ? `<c:title><c:overlay val="0"/>${lookTxPr('title')}</c:title>` : ''
    return seriesCount === 1 && !subtitle ? `${auto}<c:autoTitleDeleted val="0"/>` : '<c:autoTitleDeleted val="1"/>'
  }
  if (spec.title === '' && !subtitle) return '<c:autoTitleDeleted val="1"/>'
  return `${titleXml(`${spec.title}${subtitle}`)}<c:autoTitleDeleted val="0"/>`
}

/** `Sheet1!E2:E9` or `E2:E9` (the source sheet) as an absolute, quoted Excel reference. */
function absoluteRef(ctx: ExportContext, spec: ChartSpec, text: string): string | null {
  const parsed = parseSourceRef(text)
  if (!parsed) return null
  const sheet = parsed.sheet
    ? ctx.sheets.find((s) => s.name.toLowerCase() === parsed.sheet!.toLowerCase())
    : ctx.sheets.find((s) => s.id === spec.source.sheetId)
  if (!sheet) return null
  const { startRow, endRow, startColumn, endColumn } = parsed.range
  const area = startRow === endRow && startColumn === endColumn ? absolute(startColumn, startRow) : `${absolute(startColumn, startRow)}:${absolute(endColumn, endRow)}`
  return `${quoteSheetName(sheet.name)}!${area}`
}

/** The title cell of a chart whose title is linked to one, with its current text. */
function linkedTitle(ctx: ExportContext, spec: ChartSpec): { ref: string; text: string } | null {
  if (!spec.titleRef) return null
  const ref = absoluteRef(ctx, spec, spec.titleRef)
  const parsed = parseSourceRef(spec.titleRef)
  if (!ref || !parsed) return null
  const sheet = parsed.sheet ? ctx.sheets.find((s) => s.name.toLowerCase() === parsed.sheet!.toLowerCase()) : ctx.sheets.find((s) => s.id === spec.source.sheetId)
  const cell = (ctx.data.sheets[sheet?.id ?? '']?.cellData as Record<number, Record<number, ICellData>> | undefined)?.[parsed.range.startRow]?.[parsed.range.startColumn]
  const v = cell?.v
  return { ref, text: v === null || v === undefined ? '' : String(v) }
}

function classicChartXml(ctx: ExportContext, original: ChartSpec, refs: DataRefs, name: string): string | null {
  let spec = original
  if (spec.type === 'map') {
    // Excel's filled maps are drawn by Bing's map service, which a file cannot carry: a column chart of the same data instead.
    ctx.report.approximated(PART, `Chart "${name}": Excel's filled map needs Bing map services, so the map was exported as a column chart of the same data`)
    spec = { ...spec, type: 'column', subtype: 'clustered' }
  }
  const shown = refs.series.filter((s) => !spec.series[String(s.index)]?.hidden)
  if (!shown.length) return null
  const { type, subtype } = spec
  const groups: string[] = []
  const axes: string[] = []
  const primary = '<c:axId val="111"/><c:axId val="222"/>'
  const secondary = '<c:axId val="333"/><c:axId val="444"/>'
  const categoryAxes = (horizontal = false) => {
    if (horizontal) {
      // The app lists bar categories top to bottom; Excel draws the first at the bottom unless the
      // category axis is reversed ("Categories in reverse order", maxMin), with the value axis then
      // crossing at the maximum category so it stays at the bottom. The app's own "reverse" flips that.
      const topDown = !spec.axes.x.reverse
      axes.push(catAxXml(111, 222, 'l', { ...spec.axes.x, reverse: topDown }, false, crossY), valAxXml(222, 111, 'b', spec.axes.y, topDown ? 'max' : 'autoZero'))
      return
    }
    axes.push(catAxXml(111, 222, 'b', spec.axes.x, false, crossY, dateAxis), valAxXml(222, 111, 'l', spec.axes.y))
  }
  const grouping = subtype === 'stacked' ? 'stacked' : subtype === 'percent' ? 'percentStacked' : null
  const resolve = (text: string) => absoluteRef(ctx, spec, text)
  const stacked = grouping !== null
  const sers = (kind: SerOptions['kind'], list = shown, extra: Partial<SerOptions> = {}) => list.map((ref, i) => serXml({ idx: i, spec, ref, refs, kind, stacked, resolve, ...extra })).join('')
  // Stock charts put trading days side by side unless their x axis is set to a date axis (gaps for non-trading days).
  const dateAxis = usesDateAxis(spec, refs.table) && (spec.type !== 'stock' || spec.axes.x.kind === 'date')
  const crossY = spec.axes.y.crossesAt

  switch (type) {
    case 'column': case 'bar': {
      const overlap = grouping ? '<c:overlap val="100"/>' : spec.options.overlap ? `<c:overlap val="${Math.round(spec.options.overlap)}"/>` : ''
      groups.push(`<c:barChart><c:barDir val="${type === 'bar' ? 'bar' : 'col'}"/><c:grouping val="${grouping ?? 'clustered'}"/><c:varyColors val="0"/>${sers('bar')}<c:gapWidth val="${Math.round(spec.options.gapWidth)}"/>${overlap}${primary}</c:barChart>`)
      categoryAxes(type === 'bar')
      break
    }
    case 'line': {
      if (subtype === 'step') ctx.report.approximated(PART, `Chart "${name}": step lines are exported as straight lines (Excel has no step line)`)
      const markers = subtype === 'markers'
      groups.push(`<c:lineChart><c:grouping val="${subtype === 'stacked' ? 'stacked' : 'standard'}"/><c:varyColors val="0"/>${sers('line', shown, { markers, smooth: subtype === 'smooth' })}<c:marker val="1"/>${primary}</c:lineChart>`)
      categoryAxes()
      break
    }
    case 'area':
      groups.push(`<c:areaChart><c:grouping val="${grouping ?? 'standard'}"/><c:varyColors val="0"/>${sers('area')}${primary}</c:areaChart>`)
      categoryAxes()
      break
    case 'pie': {
      if (shown.length > 1) ctx.report.approximated(PART, `Chart "${name}": a pie shows one series; only the first was exported`)
      const ser = serXml({ idx: 0, spec, ref: shown[0], refs, kind: 'pie' })
      groups.push(subtype === 'doughnut'
        ? `<c:doughnutChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/><c:holeSize val="${Math.round(spec.options.holeSize)}"/></c:doughnutChart>`
        : `<c:pieChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/></c:pieChart>`)
      break
    }
    case 'scatter': case 'bubble': {
      const bubble = type === 'bubble'
      // X is the category column when it holds numbers, otherwise the first series (as the app draws it).
      let ys = shown
      let local = refs
      if (!refs.table.categoryValues && shown.length >= (bubble ? 3 : 2)) {
        local = { ...refs, catRefs: [shown[0].valRef], table: { ...refs.table, categoryValues: shown[0].values, categoryFormat: shown[0].format } }
        ys = shown.slice(1)
      }
      if (bubble) {
        const pairs: string[] = []
        for (let i = 0; i + 1 < ys.length; i += 2) pairs.push(serXml({ idx: i / 2, spec, ref: ys[i], refs: local, kind: 'bubble', size: ys[i + 1], resolve }))
        groups.push(`<c:bubbleChart><c:varyColors val="0"/>${pairs.join('')}<c:bubbleScale val="100"/><c:showNegBubbles val="0"/>${primary}</c:bubbleChart>`)
      } else {
        groups.push(`<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${ys.map((ref, i) => serXml({ idx: i, spec, ref, refs: local, kind: 'scatter', scatterLines: subtype === 'lines', resolve })).join('')}${primary}</c:scatterChart>`)
      }
      axes.push(valAxXml(111, 222, 'b', spec.axes.x, 'autoZero', 'midCat', crossY), valAxXml(222, 111, 'l', spec.axes.y, 'autoZero', 'midCat', spec.axes.x.crossesAt))
      break
    }
    case 'radar':
      groups.push(`<c:radarChart><c:radarStyle val="${subtype === 'filled' ? 'filled' : 'marker'}"/><c:varyColors val="0"/>${sers('radar')}${primary}</c:radarChart>`)
      axes.push(catAxXml(111, 222, 'b', spec.axes.x), valAxXml(222, 111, 'l', spec.axes.y, 'autoZero', 'between'))
      break
    case 'stock': {
      const xml = stockGroupsXml(spec, refs, shown, ctx, name)
      if (!xml) return null
      groups.push(...xml.groups)
      if (xml.volume) {
        // Excel's volume stock charts: the volume columns on the primary axes (left), the prices on
        // the secondary ones (right, crossing at the maximum), sharing one hidden category axis.
        axes.push(catAxXml(111, 222, 'b', spec.axes.x, false, null, dateAxis), valAxXml(222, 111, 'l', spec.axes.y2))
        axes.push(catAxXml(333, 444, 'b', spec.axes.x, true, null, dateAxis), valAxXml(444, 333, 'r', spec.axes.y, 'max'))
      } else categoryAxes()
      break
    }
    case 'combo': {
      const by = (kind: 'column' | 'line' | 'area', second: boolean) => shown.filter((s) => (spec.series[String(s.index)]?.kind ?? (s === shown[0] || shown.length === 1 ? 'column' : 'line')) === kind && Boolean(spec.series[String(s.index)]?.secondary) === second)
      let idx = 0
      const emit = (second: boolean) => {
        const ids = second ? secondary : primary
        const columns = by('column', second)
        const lines = by('line', second)
        const areas = by('area', second)
        if (columns.length) groups.push(`<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${columns.map((ref) => serXml({ idx: idx++, spec, ref, refs, kind: 'bar', resolve })).join('')}<c:gapWidth val="${Math.round(spec.options.gapWidth)}"/>${spec.options.overlap ? `<c:overlap val="${Math.round(spec.options.overlap)}"/>` : ''}${ids}</c:barChart>`)
        if (areas.length) groups.push(`<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>${areas.map((ref) => serXml({ idx: idx++, spec, ref, refs, kind: 'area', resolve })).join('')}${ids}</c:areaChart>`)
        if (lines.length) groups.push(`<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${lines.map((ref) => serXml({ idx: idx++, spec, ref, refs, kind: 'line', markers: false, smooth: spec.series[String(ref.index)]?.smooth, resolve })).join('')}<c:marker val="1"/>${ids}</c:lineChart>`)
        return columns.length + lines.length + areas.length
      }
      emit(false)
      const hasSecondary = emit(true) > 0
      categoryAxes()
      if (hasSecondary) axes.push(catAxXml(333, 444, 'b', spec.axes.x, true), valAxXml(444, 333, 'r', spec.axes.y2, 'max'))
      break
    }
    default:
      return null
  }
  const hidden = shown.flatMap((ref, i) => (spec.series[String(ref.index)]?.legendHidden ? [i] : []))
  const linked = linkedTitle(ctx, spec)
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="${NS.c}" xmlns:a="${NS.a}" xmlns:r="${NS.r}"><c:roundedCorners val="0"/><c:chart>${titlePart(spec, groups.join("").split("<c:ser>").length - 1, linked)}<c:plotArea><c:layout/>${groups.join('')}${axes.join('')}${dataTableXml(spec)}${fillXml(spec.plotArea.fill ?? LOOK?.plotFill ?? null, spec.plotArea.border)}</c:plotArea>${legendXml(spec, shown.length, hidden)}<c:plotVisOnly val="${spec.includeHidden ? 0 : 1}"/><c:dispBlanksAs val="gap"/></c:chart>${fillXml(spec.chartArea.fill ?? (LOOK ? LOOK.background : null), spec.chartArea.border ?? (LOOK?.border ? LOOK.gridColor : null))}</c:chartSpace>`
}

// ------------------------------------------------------------------ chartEx

const CHARTEX_LAYOUT: Partial<Record<ChartSpec['type'], string>> = {
  waterfall: 'waterfall', funnel: 'funnel', treemap: 'treemap', sunburst: 'sunburst', histogram: 'clusteredColumn', boxplot: 'boxWhisker',
}

function cxStr(textValue: string): string {
  return `<cx:tx><cx:txData><cx:v>${escapeXml(textValue)}</cx:v></cx:txData></cx:tx>`
}

function solid(hex: string): string {
  return `<cx:spPr><a:solidFill>${colorXml(hex)}</a:solidFill></cx:spPr>`
}

function chartExXml(ctx: ExportContext, spec: ChartSpec, refs: DataRefs, name: string): string | null {
  const minimal = ctx.chartEx === 'minimal'
  const layout = CHARTEX_LAYOUT[spec.type]
  if (!layout) return null
  const shown = refs.series.filter((s) => !spec.series[String(s.index)]?.hidden)
  if (!shown.length) return null
  const single = spec.type !== 'boxplot'
  const list = single ? shown.slice(0, 1) : shown
  if (single && shown.length > 1) ctx.report.approximated(PART, `Chart "${name}": a ${spec.type} chart in Excel shows one series; only the first was exported`)
  const n = refs.table.rowCount
  // A Pareto over labelled rows adds the values up per label; without labels it bins them like a histogram.
  const aggregated = spec.type === 'histogram' && spec.subtype === 'pareto' && refs.catRefs.length > 0
  const catDim = () => {
    if (!refs.catRefs.length) return ''
    // Hierarchy levels are listed innermost first.
    const levels = refs.table.levels.length ? [...refs.table.levels].reverse().map((level) => level.values) : [refs.categories]
    return `<cx:strDim type="cat"><cx:f>${escapeXml(refs.catSpan)}</cx:f>${levels.map((values) => `<cx:lvl ptCount="${n}">${values.map((v, i) => `<cx:pt idx="${i}">${escapeXml(v)}</cx:pt>`).join('')}</cx:lvl>`).join('')}</cx:strDim>`
  }
  const data = list.map((ref, i) => `<cx:data id="${i}">${aggregated || spec.type !== 'histogram' ? catDim() : ''}<cx:numDim type="${spec.type === 'treemap' || spec.type === 'sunburst' ? 'size' : 'val'}"><cx:f>${escapeXml(ref.valRef)}</cx:f><cx:lvl ptCount="${n}" formatCode="${escapeXml(ref.format ?? 'General')}">${ref.values.map((v, k) => (v === null ? '' : `<cx:pt idx="${k}">${v}</cx:pt>`)).join('')}</cx:lvl></cx:numDim></cx:data>`).join('')

  const layoutPr = (): string => {
    switch (spec.type) {
      case 'waterfall':
        return totalIndexes(spec, refs.table.categories).length ? `<cx:layoutPr><cx:subtotals>${totalIndexes(spec, refs.table.categories).map((i) => `<cx:idx val="${i}"/>`).join('')}</cx:subtotals></cx:layoutPr>` : ''
      case 'histogram': {
        if (aggregated) return '<cx:layoutPr><cx:aggregation/></cx:layoutPr>'
        const rule = spec.options.binRule
        const inner = rule === 'count' ? `<cx:binCount val="${spec.options.binCount}"/>` : rule === 'width' ? `<cx:binSize val="${spec.options.binWidth}"/>` : ''
        if (rule === 'scott') ctx.report.approximated(PART, `Chart "${name}": Scott's bin rule is exported as Excel's automatic bins`)
        return `<cx:layoutPr><cx:binning intervalClosed="${spec.options.binClosed === 'left' ? 'l' : 'r'}">${inner}</cx:binning></cx:layoutPr>`
      }
      case 'boxplot':
        return `<cx:layoutPr><cx:visibility meanLine="0" meanMarker="1" nonoutliers="0" outliers="${spec.options.outliers ? 1 : 0}"/><cx:statistics quartileMethod="${spec.options.quartiles}"/></cx:layoutPr>`
      case 'treemap':
        return '<cx:layoutPr><cx:parentLabelLayout val="overlapping"/></cx:layoutPr>'
      default:
        return ''
    }
  }
  const labels = spec.dataLabels ? '<cx:dataLabels pos="outEnd"><cx:visibility seriesName="0" categoryName="0" value="1"/></cx:dataLabels>' : ''
  const series = list.map((ref, i) => {
    const seriesName = spec.series[String(ref.index)]?.name || ref.name
    const tx = ref.nameRef && !spec.series[String(ref.index)]?.name
      ? `<cx:tx><cx:txData><cx:f>${escapeXml(ref.nameRef)}</cx:f><cx:v>${escapeXml(seriesName)}</cx:v></cx:txData></cx:tx>`
      : cxStr(seriesName)
    // Colours: the series' own colour for single-colour types; waterfall bars by kind as the app draws
    // them; treemap and sunburst take Excel's colourful palette from the colour style part.
    let fill = ''
    let points = ''
    if (!minimal && spec.type === 'waterfall') {
      points = waterfall(ref.values, totalIndexes(spec, refs.table.categories)).map((step, k) => (step ? `<cx:dataPt idx="${k}">${solid(THEME[step.kind])}</cx:dataPt>` : '')).join('')
    } else if (!minimal && spec.type !== 'treemap' && spec.type !== 'sunburst') {
      fill = solid(seriesColor(spec, ref.index))
    }
    return `<cx:series layoutId="${layout}" uniqueId="{0000000${i}-0000-4000-8000-00000000000${i}}">${tx}${fill}${points}${labels}<cx:dataId val="${i}"/>${layoutPr()}</cx:series>`
  }).join('')
  const pareto = spec.type === 'histogram' && spec.subtype === 'pareto'
    ? `<cx:series layoutId="paretoLine" ownerIdx="0" uniqueId="{00000009-0000-4000-8000-000000000009}"><cx:axisId val="2"/></cx:series>`
    : ''
  const title = spec.title ? `<cx:title pos="t" align="ctr" overlay="0">${cxStr(spec.title)}</cx:title>` : ''
  const hasAxes = !['treemap', 'sunburst', 'funnel'].includes(spec.type)
  const axes = hasAxes
    ? `<cx:axis id="0"><cx:catScaling gapWidth="${spec.type === 'histogram' ? 0 : 0.5}"/><cx:tickLabels/></cx:axis><cx:axis id="1"><cx:valScaling/><cx:majorGridlines/><cx:tickLabels/></cx:axis>${pareto ? '<cx:axis id="2"><cx:valScaling max="1" min="0"/><cx:units unit="percentage"/><cx:tickLabels/></cx:axis>' : ''}`
    : spec.type === 'funnel' ? '<cx:axis id="0"><cx:catScaling gapWidth="0.06"/><cx:tickLabels/></cx:axis>' : ''
  const showLegend = spec.legend.show === true || (spec.legend.show === 'auto' && (spec.type === 'treemap' || spec.type === 'sunburst' || list.length > 1))
  const legend = showLegend ? `<cx:legend pos="${{ top: 't', bottom: 'b', left: 'l', right: 'r' }[spec.legend.position]}" align="ctr" overlay="0"/>` : ''
  // Chart area fill and print settings, as Excel writes them (part of the packaging verified in Excel).
  const tail = minimal ? '' : '<cx:spPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:ln><a:noFill/></a:ln></cx:spPr><cx:printSettings><cx:headerFooter/><cx:pageMargins l="0.7" r="0.7" t="0.75" b="0.75" header="0.3" footer="0.3"/><cx:pageSetup/></cx:printSettings>'
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cx:chartSpace xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:cx="${NS.cx}"><cx:chartData>${data}</cx:chartData><cx:chart>${title}<cx:plotArea><cx:plotAreaRegion>${series}${pareto}</cx:plotAreaRegion>${axes}</cx:plotArea>${legend}</cx:chart>${tail}</cx:chartSpace>`
}

// ------------------------------------------------------------------ anchor

/** ` descr="…"` for a chart frame's xdr:cNvPr, when the chart has alternative text. */
function descrAttr(drawing?: UniverDrawing): string {
  const { descr } = altTextAttrs(drawing)
  return descr ? ` descr="${escapeXml(descr)}"` : ''
}

function frameXml(shapeId: number, name: string, relId: string, drawing?: UniverDrawing): string {
  const decorative = decorativeXml(drawing)
  const cNvPr = `<xdr:cNvPr id="${shapeId}" name="${escapeXml(name)}"${descrAttr(drawing)}${decorative ? `>${decorative}</xdr:cNvPr>` : '/>'}`
  return `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>${cNvPr}<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${NS.c}"><c:chart xmlns:c="${NS.c}" r:id="${relId}"/></a:graphicData></a:graphic></xdr:graphicFrame>`
}

function creationId(shapeId: number): string {
  return `<a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="{2E7A1BA0-0000-4000-8000-${String(shapeId).padStart(12, '0')}}"/></a:ext></a:extLst>`
}

/**
 * The frame of a chartEx chart, as Excel writes it: the chart inside mc:AlternateContent
 * with a text-box fallback for older versions. The fallback shape has its own id
 * (`shapeId + 1`, reserved by the drawing) and no name.
 */
function chartExFrameXml(shapeId: number, name: string, relId: string, size: { width: number; height: number }, minimal: boolean, drawing?: UniverDrawing): string {
  // Every chartEx type, funnel included, requires cx1 (2015/9/8): Excel 16 shows the fallback
  // text for a funnel marked cx2 or cx4, and draws it under cx1.
  const requires = 'cx1'
  const ns = CX1
  const cx = Math.round(size.width * 9525)
  const cy = Math.round(size.height * 9525)
  const fallback = minimal ? `id="${shapeId}" name="${escapeXml(name)}"` : `id="${shapeId + 1}" name=""`
  return `<mc:AlternateContent xmlns:mc="${NS.mc}"><mc:Choice xmlns:${requires}="${ns}" Requires="${requires}"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>${minimal ? `<xdr:cNvPr id="${shapeId}" name="${escapeXml(name)}"${descrAttr(drawing)}/>` : `<xdr:cNvPr id="${shapeId}" name="${escapeXml(name)}"${descrAttr(drawing)}>${creationId(shapeId)}</xdr:cNvPr>`}<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${NS.cx}"><cx:chart xmlns:cx="${NS.cx}" r:id="${relId}"/></a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice>`
    + `<mc:Fallback><xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr ${fallback}/><xdr:cNvSpPr><a:spLocks noTextEdit="1"/></xdr:cNvSpPr></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:prstClr val="white"/></a:solidFill><a:ln w="1"><a:solidFill><a:prstClr val="green"/></a:solidFill></a:ln></xdr:spPr><xdr:txBody><a:bodyPr vertOverflow="clip" horzOverflow="clip"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1100"/><a:t>This chart isn't available in your version of Excel.</a:t></a:r></a:p></xdr:txBody></xdr:sp></mc:Fallback></mc:AlternateContent>`
}

/** The anchor for one chart drawing, or null (with a report line) when it cannot be exported. */
export function chartAnchor(ctx: ExportContext, sheet: ExportSheet, drawing: UniverDrawing, geometry: SheetGeometry): AnchorOut | null {
  const spec = migrateSpec((drawing.data as { spec?: unknown } | undefined)?.spec)
  const name = spec?.title || (spec ? `${spec.type} chart` : 'Chart')
  if (!spec) {
    ctx.report.dropped(PART, `A chart on ${sheet.name} could not be read and was left out`)
    return null
  }
  if (spec.type === 'heatmap' || spec.type === 'gauge') {
    ctx.report.dropped(PART, `Chart "${name}" on ${sheet.name}: Excel has no ${spec.type} chart; it was left out (its data is in the cells)`)
    return null
  }
  const refs = dataRefs(ctx, spec)
  if (!refs) {
    ctx.report.dropped(PART, `Chart "${name}" on ${sheet.name} has no data to chart and was left out`)
    return null
  }
  // Office 2016 types: chartEx parts only when forced; until Excel opens them cleanly the
  // default is the closest classic chart, because a file Excel must repair is worse.
  const chartExType = CHARTEX_LAYOUT[spec.type] !== undefined
  const chartEx = chartExType && ctx.chartEx !== 'classic'
  LOOK = chartEx ? null : lookOf(spec)
  let markup: string | null
  try {
    markup = chartEx ? chartExXml(ctx, spec, refs, name) : chartExType ? classicStandIn(ctx, spec, refs, name) : classicChartXml(ctx, spec, refs, name)
  } finally {
    LOOK = null
  }
  const styled = spec.style ? exportStyleOf(spec) : null
  if (styled && markup) {
    const styleName = BUILT_IN_STYLES.find((s) => s.id === styled.id)?.name ?? 'custom'
    const lost = [
      styled.values.barRadius > 0 && ['column', 'bar', 'combo', 'histogram', 'waterfall'].includes(spec.type) ? 'rounded bar corners are square' : '',
      chartEx ? "the text, gridline and background colours are Excel's" : '',
      spec.style?.followApp ? 'it no longer follows the app theme' : '',
    ].filter(Boolean)
    if (styled.id !== 'classic') ctx.report.approximated(PART, `Chart "${name}": its ${styleName} chart style was exported as series colours, fonts and text and gridline colours${lost.length ? `; ${lost.join(', ')}` : ''}`)
  }
  if (!markup) {
    ctx.report.dropped(PART, `Chart "${name}" on ${sheet.name} could not be expressed as an Excel chart and was left out`)
    return null
  }
  if (spec.palette !== 'default' && chartEx) ctx.report.approximated(PART, `Chart "${name}": Excel's own colours are used for this chart type`)
  const placement = placementForExport(drawing, geometry)
  const frameName = spec.title || `${spec.type[0].toUpperCase()}${spec.type.slice(1)} chart`
  return {
    placement,
    build: async (drawingPath, shapeId) => {
      const path = chartEx ? ctx.pkg.freePath((n) => `xl/charts/chartEx${n}.xml`) : ctx.pkg.freePath((n) => `xl/charts/chart${n}.xml`)
      ctx.pkg.setText(path, markup)
      await ctx.pkg.addOverride(path, chartEx ? CONTENT_TYPE.chartEx : CONTENT_TYPE.chart)
      const relId = await ctx.pkg.addRel(drawingPath, chartEx ? REL.chartEx : REL.chart, path)
      if (!chartEx) return frameXml(shapeId, frameName, relId, drawing)
      const minimal = ctx.chartEx === 'minimal'
      if (!minimal) {
        // Excel opened chartEx charts only once these style and colour parts were present.
        const stylePath = ctx.pkg.freePath((n) => `xl/charts/style${n}.xml`)
        ctx.pkg.setText(stylePath, chartStyleXml(410))
        await ctx.pkg.addOverride(stylePath, CONTENT_TYPE.chartStyle)
        await ctx.pkg.addRel(path, REL.chartStyle, stylePath)
        const colorsPath = ctx.pkg.freePath((n) => `xl/charts/colors${n}.xml`)
        ctx.pkg.setText(colorsPath, chartColorsXml())
        await ctx.pkg.addOverride(colorsPath, CONTENT_TYPE.chartColors)
        await ctx.pkg.addRel(path, REL.chartColors, colorsPath)
      }
      return chartExFrameXml(shapeId, frameName, relId, placement, minimal, drawing)
    },
  }
}


// ------------------------------------------------------------------ classic stand-ins for chartEx types

/**
 * The closest classic chart for an Office 2016 chart type, used when chartEx parts
 * are not written (they made Excel offer to repair the file). Funnel, treemap and
 * sunburst keep live references (as bar charts); waterfall, histogram, Pareto and box
 * plots are computed here, so their values are fixed at export time.
 */
function numLit(values: Array<number | null>, format = 'General'): string {
  return `<c:numLit><c:formatCode>${escapeXml(format)}</c:formatCode><c:ptCount val="${values.length}"/>${values.map((v, i) => (v === null ? '' : `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`)).join('')}</c:numLit>`
}

function strLit(values: string[]): string {
  return `<c:strLit><c:ptCount val="${values.length}"/>${values.map((v, i) => `<c:pt idx="${i}"><c:v>${escapeXml(v)}</c:v></c:pt>`).join('')}</c:strLit>`
}

interface LiteralSeries { name: string; values: Array<number | null>; color: string | null; format?: string; kind?: 'bar' | 'line' }

function literalSer(idx: number, series: LiteralSeries, categories: string, kind: 'bar' | 'line' | 'stock', labels: boolean): string {
  const fill = series.color === null ? '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'
    : kind === 'bar' ? `<c:spPr><a:solidFill>${colorXml(series.color)}</a:solidFill></c:spPr>`
      : kind === 'stock' ? '<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>'
        : `<c:spPr><a:ln w="28575"><a:solidFill>${colorXml(series.color)}</a:solidFill></a:ln></c:spPr>`
  const head = `<c:idx val="${idx}"/><c:order val="${idx}"/><c:tx><c:v>${escapeXml(series.name)}</c:v></c:tx>${fill}`
  const lbl = labels && series.color !== null ? '<c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>' : ''
  const cat = `<c:cat>${categories}</c:cat>`
  const val = `<c:val>${numLit(series.values, series.format)}</c:val>`
  if (kind === 'bar') return `<c:ser>${head}<c:invertIfNegative val="0"/>${lbl}${cat}${val}</c:ser>`
  return `<c:ser>${head}<c:marker><c:symbol val="none"/></c:marker>${lbl}${cat}${val}<c:smooth val="0"/></c:ser>`
}

function chartSpaceXml(spec: ChartSpec, body: string, seriesCount: number, legend = true): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="${NS.c}" xmlns:a="${NS.a}" xmlns:r="${NS.r}"><c:roundedCorners val="0"/><c:chart>${titlePart(spec, seriesCount)}<c:plotArea><c:layout/>${body}</c:plotArea>${legend ? legendXml(spec, seriesCount) : ''}<c:plotVisOnly val="${spec.includeHidden ? 0 : 1}"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`
}

const PRIMARY_AXES = '<c:axId val="111"/><c:axId val="222"/>'

export function classicStandIn(ctx: ExportContext, spec: ChartSpec, refs: DataRefs, name: string): string | null {
  const shown = refs.series.filter((s) => !spec.series[String(s.index)]?.hidden)
  if (!shown.length) return null
  const first = shown[0]
  const labelsOn = spec.dataLabels
  const fixed = () => ctx.report.approximated(PART, `Chart "${name}": Excel cannot open this app's ${spec.type} chart parts yet; it was exported as a classic chart with its values fixed at export time`)
  switch (spec.type) {
    case 'funnel': case 'treemap': case 'sunburst': {
      // A horizontal bar per category, largest-first order kept from the sheet, top to bottom.
      ctx.report.approximated(PART, `Chart "${name}": exported as a bar chart (Excel cannot open this app's ${spec.type} chart parts yet); it still follows the cells`)
      const ser = serXml({ idx: 0, spec, ref: first, refs, kind: 'bar' })
      const axisX = catAxXml(111, 222, 'l', spec.axes.x).replace('<c:orientation val="minMax"/>', '<c:orientation val="maxMin"/>')
      return chartSpaceXml(spec, `<c:barChart><c:barDir val="bar"/><c:grouping val="clustered"/><c:varyColors val="0"/>${ser}<c:gapWidth val="${spec.type === 'funnel' ? 30 : 80}"/>${PRIMARY_AXES}</c:barChart>${axisX}${valAxXml(222, 111, 'b', spec.axes.y, 'max')}`, 1, false)
    }
    case 'waterfall': {
      fixed()
      const steps = waterfall(first.values, totalIndexes(spec, refs.table.categories))
      const base: Array<number | null> = []
      const up: Array<number | null> = []
      const down: Array<number | null> = []
      const total: Array<number | null> = []
      for (const step of steps) {
        if (!step) { base.push(null); up.push(null); down.push(null); total.push(null); continue }
        const low = Math.min(step.start, step.end)
        const size = Math.abs(step.end - step.start)
        base.push(step.kind === 'total' ? null : low)
        up.push(step.kind === 'increase' ? size : null)
        down.push(step.kind === 'decrease' ? size : null)
        total.push(step.kind === 'total' ? step.end : null)
      }
      if (steps.some((step) => step && step.kind !== 'total' && step.start * step.end < 0)) {
        ctx.report.approximated(PART, `Chart "${name}": steps that cross zero are drawn from the axis in the exported column chart`)
      }
      const categories = refs.catRefs.length ? `<c:strRef><c:f>${escapeXml(refs.catRefs[0])}</c:f>${strCache(refs.categories)}</c:strRef>` : strLit(refs.categories)
      const series: LiteralSeries[] = [
        { name: 'Base', values: base, color: null },
        { name: 'Increase', values: up, color: '#00B894', format: first.format ?? 'General' },
        { name: 'Decrease', values: down, color: '#EC4647', format: first.format ?? 'General' },
        { name: 'Total', values: total, color: '#257DE0', format: first.format ?? 'General' },
      ]
      const body = `<c:barChart><c:barDir val="col"/><c:grouping val="stacked"/><c:varyColors val="0"/>${series.map((s, i) => literalSer(i, s, categories, 'bar', labelsOn)).join('')}<c:gapWidth val="60"/><c:overlap val="100"/>${PRIMARY_AXES}</c:barChart>${catAxXml(111, 222, 'b', spec.axes.x)}${valAxXml(222, 111, 'l', spec.axes.y)}`
      return chartSpaceXml(spec, body, 1, false)
    }
    case 'histogram': {
      fixed()
      if (spec.subtype === 'pareto') {
        const items = paretoItems(spec, refs.table)
        const categories = strLit(items.map((item) => item.label))
        const bars = literalSer(0, { name: first.name, values: items.map((item) => item.value), color: seriesColor(spec, first.index) }, categories, 'bar', labelsOn)
        const line = literalSer(1, { name: 'Cumulative %', values: items.map((item) => item.cumulative / 100), color: '#F47230', format: '0%' }, categories, 'line', false)
        const body = `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${bars}<c:gapWidth val="20"/>${PRIMARY_AXES}</c:barChart><c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${line}<c:marker val="1"/><c:axId val="333"/><c:axId val="444"/></c:lineChart>${catAxXml(111, 222, 'b', spec.axes.x)}${valAxXml(222, 111, 'l', spec.axes.y)}${catAxXml(333, 444, 'b', spec.axes.x, true)}${valAxXml(444, 333, 'r', { ...spec.axes.y2, min: 0, max: 1, format: '0%' }, 'max')}`
        return chartSpaceXml(spec, body, 2)
      }
      const bins = histogramBins(spec, refs.table)
      const body = `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${literalSer(0, { name: first.name, values: bins.map((bin) => bin.count), color: seriesColor(spec, first.index) }, strLit(bins.map((bin) => bin.label)), 'bar', labelsOn)}<c:gapWidth val="0"/>${PRIMARY_AXES}</c:barChart>${catAxXml(111, 222, 'b', spec.axes.x)}${valAxXml(222, 111, 'l', spec.axes.y)}`
      return chartSpaceXml(spec, body, 1, false)
    }
    case 'boxplot': {
      fixed()
      ctx.report.approximated(PART, `Chart "${name}": box & whisker exported as a stock chart (box from first to third quartile, whiskers to the low and high values; the median and outliers are not drawn)`)
      const data = boxData(spec, refs.table)
      if (data.grouped && data.groups.length > 1) ctx.report.approximated(PART, `Chart "${name}": only the first series' boxes were exported`)
      const boxes = data.grouped ? data.groups[0]?.boxes ?? [] : data.groups.map((group, i) => group.boxes[i] ?? null)
      const categories = strLit(data.labels)
      const pick = (key: 'q1' | 'high' | 'low' | 'q3') => boxes.map((box) => (box ? box[key] : null))
      const series = [['Q1', pick('q1')], ['High', pick('high')], ['Low', pick('low')], ['Q3', pick('q3')]] as const
      const sers = series.map(([label, values], i) => literalSer(i, { name: label, values: [...values], color: '#257DE0' }, categories, 'stock', false)).join('')
      const bars = '<c:upDownBars><c:gapWidth val="100"/><c:upBars><c:spPr><a:solidFill><a:srgbClr val="9DC8F7"/></a:solidFill></c:spPr></c:upBars><c:downBars><c:spPr><a:solidFill><a:srgbClr val="9DC8F7"/></a:solidFill></c:spPr></c:downBars></c:upDownBars>'
      const body = `<c:stockChart>${sers}<c:hiLowLines/>${bars}${PRIMARY_AXES}</c:stockChart>${catAxXml(111, 222, 'b', spec.axes.x)}${valAxXml(222, 111, 'l', spec.axes.y)}`
      return chartSpaceXml(spec, body, 1, false)
    }
    default:
      return null
  }
}
