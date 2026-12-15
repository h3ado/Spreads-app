import { rangeName } from '../a1'
import type { ExportContext, ImportContext } from './context'
import { worksheetExt } from './conditional-formatting'
import { parseArea } from './ranges'
import { colorOfElement } from './styles'
import { attr, boolAttr, child, children, fragment, numAttr, NS, path, text, xml, xmlText } from './xml'

/**
 * Sparklines (SHEET_SPARKLINE_PLUGIN, see src/charts/sparklines/model.ts) <-> the
 * worksheet's `<extLst><ext uri="{05C60535-...}"><x14:sparklineGroups>`. One
 * x14:sparklineGroup per group, its settings as attributes, its colours as
 * x14:color* children in schema order, then the date range as `xm:f` when the
 * group has a date axis (`dateAxis="1"`), then one x14:sparkline per cell with the
 * source as `xm:f` (always sheet-qualified) and the cell as `xm:sqref`.
 */

export const SPARKLINE_RESOURCE = 'SHEET_SPARKLINE_PLUGIN'
export const SPARKLINE_EXT_URI = '{05C60535-1F16-4fd2-B633-F4F36F0B64E0}'

interface Range { startRow: number; endRow: number; startColumn: number; endColumn: number }
interface Sparkline { row: number; column: number; source: { sheetId: string; range: Range } }
type ColorKey = 'series' | 'negative' | 'axis' | 'markers' | 'high' | 'low' | 'first' | 'last'
interface Group {
  id: string
  type: 'line' | 'column' | 'winloss'
  sparklines: Sparkline[]
  colors: Record<ColorKey, string>
  markers: boolean
  high: boolean
  low: boolean
  first: boolean
  last: boolean
  negative: boolean
  axis: boolean
  lineWeight: number
  emptyCells: 'gap' | 'zero' | 'span'
  displayHidden: boolean
  minAxis: 'individual' | 'group' | 'custom'
  maxAxis: 'individual' | 'group' | 'custom'
  manualMin: number | null
  manualMax: number | null
  rightToLeft: boolean
  dateAxis?: { sheetId: string; range: Range } | null
}

/** x14 colour elements in the order CT_SparklineGroup requires, with the setting each one holds. */
const COLOR_ELEMENTS: Array<[string, ColorKey]> = [
  ['colorSeries', 'series'], ['colorNegative', 'negative'], ['colorAxis', 'axis'], ['colorMarkers', 'markers'],
  ['colorFirst', 'first'], ['colorLast', 'last'], ['colorHigh', 'high'], ['colorLow', 'low'],
]

/** Excel's own defaults for a group that leaves a colour out. */
const EXCEL_DEFAULT_COLORS: Record<ColorKey, string> = {
  series: '#376092', negative: '#d00000', axis: '#000000', markers: '#d00000', first: '#d00000', last: '#d00000', high: '#d00000', low: '#d00000',
}

function quoteSheet(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`
}

/** `Sheet1!B2:M2` or `'Q1 data'!$B$2:$M$2` as sheet name and range; `null` for external or invalid references. */
export function parseSheetRef(formula: string): { sheet: string | null; range: Range } | null {
  const trimmed = formula.trim().replace(/^=/, '')
  if (trimmed.startsWith('[') || /^'\[/.test(trimmed)) return null
  const bang = trimmed.lastIndexOf('!')
  let sheet: string | null = null
  let address = trimmed
  if (bang >= 0) {
    sheet = trimmed.slice(0, bang)
    if (/^'.*'$/.test(sheet)) sheet = sheet.slice(1, -1).replace(/''/g, "'")
    address = trimmed.slice(bang + 1)
  }
  const area = parseArea(address)
  if (!area || area.rangeType !== 0) return null
  return { sheet, range: { startRow: area.startRow, endRow: area.endRow, startColumn: area.startColumn, endColumn: area.endColumn } }
}

export function sparklineGroupXml(group: Group, sheetName: (sheetId: string) => string | null): string | null {
  const lines = group.sparklines.flatMap((s) => {
    const name = sheetName(s.source.sheetId)
    if (name === null) return []
    return [xml('x14:sparkline', {}, xmlText('xm:f', `${quoteSheet(name)}!${rangeName(s.source.range)}`), xmlText('xm:sqref', rangeName({ startRow: s.row, endRow: s.row, startColumn: s.column, endColumn: s.column })))]
  })
  if (!lines.length) return null
  const custom = (rule: string) => rule === 'custom'
  const dateSheet = group.dateAxis ? sheetName(group.dateAxis.sheetId) : null
  const dates = group.dateAxis && dateSheet !== null ? xmlText('xm:f', `${quoteSheet(dateSheet)}!${rangeName(group.dateAxis.range)}`) : ''
  const attrs = {
    manualMax: custom(group.maxAxis) && group.manualMax !== null ? group.manualMax : undefined,
    manualMin: custom(group.minAxis) && group.manualMin !== null ? group.manualMin : undefined,
    lineWeight: group.lineWeight !== 0.75 ? group.lineWeight : undefined,
    type: group.type === 'column' ? 'column' : group.type === 'winloss' ? 'stem' : undefined,
    dateAxis: dates ? true : undefined,
    displayEmptyCellsAs: group.emptyCells,
    markers: group.markers || undefined,
    high: group.high || undefined,
    low: group.low || undefined,
    first: group.first || undefined,
    last: group.last || undefined,
    negative: group.negative || undefined,
    displayXAxis: group.axis || undefined,
    displayHidden: group.displayHidden || undefined,
    minAxisType: group.minAxis !== 'individual' ? group.minAxis : undefined,
    maxAxisType: group.maxAxis !== 'individual' ? group.maxAxis : undefined,
    rightToLeft: group.rightToLeft || undefined,
  }
  const colors = COLOR_ELEMENTS.map(([tag, key]) => xml(`x14:${tag}`, { rgb: `FF${(group.colors[key] ?? EXCEL_DEFAULT_COLORS[key]).replace('#', '').toUpperCase()}` }))
  return xml('x14:sparklineGroup', attrs, ...colors, dates, xml('x14:sparklines', {}, ...lines))
}

export function exportSparklines(ctx: ExportContext): void {
  const state = ctx.resources[SPARKLINE_RESOURCE] as { sheets?: Record<string, Group[]> } | undefined
  if (!state?.sheets) return
  const names = new Map(ctx.sheets.map((sheet) => [sheet.id, sheet.name]))
  for (const sheet of ctx.sheets) {
    const groups = state.sheets[sheet.id]
    if (!groups?.length) continue
    let dropped = 0
    const blocks = groups.map((group) => {
      const block = sparklineGroupXml(group, (id) => names.get(id) ?? null)
      if (!block) dropped += 1
      return block
    }).filter((block): block is string => block !== null)
    if (dropped) ctx.report.dropped('Sparklines', `${dropped} sparkline group(s) on ${sheet.name} read from a deleted sheet and were left out`)
    if (!blocks.length) continue
    const ext = worksheetExt(sheet, SPARKLINE_EXT_URI, { x14: NS.x14 })
    const markup = `<x14:sparklineGroups xmlns:x14="${NS.x14}" xmlns:xm="${NS.xm}">${blocks.join('')}</x14:sparklineGroups>`
    for (const el of fragment(sheet.doc, markup)) ext.appendChild(el)
  }
}

function readGroupElement(el: Element, theme: readonly string[], sheetIdOf: (name: string | null) => string | null, report: (line: string) => void): Group | null {
  const sparklines: Sparkline[] = []
  for (const line of children(child(el, 'sparklines'), 'sparkline')) {
    const source = parseSheetRef(text(child(line, 'f')))
    const location = parseArea(text(child(line, 'sqref')))
    if (!location) continue
    const sheetId = source ? sheetIdOf(source.sheet) : null
    if (!source || !sheetId) {
      report(`A sparkline in ${rangeName(location)} reads from ${text(child(line, 'f')) || 'nothing'}, which this workbook does not have, and was left out`)
      continue
    }
    sparklines.push({ row: location.startRow, column: location.startColumn, source: { sheetId, range: source.range } })
  }
  if (!sparklines.length) return null
  const colors = {} as Record<ColorKey, string>
  for (const [tag, key] of COLOR_ELEMENTS) colors[key] = (colorOfElement(child(el, tag), theme) ?? EXCEL_DEFAULT_COLORS[key]).toLowerCase()
  const type = attr(el, 'type')
  const rule = (value: string | null): Group['minAxis'] => (value === 'group' || value === 'custom' ? value : 'individual')
  const empty = attr(el, 'displayEmptyCellsAs')
  // Date axis: the group's own xm:f (the sparklines' xm:f elements are deeper).
  let dateAxis: Group['dateAxis'] = null
  if (boolAttr(el, 'dateAxis')) {
    const ref = parseSheetRef(text(child(el, 'f')))
    const sheetId = ref ? sheetIdOf(ref.sheet) : null
    if (ref && sheetId) dateAxis = { sheetId, range: ref.range }
    else report(`A sparkline group's date axis reads from ${text(child(el, 'f')) || 'nothing'}, which this workbook does not have; its points are spaced evenly`)
  }
  return {
    id: `spk-x${Math.random().toString(36).slice(2, 10)}`,
    type: type === 'column' ? 'column' : type === 'stem' ? 'winloss' : 'line',
    sparklines,
    colors,
    markers: boolAttr(el, 'markers'),
    high: boolAttr(el, 'high'),
    low: boolAttr(el, 'low'),
    first: boolAttr(el, 'first'),
    last: boolAttr(el, 'last'),
    negative: boolAttr(el, 'negative'),
    axis: boolAttr(el, 'displayXAxis'),
    lineWeight: numAttr(el, 'lineWeight') ?? 0.75,
    // The schema default is "zero"; Excel itself writes "gap" for new groups.
    emptyCells: empty === 'gap' || empty === 'span' ? empty : 'zero',
    displayHidden: boolAttr(el, 'displayHidden'),
    minAxis: rule(attr(el, 'minAxisType')),
    maxAxis: rule(attr(el, 'maxAxisType')),
    manualMin: numAttr(el, 'manualMin'),
    manualMax: numAttr(el, 'manualMax'),
    rightToLeft: boolAttr(el, 'rightToLeft'),
    dateAxis,
  }
}

export function importSparklines(ctx: ImportContext): void {
  const sheets: Record<string, Group[]> = {}
  const byName = new Map(ctx.sheets.map((sheet) => [sheet.name.toLowerCase(), sheet.id]))
  for (const sheet of ctx.sheets) {
    const ext = children(path(sheet.doc?.documentElement, 'extLst'), 'ext').find((el) => attr(el, 'uri') === SPARKLINE_EXT_URI)
    const groupEls = children(child(ext ?? null, 'sparklineGroups'), 'sparklineGroup')
    if (!groupEls.length) continue
    const groups: Group[] = []
    let count = 0
    for (const el of groupEls) {
      const group = readGroupElement(el, ctx.theme, (name) => (name === null ? sheet.id : byName.get(name.toLowerCase()) ?? null), (line) => ctx.report.dropped('Sparklines', line))
      if (!group) continue
      groups.push(group)
      count += group.sparklines.length
    }
    if (!groups.length) continue
    sheets[sheet.id] = groups
    ctx.report.info('Sparklines', `${count} sparkline(s) on ${sheet.name} were imported`)
  }
  if (Object.keys(sheets).length) ctx.resources[SPARKLINE_RESOURCE] = { version: 1, sheets }
}
