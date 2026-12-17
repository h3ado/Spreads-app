import type { IStyleData } from '@univerjs/presets'
import { rangeName } from '../a1'
import type { ExportContext, ExportSheet, ImportContext, ImportSheet } from './context'
import { addDxf, importDxfs } from './dxf'
import { addFormulaPrefixes, stripFormulaPrefixes } from './formulas'
import { parseSqref, type SheetRange, sqrefOut } from './ranges'
import { colorOfElement, colorOut } from './styles'
import { attr, boolAttr, child, children, descendants, fragment, insertOrdered, NS, numAttr, path, text, WORKSHEET_ORDER, xml, xmlText } from './xml'

/**
 * Conditional formatting, mapped to Univer's rule model and back.
 *
 * Univer keeps rules in the SHEET_CONDITIONAL_FORMATTING_PLUGIN resource as
 * `{ [sheetId]: [{ cfId, ranges, stopIfTrue, rule }] }`, the first rule having the
 * highest priority (it wins where two rules set the same property). Rule kinds:
 * highlightCell (subType number | text | timePeriod | rank | average | uniqueValues |
 * duplicateValues | formula, with a `style`), colorScale, dataBar, iconSet.
 *
 * Excel 2010 parts of a rule (data-bar negative colours and gradient, custom icon
 * sets, the newer icon sets) live in the worksheet's <extLst> as x14 rules; they are
 * read from there and written there.
 */

export const CF_RESOURCE = 'SHEET_CONDITIONAL_FORMATTING_PLUGIN'
const PART = 'Conditional formatting'
const CF_EXT_URI = '{78C0D931-6437-407d-A8EE-F0AAD7539E65}'
const DATABAR_EXT_URI = '{B025F937-C7B1-47D3-B67F-A62EFF666E3E}'

type ValueConfig = { type: string; value?: number | string }

export interface UniverCfRule {
  cfId: string
  ranges: SheetRange[]
  stopIfTrue: boolean
  rule: Record<string, unknown> & { type: string }
}

/** Icon sets whose Univer icon list is ordered worst-first, like Excel's; all others are best-first. */
const ASCENDING_ICON_SETS = new Set(['4Rating', '5Rating'])
const ICON_COUNTS: Record<string, number> = {
  '3Arrows': 3, '3ArrowsGray': 3, '3Flags': 3, '3TrafficLights1': 3, '3TrafficLights2': 3, '3Signs': 3, '3Symbols': 3,
  '3Symbols2': 3, '3Stars': 3, '3Triangles': 3, '4Arrows': 4, '4ArrowsGray': 4, '4RedToBlack': 4, '4Rating': 4,
  '4TrafficLights': 4, '5Arrows': 5, '5ArrowsGray': 5, '5Rating': 5, '5Quarters': 5, '5Boxes': 5,
}
const X14_ICON_SETS = new Set(['3Stars', '3Triangles', '5Boxes'])

/** Excel icon index (0 = worst) to Univer's iconId within the same set. */
function univerIconId(set: string, excelIndex: number): string {
  const n = ICON_COUNTS[set] ?? 3
  return String(ASCENDING_ICON_SETS.has(set) ? excelIndex : n - 1 - excelIndex)
}

function excelIconIndex(set: string, iconId: string): number {
  const n = ICON_COUNTS[set] ?? 3
  const id = Number(iconId)
  return ASCENDING_ICON_SETS.has(set) ? id : n - 1 - id
}

const NUMBER_OPERATORS = new Set(['between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'])
const TEXT_TYPES: Record<string, string> = {
  containsText: 'containsText', notContainsText: 'notContainsText', beginsWith: 'beginsWith', endsWith: 'endsWith',
  containsBlanks: 'containsBlanks', notContainsBlanks: 'notContainsBlanks', containsErrors: 'containsErrors', notContainsErrors: 'notContainsErrors',
}
const TIME_PERIODS = new Set(['today', 'yesterday', 'tomorrow', 'last7Days', 'thisMonth', 'lastMonth', 'nextMonth', 'thisWeek', 'lastWeek', 'nextWeek'])

function cfvoIn(el: Element): ValueConfig {
  const type = attr(el, 'type') ?? 'num'
  const raw = attr(el, 'val') ?? text(child(el, 'f')).trim()
  const mapped = type === 'autoMin' ? 'min' : type === 'autoMax' ? 'max' : type
  if (mapped === 'min' || mapped === 'max') return { type: mapped }
  if (mapped === 'formula') return { type: 'formula', value: `=${stripFormulaPrefixes(raw)}` }
  if (raw !== '' && Number.isFinite(Number(raw))) return { type: mapped, value: Number(raw) }
  // A cell reference or other formula as the threshold of a num/percent cfvo.
  return { type: 'formula', value: `=${stripFormulaPrefixes(raw)}` }
}

function cfvoOut(value: ValueConfig | undefined, fallback: 'min' | 'max', x14 = false): string {
  const type = value?.type ?? fallback
  if (type === 'min' || type === 'max') return xml(x14 ? 'x14:cfvo' : 'cfvo', { type: x14 ? (type === 'min' ? 'autoMin' : 'autoMax') : type })
  const raw = typeof value?.value === 'string' ? value.value.replace(/^=/, '') : String(value?.value ?? 0)
  const formula = type === 'formula' ? addFormulaPrefixes(raw) : raw
  if (x14) return xml('x14:cfvo', { type }, xmlText('xm:f', formula))
  return xml('cfvo', { type, val: formula })
}

function topLeft(ranges: SheetRange[]): string {
  const first = ranges[0]
  return first ? rangeName({ startRow: first.startRow, endRow: first.startRow, startColumn: first.startColumn, endColumn: first.startColumn }) : 'A1'
}

function isNumberLiteral(formula: string): boolean {
  return /^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(formula.trim())
}

/** One <cfRule> (with its x14 twin, if any) as a Univer rule. Returns null with a report line when it cannot be mapped. */
function ruleIn(ctx: ImportContext, el: Element, x14: Element | null, ranges: SheetRange[], dxfs: IStyleData[]): UniverCfRule['rule'] | null {
  const type = attr(el, 'type') ?? ''
  const formulas = children(el, 'formula').map((f) => stripFormulaPrefixes(text(f).trim()))
  const dxfId = numAttr(el, 'dxfId')
  const style = dxfId !== null ? { ...(dxfs[dxfId] ?? {}) } : {}
  if (style.bd || style.n || style.ff || style.fs) {
    ctx.report.approximated(PART, 'Rule formats with borders, number formats or fonts: only colours, bold, italic, underline and strikethrough are applied')
    delete style.bd
    delete style.n
    delete style.ff
    delete style.fs
  }
  const highlight = (subType: string, extra: Record<string, unknown>) => ({ type: 'highlightCell', subType, style, ...extra })

  switch (type) {
    case 'cellIs': {
      const operator = attr(el, 'operator') ?? 'equal'
      if (!NUMBER_OPERATORS.has(operator)) return null
      if (formulas.every(isNumberLiteral)) {
        const values = formulas.map(Number)
        return highlight('number', { operator, value: operator === 'between' || operator === 'notBetween' ? [values[0], values[1] ?? values[0]] : values[0] })
      }
      const quoted = formulas.length === 1 && /^"(?:[^"]|"")*"$/.test(formulas[0])
      if (quoted && (operator === 'equal' || operator === 'notEqual')) {
        return highlight('text', { operator, value: formulas[0].slice(1, -1).replace(/""/g, '"') })
      }
      // Thresholds that are cell references or formulas: the same test as a formula rule.
      const cell = topLeft(ranges)
      const compare: Record<string, string> = { equal: '=', notEqual: '<>', greaterThan: '>', lessThan: '<', greaterThanOrEqual: '>=', lessThanOrEqual: '<=' }
      let formula: string
      if (operator === 'between') formula = `AND(${cell}>=MIN(${formulas[0]},${formulas[1]}),${cell}<=MAX(${formulas[0]},${formulas[1]}))`
      else if (operator === 'notBetween') formula = `OR(${cell}<MIN(${formulas[0]},${formulas[1]}),${cell}>MAX(${formulas[0]},${formulas[1]}))`
      else formula = `${cell}${compare[operator]}(${formulas[0]})`
      ctx.report.info(PART, '"Cell value" rules that compare with a cell or formula were imported as formula rules (same result)')
      return highlight('formula', { value: `=${formula}` })
    }
    case 'containsText': case 'notContainsText': case 'beginsWith': case 'endsWith':
    case 'containsBlanks': case 'notContainsBlanks': case 'containsErrors': case 'notContainsErrors': {
      const operator = TEXT_TYPES[type]
      const needsText = type === 'containsText' || type === 'notContainsText' || type === 'beginsWith' || type === 'endsWith'
      // Some writers (ExcelJS) leave out the text attribute. Excel evaluates the rule's own
      // formula, so do the same rather than test for "" (which every cell contains).
      if (needsText && attr(el, 'text') === null && formulas[0]) {
        ctx.report.info(PART, 'Text rules without their text were imported as formula rules (same result)')
        return highlight('formula', { value: `=${formulas[0]}` })
      }
      return highlight('text', { operator, value: attr(el, 'text') ?? '' })
    }
    case 'timePeriod': {
      const period = attr(el, 'timePeriod') ?? 'today'
      if (!TIME_PERIODS.has(period)) return null
      return highlight('timePeriod', { operator: period })
    }
    case 'top10':
      return highlight('rank', { isBottom: boolAttr(el, 'bottom'), isPercent: boolAttr(el, 'percent'), value: numAttr(el, 'rank') ?? 10 })
    case 'aboveAverage': {
      const above = boolAttr(el, 'aboveAverage', true)
      const equal = boolAttr(el, 'equalAverage')
      if (numAttr(el, 'stdDev')) ctx.report.approximated(PART, '"Standard deviations above/below average" rules were imported as plain above/below average rules')
      return highlight('average', { operator: above ? (equal ? 'greaterThanOrEqual' : 'greaterThan') : (equal ? 'lessThanOrEqual' : 'lessThan') })
    }
    case 'duplicateValues':
      return highlight('duplicateValues', {})
    case 'uniqueValues':
      return highlight('uniqueValues', {})
    case 'expression':
      return highlight('formula', { value: `=${formulas[0] ?? 'FALSE'}` })
    case 'colorScale': {
      const scale = child(el, 'colorScale')
      const cfvos = children(scale, 'cfvo')
      const colors = children(scale, 'color')
      return {
        type: 'colorScale',
        config: cfvos.map((cfvo, index) => ({ index, color: colorOfElement(colors[index], ctx.theme) ?? '#FFFFFF', value: cfvoIn(cfvo) })),
      }
    }
    case 'dataBar': {
      const bar = child(el, 'dataBar')
      const ext = child(x14, 'dataBar')
      const cfvos = children(ext ?? bar, 'cfvo')
      const positive = colorOfElement(child(ext, 'fillColor'), ctx.theme) ?? colorOfElement(child(bar, 'color'), ctx.theme) ?? '#638EC6'
      const negative = colorOfElement(child(ext, 'negativeFillColor'), ctx.theme) ?? '#FF0000'
      if (ext && (attr(ext, 'axisPosition') === 'none' || attr(ext, 'axisPosition') === 'middle' || attr(ext, 'direction') === 'rightToLeft' || boolAttr(ext, 'border'))) {
        ctx.report.approximated(PART, 'Data bar axis position, direction and borders are drawn with the app defaults')
      }
      if (numAttr(bar, 'minLength') || (numAttr(bar, 'maxLength') ?? 90) !== 90 || numAttr(ext, 'minLength') || (numAttr(ext, 'maxLength') ?? 100) !== 100) {
        ctx.report.approximated(PART, 'Data bar minimum/maximum lengths are drawn with the app defaults')
      }
      return {
        type: 'dataBar',
        isShowValue: boolAttr(bar, 'showValue', true),
        config: {
          min: cfvos[0] ? cfvoIn(cfvos[0]) : { type: 'min' },
          max: cfvos[1] ? cfvoIn(cfvos[1]) : { type: 'max' },
          // Excel 2007 bars are always gradient; Excel 2010 says so explicitly.
          isGradient: ext ? boolAttr(ext, 'gradient', true) : true,
          positiveColor: positive,
          nativeColor: negative,
        },
      }
    }
    case 'iconSet': {
      const main = child(el, 'iconSet')
      const ext = child(x14, 'iconSet')
      const source = ext ?? main
      const set = attr(source, 'iconSet') ?? '3TrafficLights1'
      if (!ICON_COUNTS[set]) {
        ctx.report.dropped(PART, `Icon set ${set} is not available`)
        return null
      }
      const cfvos = children(source, 'cfvo')
      const custom = ext ? children(ext, 'cfIcon') : []
      const reverse = boolAttr(source, 'reverse')
      const n = cfvos.length
      // Excel lists thresholds lowest first; Univer checks rules top-down, best icon first.
      const config = []
      for (let k = n - 1; k >= 0; k--) {
        const excelIndex = reverse ? n - 1 - k : k
        const icon = custom[k]
        const iconSet = icon ? attr(icon, 'iconSet') ?? set : set
        const iconIndex = icon ? numAttr(icon, 'iconId') ?? 0 : excelIndex
        const entry = iconSet === 'NoIcons'
          ? { iconType: 'EMPTY_ICON_TYPE', iconId: '' }
          : { iconType: iconSet, iconId: univerIconId(iconSet, iconIndex) }
        if (k > 0) {
          config.push({ operator: boolAttr(cfvos[k], 'gte', true) ? 'greaterThanOrEqual' : 'greaterThan', value: cfvoIn(cfvos[k]), ...entry })
        } else {
          // The lowest icon: everything below the next threshold.
          const next = cfvos[1]
          config.push({ operator: next && !boolAttr(next, 'gte', true) ? 'lessThanOrEqual' : 'lessThan', value: next ? cfvoIn(next) : { type: 'num', value: 0 }, ...entry })
        }
      }
      if (custom.length) ctx.report.info(PART, 'Icon sets with custom icons were imported with the same icons')
      return { type: 'iconSet', isShowValue: boolAttr(source, 'showValue', true), config }
    }
    default:
      ctx.report.dropped(PART, `Rules of type "${type}" are not supported and were left out`)
      return null
  }
}

/** x14 rules by id (Excel 2010 extensions referenced from the main rules), plus standalone x14 rules. */
function x14Rules(sheet: ImportSheet): { byId: Map<string, Element>; standalone: Array<{ rule: Element; sqref: string }> } {
  const byId = new Map<string, Element>()
  const standalone: Array<{ rule: Element; sqref: string }> = []
  const ext = children(path(sheet.doc?.documentElement, 'extLst'), 'ext').find((el) => attr(el, 'uri') === CF_EXT_URI)
  for (const cf of children(child(ext, 'conditionalFormattings'), 'conditionalFormatting')) {
    const sqref = text(child(cf, 'sqref'))
    for (const rule of children(cf, 'cfRule')) {
      const id = attr(rule, 'id')
      if (id) byId.set(id, rule)
      standalone.push({ rule, sqref })
    }
  }
  return { byId, standalone }
}

export async function importConditionalFormatting(ctx: ImportContext): Promise<void> {
  const dxfs = await importDxfs(ctx)
  const out: Record<string, UniverCfRule[]> = {}
  let n = 0
  for (const sheet of ctx.sheets) {
    const root = sheet.doc?.documentElement
    if (!root) continue
    const { byId, standalone } = x14Rules(sheet)
    const used = new Set<Element>()
    const rules: Array<{ priority: number; rule: UniverCfRule }> = []
    const add = (el: Element, x14: Element | null, ranges: SheetRange[], priority: number) => {
      const rule = ruleIn(ctx, el, x14, ranges, dxfs)
      if (!rule || !ranges.length) return
      rules.push({ priority, rule: { cfId: `cf-x${++n}`, ranges, stopIfTrue: boolAttr(el, 'stopIfTrue'), rule } })
    }
    for (const cf of children(root, 'conditionalFormatting')) {
      const ranges = parseSqref(attr(cf, 'sqref'))
      if (boolAttr(cf, 'pivot')) ctx.report.dropped(PART, 'Rules attached to pivot tables were left out')
      for (const el of children(cf, 'cfRule')) {
        const id = text(descendants(el, 'id')[0]).trim()
        const twin = id ? byId.get(id) ?? null : null
        if (twin) used.add(twin)
        add(el, twin, ranges, numAttr(el, 'priority') ?? 1e6)
      }
    }
    // Rules that only exist as x14 rules (custom icon sets, newer icon sets, formula-based data bars).
    for (const { rule, sqref } of standalone) {
      if (used.has(rule)) continue
      add(rule, rule, parseSqref(sqref), numAttr(rule, 'priority') ?? 1e6)
    }
    if (rules.length) out[sheet.id] = rules.sort((a, b) => a.priority - b.priority).map((entry) => entry.rule)
  }
  if (Object.keys(out).length) ctx.resources[CF_RESOURCE] = out
}

// ------------------------------------------------------------------ export

const TIME_PERIOD_FORMULAS: Record<string, (c: string) => string> = {
  today: (c) => `FLOOR(${c},1)=TODAY()`,
  yesterday: (c) => `FLOOR(${c},1)=TODAY()-1`,
  tomorrow: (c) => `FLOOR(${c},1)=TODAY()+1`,
  last7Days: (c) => `AND(TODAY()-FLOOR(${c},1)<=6,FLOOR(${c},1)<=TODAY())`,
  thisWeek: (c) => `AND(TODAY()-ROUNDDOWN(${c},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN(${c},0)-TODAY()<=7-WEEKDAY(TODAY()))`,
  lastWeek: (c) => `AND(TODAY()-ROUNDDOWN(${c},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN(${c},0)<(WEEKDAY(TODAY())+7))`,
  nextWeek: (c) => `AND(ROUNDDOWN(${c},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN(${c},0)-TODAY()<(15-WEEKDAY(TODAY())))`,
  thisMonth: (c) => `AND(MONTH(${c})=MONTH(TODAY()),YEAR(${c})=YEAR(TODAY()))`,
  lastMonth: (c) => `AND(MONTH(${c})=MONTH(EDATE(TODAY(),0-1)),YEAR(${c})=YEAR(EDATE(TODAY(),0-1)))`,
  nextMonth: (c) => `AND(MONTH(${c})=MONTH(EDATE(TODAY(),0+1)),YEAR(${c})=YEAR(EDATE(TODAY(),0+1)))`,
}

function quoted(value: string): string {
  return `"${value.replace(/"/g, '""')}"`
}

const TEXT_FORMULAS: Record<string, (c: string, t: string) => string> = {
  containsText: (c, t) => `NOT(ISERROR(SEARCH(${quoted(t)},${c})))`,
  notContainsText: (c, t) => `ISERROR(SEARCH(${quoted(t)},${c}))`,
  beginsWith: (c, t) => `LEFT(${c},LEN(${quoted(t)}))=${quoted(t)}`,
  endsWith: (c, t) => `RIGHT(${c},LEN(${quoted(t)}))=${quoted(t)}`,
  containsBlanks: (c) => `LEN(TRIM(${c}))=0`,
  notContainsBlanks: (c) => `LEN(TRIM(${c}))>0`,
  containsErrors: (c) => `ISERROR(${c})`,
  notContainsErrors: (c) => `NOT(ISERROR(${c}))`,
}

let guidCounter = 0
function guid(): string {
  guidCounter++
  const hex = (n: number, width: number) => n.toString(16).toUpperCase().padStart(width, '0').slice(-width)
  const random = () => Math.floor(Math.random() * 0x10000)
  return `{${hex(random() * 0x10000 + random(), 8)}-${hex(random(), 4)}-${hex(guidCounter, 4)}-${hex(random(), 4)}-${hex(random(), 4)}${hex(random() * 0x10000 + random(), 8)}}`
}

interface RuleMarkup {
  main: string | null
  x14: string | null
}

async function ruleOut(ctx: ExportContext, item: UniverCfRule, priority: number): Promise<RuleMarkup | null> {
  const rule = item.rule
  const cell = topLeft(item.ranges)
  const stop = item.stopIfTrue ? 1 : undefined
  const formula = (f: string) => xmlText('formula', addFormulaPrefixes(f.replace(/^=/, '')))
  const dxf = async () => addDxf(ctx, (rule.style ?? {}) as IStyleData)

  if (rule.type === 'highlightCell') {
    const subType = rule.subType as string
    const operator = rule.operator as string
    if (subType === 'number') {
      const value = rule.value
      const values = Array.isArray(value) ? value : [value ?? 0]
      return { main: xml('cfRule', { type: 'cellIs', dxfId: await dxf(), priority, stopIfTrue: stop, operator }, ...values.map((v) => formula(String(v)))), x14: null }
    }
    if (subType === 'text') {
      const value = String(rule.value ?? '')
      if (operator === 'equal' || operator === 'notEqual') {
        return { main: xml('cfRule', { type: 'cellIs', dxfId: await dxf(), priority, stopIfTrue: stop, operator }, formula(quoted(value))), x14: null }
      }
      const build = TEXT_FORMULAS[operator]
      if (!build) return null
      const textAttr = ['containsText', 'notContainsText', 'beginsWith', 'endsWith'].includes(operator) ? value : undefined
      return {
        main: xml('cfRule', { type: operator, dxfId: await dxf(), priority, stopIfTrue: stop, operator: textAttr !== undefined ? operator : undefined, text: textAttr }, formula(build(cell, value))),
        x14: null,
      }
    }
    if (subType === 'timePeriod') {
      const build = TIME_PERIOD_FORMULAS[operator]
      if (!build) return null
      return { main: xml('cfRule', { type: 'timePeriod', dxfId: await dxf(), priority, stopIfTrue: stop, timePeriod: operator }, formula(build(cell))), x14: null }
    }
    if (subType === 'rank') {
      return { main: xml('cfRule', { type: 'top10', dxfId: await dxf(), priority, stopIfTrue: stop, percent: rule.isPercent ? 1 : undefined, bottom: rule.isBottom ? 1 : undefined, rank: Number(rule.value ?? 10) }), x14: null }
    }
    if (subType === 'average') {
      const above = operator === 'greaterThan' || operator === 'greaterThanOrEqual'
      const equal = operator === 'greaterThanOrEqual' || operator === 'lessThanOrEqual'
      if (operator === 'equal' || operator === 'notEqual') {
        ctx.report.dropped(PART, '"Equal to average" rules have no Excel equivalent and were left out')
        return null
      }
      return { main: xml('cfRule', { type: 'aboveAverage', dxfId: await dxf(), priority, stopIfTrue: stop, aboveAverage: above ? undefined : 0, equalAverage: equal ? 1 : undefined }), x14: null }
    }
    if (subType === 'duplicateValues' || subType === 'uniqueValues') {
      return { main: xml('cfRule', { type: subType, dxfId: await dxf(), priority, stopIfTrue: stop }), x14: null }
    }
    if (subType === 'formula') {
      return { main: xml('cfRule', { type: 'expression', dxfId: await dxf(), priority, stopIfTrue: stop }, formula(String(rule.value ?? 'FALSE'))), x14: null }
    }
    return null
  }

  if (rule.type === 'colorScale') {
    const config = [...((rule.config as Array<{ index: number; color: string; value: ValueConfig }>) ?? [])].sort((a, b) => a.index - b.index)
    if (config.length < 2) return null
    if (config.length > 3) ctx.report.approximated(PART, 'Colour scales with more than three colours were exported with their first, middle and last colour')
    const stops = config.length > 3 ? [config[0], config[Math.floor(config.length / 2)], config[config.length - 1]] : config
    return {
      main: xml('cfRule', { type: 'colorScale', priority, stopIfTrue: stop }, xml('colorScale', {},
        ...stops.map((entry, i) => cfvoOut(entry.value, i === 0 ? 'min' : 'max')),
        ...stops.map((entry) => xml('color', { rgb: colorOut(entry.color)?.argb ?? 'FFFFFFFF' })))),
      x14: null,
    }
  }

  if (rule.type === 'dataBar') {
    const config = rule.config as { min: ValueConfig; max: ValueConfig; isGradient: boolean; positiveColor: string; nativeColor: string }
    const id = guid()
    const positive = colorOut(config.positiveColor)?.argb ?? 'FF638EC6'
    const negative = colorOut(config.nativeColor)?.argb ?? 'FFFF0000'
    return {
      main: xml('cfRule', { type: 'dataBar', priority, stopIfTrue: stop },
        xml('dataBar', { showValue: rule.isShowValue === false ? 0 : undefined }, cfvoOut(config.min, 'min'), cfvoOut(config.max, 'max'), xml('color', { rgb: positive })),
        xml('extLst', {}, xml('ext', { uri: DATABAR_EXT_URI, 'xmlns:x14': NS.x14 }, xmlText('x14:id', id)))),
      x14: xml('x14:cfRule', { type: 'dataBar', id },
        xml('x14:dataBar', { minLength: 0, maxLength: 100, gradient: config.isGradient ? undefined : 0, negativeBarColorSameAsPositive: 0, negativeBarBorderColorSameAsPositive: 0 },
          cfvoOut(config.min, 'min', true), cfvoOut(config.max, 'max', true),
          xml('x14:fillColor', { rgb: positive }),
          xml('x14:negativeFillColor', { rgb: negative }),
          xml('x14:axisColor', { rgb: 'FF000000' }))),
    }
  }

  if (rule.type === 'iconSet') {
    const config = (rule.config as Array<{ operator: string; value: ValueConfig; iconType: string; iconId: string }>) ?? []
    const n = config.length
    if (n < 3 || n > 5) return null
    // Univer lists best icon first; Excel lists thresholds lowest first.
    const ascending = [...config].reverse()
    const set = ascending.find((entry) => ICON_COUNTS[entry.iconType])?.iconType ?? '3TrafficLights1'
    let excelSet = set
    if (!ICON_COUNTS[excelSet] || ICON_COUNTS[excelSet] !== n) {
      excelSet = n === 3 ? '3TrafficLights1' : n === 4 ? '4TrafficLights' : '5Rating'
      ctx.report.approximated(PART, `Icon set "${set}" has no Excel equivalent; exported as ${excelSet}`)
    }
    const indices = ascending.map((entry) => (entry.iconType === excelSet ? excelIconIndex(excelSet, entry.iconId) : -1))
    const standard = indices.every((index, k) => index === k)
    const reversed = indices.every((index, k) => index === n - 1 - k)
    const custom = !standard && !reversed
    // Thresholds: entry k (k >= 1) of the ascending list starts icon k; Excel's first cfvo is a placeholder.
    const cfvos = ascending.map((entry, k) => {
      if (k === 0) return { value: { type: 'percent', value: 0 } as ValueConfig, gte: true }
      const holder = ascending[k]
      return { value: holder.value, gte: holder.operator !== 'greaterThan' }
    })
    const showValue = rule.isShowValue === false ? 0 : undefined
    if (!custom && !X14_ICON_SETS.has(excelSet)) {
      return {
        main: xml('cfRule', { type: 'iconSet', priority, stopIfTrue: stop }, xml('iconSet', { iconSet: excelSet === '3TrafficLights1' ? undefined : excelSet, showValue, reverse: reversed && !standard ? 1 : undefined },
          ...cfvos.map((entry) => {
            const markup = cfvoOut(entry.value, 'min')
            return entry.gte ? markup : markup.replace('<cfvo ', '<cfvo gte="0" ')
          }))),
        x14: null,
      }
    }
    return {
      main: null,
      x14: xml('x14:cfRule', { type: 'iconSet', priority, id: guid() },
        xml('x14:iconSet', { iconSet: excelSet, showValue, reverse: reversed && !standard ? 1 : undefined, custom: custom ? 1 : undefined },
          ...cfvos.map((entry) => {
            const markup = cfvoOut(entry.value.type === 'min' || entry.value.type === 'max' ? { type: 'num', value: 0 } : entry.value, 'min', true)
            return entry.gte ? markup : markup.replace('<x14:cfvo ', '<x14:cfvo gte="0" ')
          }),
          ...(custom ? ascending.map((entry) => (entry.iconType === 'EMPTY_ICON_TYPE' || !ICON_COUNTS[entry.iconType]
            ? xml('x14:cfIcon', { iconSet: 'NoIcons', iconId: 0 })
            : xml('x14:cfIcon', { iconSet: entry.iconType, iconId: excelIconIndex(entry.iconType, entry.iconId) }))) : []))),
    }
  }
  return null
}

/** Adds an <ext> to the worksheet's extLst (creating it) and returns the ext element. */
export function worksheetExt(sheet: ExportSheet, uri: string, namespaces: Record<string, string>): Element {
  const doc = sheet.doc
  const root = doc.documentElement
  let extLst = child(root, 'extLst')
  if (!extLst) {
    ;[extLst] = fragment(doc, xml('extLst'))
    insertOrdered(root, extLst, WORKSHEET_ORDER)
  }
  let ext = children(extLst, 'ext').find((el) => attr(el, 'uri') === uri)
  if (!ext) {
    const decls = Object.fromEntries(Object.entries(namespaces).map(([prefix, ns]) => [`xmlns:${prefix}`, ns]))
    ;[ext] = fragment(doc, xml('ext', { uri, ...decls }))
    extLst.appendChild(ext)
  }
  return ext
}

export async function exportConditionalFormatting(ctx: ExportContext): Promise<void> {
  const stored = ctx.resources[CF_RESOURCE] as Record<string, UniverCfRule[]> | undefined
  if (!stored) return
  for (const sheet of ctx.sheets) {
    const rules = stored[sheet.id]
    if (!rules?.length) continue
    const blocks: string[] = []
    const x14Blocks: string[] = []
    let priority = 0
    for (const item of rules) {
      if (!item?.rule || !item.ranges?.length) continue
      const markup = await ruleOut(ctx, item, ++priority)
      if (!markup) {
        ctx.report.dropped(PART, 'A rule this app could not express in Excel was left out')
        continue
      }
      const sqref = sqrefOut(item.ranges)
      if (markup.main) blocks.push(xml('conditionalFormatting', { sqref }, markup.main))
      if (markup.x14) x14Blocks.push(xml('x14:conditionalFormatting', { 'xmlns:xm': NS.xm }, markup.x14, xmlText('xm:sqref', sqref)))
    }
    if (blocks.length) {
      const elements = fragment(sheet.doc, blocks.join(''), { x14: NS.x14 })
      // Insert all after any existing ones, in priority order.
      for (const el of children(sheet.doc.documentElement, 'conditionalFormatting')) sheet.doc.documentElement.removeChild(el)
      for (const el of elements) insertOrdered(sheet.doc.documentElement, el, WORKSHEET_ORDER, false)
    }
    if (x14Blocks.length) {
      const ext = worksheetExt(sheet, CF_EXT_URI, { x14: NS.x14 })
      const [list] = fragment(sheet.doc, xml('x14:conditionalFormattings', {}, ...x14Blocks), { x14: NS.x14, xm: NS.xm })
      ext.appendChild(list)
    }
  }
}
