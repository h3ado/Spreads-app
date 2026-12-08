import type { ExportContext, ImportContext } from './context'
import { addFormulaPrefixes, stripFormulaPrefixes } from './formulas'
import { parseSqref, type SheetRange, sqrefOut } from './ranges'
import { attr, boolAttr, child, children, fragment, insertOrdered, path, text, unescapeOoxml, WORKSHEET_ORDER, xml, xmlText } from './xml'

/**
 * Data validation, both ways.
 *
 * Univer keeps rules in the SHEET_DATA_VALIDATION_PLUGIN resource as
 * `{ [sheetId]: [{ uid, type, ranges, formula1, formula2, operator, allowBlank,
 * showDropDown, showErrorMessage, error, errorStyle, errorTitle, showInputMessage,
 * prompt, promptTitle }] }`. A literal list is a JSON array of strings in formula1;
 * a range or name source is a formula ("=Lists!$A$1:$A$4"). errorStyle is 0 info,
 * 1 stop, 2 warning.
 *
 * Excel's `showDropDown="1"` means the in-cell arrow is HIDDEN; Univer's
 * `showDropDown: true` means it is shown.
 */

export const DV_RESOURCE = 'SHEET_DATA_VALIDATION_PLUGIN'
const PART = 'Data validation'
const DV_EXT_URI = '{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}'

export interface UniverValidation {
  uid: string
  type: string
  ranges: SheetRange[]
  formula1?: string
  formula2?: string
  operator?: string
  allowBlank?: boolean
  showDropDown?: boolean
  showErrorMessage?: boolean
  error?: string
  errorStyle?: number
  errorTitle?: string
  showInputMessage?: boolean
  prompt?: string
  promptTitle?: string
  /** Where Univer has no equivalent type, the Excel type, so an export writes it back. */
  bizInfo?: { excelType?: string }
}

const ERROR_STYLE_IN: Record<string, number> = { stop: 1, warning: 2, information: 0 }
const ERROR_STYLE_OUT: Record<number, string> = { 1: 'stop', 2: 'warning', 0: 'information' }
const OPERATORS = new Set(['between', 'notBetween', 'equal', 'notEqual', 'lessThan', 'lessThanOrEqual', 'greaterThan', 'greaterThanOrEqual'])

/** Splits Excel's quoted inline list "a,b,c" into items. */
function inlineList(formula: string): string[] | null {
  const m = /^"((?:[^"]|"")*)"$/.exec(formula.trim())
  if (!m) return null
  return m[1].replace(/""/g, '"').split(',').map((item) => item.trim()).filter((item) => item !== '')
}

function valueFormula(formula: string | null): string | undefined {
  if (formula === null || formula === '') return undefined
  const plain = stripFormulaPrefixes(formula.trim())
  return /^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(plain) ? plain : `=${plain}`
}

function ruleIn(ctx: ImportContext, el: Element, formula1: string | null, formula2: string | null, ranges: SheetRange[], uid: string): UniverValidation | null {
  const excelType = attr(el, 'type') ?? 'none'
  const rule: UniverValidation = {
    uid,
    type: 'any',
    ranges,
    allowBlank: boolAttr(el, 'allowBlank'),
    showErrorMessage: boolAttr(el, 'showErrorMessage'),
    showInputMessage: boolAttr(el, 'showInputMessage'),
    errorStyle: ERROR_STYLE_IN[attr(el, 'errorStyle') ?? 'stop'] ?? 1,
  }
  for (const key of ['error', 'errorTitle', 'prompt', 'promptTitle'] as const) {
    const value = attr(el, key)
    if (value) rule[key] = unescapeOoxml(value)
  }
  const operator = attr(el, 'operator') ?? 'between'
  switch (excelType) {
    case 'none':
      if (!rule.prompt && !rule.promptTitle) return null
      break
    case 'list': {
      rule.type = 'list'
      rule.showDropDown = !boolAttr(el, 'showDropDown')
      const items = formula1 !== null ? inlineList(formula1) : null
      if (items) rule.formula1 = JSON.stringify(items)
      else if (formula1) rule.formula1 = `=${stripFormulaPrefixes(formula1.trim())}`
      else return null
      if (!rule.showDropDown) ctx.report.approximated(PART, 'Lists set to hide the in-cell dropdown arrow show it in this app')
      break
    }
    case 'whole': case 'decimal': case 'date': case 'textLength': case 'time':
      rule.type = excelType === 'time' ? 'decimal' : excelType
      rule.operator = OPERATORS.has(operator) ? operator : 'between'
      rule.formula1 = valueFormula(formula1)
      if (rule.operator === 'between' || rule.operator === 'notBetween') rule.formula2 = valueFormula(formula2)
      if (excelType === 'time') {
        rule.bizInfo = { excelType: 'time' }
        ctx.report.approximated(PART, 'Time validation is checked as a decimal number (time as a fraction of a day)')
      }
      break
    case 'custom':
      rule.type = 'custom'
      rule.formula1 = formula1 ? `=${stripFormulaPrefixes(formula1.trim())}` : '=TRUE'
      break
    default:
      ctx.report.dropped(PART, `Validation of type "${excelType}" is not supported and was left out`)
      return null
  }
  if (boolAttr(el, 'imeMode') || attr(el, 'imeMode')) ctx.report.info(PART, 'Input method (IME) settings were ignored')
  return rule
}

export function importDataValidation(ctx: ImportContext): void {
  const out: Record<string, UniverValidation[]> = {}
  let n = 0
  for (const sheet of ctx.sheets) {
    const root = sheet.doc?.documentElement
    if (!root) continue
    const rules: UniverValidation[] = []
    for (const el of children(child(root, 'dataValidations'), 'dataValidation')) {
      const ranges = parseSqref(attr(el, 'sqref'))
      if (!ranges.length) continue
      const f1 = child(el, 'formula1')
      const f2 = child(el, 'formula2')
      const rule = ruleIn(ctx, el, f1 ? unescapeOoxml(text(f1)) : null, f2 ? unescapeOoxml(text(f2)) : null, ranges, `dv-x${++n}`)
      if (rule) rules.push(rule)
    }
    // Excel 2010 writes validations whose list lives on another sheet here.
    const ext = children(path(root, 'extLst'), 'ext').find((el) => attr(el, 'uri') === DV_EXT_URI)
    for (const el of children(child(ext, 'dataValidations'), 'dataValidation')) {
      const ranges = parseSqref(text(child(el, 'sqref')))
      if (!ranges.length) continue
      const f1 = path(el, 'formula1', 'f')
      const f2 = path(el, 'formula2', 'f')
      const rule = ruleIn(ctx, el, f1 ? text(f1) : null, f2 ? text(f2) : null, ranges, `dv-x${++n}`)
      if (rule) rules.push(rule)
    }
    if (rules.length) out[sheet.id] = rules
  }
  if (Object.keys(out).length) ctx.resources[DV_RESOURCE] = out
}

function formulaOut(tag: string, value: string | undefined): string {
  if (value === undefined || value === '') return ''
  return xmlText(tag, addFormulaPrefixes(value.replace(/^=/, '')))
}

/** Items of a literal list as Univer stores it (JSON array, or comma-separated in older data). */
function listItems(formula: string): string[] {
  try {
    const parsed = JSON.parse(formula)
    if (Array.isArray(parsed)) return parsed.map(String).filter(Boolean)
  } catch {
    // Not JSON: comma-separated.
  }
  return formula.split(',').map((item) => item.trim()).filter(Boolean)
}

export function exportDataValidation(ctx: ExportContext): void {
  const stored = ctx.resources[DV_RESOURCE] as Record<string, UniverValidation[]> | undefined
  if (!stored) return
  for (const sheet of ctx.sheets) {
    const rules = stored[sheet.id]
    if (!rules?.length) continue
    const items: string[] = []
    for (const rule of rules) {
      if (!rule?.ranges?.length) continue
      const common = {
        allowBlank: rule.allowBlank ? 1 : undefined,
        showInputMessage: rule.showInputMessage ? 1 : undefined,
        showErrorMessage: rule.showErrorMessage ? 1 : undefined,
        errorStyle: rule.errorStyle !== undefined && rule.errorStyle !== 1 ? ERROR_STYLE_OUT[rule.errorStyle] : undefined,
        errorTitle: rule.errorTitle || undefined,
        error: rule.error || undefined,
        promptTitle: rule.promptTitle || undefined,
        prompt: rule.prompt || undefined,
        sqref: sqrefOut(rule.ranges),
      }
      let type = rule.type
      let operator: string | undefined
      let f1 = ''
      let f2 = ''
      let hideArrow: number | undefined
      switch (rule.type) {
        case 'list': case 'listMultiple': {
          type = 'list'
          if (rule.type === 'listMultiple') ctx.report.approximated(PART, 'Multiple-choice lists were exported as single-choice lists (Excel has no multi-select)')
          const source = rule.formula1 ?? ''
          if (source.startsWith('=')) f1 = formulaOut('formula1', source)
          else {
            const list = listItems(source)
            const joined = list.join(',')
            if (joined.length > 255) ctx.report.approximated(PART, 'A list longer than Excel\'s 255-character limit was cut short')
            f1 = xmlText('formula1', `"${joined.slice(0, 255).replace(/"/g, '""')}"`)
          }
          hideArrow = rule.showDropDown === false ? 1 : undefined
          break
        }
        case 'checkbox': {
          // Excel has no checkbox validation; a TRUE/FALSE list keeps the cell restricted to the same two values.
          type = 'list'
          const checked = rule.formula1 && !rule.formula1.startsWith('=') ? rule.formula1 : 'TRUE'
          const unchecked = rule.formula2 && !rule.formula2.startsWith('=') ? rule.formula2 : 'FALSE'
          f1 = xmlText('formula1', `"${checked},${unchecked}"`)
          ctx.report.approximated(PART, 'Checkboxes were exported as TRUE/FALSE dropdown lists')
          break
        }
        case 'whole': case 'decimal': case 'date': case 'textLength': {
          if (rule.type === 'decimal' && rule.bizInfo?.excelType === 'time') type = 'time'
          operator = rule.operator && rule.operator !== 'between' ? rule.operator : undefined
          f1 = formulaOut('formula1', rule.formula1)
          if (!rule.operator || rule.operator === 'between' || rule.operator === 'notBetween') f2 = formulaOut('formula2', rule.formula2)
          break
        }
        case 'custom':
          f1 = formulaOut('formula1', rule.formula1)
          break
        case 'any':
          type = 'none'
          if (!rule.prompt && !rule.promptTitle) continue
          break
        default:
          ctx.report.dropped(PART, `Validation of type "${rule.type}" has no Excel equivalent and was left out`)
          continue
      }
      items.push(xml('dataValidation', { type: type === 'none' ? undefined : type, operator, showDropDown: hideArrow, ...common }, f1, f2))
    }
    if (!items.length) continue
    const [el] = fragment(sheet.doc, xml('dataValidations', { count: items.length }, ...items))
    insertOrdered(sheet.doc.documentElement, el, WORKSHEET_ORDER)
  }
}
