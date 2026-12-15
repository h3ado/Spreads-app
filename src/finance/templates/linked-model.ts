/**
 * A three-statement model (./three-statement.ts) that a valuation builder links to: where its
 * lines are, so the DCF and the LBO read EBITDA, D&A, capex, working-capital changes, the tax
 * rate and net debt from its rows instead of their own drivers.
 *
 * From the `ThreeStatementModel` a build returned (`linkedModelOf`), or found in a workbook by its
 * defined names (`EBITDA`, `FCF`, `NetDebt`, `DaysInYear`, with the model's suffix) and the line
 * labels the builder writes (`findThreeStatementModels`, for the dialogs).
 */
import type { FUniver, Workbook } from '@univerjs/presets'
import { IDefinedNamesService } from '@univerjs/engine-formula'
import { rangeOfRefersTo } from '../../audit/names/logic'
import { listTimelines, resolveTimeline } from '../timeline/api'
import { injectorOf, workbookOf } from './valuation-kit'
import type { ThreeStatementModel } from './three-statement'

export type LinkedLine = 'revenue' | 'ebitda' | 'da' | 'capex' | 'changeAr' | 'changeInventory' | 'changeAp' | 'taxRate' | 'netDebt'
export type LinkedSheet = 'is' | 'cf' | 'assumptions' | 'schedules'

export interface LinkedModel {
  /** In words, for the dialog: "Three-statement model (IS, BS, CF…)". */
  label: string
  /** The defined-name suffix of the model (`''` or `_2`…). */
  suffix: string
  timelineName: string
  sheets: Record<LinkedSheet, string>
  /** Row (0-based) of each line, and the sheet it is on. */
  lines: Record<LinkedLine, { sheet: LinkedSheet; row: number }>
}

const LINE_SHEETS: Record<LinkedLine, LinkedSheet> = {
  revenue: 'is', ebitda: 'is', da: 'is', capex: 'cf', changeAr: 'cf', changeInventory: 'cf', changeAp: 'cf', taxRate: 'assumptions', netDebt: 'schedules',
}

/** From a model a build returned. */
export function linkedModelOf(model: ThreeStatementModel): LinkedModel {
  const lines = {} as LinkedModel['lines']
  const rowOf: Record<LinkedLine, number | undefined> = {
    revenue: model.rows.is.revenue,
    ebitda: model.rows.is.ebitda,
    da: model.rows.is.da,
    capex: model.rows.cf.capex,
    changeAr: model.rows.cf.changeAr,
    changeInventory: model.rows.cf.changeInventory,
    changeAp: model.rows.cf.changeAp,
    taxRate: model.rows.assumptions.taxRate,
    netDebt: model.rows.schedules.netDebt,
  }
  for (const [line, row] of Object.entries(rowOf) as Array<[LinkedLine, number | undefined]>) {
    if (row === undefined) throw new Error(`The three-statement model has no ${line} line.`)
    lines[line] = { sheet: LINE_SHEETS[line], row }
  }
  const sheets = { is: model.sheets.is.name, cf: model.sheets.cf.name, assumptions: model.sheets.assumptions.name, schedules: model.sheets.schedules.name }
  return { label: describe(sheets), suffix: model.names.ebitda.slice('EBITDA'.length), timelineName: model.timeline.name, sheets, lines }
}

const describe = (sheets: Record<LinkedSheet, string>) => `Three-statement model (${sheets.assumptions}, ${sheets.is}, ${sheets.cf}, ${sheets.schedules})`

/** The labels the three-statement builder writes, by line (./three-statement-plan.ts). */
const LABELS: Record<LinkedLine, RegExp> = {
  revenue: /^Revenue$/,
  ebitda: /^EBITDA$/,
  da: /^Depreciation and amortisation$/,
  capex: /^Capital expenditure$/,
  changeAr: /^\(Increase\) \/ decrease in receivables$/,
  changeInventory: /^\(Increase\) \/ decrease in inventory$/,
  changeAp: /^Increase \/ \(decrease\) in payables$/,
  taxRate: /^Tax rate/,
  netDebt: /^Net debt/,
}

/** Three-statement models in a workbook (by their defined names), each with its lines found by label. */
export function findThreeStatementModels(api: FUniver, unitId: string): LinkedModel[] {
  const injector = injectorOf(api)
  let workbook: Workbook
  try {
    workbook = workbookOf(injector, unitId)
  } catch {
    return []
  }
  const defined = Object.values((injector.get(IDefinedNamesService).getDefinedNameMap(unitId) ?? {}) as Record<string, { name: string; formulaOrRefString: string }>)
  const byName = new Map(defined.map((d) => [d.name.toLowerCase(), d.formulaOrRefString]))
  const out: LinkedModel[] = []
  for (const d of defined) {
    const match = /^EBITDA(_\d+)?$/i.exec(d.name)
    if (!match) continue
    const suffix = match[1] ?? ''
    const sheetOf = (name: string) => {
      const ref = byName.get(`${name}${suffix}`.toLowerCase())
      const target = ref ? rangeOfRefersTo(ref) : null
      return target?.sheet ? { sheet: target.sheet, range: target.range } : null
    }
    const is = sheetOf('EBITDA')
    const cf = sheetOf('FCF')
    const schedules = sheetOf('NetDebt')
    const assumptions = sheetOf('DaysInYear')
    if (!is || !cf || !schedules || !assumptions) continue
    const sheets = { is: is.sheet, cf: cf.sheet, assumptions: assumptions.sheet, schedules: schedules.sheet }
    // The timeline whose period columns the model's rows span.
    const timelines = listTimelines(unitId).map(resolveTimeline)
    const timeline = timelines.find((t) => t.columns[0] === is.range.startColumn && t.columns[t.columns.length - 1] === is.range.endColumn)
    if (!timeline) continue
    const labelColumn = timeline.timeline.anchor.column
    const lines = {} as LinkedModel['lines']
    let complete = true
    for (const [line, pattern] of Object.entries(LABELS) as Array<[LinkedLine, RegExp]>) {
      const sheetKey = LINE_SHEETS[line]
      const sheet = workbook.getSheetBySheetName(sheets[sheetKey])
      let found = -1
      const last = sheet ? Math.min(sheet.getRowCount(), 400) : 0
      for (let row = 0; row < last && found < 0; row++) {
        const v = sheet!.getCellRaw(row, labelColumn)?.v
        if (typeof v !== 'string' || !pattern.test(v.trim())) continue
        // A line, not a heading: something in its period columns.
        const hasData = timeline.columns.some((c) => {
          const cell = sheet!.getCellRaw(row, c)
          return !!cell && (!!cell.f || (cell.v !== undefined && cell.v !== null && cell.v !== ''))
        })
        if (hasData) found = row
      }
      if (found < 0) {
        complete = false
        break
      }
      lines[line] = { sheet: sheetKey, row: found }
    }
    if (!complete) continue
    out.push({ label: describe(sheets), suffix, timelineName: timeline.timeline.name, sheets, lines })
  }
  return out.sort((a, b) => a.suffix.localeCompare(b.suffix))
}

/**
 * The currency and unit the model states on its income statement ("(USD 000)", "(EUR m)"): a
 * valuation linked to it must use the same, or its lines would mix thousands and millions.
 */
export function modelUnits(workbook: Workbook, model: LinkedModel): { currency: string; units: 'thousands' | 'millions' } | null {
  const sheet = workbook.getSheetBySheetName(model.sheets.is)
  if (!sheet) return null
  for (let row = 0; row < 4; row++) {
    for (let column = 0; column < 4; column++) {
      const v = sheet.getCellRaw(row, column)?.v
      const match = typeof v === 'string' ? /\(([A-Z]{3}) (000|m)\b/.exec(v) : null
      if (match) return { currency: match[1], units: match[2] === '000' ? 'thousands' : 'millions' }
    }
  }
  return null
}
