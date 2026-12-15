/**
 * Finding a three-statement model (src/finance/templates/three-statement.ts) in a workbook, so a
 * block can link into it: its timeline, sheets and the rows a debt schedule reads and replaces.
 * A model built in this session gives its map directly (`linkOf`); one built earlier (or opened
 * from a file) is found by its sheet names and row labels (`findModels`).
 */
import type { FUniver, Workbook, Worksheet } from '@univerjs/presets'
import type { ThreeStatementModel } from '../templates/three-statement'
import { listTimelines } from '../timeline/api'
import { definedName, injectorOf, workbookOf } from './common'

export interface ModelLink {
  /** e.g. "Three-statement model (IS, BS, CF, Schedules)". */
  title: string
  timelineName: string
  sheets: Record<'is' | 'bs' | 'cf' | 'schedules', { id: string; name: string }> & { assumptions?: { id: string; name: string } }
  rows: {
    is: { ebitda: number; interest: number }
    bs: { cash: number; debt: number }
    cf: { openingCash: number; operating: number; investing: number; shareIssuance: number; dividends: number; endingCash: number }
    schedules: { debtOpening: number; drawdowns: number; repayments: number; debtClosing: number; interest: number }
    /** The term-loan drivers the debt schedule makes unused (relabelled). */
    assumptions?: { newBorrowing?: number; repayment?: number; interestRate?: number }
  }
  /** Defined names of the model's settings (DaysInYear, CheckTolerance), when it has them. */
  names: { daysInYear: string | null; checkTolerance: string | null }
  /** Label column and period columns (the timeline's). */
  labelColumn: number
  /** True when a debt schedule already feeds the model. */
  linked: boolean
}

/** Marks the labels of model rows a debt schedule feeds. */
export const LINK_MARK = '(from '

export function linkOf(model: ThreeStatementModel): ModelLink {
  if (!model.debt) throw new Error('The model has no debt schedule to replace: build it with a term loan.')
  const r = model.rows
  return {
    title: `Three-statement model (${model.sheets.is.name}, ${model.sheets.bs.name}, ${model.sheets.cf.name}, ${model.sheets.schedules.name})`,
    timelineName: model.timeline.name,
    sheets: { is: model.sheets.is, bs: model.sheets.bs, cf: model.sheets.cf, schedules: model.sheets.schedules, assumptions: model.sheets.assumptions },
    rows: {
      is: { ebitda: r.is.ebitda, interest: r.is.interest },
      bs: { cash: r.bs.cash, debt: r.bs.debt },
      cf: { openingCash: r.cf.openingCash, operating: r.cf.operating, investing: r.cf.investing, shareIssuance: r.cf.shareIssuance, dividends: r.cf.dividends, endingCash: r.cf.endingCash },
      schedules: { debtOpening: r.schedules.debtOpening, drawdowns: r.schedules.drawdowns, repayments: r.schedules.repayments, debtClosing: r.schedules.debtClosing, interest: r.schedules.interest },
      assumptions: { newBorrowing: r.assumptions.newBorrowing, repayment: r.assumptions.repayment, interestRate: r.assumptions.interestRate },
    },
    names: { daysInYear: model.names.daysInYear, checkTolerance: model.names.checkTolerance },
    labelColumn: model.timeline.labelColumn,
    linked: false,
  }
}

/** Rows of a sheet by label in a column: first row whose label matches. */
function labelRows(sheet: Worksheet, column: number, maxRow = 400): Array<[number, string]> {
  const out: Array<[number, string]> = []
  const last = Math.min(sheet.getMaxRows() - 1, maxRow)
  for (let row = 0; row <= last; row++) {
    const v = sheet.getCellRaw(row, column)?.v
    if (typeof v === 'string' && v.trim()) out.push([row, v.trim()])
  }
  return out
}

const find = (rows: Array<[number, string]>, test: (label: string) => boolean, after = -1): number | null => rows.find(([row, label]) => row > after && test(label))?.[0] ?? null
const exactly = (text: string) => (label: string) => label === text
const startsWith = (text: string) => (label: string) => label.startsWith(text)

/** The three-statement models of a workbook (sheets IS/BS/CF/Schedules with the builder's labels, on a timeline). */
export function findModels(api: FUniver, unitId: string): ModelLink[] {
  const injector = injectorOf(api)
  const workbook: Workbook = workbookOf(injector, unitId)
  const out: ModelLink[] = []
  const timelines = listTimelines(unitId)
  for (let n = 1; n < 20; n++) {
    const sfx = n === 1 ? '' : ` ${n}`
    const sheet = (title: string) => workbook.getSheetBySheetName(`${title}${sfx}`) ?? null
    const is = sheet('IS')
    const bs = sheet('BS')
    const cf = sheet('CF')
    const schedules = sheet('Schedules')
    const assumptions = sheet('Assumptions')
    if (!is || !bs || !cf || !schedules) {
      if (n > 1) continue
      continue
    }
    for (const t of timelines) {
      const column = t.anchor.column
      const isRows = labelRows(is, column)
      const bsRows = labelRows(bs, column)
      const cfRows = labelRows(cf, column)
      const sRows = labelRows(schedules, column)
      const debtHeading = find(sRows, startsWith('Debt'))
      const found = {
        is: { ebitda: find(isRows, exactly('EBITDA')), interest: find(isRows, startsWith('Interest expense')) },
        bs: { cash: find(bsRows, exactly('Cash')), debt: find(bsRows, exactly('Debt')) },
        cf: {
          openingCash: find(cfRows, exactly('Opening cash')), operating: find(cfRows, exactly('Cash from operating activities')), investing: find(cfRows, exactly('Cash from investing activities')),
          shareIssuance: find(cfRows, exactly('Share issuance')), dividends: find(cfRows, exactly('Dividends paid')), endingCash: find(cfRows, exactly('Ending cash')),
        },
        schedules: {
          debtOpening: find(sRows, exactly('Opening debt')), drawdowns: find(sRows, startsWith('Drawdowns')), repayments: find(sRows, startsWith('Repayments')),
          debtClosing: find(sRows, exactly('Closing debt')), interest: debtHeading === null ? null : find(sRows, startsWith('Interest expense'), debtHeading),
        },
      }
      const all = [...Object.values(found.is), ...Object.values(found.bs), ...Object.values(found.cf), ...Object.values(found.schedules)]
      if (all.some((x) => x === null)) continue
      const aRows = assumptions ? labelRows(assumptions, column) : []
      const label = (row: number | null) => (row === null ? '' : String(schedules.getCellRaw(row, column)?.v ?? ''))
      const linked = [found.schedules.drawdowns, found.schedules.interest].some((row) => label(row).includes(LINK_MARK))
      const nameSfx = n === 1 ? '' : `_${n}`
      out.push({
        title: `Three-statement model (${is.getName()}, ${bs.getName()}, ${cf.getName()}, ${schedules.getName()})`,
        timelineName: t.name,
        sheets: {
          is: { id: is.getSheetId(), name: is.getName() }, bs: { id: bs.getSheetId(), name: bs.getName() }, cf: { id: cf.getSheetId(), name: cf.getName() },
          schedules: { id: schedules.getSheetId(), name: schedules.getName() },
          ...(assumptions ? { assumptions: { id: assumptions.getSheetId(), name: assumptions.getName() } } : {}),
        },
        rows: {
          ...(found as unknown as Omit<ModelLink['rows'], 'assumptions'>),
          assumptions: {
            newBorrowing: find(aRows, startsWith('New borrowing')) ?? undefined,
            repayment: find(aRows, startsWith('Scheduled repayment')) ?? undefined,
            interestRate: find(aRows, startsWith('Interest rate')) ?? undefined,
          },
        },
        names: { daysInYear: definedName(injector, unitId, `DaysInYear${nameSfx}`), checkTolerance: definedName(injector, unitId, `CheckTolerance${nameSfx}`) },
        labelColumn: column,
        linked,
      })
      break
    }
  }
  return out
}

/** The model's debt on the balance sheet at the last actual period (to open the tranches with), or 0. */
export function modelOpeningDebt(api: FUniver, unitId: string, link: ModelLink, lastActualColumn: number | null): number {
  if (lastActualColumn === null) return 0
  const sheet = workbookOf(injectorOf(api), unitId).getSheetBySheetId(link.sheets.bs.id)
  const v = sheet?.getCellRaw(link.rows.bs.debt, lastActualColumn)?.v
  return typeof v === 'number' && Number.isFinite(v) ? v : 0
}
