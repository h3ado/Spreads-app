/**
 * `inconsistent-periodicity`: a total of a flow (an income-statement or cash-flow line,
 * not a balance) over period columns that mixes or miscounts periods.
 *
 * The formula must add cells of its own row (SUM of row ranges, or a chain of +). Each
 * summed column's period comes from the timeline over it, else from the header above
 * ("Jan-25", "Q1 2025", "FY2025", 2025).
 *  - Mixed lengths: months with quarters (or quarters with years…): the longer periods
 *    already contain the shorter ones, so something is counted twice.
 *  - The same period twice, or a period skipped between the first and the last.
 *  - A yearly total (its own column headed by a year, or outside the timeline) adding
 *    one period more or fewer than a year has, or a year's worth that straddles two
 *    fiscal years of the timeline (shifted by a column).
 */
import { columnLabel } from '../../../audit/formula/parse'
import { quote, type RuleContext } from '../context'
import { additiveTerms, treeOf } from '../refs'
import { isBalanceLike, type PeriodKind } from '../text'
import { MONTHS_PER_PERIOD } from '../../timeline/model'

const PER_YEAR: Record<PeriodKind, number> = { month: 12, quarter: 4, half: 2, year: 1 }
const KIND_NAME: Record<PeriodKind, string> = { month: 'monthly', quarter: 'quarterly', half: 'half-yearly', year: 'yearly' }

interface ColumnPeriod {
  column: number
  kind: PeriodKind
  /** Months since year 0 at the period's start (for order and gaps); null when the label has no year. */
  ordinal: number | null
  fiscalYear: number | null
  name: string
}

export function inconsistentPeriodicity(ctx: RuleContext): void {
  for (const sheet of ctx.workbook.sheets) {
    const layout = ctx.layout(sheet.id)
    if (!layout || (!layout.headers.length && !layout.timelines.length)) continue
    for (const [row, column] of sheet.formulas) {
      const formula = sheet.cell(row, column)?.f
      if (!formula || !/SUM\(|\+/i.test(formula) || !new RegExp(`[A-Za-z]\\$?${row + 1}(?![0-9])`).test(formula)) continue
      const info = layout.rows.get(row)
      if (info?.label && isBalanceLike(info.label)) continue
      const tree = treeOf(formula)
      const terms = tree ? additiveTerms(tree) : null
      if (!terms || terms.length === 0 || terms.some((t) => t.sign < 0)) continue
      const summed: number[] = []
      let ok = true
      for (const term of terms) {
        const area = ctx.area((term.node as { text: string }).text, sheet.id)
        if (!area || area.sheetId !== sheet.id || area.startRow !== row || area.endRow !== row) {
          ok = false
          break
        }
        for (let c = area.startColumn; c <= area.endColumn; c++) summed.push(c)
      }
      if (!ok || summed.length < 2 || summed.includes(column)) continue

      const periods: ColumnPeriod[] = []
      for (const c of summed) {
        const p = periodOf(layout, row, c)
        if (p) periods.push(p)
        else if (sheet.cell(row, c)?.v !== null && sheet.cell(row, c) !== null) {
          ok = false
          break
        }
      }
      if (!ok || periods.length < 2) continue
      const cells = periods.slice(0, 4).map((p) => ({ sheetId: sheet.id, row, column: p.column }))
      const where = `${columnLabel(column)}${row + 1}${info?.label ? ` (${quote(info.label)})` : ''}`
      const add = (message: string) => ctx.add({ rule: 'inconsistent-periodicity', sheetId: sheet.id, row, column, cells, message })

      const kinds = [...new Set(periods.map((p) => p.kind))]
      if (kinds.length > 1) {
        const sorted = kinds.sort((a, b) => PER_YEAR[b] - PER_YEAR[a])
        add(`${where} adds ${KIND_NAME[sorted[0]]} and ${KIND_NAME[sorted[1]]} columns together (${periods.slice(0, 4).map((p) => p.name).join(', ')}…): the ${KIND_NAME[sorted[1]]} totals already include their ${sorted[0] === 'month' ? 'months' : 'periods'}, so they are counted twice.`)
        continue
      }
      const kind = kinds[0]
      if (kind === 'year') continue
      const ordinals = periods.map((p) => p.ordinal)
      if (ordinals.every((o) => o !== null)) {
        const seen = new Map<number, ColumnPeriod>()
        const twice = periods.find((p) => {
          if (seen.has(p.ordinal!)) return true
          seen.set(p.ordinal!, p)
          return false
        })
        if (twice) {
          add(`${where} counts ${twice.name} twice (columns ${columnLabel(seen.get(twice.ordinal!)!.column)} and ${columnLabel(twice.column)}).`)
          continue
        }
        const step = kind === 'month' ? 1 : kind === 'quarter' ? 3 : 6
        const sorted = [...periods].sort((a, b) => a.ordinal! - b.ordinal!)
        const gap = sorted.findIndex((p, i) => i > 0 && p.ordinal! - sorted[i - 1].ordinal! > step)
        if (gap > 0) {
          const missing = (sorted[gap].ordinal! - sorted[gap - 1].ordinal!) / step - 1
          add(`${where} skips ${missing === 1 ? 'a period' : `${missing} periods`} between ${sorted[gap - 1].name} and ${sorted[gap].name}.`)
          continue
        }
      }
      // A yearly total: headed by a year, or (in a timeline) a column outside the timeline's columns.
      const own = periodOf(layout, row, column)
      const timeline = layout.timelineFor(row)
      const yearly = own?.kind === 'year' || (!own && !!timeline && !timeline.columns.includes(column) && PER_YEAR[kind] > 1)
      if (!yearly) continue
      const expected = PER_YEAR[kind]
      if (periods.length !== expected && Math.abs(periods.length - expected) <= Math.ceil(expected / 4)) {
        add(`${where} looks like a yearly total but adds ${periods.length} ${kind}s; a year has ${expected}.`)
        continue
      }
      const years = [...new Set(periods.map((p) => p.fiscalYear).filter((y): y is number => y !== null))]
      if (periods.length === expected && timeline && years.length > 1) {
        add(`${where} adds a year's worth of ${kind}s, but they straddle FY${years[0]} and FY${years[1]}: the range is shifted by a column.`)
        continue
      }
      if (own?.kind === 'year' && own.fiscalYear !== null && timeline && years.length === 1 && years[0] !== own.fiscalYear) {
        add(`${where} is headed ${own.name} but adds the ${kind}s of FY${years[0]}.`)
      }
    }
  }
}

function periodOf(layout: NonNullable<ReturnType<RuleContext['layout']>>, row: number, column: number): ColumnPeriod | null {
  const timeline = layout.timelineFor(row, column)
  if (timeline) {
    const index = timeline.columns.indexOf(column)
    const p = timeline.periods[index]
    if (!p) return null
    const kind = timeline.periodicity as PeriodKind
    const start = new Date(p.start * 86_400_000)
    return {
      column,
      kind,
      ordinal: start.getUTCFullYear() * 12 + start.getUTCMonth(),
      fiscalYear: p.fiscalYear,
      name: `${kind === 'month' ? start.toLocaleString('en-US', { month: 'short', timeZone: 'UTC' }) : `period ${index + 1}`} ${kind === 'month' ? start.getUTCFullYear() : `(FY${p.fiscalYear})`}`,
    }
  }
  const header = layout.headerFor(row)
  const p = header?.periods.get(column)
  if (!p) return null
  const months = MONTHS_PER_PERIOD[p.kind]
  const ordinal = p.year === null || (p.part === null && p.kind !== 'year') ? null : p.year * 12 + ((p.part ?? 1) - 1) * months
  return { column, kind: p.kind, ordinal, fiscalYear: p.kind === 'year' ? p.year : null, name: header!.labels.get(column) ?? columnLabel(column) }
}
