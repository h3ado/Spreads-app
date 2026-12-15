/**
 * The variance block's layout (pure): every cell, defined name, drop-down, conditional format
 * and the bridge's helper table, from the lines and the source formulas already resolved by
 * ./build.ts. Nothing here reads the workbook.
 *
 *   Title, sources note
 *   Highlight |Var %| ≥ · |Var| ≥ · Costs are stored as · (Period)        ← blue inputs, named
 *   Line | Type | Actual | Budget | Var | Var % | (F | Var vs F | %) | Favourable? | Flag | Commentary
 *   one row per line…
 *
 * and, beside it (one blank column), the bridge's helper table: per driver its effect on the
 * total and the rank of its size, then the chart's table (start total, top N by rank, Other,
 * end total) and a check row (start + steps − end = 0).
 */
import type { ICellData, IStyleData } from '@univerjs/presets'
import { columnLabel } from '../../audit/formula/parse'
import { quoteSheet } from '../../refs/mover'
import { styled } from '../blocks/common'
import {
  type CompareRole, type CostStorage, FAVOURABLE_TEXT, FLAG_TEXT, type LineType, PALETTE, PERIOD_MODE_TEXT, type PeriodMode, ROLE_SHORT, type Thresholds, TYPE_TEXT,
} from './model'

export const NUMBER_FORMAT = '#,##0_);(#,##0)'
export const PERCENT_FORMAT = '0.0%'

export interface PlanLine {
  label: string
  type: LineType
  driver: boolean
  /** No source has a number for it: written as a bold label only. */
  heading: boolean
  /** Number format for its values (the source's, else NUMBER_FORMAT). */
  format: string | null
}

export interface PlanSource {
  role: CompareRole
  header: string
  /** Per line: the formula (without "="), or null when the line has no match. */
  formulas: Array<string | null>
}

export interface PlanPeriod {
  mode: PeriodMode
  period: number
  count: number
  /** `TL_<name>_End` of the first timeline source, for the "period ends" cell. */
  endName: string | null
}

export interface PlanInput {
  sheetName: string
  startRow: number
  labelColumn: number
  prefix: string
  title: string
  note: string
  lines: PlanLine[]
  /** Actual, Budget, then an optional third. */
  sources: PlanSource[]
  thresholds: Thresholds
  costs: CostStorage
  /** Says what was detected, beside the costs input. */
  costsNote: string
  period: PlanPeriod | null
  /** Bridge drivers' totals: a line (its index) or null for the sum of the drivers' effects. */
  bridge: { topN: number; totalLine: number | null; totalLabel: string } | null
}

export interface PlanValidation {
  row: number
  column: number
  rows: number
  values: string[]
}

export interface PlanCfRule {
  range: { startRow: number; endRow: number; startColumn: number; endColumn: number }
  rule: Record<string, unknown>
}

export interface PlanColumns {
  line: number
  type: number
  actual: number
  budget: number
  var: number
  pct: number
  third: number | null
  varThird: number | null
  pctThird: number | null
  favourable: number
  flag: number
  commentary: number
  /** First column of the bridge's helper table (labels), or null without a bridge. */
  helper: number | null
}

export interface VariancePlan {
  cells: Record<number, Record<number, ICellData>>
  names: Array<{ name: string; ref: string; comment: string }>
  validations: PlanValidation[]
  cf: PlanCfRule[]
  columns: PlanColumns
  /** Rows of the settings. */
  settings: { thresholdPct: number; thresholdAbs: number; costs: number; period: number | null }
  headerRow: number
  /** Row of each line (same order as `lines`). */
  lineRows: number[]
  firstRow: number
  lastRow: number
  lastColumn: number
  /** The chart's table (headers included): column of the labels, then the amounts. */
  bridge: { startRow: number; endRow: number; startColumn: number; endColumn: number; checkRow: number; driverRows: number[] } | null
  /** Where the chart goes (under the lines). */
  chartAnchor: { row: number; column: number }
  widths: Record<number, number>
  formulaCount: number
}

const quoteText = (text: string) => `"${text.replace(/"/g, '""')}"`
/** Right-aligned, so "n.m." lines up with the percentages. */
const right = (style: IStyleData): IStyleData => ({ ...style, ht: 3 })

/** Lays the block out. */
export function planVariance(input: PlanInput): VariancePlan {
  const { startRow: r0, labelColumn: L, prefix: P, lines, sources } = input
  if (sources.length < 2 || sources.length > 3) throw new Error('A variance block compares two or three sources.')
  const hasThird = sources.length === 3
  const k = hasThird ? L + 9 : L + 6
  const columns: PlanColumns = {
    line: L, type: L + 1, actual: L + 2, budget: L + 3, var: L + 4, pct: L + 5,
    third: hasThird ? L + 6 : null, varThird: hasThird ? L + 7 : null, pctThird: hasThird ? L + 8 : null,
    favourable: k, flag: k + 1, commentary: k + 2, helper: null,
  }
  const cells: Record<number, Record<number, ICellData>> = {}
  let formulaCount = 0
  const put = (row: number, column: number, cell: ICellData) => {
    ;(cells[row] ??= {})[column] = cell
  }
  const text = (row: number, column: number, value: string, style: IStyleData = styled('label')) => put(row, column, { v: value, t: 1, s: style })
  const formula = (row: number, column: number, f: string, style: IStyleData) => {
    put(row, column, { f: `=${f}`, s: style })
    formulaCount++
  }
  const A = (column: number, row: number) => `${columnLabel(column)}${row + 1}`
  const absCol = (column: number, row: number) => `$${columnLabel(column)}${row + 1}`
  const sheet = quoteSheet(input.sheetName)
  const absRange = (c0: number, r0_: number, c1: number, r1: number) => `${sheet}!$${columnLabel(c0)}$${r0_ + 1}:$${columnLabel(c1)}$${r1 + 1}`
  const names: VariancePlan['names'] = []
  const name = (suffix: string, ref: string, comment: string) => {
    names.push({ name: `${P}_${suffix}`, ref, comment })
    return `${P}_${suffix}`
  }

  // ---- title and settings
  text(r0, L, input.title, styled('title'))
  text(r0 + 1, L, input.note, styled('note'))
  let row = r0 + 2
  const settings = { thresholdPct: row, thresholdAbs: row + 1, costs: row + 2, period: null as number | null }
  text(row, L, 'Highlight when |Var %| is at least (0 = off)')
  put(row, columns.actual, { v: input.thresholds.percent, t: 2, s: styled('input', '0%') })
  const pctName = name('ThresholdPct', absRange(columns.actual, row, columns.actual, row), 'Variance block: flag lines whose |Var %| is at least this (0 = off)')
  row++
  text(row, L, '…or when |Var| is at least (0 = off)')
  put(row, columns.actual, { v: input.thresholds.amount, t: 2, s: styled('input', NUMBER_FORMAT) })
  const absName = name('ThresholdAbs', absRange(columns.actual, row, columns.actual, row), 'Variance block: flag lines whose |Var| is at least this (0 = off)')
  row++
  text(row, L, 'Costs are stored as')
  put(row, columns.actual, { v: input.costs === 'negative' ? 'Negative' : 'Positive', t: 1, s: styled('input') })
  text(row, columns.budget, input.costsNote, styled('note'))
  const costsName = name('CostsAs', absRange(columns.actual, row, columns.actual, row), 'Variance block: "Positive" or "Negative" — how cost lines are stored in the sources (flips the favourable test for costs)')
  const validations: PlanValidation[] = [{ row, column: columns.actual, rows: 1, values: ['Positive', 'Negative'] }]
  row++
  let periodName: string | null = null
  if (input.period) {
    settings.period = row
    text(row, L, `Period (1–${input.period.count})`)
    put(row, columns.actual, { v: input.period.period, t: 2, s: styled('input', '0') })
    periodName = name('Period', absRange(columns.actual, row, columns.actual, row), `Variance block: the timeline period compared (${PERIOD_MODE_TEXT[input.period.mode].toLowerCase()})`)
    if (input.period.endName) {
      formula(row, columns.budget, `IFERROR(INDEX(${input.period.endName},${periodName}),"")`, styled('formula', 'yyyy-mm-dd'))
    }
    text(row, columns.var, `${PERIOD_MODE_TEXT[input.period.mode]}${input.period.mode === 'single' ? '' : ' (fiscal year of the period)'}`, styled('note'))
    row++
  }
  row++

  // ---- header
  const headerRow = row
  const header = styled('header')
  const third = hasThird ? sources[2] : null
  const heads: Array<[number, string]> = [
    [columns.line, 'Line'], [columns.type, 'Type'], [columns.actual, sources[0].header], [columns.budget, sources[1].header],
    [columns.var, 'Var'], [columns.pct, 'Var %'],
    ...(third ? [[columns.third!, third.header], [columns.varThird!, `Var vs ${ROLE_SHORT[third.role]}`], [columns.pctThird!, `Var vs ${ROLE_SHORT[third.role]} %`]] as Array<[number, string]> : []),
    [columns.favourable, 'Favourable?'], [columns.flag, 'Flag'], [columns.commentary, 'Commentary'],
  ]
  for (const [column, title] of heads) text(headerRow, column, title, header)

  // ---- lines
  const lineRows: number[] = []
  const first = headerRow + 1
  lines.forEach((line, i) => {
    const r = first + i
    lineRows.push(r)
    if (line.heading) {
      text(r, L, line.label, styled('label', undefined, true))
      return
    }
    const fmt = line.format ?? NUMBER_FORMAT
    const bold = line.type === 'profit'
    text(r, L, line.label, styled('label', undefined, bold))
    put(r, columns.type, { v: TYPE_TEXT[line.type], t: 1, s: styled('input') })
    const value = (column: number, f: string | null) => {
      if (f) formula(r, column, f, styled(/!/.test(f) ? 'link' : 'formula', fmt, bold))
      else put(r, column, { s: styled('formula', fmt, bold) })
    }
    value(columns.actual, sources[0].formulas[i])
    value(columns.budget, sources[1].formulas[i])
    const a = A(columns.actual, r)
    const b = A(columns.budget, r)
    const v = A(columns.var, r)
    const p = A(columns.pct, r)
    formula(r, columns.var, `${a}-${b}`, styled('formula', fmt, bold))
    formula(r, columns.pct, `IF(${b}=0,"n.m.",${v}/ABS(${b}))`, right(styled('formula', PERCENT_FORMAT, bold)))
    if (third) {
      value(columns.third!, third.formulas[i])
      const t = A(columns.third!, r)
      const vt = A(columns.varThird!, r)
      formula(r, columns.varThird!, `${a}-${t}`, styled('formula', fmt, bold))
      formula(r, columns.pctThird!, `IF(${t}=0,"n.m.",${vt}/ABS(${t}))`, right(styled('formula', PERCENT_FORMAT, bold)))
    }
    const sign = signFormula(absCol(columns.type, r), costsName)
    formula(r, columns.favourable, `IF(${sign}=0,${quoteText(FAVOURABLE_TEXT['n/a'])},IF(${sign}*${v}>0,${quoteText(FAVOURABLE_TEXT.favourable)},IF(${sign}*${v}<0,${quoteText(FAVOURABLE_TEXT.unfavourable)},${quoteText(FAVOURABLE_TEXT.none)})))`, styled('formula'))
    formula(r, columns.flag, `IF(OR(AND(${pctName}>0,ISNUMBER(${p}),IFERROR(ABS(${p}),0)>=${pctName}),AND(${absName}>0,ABS(${v})>=${absName})),${quoteText(FLAG_TEXT)},"")`, styled('formula'))
    put(r, columns.commentary, { s: { ...styled('input'), bg: undefined } })
  })
  const last = lines.length ? first + lines.length - 1 : first
  const typedRows = lines.flatMap((l, i) => (l.heading ? [] : [lineRows[i]]))
  for (const run of runs(typedRows)) validations.push({ row: run.start, column: columns.type, rows: run.end - run.start + 1, values: Object.values(TYPE_TEXT) })

  const colRange = (column: number) => absRange(column, first, column, last)
  name('Lines', colRange(columns.line), 'Variance block: line labels')
  name('Type', colRange(columns.type), 'Variance block: line types (Revenue, Cost, Profit, Other)')
  name(roleName(sources[0].role), colRange(columns.actual), `Variance block: ${sources[0].header}`)
  name(roleName(sources[1].role), colRange(columns.budget), `Variance block: ${sources[1].header}`)
  name('Var', colRange(columns.var), `Variance block: ${sources[0].header} − ${sources[1].header}`)
  name('VarPct', colRange(columns.pct), 'Variance block: Var ÷ |budget| ("n.m." when the budget is 0)')
  if (third) {
    name(roleName(third.role), colRange(columns.third!), `Variance block: ${third.header}`)
    name(`Var${ROLE_SHORT[third.role]}`, colRange(columns.varThird!), `Variance block: ${sources[0].header} − ${third.header}`)
  }
  name('Favourable', colRange(columns.favourable), 'Variance block: ▲ Favourable / ▼ Unfavourable per line')
  name('Flag', colRange(columns.flag), 'Variance block: lines over a threshold')
  name('Commentary', colRange(columns.commentary), 'Variance block: commentary (your own text)')

  // ---- conditional formatting: blue / orange with the ▲ ▼ markers; flagged lines bold on grey
  const cf: PlanCfRule[] = []
  const lineRange = (c0: number, c1: number) => ({ startRow: first, endRow: last, startColumn: c0, endColumn: c1 })
  const favStyle = { bg: { rgb: PALETTE.favourableCell.bg }, cl: { rgb: PALETTE.favourableCell.text } }
  const unfavStyle = { bg: { rgb: PALETTE.unfavourableCell.bg }, cl: { rgb: PALETTE.unfavourableCell.text } }
  if (lines.length) {
    const favCell = absCol(columns.favourable, first)
    cf.push({ range: lineRange(columns.favourable, columns.favourable), rule: { type: 'highlightCell', subType: 'text', operator: 'beginsWith', value: '▲', style: favStyle } })
    cf.push({ range: lineRange(columns.favourable, columns.favourable), rule: { type: 'highlightCell', subType: 'text', operator: 'beginsWith', value: '▼', style: unfavStyle } })
    cf.push({ range: lineRange(columns.var, columns.pct), rule: { type: 'highlightCell', subType: 'formula', value: `=LEFT(${favCell},1)="▲"`, style: { cl: { rgb: PALETTE.favourableCell.text } } } })
    cf.push({ range: lineRange(columns.var, columns.pct), rule: { type: 'highlightCell', subType: 'formula', value: `=LEFT(${favCell},1)="▼"`, style: { cl: { rgb: PALETTE.unfavourableCell.text } } } })
    cf.push({ range: lineRange(columns.line, columns.line), rule: { type: 'highlightCell', subType: 'formula', value: `=${absCol(columns.flag, first)}<>""`, style: { bl: 1, bg: { rgb: PALETTE.flagCell.bg } } } })
    cf.push({ range: lineRange(columns.flag, columns.flag), rule: { type: 'highlightCell', subType: 'text', operator: 'beginsWith', value: '◆', style: { bl: 1, bg: { rgb: PALETTE.flagCell.bg } } } })
  }

  // ---- the bridge's helper table, beside the block
  let bridge: VariancePlan['bridge'] = null
  let lastColumn = columns.commentary
  let lastRow = last
  const drivers = lines.flatMap((l, i) => (l.driver && !l.heading ? [i] : []))
  if (input.bridge && drivers.length) {
    const H = columns.commentary + 2
    columns.helper = H
    lastColumn = H + 5
    const hb = H + 1 // budget effect
    const ha = H + 2 // actual effect
    const he = H + 3 // effect
    const hs = H + 4 // size
    const hr = H + 5 // rank
    const top = Math.max(1, Math.min(input.bridge.topN, drivers.length))
    text(headerRow - 1, H, `Variance bridge: ${input.bridge.totalLabel}, ${sources[1].header} to ${sources[0].header} (chart data)`, styled('label', undefined, true))
    for (const [column, title] of [[H, 'Driver'], [hb, `${sources[1].header} effect`], [ha, `${sources[0].header} effect`], [he, 'Effect'], [hs, 'Size'], [hr, 'Rank']] as Array<[number, string]>) text(headerRow, column, title, header)
    const driverRows = drivers.map((_, j) => first + j)
    const d0 = driverRows[0]
    const d1 = driverRows[driverRows.length - 1]
    const sizes = `$${columnLabel(hs)}$${d0 + 1}:$${columnLabel(hs)}$${d1 + 1}`
    drivers.forEach((i, j) => {
      const r = driverRows[j]
      const src = lineRows[i]
      const fmt = lines[i].format ?? NUMBER_FORMAT
      const sign = signFormula(absCol(columns.type, src), costsName)
      formula(r, H, `${absCol(columns.line, src)}`, styled('formula'))
      formula(r, hb, `${sign}*${A(columns.budget, src)}`, styled('formula', fmt))
      formula(r, ha, `${sign}*${A(columns.actual, src)}`, styled('formula', fmt))
      formula(r, he, `${A(ha, r)}-${A(hb, r)}`, styled('formula', fmt))
      formula(r, hs, `ABS(${A(he, r)})`, styled('formula', fmt))
      formula(r, hr, `SUMPRODUCT(--(${sizes}>${A(hs, r)}))+SUMPRODUCT(--($${columnLabel(hs)}$${d0 + 1}:${A(hs, r)}=${A(hs, r)}))`, styled('formula', '0'))
    })
    const fmt = input.bridge.totalLine !== null ? (lines[input.bridge.totalLine].format ?? NUMBER_FORMAT) : NUMBER_FORMAT
    const totalRow = input.bridge.totalLine !== null ? lineRows[input.bridge.totalLine] : null
    const budgetTotal = totalRow !== null ? A(columns.budget, totalRow) : `SUM($${columnLabel(hb)}$${d0 + 1}:$${columnLabel(hb)}$${d1 + 1})`
    const actualTotal = totalRow !== null ? A(columns.actual, totalRow) : `SUM($${columnLabel(ha)}$${d0 + 1}:$${columnLabel(ha)}$${d1 + 1})`
    const labels = `$${columnLabel(H)}$${d0 + 1}:$${columnLabel(H)}$${d1 + 1}`
    const effects = `$${columnLabel(he)}$${d0 + 1}:$${columnLabel(he)}$${d1 + 1}`
    const ranks = `$${columnLabel(hr)}$${d0 + 1}:$${columnLabel(hr)}$${d1 + 1}`
    const t0 = d1 + 2
    text(t0, H, 'Step', header)
    text(t0, hb, 'Amount', header)
    const start = t0 + 1
    text(start, H, `${sources[1].header}: ${input.bridge.totalLabel}`)
    formula(start, hb, budgetTotal, styled('formula', fmt, true))
    for (let n = 1; n <= top; n++) {
      formula(start + n, H, `IFERROR(INDEX(${labels},MATCH(${n},${ranks},0)),"")`, styled('formula'))
      formula(start + n, hb, `IFERROR(INDEX(${effects},MATCH(${n},${ranks},0)),0)`, styled('formula', fmt))
    }
    const other = start + top + 1
    const end = other + 1
    text(other, H, 'Other')
    formula(other, hb, `(${A(hb, end)}-${A(hb, start)})-SUM(${A(hb, start + 1)}:${A(hb, start + top)})`, styled('formula', fmt))
    text(end, H, `${sources[0].header}: ${input.bridge.totalLabel}`)
    formula(end, hb, actualTotal, styled('formula', fmt, true))
    const checkRow = end + 1
    text(checkRow, H, 'Check: start + steps − end (0 = ties)', styled('note'))
    formula(checkRow, hb, `ROUND(SUM(${A(hb, start)}:${A(hb, other)})-${A(hb, end)},6)`, styled('formula', fmt))
    name('Bridge', absRange(H, t0, hb, end), 'Variance block: the bridge chart’s data (start total, largest effects, Other, end total)')
    name('BudgetTotal', absRange(hb, start, hb, start), `Variance block: ${sources[1].header} total the bridge starts from`)
    name('ActualTotal', absRange(hb, end, hb, end), `Variance block: ${sources[0].header} total the bridge ends at`)
    bridge = { startRow: t0, endRow: end, startColumn: H, endColumn: hb, checkRow, driverRows }
    lastRow = Math.max(lastRow, checkRow)
  }

  const widths: Record<number, number> = {
    [columns.line]: 230, [columns.type]: 100, [columns.actual]: 104, [columns.budget]: 104, [columns.var]: 96, [columns.pct]: 76,
    [columns.favourable]: 128, [columns.flag]: 84, [columns.commentary]: 340,
  }
  if (hasThird) Object.assign(widths, { [columns.third!]: 104, [columns.varThird!]: 96, [columns.pctThird!]: 92 })
  if (columns.helper !== null) Object.assign(widths, { [columns.helper]: 210, [columns.helper + 1]: 100, [columns.helper + 2]: 100, [columns.helper + 3]: 90, [columns.helper + 4]: 80, [columns.helper + 5]: 56 })

  return {
    cells, names, validations, cf, columns, settings, headerRow, lineRows,
    firstRow: r0, lastRow, lastColumn,
    bridge,
    chartAnchor: { row: last + 2, column: L },
    widths,
    formulaCount,
  }
}

/** +1 revenue/profit, −1 costs stored positive, +1 costs stored negative, 0 other: the profit sign of a line. */
export function signFormula(typeCell: string, costsName: string): string {
  return `IF(${typeCell}="Cost",IF(${costsName}="Negative",1,-1),IF(${typeCell}="Other",0,1))`
}

export function roleName(role: CompareRole): string {
  return role === 'prior' ? 'PriorYear' : role[0].toUpperCase() + role.slice(1)
}

/** Consecutive runs of sorted row numbers. */
function runs(rows: number[]): Array<{ start: number; end: number }> {
  const out: Array<{ start: number; end: number }> = []
  for (const r of rows) {
    const lastRun = out[out.length - 1]
    if (lastRun && r === lastRun.end + 1) lastRun.end = r
    else out.push({ start: r, end: r })
  }
  return out
}
