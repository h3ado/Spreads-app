/**
 * Where imported statements go (pure): the cells of an "AAPL financials" sheet, the rows of a
 * long-format data table, and the plan for filling a three-statement model's actual columns.
 *
 * Sheet layout: title and source lines, a period header (fiscal period, period end), then the
 * statements with labels in column A and periods across (oldest left). Reported figures are typed
 * and blue (inputs, by the colour convention); derived figures are typed, blue and italic, with
 * "(derived)" in the label; totals are formulas (black, bold, a rule above) over the lines above
 * them. Each line's label cell carries a note naming the concept and filing (accession number) of
 * every figure, or how a derived figure was worked out. Units are stated in each block's heading
 * ("Income statement (USD millions)"), which the integrity checks read.
 *
 * Text from EDGAR (the company name) only ever becomes plain cell text (`v` with `t: 1`), never a
 * formula.
 */
import type { ICellData, IStyleData } from '@univerjs/presets'
import { columnLabel } from '../../audit/formula/parse'
import { FMT } from '../templates/builder'
import { styled } from '../templates/valuation-kit'
import { LINES } from './concepts'
import { dayOf, type Period, type PeriodValue } from './periods'
import type { Section, StatementRow, Statements } from './statements'

export type Scale = 1 | 1e3 | 1e6 | 1e9

export const SCALES: Array<{ value: Scale; label: string }> = [
  { value: 1, label: 'Units' },
  { value: 1e3, label: 'Thousands' },
  { value: 1e6, label: 'Millions' },
  { value: 1e9, label: 'Billions' },
]

export const scaleWord = (scale: Scale): string => (scale === 1e9 ? 'billions' : scale === 1e6 ? 'millions' : scale === 1e3 ? 'thousands' : '')
/** "(USD millions)", "(USD)". */
export const unitText = (currency: string, scale: Scale): string => `(${currency}${scale === 1 ? '' : ` ${scaleWord(scale)}`})`

const SECTION_TITLE: Record<Section, string> = { is: 'Income statement', ps: 'Per share and shares', bs: 'Balance sheet', cf: 'Cash flow' }

export const SERIAL_EPOCH = 25_569
/** A date as a spreadsheet serial (days since 1899-12-30). */
export const serialOf = (iso: string): number => dayOf(iso) + SERIAL_EPOCH

/** A sheet name from the company: "AAPL financials" (letters Excel refuses in names removed). */
export function sheetNameFor(st: Pick<Statements, 'company'>): string {
  const base = (st.company.ticker ?? `CIK ${Number(st.company.cik)}`).replace(/[[\]:*?/\\']/g, '').slice(0, 20)
  return `${base || 'SEC'} financials`
}

/** The value a row shows for a cell, in the sheet's units. */
export function shown(row: StatementRow, value: number, scale: Scale): number {
  if (row.unit === 'per-share') return value
  if (row.unit === 'shares') return value / 1e6
  return value / scale
}

const formatOf = (row: StatementRow, scale: Scale): string =>
  row.unit === 'per-share' ? '#,##0.00_);(#,##0.00)' : row.unit === 'shares' ? '#,##0.0' : scale >= 1e6 ? FMT.money : FMT.money0

const italic = (style: IStyleData): IStyleData => ({ ...style, it: 1 })

const describeSource = (v: PeriodValue) => `${v.concept}, ${v.accn} (${v.form} filed ${v.filed})${v.restated ? `; restated (first reported ${v.restated.value.toLocaleString('en-US')} in ${v.restated.accn})` : ''}`

/** The note on a row's label cell: where every figure came from. */
export function rowNote(row: StatementRow, periods: Period[]): string {
  const lines: string[] = []
  if (row.type === 'line') {
    const line = LINES[row.key]
    lines.push(`${row.label}: ${line.kind === 'cover' ? 'cover page of the following filing' : 'as filed'}${row.negate ? ' (shown negative: a cash outflow)' : ''}.`)
    row.cells.forEach((c, p) => {
      if (c.kind === 'empty') return
      if (c.source && !c.source.derived) lines.push(`${periods[p].label}: ${describeSource(c.source)}`)
      else lines.push(`${periods[p].label}: derived — ${c.why ?? 'worked out from other figures'}${c.source ? ` (${c.source.concept})` : ''}`)
    })
  } else if (row.type === 'derived') {
    lines.push(`${row.label.replace(/ \(derived\)$/, '')}: not reported by the filer. Worked out so the total below equals the filer's reported figure:`)
    row.cells.forEach((c, p) => {
      if (c.kind !== 'empty') lines.push(`${periods[p].label}: ${c.why}`)
    })
  } else if (row.type === 'total') {
    lines.push(`${row.label}: a formula adding up the lines above.`)
    row.cells.forEach((c, p) => {
      if (c.kind === 'formula' && c.source) lines.push(`${periods[p].label}: the filer reported ${describeSource(c.source)}`)
      else if (c.kind === 'reported' && c.source) lines.push(`${periods[p].label}: typed in as reported (its lines are missing): ${describeSource(c.source)}`)
    })
  }
  const text = lines.join('\n')
  return text.length > 2000 ? `${text.slice(0, 1990)}\n…` : text
}

export interface SheetPlan {
  name: string
  cells: Record<number, Record<number, ICellData>>
  notes: Array<{ row: number; column: number; text: string }>
  rowCount: number
  columnCount: number
  widths: Record<number, number>
  freeze: { rows: number; columns: number }
  /** Sheet row (0-based) of each statement row, by key and section (`bs:cash`). */
  rows: Record<string, number>
  /** Sheet column of each period. */
  columns: number[]
}

/** Header rows: title, source, blank, fiscal period, period end, blank. */
export const FIRST_BODY_ROW = 6

export function planSheet(st: Statements, options: { scale: Scale; loadedOn: string; name?: string }): SheetPlan {
  const { scale } = options
  const cells: SheetPlan['cells'] = {}
  const notes: SheetPlan['notes'] = []
  const put = (row: number, column: number, cell: ICellData) => {
    (cells[row] ??= {})[column] = cell
  }
  const text = (value: string, style: IStyleData): ICellData => ({ v: value, t: 1, s: style })
  const columns = st.periods.map((_, i) => 1 + i)
  const company = `${st.company.name}${st.company.ticker ? ` (${st.company.ticker})` : ''}`
  put(0, 0, text(`${company}: ${st.frequency === 'annual' ? 'annual' : 'quarterly'} financial statements from SEC EDGAR`, styled('title')))
  put(1, 0, text(`${st.currency}${scale === 1 ? '' : ` ${scaleWord(scale)}`} except per-share figures (${st.currency}) and shares (millions). Blue: as filed (the latest filing for each period); italic: derived, not reported. Notes on the labels name each figure's concept and filing. Source: SEC EDGAR XBRL company facts, CIK ${st.company.cik}, ${st.taxonomy === 'us-gaap' ? 'US GAAP' : 'IFRS'}; loaded ${options.loadedOn}.`, styled('note')))
  put(3, 0, text(st.frequency === 'annual' ? 'Fiscal year' : 'Fiscal quarter', styled('header', undefined, true)))
  put(4, 0, text('Period end', styled('header', undefined, true)))
  st.periods.forEach((p, i) => {
    put(3, columns[i], { v: p.label, t: 1, s: { ...styled('header', undefined, true), ht: 3 } })
    put(4, columns[i], { v: serialOf(p.end), t: 2, s: { ...styled('header', FMT.date, true), ht: 3 } })
  })

  const rows: Record<string, number> = {}
  let r = FIRST_BODY_ROW
  for (const row of st.rows) {
    rows[`${row.section}:${row.key}`] = r
    r++
  }
  const rowOf = (row: StatementRow, key: string) => rows[`${row.section}:${key}`]
  for (const row of st.rows) {
    const at = rowOf(row, row.key)
    if (row.type === 'blank') continue
    if (row.type === 'heading') {
      const unit = row.section === 'ps' ? `(${st.currency} per share; shares in millions)` : unitText(st.currency, scale)
      put(at, 0, text(`${SECTION_TITLE[row.section]} ${unit}`, styled('label', undefined, true)))
      continue
    }
    const total = row.type === 'total'
    const labelStyle = row.type === 'derived' ? italic(styled('label')) : styled('label', undefined, total, total)
    put(at, 0, text(row.label, labelStyle))
    const note = rowNote(row, st.periods)
    if (note) notes.push({ row: at, column: 0, text: note })
    const format = formatOf(row, scale)
    row.cells.forEach((c, i) => {
      const column = columns[i]
      if (c.value === null || c.kind === 'empty') {
        if (total) put(at, column, { s: styled('formula', format, true, true) })
        return
      }
      if (c.kind === 'formula' && c.terms?.length) {
        put(at, column, { f: `=${formulaOf(c.terms.map((t) => ({ row: rowOf(row, t.key), sign: t.sign })), at, column)}`, s: styled('formula', format, true, true) })
        return
      }
      const style = styled('input', format, false, total)
      put(at, column, { v: shown(row, c.value, scale), t: 2, s: c.kind === 'derived' ? italic(style) : total ? { ...style, bl: 1 } : style })
    })
  }
  return {
    name: options.name ?? sheetNameFor(st),
    cells,
    notes,
    rowCount: Math.max(100, r + 20),
    columnCount: Math.max(20, columns.length + 4),
    widths: { 0: 330, ...Object.fromEntries(columns.map((c) => [c, 96])) },
    freeze: { rows: FIRST_BODY_ROW - 1, columns: 1 },
    rows,
    columns,
  }
}

/** `SUM(B7:B10)` when the terms are the rows right above, all added; else `B7-B8+B9`. */
export function formulaOf(terms: Array<{ row: number; sign: 1 | -1 }>, at: number, column: number): string {
  const letter = columnLabel(column)
  const sorted = terms.map((t) => t.row).sort((a, b) => a - b)
  const contiguous = terms.every((t) => t.sign === 1) && sorted.length > 1 && sorted[sorted.length - 1] === at - 1 && sorted.every((row, i) => i === 0 || row === sorted[i - 1] + 1)
  if (contiguous) return `SUM(${letter}${sorted[0] + 1}:${letter}${at})`
  return terms.map((t, i) => `${t.sign < 0 ? '-' : i > 0 ? '+' : ''}${letter}${t.row + 1}`).join('')
}

// ------------------------------------------------------------------ long format (data table)

export const LONG_COLUMNS = ['line', 'concept', 'period', 'period_start', 'period_end', 'value', 'unit', 'form', 'filed', 'accn', 'derived'] as const

/** One row per figure of the chosen statements, in the filer's units (as filed, not scaled). */
export function longRows(st: Statements, sections: Section[]): Array<Array<string | number | boolean>> {
  const wanted = new Set(sections)
  const out: Array<Array<string | number | boolean>> = []
  for (const [key, values] of Object.entries(st.lines)) {
    const line = LINES[key]
    if (!line) continue
    const section: Section = line.kind === 'per-share' || line.kind === 'shares' || line.kind === 'cover' ? 'ps' : line.statement
    if (!wanted.has(section)) continue
    const unit = line.kind === 'per-share' ? `${st.currency}/shares` : line.kind === 'shares' || line.kind === 'cover' ? 'shares' : st.currency
    values.forEach((v, i) => {
      if (!v) return
      const p = st.periods[i]
      out.push([key, v.concept, p.label, p.start ?? '', p.end, v.value, unit, v.form, v.filed, v.accn, !!v.derived])
    })
  }
  return out
}

/** RFC 4180 CSV with a header row. */
export function toCsv(header: readonly string[], rows: Array<Array<string | number | boolean>>): string {
  const field = (value: string | number | boolean) => {
    const text = typeof value === 'number' ? (Number.isFinite(value) ? String(value) : '') : String(value)
    return /[",\r\n]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text
  }
  return [header, ...rows].map((r) => r.map(field).join(',')).join('\r\n') + '\r\n'
}

// ------------------------------------------------------------------ a three-statement model's actuals

/** Assumptions' historical rows (src/finance/templates/three-statement-plan.ts) and the EDGAR line each takes. */
export const MODEL_LINES: Array<{ key: string; label: string; line: string }> = [
  { key: 'histRevenue', label: 'Revenue', line: 'revenue' },
  { key: 'histCogs', label: 'Cost of goods sold', line: 'cogs' },
  { key: 'histSga', label: 'SG&A', line: 'sga' },
  { key: 'histRnd', label: 'R&D', line: 'rnd' },
  { key: 'histDa', label: 'Depreciation and amortisation', line: 'da' },
  { key: 'histInterest', label: 'Interest expense', line: 'interest' },
  { key: 'histTax', label: 'Income tax', line: 'tax' },
  { key: 'histCash', label: 'Cash', line: 'cash' },
  { key: 'histAr', label: 'Accounts receivable', line: 'receivables' },
  { key: 'histInventory', label: 'Inventory', line: 'inventory' },
  { key: 'histPpe', label: 'PP&E, net', line: 'ppe' },
  { key: 'histAp', label: 'Accounts payable', line: 'payables' },
  { key: 'histDebt', label: 'Debt', line: 'longTermDebt' },
  { key: 'histShareCapital', label: 'Share capital', line: 'shareCapital' },
  { key: 'histRetained', label: 'Retained earnings', line: 'retainedEarnings' },
]

export interface ModelTarget {
  label: string
  currency: string
  /** The model's unit: thousands or millions. */
  scale: Scale
  periodicity: 'month' | 'quarter' | 'half' | 'year'
  /** The model's actual periods: their column on Assumptions and end date. */
  actuals: Array<{ column: number; end: string; label: string }>
  /** Row (0-based) of each historical line on Assumptions, by `MODEL_LINES` key; missing lines are absent. */
  rows: Record<string, number>
}

export interface ModelPlan {
  /** Each actual period of the model and the EDGAR period that fills it (null: none matches). */
  matches: Array<{ model: string; column: number; edgar: Period | null; index: number | null }>
  /** Cells to write: the model's row/column, the value in the model's units, the source. */
  writes: Array<{ row: number; column: number; value: number; key: string; label: string; period: string; source: PeriodValue }>
  /** Lines with no EDGAR value for a matched period (the cell is left as it is). */
  missing: Array<{ label: string; period: string }>
  /** Assets less liabilities and equity the model's lines would hold, per matched period (in the model's units). */
  imbalance: Array<{ period: string; value: number }>
  problem: string | null
}

const PERIOD_TOLERANCE_DAYS = 20

/** Which EDGAR figures go into which cells of the model's actual columns. */
export function planModel(st: Statements, target: ModelTarget): ModelPlan {
  const plan: ModelPlan = { matches: [], writes: [], missing: [], imbalance: [], problem: null }
  const want = target.periodicity === 'year' ? 'annual' : target.periodicity === 'quarter' ? 'quarterly' : null
  if (!want) plan.problem = `The model's periods are ${target.periodicity === 'month' ? 'months' : 'half years'}; EDGAR has annual and quarterly figures only.`
  else if (want !== st.frequency) plan.problem = `The model's periods are ${want === 'annual' ? 'years' : 'quarters'}: choose ${want === 'annual' ? 'Annual' : 'Quarterly'} periods.`
  else if (target.currency.toUpperCase() !== st.currency) plan.problem = `The model is in ${target.currency.toUpperCase()}, but ${st.company.name} reports in ${st.currency}.`
  if (!target.actuals.length) plan.problem ??= 'The model has no actual periods.'
  for (const actual of target.actuals) {
    const index = st.periods.findIndex((p) => Math.abs(dayOf(p.end) - dayOf(actual.end)) <= PERIOD_TOLERANCE_DAYS)
    plan.matches.push({ model: actual.label, column: actual.column, edgar: index >= 0 ? st.periods[index] : null, index: index >= 0 ? index : null })
  }
  if (!plan.problem && !plan.matches.some((m) => m.edgar)) plan.problem = `None of the model's actual periods (${target.actuals.map((a) => a.label).join(', ')}) matches a period loaded from EDGAR (${st.periods.map((p) => p.label).join(', ')}). Load more periods, or periods ending on the model's dates.`
  if (plan.problem) return plan
  for (const m of plan.matches) {
    if (m.index === null) continue
    const valueOf = (line: string) => st.lines[line]?.[m.index!]?.value ?? null
    for (const line of MODEL_LINES) {
      const row = target.rows[line.key]
      if (row === undefined) continue
      const v = st.lines[line.line]?.[m.index]
      if (!v) {
        plan.missing.push({ label: line.label, period: m.model })
        continue
      }
      plan.writes.push({ row, column: m.column, value: v.value / target.scale, key: line.key, label: line.label, period: m.model, source: v })
    }
    // The model's balance sheet holds only these lines; what's left over shows in its Balance check.
    const has = (key: string) => target.rows[key] !== undefined
    const assets = ['cash', 'receivables', 'inventory', 'ppe'].reduce((n, k) => n + (valueOf(k) ?? 0), 0)
    const others = [['histAp', 'payables'], ['histDebt', 'longTermDebt'], ['histShareCapital', 'shareCapital'], ['histRetained', 'retainedEarnings']]
      .reduce((n, [key, line]) => n + (has(key) ? valueOf(line) ?? 0 : 0), 0)
    const diff = (assets - others) / target.scale
    if (Math.abs(diff) >= 0.5) plan.imbalance.push({ period: m.model, value: diff })
  }
  return plan
}
