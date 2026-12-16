/**
 * Finance › Model › Recognise Model Structure: what an existing financial model (opened from
 * .xlsx, not built here) is made of, inferred from its cells.
 *
 * - Timelines: period header rows ("2019A … 2028E", "FY2025", "Q1 2025", "Jan-25", year numbers,
 *   dates), the actual/forecast split from "A/E/F" suffixes or a flag row, and the fiscal year end.
 * - Inputs and calculations: constants that formulas read (src/audit-trail/inputs.ts), per sheet,
 *   and the colour convention (blue inputs, black formulas, green links) with where it is broken.
 * - Blocks: income statement, balance sheet, cash flow and valuation blocks by their labels;
 *   subtotal rows (a SUM over the rows above); key lines (revenue, EBITDA, total assets, …) and
 *   outputs (NPV, IRR, EV, equity value); single-cell scalar inputs.
 *
 * Every finding carries a confidence (0–1) and the reasons for it. Pure: works on the integrity
 * view of a workbook (src/finance/integrity/types.ts) plus font colours; no Univer, no DOM.
 */
import { columnLabel } from '../../audit/formula/parse'
import { buildInputIndex, listInputs } from '../../audit-trail/inputs'
import { readsOtherSheet } from '../templates/builder'
import { balanceLabel, headerFlag, normalise, parseHeaderPeriod, type HeaderPeriod } from '../integrity/text'
import type { IntegrityCell, IntegritySheet, IntegrityWorkbook } from '../integrity/types'
import { type Periodicity, TIMELINE_NAME } from '../timeline/model'
import { addMonths, dayOfSerial, daysInMonth, fromYmd, isoOf, ymd } from '../timeline/periods'

export interface RecogniseWorkbook extends IntegrityWorkbook {
  /** Font colour of a cell as #rrggbb (any case), or null for the default (black). */
  fontColour?(sheetId: string, row: number, column: number): string | null
  /** Timelines the workbook already has (their sheets are not proposed again). */
  existingTimelines?: ReadonlyArray<{ name: string; sheetId: string }>
}

export type Flag = 'actual' | 'forecast' | null

export interface DetectedTimeline {
  sheetId: string
  sheetName: string
  /** Header row (0-based) and the period columns, left to right, contiguous. */
  headerRow: number
  columns: number[]
  /** The header cells as written. */
  labels: string[]
  periodicity: Periodicity
  firstPeriodStart: string
  count: number
  fiscalYearEndMonth: number
  /** Last day of the last actual period, when the split is known. */
  actualsThrough?: string
  flags: Flag[]
  /** Where the actual/forecast split was read. */
  flagSource: 'suffix' | 'flag-row' | 'none'
  flagRow?: number
  /** Proposed timeline name (unique in the workbook). */
  name: string
  confidence: number
  reasons: string[]
  /** False when the timeline cannot be registered over the header (no column left of it for labels). */
  adoptable: boolean
}

export type BlockKind = 'income' | 'balance' | 'cashflow' | 'valuation'
export const BLOCK_LABEL: Record<BlockKind, string> = { income: 'Income statement', balance: 'Balance sheet', cashflow: 'Cash flow', valuation: 'Valuation' }
const BLOCK_NAME: Record<BlockKind, string> = { income: 'IS', balance: 'BS', cashflow: 'CF', valuation: 'Valuation' }

export interface Area { sheetId: string; startRow: number; endRow: number; startColumn: number; endColumn: number }

export interface DetectedBlock {
  kind: BlockKind
  name: string
  area: Area
  /** Labels that identified it. */
  evidence: string[]
  subtotals: Array<{ row: number; label: string; from: number; to: number }>
  confidence: number
}

export type LineKey = 'revenue' | 'cogs' | 'grossProfit' | 'ebitda' | 'ebit' | 'netIncome' | 'totalAssets' | 'totalLiabilitiesEquity' | 'totalLiabilities' | 'totalEquity' | 'cash' | 'endingCash' | 'freeCashFlow'
export type OutputKey = 'npv' | 'irr' | 'ev' | 'equityValue' | 'valuePerShare'

export interface DetectedLine {
  key: LineKey | OutputKey
  kind: 'line' | 'output'
  name: string
  label: string
  /** The row's period cells (a line) or one cell (an output). */
  area: Area
  confidence: number
}

export interface ScalarInput {
  name: string
  label: string
  sheetId: string
  row: number
  column: number
  value: number
}

export type ColourIssueKind = 'input-not-blue' | 'formula-blue' | 'link-not-green'
export const COLOUR_ISSUE_LABEL: Record<ColourIssueKind, string> = {
  'input-not-blue': 'Input (a typed number formulas read) not in blue',
  'formula-blue': 'Formula in blue, the input colour',
  'link-not-green': 'Link to another sheet not in green',
}

export interface SheetInputs {
  sheetId: string
  sheetName: string
  inputs: number
  formulas: number
  links: number
  blueInputs: number
  greenLinks: number
  blueFormulas: number
}

export interface ColourIssue { kind: ColourIssueKind; sheetId: string; row: number; column: number }

export interface Recognition {
  timelines: DetectedTimeline[]
  blocks: DetectedBlock[]
  lines: DetectedLine[]
  scalarInputs: ScalarInput[]
  inputs: SheetInputs[]
  /** Whether the workbook follows the colour convention (most inputs blue). */
  convention: { inputsBlue: boolean; linksGreen: boolean; blueShare: number }
  colourIssues: ColourIssue[]
  /** Which integrity checks the structure makes possible. */
  checks: { balance: boolean; cash: boolean; forecastColumns: boolean }
  /** Cells that are inputs (for "Apply input colouring"): constants formulas read, header rows left out. */
  inputCells: Array<{ sheetId: string; row: number; column: number }>
  linkCells: Array<{ sheetId: string; row: number; column: number }>
  formulaCells: Array<{ sheetId: string; row: number; column: number }>
}

/** Colour issues and cells listed at most. */
const MAX_LISTED = 5_000
const MAX_SCALARS = 40

// ------------------------------------------------------------------ timelines

type PeriodCell = { column: number; label: string; kind: 'year' | 'quarter' | 'half' | 'month' | 'date'; year: number | null; part: number | null; flag: Flag; day?: number }

const DATE_FORMAT = /(^|[^"\\])(d{1,4}|m{1,5}|y{2,4})/i

/** A header cell read as a period, or null. */
function periodCell(column: number, cell: IntegrityCell): PeriodCell | null {
  if (cell.f && typeof cell.v !== 'number' && typeof cell.v !== 'string') return null
  if (typeof cell.v === 'string') {
    const label = cell.v.trim()
    const p: HeaderPeriod | null = parseHeaderPeriod(label)
    if (!p) return null
    return { column, label, kind: p.kind, year: p.year, part: p.part, flag: p.flag }
  }
  if (typeof cell.v === 'number') {
    const v = cell.v
    if (Number.isInteger(v) && v >= 1950 && v <= 2150 && (!cell.fmt || /^(general|0|@)$/i.test(cell.fmt))) return { column, label: String(v), kind: 'year', year: v, part: null, flag: null }
    if (v > 18_000 && v < 80_000 && cell.fmt && DATE_FORMAT.test(cell.fmt.replace(/\[[^\]]*\]/g, ''))) {
      const day = dayOfSerial(v)
      const d = ymd(day)
      return { column, label: isoOf(day), kind: 'date', year: d.year, part: d.month, flag: null, day }
    }
  }
  return null
}

/** Months from one period cell to the next, or null when they do not follow on. */
function step(a: PeriodCell, b: PeriodCell): number | null {
  if (a.kind !== b.kind) return null
  switch (a.kind) {
    case 'year': return a.year !== null && b.year === a.year + 1 ? 12 : null
    case 'quarter': case 'half': {
      const per = a.kind === 'quarter' ? 4 : 2
      if (a.part === null || b.part === null) return null
      const ai = (a.year ?? 0) * per + a.part - 1
      const bi = (b.year ?? (a.year !== null && b.part === 1 && a.part === per ? a.year + 1 : a.year ?? 0)) * per + b.part - 1
      return bi - ai === 1 ? 12 / per : null
    }
    case 'month': {
      if (a.part === null || b.part === null) return null
      const ay = a.year ?? 0
      const by = b.year ?? (b.part === 1 && a.part === 12 ? ay + 1 : ay)
      return (by * 12 + b.part) - (ay * 12 + a.part) === 1 ? 1 : null
    }
    case 'date': {
      const da = ymd(a.day!)
      const db = ymd(b.day!)
      const months = (db.year * 12 + db.month) - (da.year * 12 + da.month)
      return [1, 3, 6, 12].includes(months) ? months : null
    }
  }
}

const PERIODICITY: Record<number, Periodicity> = { 1: 'month', 3: 'quarter', 6: 'half', 12: 'year' }
const MONTH_NAMES = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec']

/** "Fiscal year ends 30 June", "FYE June", "year ending 31 March": the month, or null. */
export function statedYearEnd(text: string): number | null {
  const t = normalise(text)
  const m = /\b(fiscal year end(s|ing)?|financial year end(s|ing)?|year end(s|ing|ed)?|fye|fy end(s|ing)?)\b(\s+(on|in|at))?(\s+\d{1,2})?\s+([a-z]+)/.exec(t)
  if (!m) return null
  const month = MONTH_NAMES.indexOf(m[m.length - 1].slice(0, 3))
  return month >= 0 ? month + 1 : null
}

/** A flag cell of a flag row: "A", "F", "E", "Actual", "Forecast", "Budget". */
function flagCell(cell: IntegrityCell | null): Flag {
  if (!cell || typeof cell.v !== 'string') return null
  const t = cell.v.trim()
  if (/^(a|act)$/i.test(t)) return 'actual'
  if (/^(e|f|b|p|fc|fcst|est|bud)$/i.test(t)) return 'forecast'
  return headerFlag(t)
}

/** Reads the period header at one row (over the given columns, or the longest run found). */
export function detectTimelineAt(view: RecogniseWorkbook, sheet: IntegritySheet, row: number, columns?: { first: number; last: number }, taken: Set<string> = new Set()): DetectedTimeline | null {
  const cells: PeriodCell[] = []
  const lastColumn = columns ? columns.last : sheet.lastColumn
  for (let c = columns ? columns.first : 0; c <= lastColumn; c++) {
    const cell = sheet.cell(row, c)
    const p = cell ? periodCell(c, cell) : null
    if (p) cells.push(p)
    else if (columns) return null
  }
  // The longest run of neighbouring columns that follow on period by period.
  let best: PeriodCell[] = []
  let run: PeriodCell[] = []
  let months: number | null = null
  for (const p of cells) {
    const prev = run[run.length - 1]
    const m = prev && p.column === prev.column + 1 ? step(prev, p) : null
    if (prev && m !== null && (months === null || m === months)) {
      run.push(p)
      months = m
    } else {
      run = [p]
      months = null
    }
    if (run.length > best.length) best = [...run]
  }
  if (best.length < (columns ? 2 : 3)) return null
  const first = best[0]
  const monthsPer = best.length > 1 ? step(best[0], best[1])! : 12
  const periodicity = PERIODICITY[monthsPer]
  if (!periodicity) return null
  const reasons: string[] = []
  let confidence = 0.6

  // Fiscal year end: dates at year steps give it; a stated year end in the top rows; else December.
  let fye = 12
  for (let r = 0; r <= Math.min(sheet.lastRow, 12); r++) {
    for (let c = 0; c <= Math.min(sheet.lastColumn, 8); c++) {
      const v = sheet.cell(r, c)?.v
      const month = typeof v === 'string' ? statedYearEnd(v) : null
      if (month) {
        fye = month
        reasons.push(`Year end ${MONTH_NAMES[month - 1]} read from "${String(v).slice(0, 60)}"`)
        r = Infinity
        break
      }
    }
  }

  // First period start.
  let start: number
  if (first.kind === 'date') {
    const d = ymd(first.day!)
    const isMonthEnd = d.day === daysInMonth(d.year, d.month)
    if (d.day === 1) {
      start = first.day!
      reasons.push('Dates are period starts')
    } else {
      start = addMonths(fromYmd(d.year, d.month, 1), -monthsPer + 1)
      if (!isMonthEnd) confidence -= 0.15
      reasons.push(isMonthEnd ? 'Dates are period ends' : 'Dates read as period ends (not month ends)')
      if (periodicity === 'year') fye = d.month
    }
    confidence += 0.25
  } else if (first.kind === 'month') {
    if (first.year === null) return null
    start = fromYmd(first.year, first.part!, 1)
    confidence += 0.2
  } else {
    if (first.year === null) return null
    // Fiscal year Y ends in month fye of Y (or of Y when fye = 12): it starts the month after fye of Y − 1.
    const fyStart = fye === 12 ? fromYmd(first.year, 1, 1) : fromYmd(first.year - 1, fye + 1, 1)
    const per = first.kind === 'year' ? 12 : first.kind === 'half' ? 6 : 3
    start = addMonths(fyStart, ((first.part ?? 1) - 1) * per)
    confidence += first.kind === 'year' && /^\d{4}$/.test(first.label) ? 0.15 : 0.25
  }

  // Actual / forecast: suffixes on the header, else a flag row just below or above.
  let flags: Flag[] = best.map((p) => p.flag)
  let flagSource: DetectedTimeline['flagSource'] = flags.some(Boolean) ? 'suffix' : 'none'
  let flagRow: number | undefined
  if (flagSource === 'none') {
    for (const r of [row + 1, row - 1, row + 2, row - 2]) {
      if (r < 0) continue
      const row2 = best.map((p) => flagCell(sheet.cell(r, p.column)))
      if (row2.filter(Boolean).length >= Math.max(2, Math.ceil(best.length * 0.75))) {
        flags = row2
        flagSource = 'flag-row'
        flagRow = r
        break
      }
    }
  }
  let actualsThrough: string | undefined
  if (flagSource !== 'none') {
    const lastActual = flags.lastIndexOf('actual')
    const firstForecast = flags.indexOf('forecast')
    const ordered = lastActual < 0 || firstForecast < 0 || lastActual < firstForecast
    if (!ordered) {
      reasons.push('Actual and forecast columns are mixed: no actuals cut-off')
      confidence -= 0.1
    } else if (lastActual >= 0) {
      actualsThrough = isoOf(addMonths(start, monthsPer * (lastActual + 1)) - 1)
      reasons.push(`${lastActual + 1} actual and ${best.length - lastActual - 1} forecast periods (${flagSource === 'suffix' ? 'A/E/F in the header' : `flag row ${flagRow! + 1}`})`)
      confidence += 0.1
    } else reasons.push('All periods are forecasts')
  } else reasons.push('No actual/forecast markers: all periods are treated as forecasts')

  const sheetName = sheet.name
  const name = uniqueTimelineName(sheetName, taken)
  const anchorColumn = best[0].column - 1
  return {
    sheetId: sheet.id,
    sheetName,
    headerRow: row,
    columns: best.map((p) => p.column),
    labels: best.map((p) => p.label),
    periodicity,
    firstPeriodStart: isoOf(start),
    count: best.length,
    fiscalYearEndMonth: fye,
    ...(actualsThrough ? { actualsThrough } : {}),
    flags,
    flagSource,
    ...(flagRow !== undefined ? { flagRow } : {}),
    name,
    confidence: clamp(confidence + Math.min(0.1, best.length / 100)),
    reasons: [`${best.length} ${periodicity === 'half' ? 'half-year' : periodicity} columns ${columnLabel(best[0].column)}–${columnLabel(best[best.length - 1].column)} on row ${row + 1} ("${best[0].label}" … "${best[best.length - 1].label}")`, ...reasons],
    adoptable: anchorColumn >= 0,
  }
}

function uniqueTimelineName(sheetName: string, taken: Set<string>): string {
  let base = sheetName.replace(/[^A-Za-z0-9_]+/g, '_').replace(/^[^A-Za-z]+/, '').replace(/_+$/, '').slice(0, 24) || 'Model'
  if (!TIMELINE_NAME.test(base)) base = 'Model'
  let name = base
  for (let i = 2; taken.has(name.toUpperCase()); i++) name = `${base}${i}`
  taken.add(name.toUpperCase())
  return name
}

const clamp = (n: number) => Math.round(Math.max(0.05, Math.min(0.99, n)) * 100) / 100

/** The best period header of each sheet. */
export function detectTimelines(view: RecogniseWorkbook): DetectedTimeline[] {
  const taken = new Set((view.existingTimelines ?? []).map((t) => t.name.toUpperCase()))
  const busy = new Set((view.existingTimelines ?? []).map((t) => t.sheetId))
  const out: DetectedTimeline[] = []
  for (const sheet of view.sheets) {
    if (busy.has(sheet.id)) continue
    let best: DetectedTimeline | null = null
    const scratch = new Set(taken)
    for (let row = 0; row <= Math.min(sheet.lastRow, 400); row++) {
      const found = detectTimelineAt(view, sheet, row, undefined, new Set(scratch))
      // The first long header wins over later repeats (sections often repeat the header).
      if (found && (!best || found.count > best.count || (found.count === best.count && found.confidence > best.confidence + 0.05))) best = found
    }
    if (best) {
      best.name = uniqueTimelineName(sheet.name, taken)
      out.push(best)
    }
  }
  return out
}

// ------------------------------------------------------------------ labels and blocks

/** A row's label: the first text cell left of its first number or formula. */
function rowLabels(sheet: IntegritySheet): Map<number, { label: string; column: number; data: number[] }> {
  const rows = new Map<number, Array<[number, IntegrityCell]>>()
  sheet.forEach((row, column, cell) => {
    let list = rows.get(row)
    if (!list) rows.set(row, (list = []))
    list.push([column, cell])
  })
  const out = new Map<number, { label: string; column: number; data: number[] }>()
  for (const [row, cells] of rows) {
    const data = cells.filter(([, c]) => typeof c.v === 'number' || (!!c.f && typeof c.v !== 'string')).map(([col]) => col)
    const firstData = data.length ? data[0] : Infinity
    const text = cells.find(([col, c]) => col < firstData && !c.f && typeof c.v === 'string' && c.v.trim() && !/^[-–—=_.\s]+$/.test(c.v))
    if (text) out.set(row, { label: String(text[1].v).trim(), column: text[0], data })
    else if (data.length) out.set(row, { label: '', column: -1, data })
  }
  return out
}

const LINE_PATTERNS: Array<{ key: LineKey; name: string; test: (t: string, raw: string) => boolean; kind: BlockKind }> = [
  { key: 'revenue', name: 'Revenue', kind: 'income', test: (t) => /^(total )?(net )?(revenues?|sales|turnover)( total)?$/.test(t) },
  { key: 'cogs', name: 'COGS', kind: 'income', test: (t) => /^(total )?(cost of (goods sold|sales|revenues?)|cogs)$/.test(t) },
  { key: 'grossProfit', name: 'GrossProfit', kind: 'income', test: (t) => /^gross (profit|margin)$/.test(t) },
  { key: 'ebitda', name: 'EBITDA', kind: 'income', test: (t) => /^(adjusted )?ebitda$/.test(t) },
  { key: 'ebit', name: 'EBIT', kind: 'income', test: (t) => /^(ebit|operating (income|profit))$/.test(t) },
  { key: 'netIncome', name: 'NetIncome', kind: 'income', test: (t) => /^(net (income|profit|earnings)|profit (after tax|for the (year|period)))$/.test(t) },
  { key: 'totalAssets', name: 'TotalAssets', kind: 'balance', test: (_t, raw) => balanceLabel(raw) === 'assets' },
  { key: 'totalLiabilitiesEquity', name: 'TotalLiabEquity', kind: 'balance', test: (_t, raw) => balanceLabel(raw) === 'liabilities+equity' },
  { key: 'totalLiabilities', name: 'TotalLiabilities', kind: 'balance', test: (_t, raw) => balanceLabel(raw) === 'liabilities' },
  { key: 'totalEquity', name: 'TotalEquity', kind: 'balance', test: (_t, raw) => balanceLabel(raw) === 'equity' },
  { key: 'cash', name: 'Cash', kind: 'balance', test: (_t, raw) => balanceLabel(raw) === 'cash' },
  { key: 'endingCash', name: 'EndingCash', kind: 'cashflow', test: (_t, raw) => balanceLabel(raw) === 'ending-cash' },
  { key: 'freeCashFlow', name: 'FreeCashFlow', kind: 'valuation', test: (t) => /^(unlevered |levered )?free cash flows?( \(?fcf\)?)?$|^u?fcf$/.test(t) },
]

const OUTPUT_PATTERNS: Array<{ key: OutputKey; name: string; test: (t: string) => boolean }> = [
  { key: 'npv', name: 'NPV', test: (t) => /^(npv|net present value)\b/.test(t) },
  { key: 'irr', name: 'IRR', test: (t) => /^(irr|internal rate of return)\b/.test(t) },
  { key: 'ev', name: 'EV', test: (t) => /^(implied )?(enterprise value|ev)( \(?ev\)?)?$/.test(t) },
  { key: 'equityValue', name: 'EquityValue', test: (t) => /^(implied )?equity value$/.test(t) },
  { key: 'valuePerShare', name: 'ValuePerShare', test: (t) => /^(implied )?(value|price) per share$|^implied share price$/.test(t) },
]

const KEYWORDS: Record<BlockKind, RegExp[]> = {
  income: [/^(total )?(net )?(revenues?|sales|turnover)$/, /cost of (goods sold|sales|revenues?)|^cogs$/, /^gross (profit|margin)$/, /^(adjusted )?ebitda$/, /^ebit$|^operating (income|profit)$/, /operating expenses|^opex$|sg ?and ?a/, /^interest expense$/, /^(income )?tax(es)?( expense)?$/, /^net (income|profit|earnings)$/, /profit before tax|^pbt$|^ebt$/, /^depreciation( and amorti[sz]ation)?$/],
  balance: [/^total assets$/, /^total liabilities$/, /^total (liabilities and|equity and)/, /^(cash( and (cash )?equivalents)?)$/, /receivables?/, /^inventor(y|ies)$/, /payables?/, /retained earnings/, /share capital|common stock/, /pp ?and ?e|property,? plant/, /^total (shareholders'? |stockholders'? )?equity$/, /^debt$|borrowings|^long term debt$/],
  cashflow: [/cash (flow )?from operat|operating activities/, /capital expenditure|^capex$/, /investing activities|cash from investing/, /financing activities|cash from financing/, /net (change|increase|decrease)( \(decrease\))? in cash/, /(beginning|opening) cash|cash at (the )?beginning/, /(ending|closing) cash|cash at (the )?end/, /change in (working capital|receivables|payables|inventor)/],
  valuation: [/free cash flow|^u?fcf$/, /discount factor/, /present value/, /terminal value/, /enterprise value/, /equity value/, /^wacc$|cost of capital/, /terminal growth/, /^net debt$/, /per share/, /^npv$|^irr$/],
}

const TITLE: Array<[BlockKind, RegExp]> = [
  ['income', /^(income statement|profit (and|&) loss( account)?|p ?and ?l|statement of (profit|income|operations)|operating model)\b/],
  ['balance', /^(balance sheet|statement of financial position)\b/],
  ['cashflow', /^(cash ?flow( statement)?|statement of cash flows?)\b/],
  ['valuation', /^(dcf|discounted cash flow|valuation)\b/],
]

function blocksOf(sheet: IntegritySheet, labels: Map<number, { label: string; column: number; data: number[] }>, headerRows: Set<number>, used: Map<string, number>, lastPeriodColumn: number | null): DetectedBlock[] {
  const rows = [...labels.keys()].sort((a, b) => a - b)
  // Segments start at statement titles and at period header rows.
  const starts: Array<{ row: number; title: BlockKind | null }> = []
  for (const row of rows) {
    const info = labels.get(row)!
    const title = info.data.length === 0 ? TITLE.find(([, re]) => re.test(normalise(info.label)))?.[0] ?? null : null
    if (title || (headerRows.has(row) && !starts.some((s) => s.row === row - 1 && s.title))) starts.push({ row, title })
  }
  if (!starts.length || starts[0].row > (rows[0] ?? 0)) starts.unshift({ row: rows[0] ?? 0, title: null })
  const out: DetectedBlock[] = []
  for (let i = 0; i < starts.length; i++) {
    const top = starts[i].row
    const limit = i + 1 < starts.length ? starts[i + 1].row - 1 : rows[rows.length - 1] ?? top
    const segment = rows.filter((r) => r >= top && r <= limit)
    const hits: Record<BlockKind, string[]> = { income: [], balance: [], cashflow: [], valuation: [] }
    for (const r of segment) {
      const label = labels.get(r)!.label
      if (!label || headerRows.has(r)) continue
      const t = normalise(label).replace(/\s*\(.*?\)\s*/g, ' ').trim()
      for (const kind of Object.keys(KEYWORDS) as BlockKind[]) if (KEYWORDS[kind].some((re) => re.test(t))) hits[kind].push(label)
    }
    const title = starts[i].title
    const ranked = (Object.keys(hits) as BlockKind[]).sort((a, b) => hits[b].length + (title === b ? 3 : 0) - (hits[a].length + (title === a ? 3 : 0)))
    const kind = ranked[0]
    const score = hits[kind].length + (title === kind ? 3 : 0)
    if (score < 3) continue
    const withData = segment.filter((r) => labels.get(r)!.data.length)
    if (!withData.length) continue
    const labelColumn = Math.min(...segment.map((r) => labels.get(r)!.column).filter((c) => c >= 0))
    const endColumn = lastPeriodColumn ?? Math.max(...withData.flatMap((r) => labels.get(r)!.data))
    const n = (used.get(kind) ?? 0) + 1
    used.set(kind, n)
    out.push({
      kind,
      name: `MDL_${BLOCK_NAME[kind]}${n > 1 ? `_${n}` : ''}`,
      area: { sheetId: sheet.id, startRow: top, endRow: withData[withData.length - 1], startColumn: Number.isFinite(labelColumn) ? labelColumn : 0, endColumn },
      evidence: [...(title === kind ? [`title "${labels.get(top)?.label ?? ''}"`] : []), ...hits[kind].slice(0, 6)],
      subtotals: subtotalsIn(sheet, segment, labels),
      confidence: clamp(0.35 + Math.min(0.45, hits[kind].length * 0.08) + (title === kind ? 0.15 : 0)),
    })
  }
  return out
}

const SUM = /^=\s*SUM\(\s*\$?([A-Z]{1,3})\$?(\d+)\s*:\s*\$?([A-Z]{1,3})\$?(\d+)\s*\)\s*$/i

/** Rows whose formulas are mostly SUMs over the rows right above them in the same column. */
function subtotalsIn(sheet: IntegritySheet, segment: number[], labels: Map<number, { label: string; column: number; data: number[] }>): DetectedBlock['subtotals'] {
  const out: DetectedBlock['subtotals'] = []
  for (const row of segment) {
    const info = labels.get(row)!
    let sums = 0
    let formulas = 0
    let from = Infinity
    for (const column of info.data) {
      const f = sheet.cell(row, column)?.f
      if (!f) continue
      formulas++
      const m = SUM.exec(f)
      if (!m) continue
      const col = columnLabel(column)
      const top = Number(m[2]) - 1
      const bottom = Number(m[4]) - 1
      if (m[1].toUpperCase() === col && m[3].toUpperCase() === col && bottom === row - 1 && top < bottom) {
        sums++
        from = Math.min(from, top)
      }
    }
    if (formulas >= 1 && sums * 2 >= formulas && sums > 0) out.push({ row, label: info.label, from, to: row - 1 })
  }
  return out
}

// ------------------------------------------------------------------ colours

function colourOf(hex: string | null): 'blue' | 'green' | 'black' | 'other' {
  if (!hex) return 'black'
  const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})/i.exec(hex.trim())
  if (!m) return 'other'
  const [r, g, b] = [parseInt(m[1], 16), parseInt(m[2], 16), parseInt(m[3], 16)]
  if (r < 80 && g < 80 && b < 80) return 'black'
  if (b >= 150 && r < 100 && g < 140) return 'blue'
  if (g >= 90 && r < 90 && b < 90) return 'green'
  return 'other'
}

// ------------------------------------------------------------------ the whole thing

export function recogniseModel(view: RecogniseWorkbook): Recognition {
  const timelines = detectTimelines(view)
  const timelineOf = new Map(timelines.map((t) => [t.sheetId, t]))

  // Header and flag rows are not inputs or line items.
  const headerRowsBySheet = new Map<string, Set<number>>()
  for (const sheet of view.sheets) {
    const set = new Set<number>()
    for (let row = 0; row <= Math.min(sheet.lastRow, 400); row++) {
      const found = detectTimelineAt(view, sheet, row)
      if (found) {
        set.add(row)
        if (found.flagRow !== undefined) set.add(found.flagRow)
      }
    }
    headerRowsBySheet.set(sheet.id, set)
  }

  // ---- inputs: constants formulas read (the audit trail's rule), numbers only, header rows left out.
  const index = buildInputIndex(view)
  const inputCells: Recognition['inputCells'] = []
  const linkCells: Recognition['linkCells'] = []
  const formulaCells: Recognition['formulaCells'] = []
  const isInput = new Set<string>()
  for (const cell of listInputs(view, index)) {
    const sheet = view.sheets.find((s) => s.id === cell.sheetId)
    const value = sheet?.cell(cell.row, cell.col)
    if (typeof value?.v !== 'number' || headerRowsBySheet.get(cell.sheetId)?.has(cell.row)) continue
    isInput.add(`${cell.sheetId}|${cell.row}|${cell.col}`)
    if (inputCells.length < 200_000) inputCells.push({ sheetId: cell.sheetId, row: cell.row, column: cell.col })
  }
  const inputs: SheetInputs[] = []
  const colourIssues: ColourIssue[] = []
  const pending: ColourIssue[] = []
  let blue = 0
  let totalInputs = 0
  let green = 0
  let totalLinks = 0
  for (const sheet of view.sheets) {
    const stats: SheetInputs = { sheetId: sheet.id, sheetName: sheet.name, inputs: 0, formulas: 0, links: 0, blueInputs: 0, greenLinks: 0, blueFormulas: 0 }
    sheet.forEach((row, column, cell) => {
      const colour = colourOf(view.fontColour?.(sheet.id, row, column) ?? null)
      if (cell.f) {
        const link = readsOtherSheet(cell.f)
        if (link) {
          stats.links++
          if (linkCells.length < 200_000) linkCells.push({ sheetId: sheet.id, row, column })
          if (colour === 'green') stats.greenLinks++
          else pending.push({ kind: 'link-not-green', sheetId: sheet.id, row, column })
        } else {
          stats.formulas++
          if (formulaCells.length < 200_000) formulaCells.push({ sheetId: sheet.id, row, column })
        }
        if (colour === 'blue') {
          stats.blueFormulas++
          pending.push({ kind: 'formula-blue', sheetId: sheet.id, row, column })
        }
      } else if (isInput.has(`${sheet.id}|${row}|${column}`)) {
        stats.inputs++
        if (colour === 'blue') stats.blueInputs++
        else pending.push({ kind: 'input-not-blue', sheetId: sheet.id, row, column })
      }
    })
    blue += stats.blueInputs
    totalInputs += stats.inputs
    green += stats.greenLinks
    totalLinks += stats.links
    inputs.push(stats)
  }
  const blueShare = totalInputs ? blue / totalInputs : 0
  const inputsBlue = totalInputs >= 3 && blueShare >= 0.5
  const linksGreen = totalLinks > 0 && green / totalLinks >= 0.5
  // Inconsistencies only mean something where the workbook follows the convention.
  for (const issue of pending) {
    if (colourIssues.length >= MAX_LISTED) break
    if (issue.kind === 'link-not-green' ? linksGreen : inputsBlue) colourIssues.push(issue)
  }

  // ---- blocks, lines and outputs
  const blocks: DetectedBlock[] = []
  const lines: DetectedLine[] = []
  const scalarInputs: ScalarInput[] = []
  const used = new Map<string, number>()
  const lineNames = new Set<string>()
  const scalarNames = new Set<string>()
  for (const sheet of view.sheets) {
    const labels = rowLabels(sheet)
    const headerRows = headerRowsBySheet.get(sheet.id) ?? new Set<number>()
    // Period columns: the timeline found now, else one the workbook already has on the sheet.
    const existing = view.timelines.find((t) => t.sheetId === sheet.id)
    const timeline = timelineOf.get(sheet.id) ?? (existing ? { columns: [...existing.columns] } : null)
    const lastPeriod = timeline ? timeline.columns[timeline.columns.length - 1] : null
    blocks.push(...blocksOf(sheet, labels, headerRows, used, lastPeriod))
    for (const [row, info] of [...labels].sort((a, b) => a[0] - b[0])) {
      if (!info.label || !info.data.length || headerRows.has(row)) continue
      const t = normalise(info.label).replace(/\s*\(.*?\)\s*/g, ' ').trim()
      const output = OUTPUT_PATTERNS.find((p) => p.test(t))
      if (output) {
        const column = info.data[0]
        const name = `MDL_${output.name}`
        if (!lineNames.has(name)) {
          lineNames.add(name)
          lines.push({ key: output.key, kind: 'output', name, label: info.label, area: { sheetId: sheet.id, startRow: row, endRow: row, startColumn: column, endColumn: column }, confidence: info.data.length === 1 ? 0.9 : 0.7 })
        }
        continue
      }
      const line = LINE_PATTERNS.find((p) => p.test(t, info.label))
      if (line && timeline) {
        const name = `MDL_${line.name}`
        const columns = timeline.columns.filter((c) => info.data.includes(c))
        if (!lineNames.has(name) && columns.length >= Math.min(2, timeline.columns.length)) {
          lineNames.add(name)
          lines.push({ key: line.key, kind: 'line', name, label: info.label, area: { sheetId: sheet.id, startRow: row, endRow: row, startColumn: timeline.columns[0], endColumn: timeline.columns[timeline.columns.length - 1] }, confidence: columns.length === timeline.columns.length ? 0.9 : 0.7 })
        }
        continue
      }
      // A scalar input: one typed number that formulas read, beside its label, outside the period columns.
      if (info.data.length === 1 && scalarInputs.length < MAX_SCALARS) {
        const column = info.data[0]
        const cell = sheet.cell(row, column)
        if (!cell || cell.f || typeof cell.v !== 'number' || !isInput.has(`${sheet.id}|${row}|${column}`)) continue
        const base = `MDL_${info.label.replace(/[%]/g, ' pct').replace(/[^A-Za-z0-9]+/g, '_').replace(/^_+|_+$/g, '').slice(0, 40)}`
        if (base === 'MDL_' || /^MDL_\d/.test(base)) continue
        let name = base
        for (let i = 2; scalarNames.has(name.toUpperCase()) || lineNames.has(name); i++) name = `${base}_${i}`
        scalarNames.add(name.toUpperCase())
        scalarInputs.push({ name, label: info.label, sheetId: sheet.id, row, column, value: cell.v })
      }
    }
  }
  const has = (key: string) => lines.some((l) => l.key === key)
  return {
    timelines,
    blocks,
    lines,
    scalarInputs,
    inputs,
    convention: { inputsBlue, linksGreen, blueShare: Math.round(blueShare * 100) / 100 },
    colourIssues,
    checks: {
      balance: has('totalAssets') && (has('totalLiabilitiesEquity') || (has('totalLiabilities') && has('totalEquity'))),
      cash: has('cash') && has('endingCash'),
      forecastColumns: timelines.some((t) => t.flags.includes('forecast') || !t.actualsThrough),
    },
    inputCells,
    linkCells,
    formulaCells,
  }
}

/** "Sheet1!C5:L5" for an area (sheet names quoted when they need it). */
export function areaAddress(area: Area, sheetName: string, absolute = false): string {
  const d = absolute ? '$' : ''
  const quoted = /^[A-Za-z_][A-Za-z0-9_.]*$/.test(sheetName) ? sheetName : `'${sheetName.replace(/'/g, "''")}'`
  const a = `${d}${columnLabel(area.startColumn)}${d}${area.startRow + 1}`
  const b = `${d}${columnLabel(area.endColumn)}${d}${area.endRow + 1}`
  return `${quoted}!${a}${a === b ? '' : `:${b}`}`
}
