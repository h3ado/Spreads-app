/**
 * Trading comparables builder (Finance › Build Model › Trading Comps…): a peer table of blue
 * inputs (company, ticker, share price, diluted shares, net debt; revenue, EBITDA and EPS for the
 * last and next twelve months), market cap and EV, the multiples EV/Revenue, EV/EBITDA and P/E
 * (LTM and NTM; "n.m." when the denominator is not positive), their statistics (maximum, 75th
 * percentile, median, mean, 25th percentile, minimum, count — n.m. left out, as Excel's statistics
 * leave out text) and the implied valuation of a target from the chosen multiples: implied EV,
 * equity value and value per share at the 25th percentile, median and 75th percentile (a
 * football-field-ready range). One undo step ("Build trading comps").
 *
 * Peers can take their share price from a Stocks linked-data cell (`=Sheet1!A2.Price`) instead of
 * a typed price. No timeline: comps are a point in time.
 */
import type { FUniver, IStyleData } from '@univerjs/presets'
import { columnLabel } from '../../audit/formula/parse'
import { quoteSheet } from '../../refs/mover'
import {
  a1, type Cells, cellOf, F, freeNames, I, injectorOf, MONEY, MULT, newSheetId, PER_SHARE, type PlannedName, rangeProblem, type Spec, styled,
  type ValuationPlan, workbookOf, type WriteDependencies, writeValuationPlan,
} from './valuation-kit'

export const COMPS_LABEL = 'Build trading comps'

export { compsInfo } from './valuation-info'

export interface Peer {
  company: string
  ticker: string
  /** Typed share price, or null with `stockCell` set. */
  price: number | null
  /** A Stocks linked-data cell (`Sheet1!A2`): the price becomes `=Sheet1!A2.Price`. */
  stockCell?: string
  shares: number
  netDebt: number
  revenueLtm: number
  revenueNtm: number
  ebitdaLtm: number
  ebitdaNtm: number
  epsLtm: number
  epsNtm: number
}

export const MULTIPLE_KEYS = ['evRevenueLtm', 'evRevenueNtm', 'evEbitdaLtm', 'evEbitdaNtm', 'peLtm', 'peNtm'] as const
export type MultipleKey = typeof MULTIPLE_KEYS[number]

export const MULTIPLE_LABELS: Record<MultipleKey, string> = {
  evRevenueLtm: 'EV / Revenue LTM', evRevenueNtm: 'EV / Revenue NTM', evEbitdaLtm: 'EV / EBITDA LTM', evEbitdaNtm: 'EV / EBITDA NTM', peLtm: 'P / E LTM', peNtm: 'P / E NTM',
}

export interface CompsOptions {
  unitId?: string
  targetName: string
  currency: string
  units: 'thousands' | 'millions'
  peers: Peer[]
  /** The target's figures (price optional: shown for comparison). */
  target: Omit<Peer, 'company' | 'ticker' | 'stockCell'> & { ticker: string }
  /** Multiples applied to the target. */
  multiples: MultipleKey[]
}

export function defaultCompsOptions(): CompsOptions {
  // Fictional peers with realistic figures (millions; EPS and prices per share).
  const peer = (company: string, ticker: string, price: number, shares: number, netDebt: number, r: [number, number], e: [number, number], eps: [number, number]): Peer => ({
    company, ticker, price, shares, netDebt, revenueLtm: r[0], revenueNtm: r[1], ebitdaLtm: e[0], ebitdaNtm: e[1], epsLtm: eps[0], epsNtm: eps[1],
  })
  return {
    targetName: 'Target Co',
    currency: 'USD',
    units: 'millions',
    peers: [
      peer('Northwind Industrial', 'NWI', 48.2, 210, 1450, [5200, 5560], [880, 960], [2.35, 2.6]),
      peer('Bluecrest Systems', 'BCS', 72.5, 145, 620, [3900, 4250], [710, 790], [3.4, 3.85]),
      peer('Harbor Point Holdings', 'HPH', 31.8, 320, 2100, [6100, 6400], [905, 980], [1.55, 1.7]),
      peer('Silverline Technologies', 'SLT', 95.1, 88, -150, [2600, 2950], [520, 610], [4.9, 5.6]),
      peer('Cedar Ridge Group', 'CRG', 22.4, 260, 980, [3300, 3420], [300, 410], [-0.35, 0.65]),
      peer('Ironbridge Manufacturing', 'IRB', 57.3, 175, 1300, [4800, 5050], [760, 820], [2.95, 3.2]),
    ],
    target: { ticker: 'TGT', price: 45, shares: 120, netDebt: 650, revenueLtm: 2800, revenueNtm: 3020, ebitdaLtm: 470, ebitdaNtm: 520, epsLtm: 1.9, epsNtm: 2.15 },
    multiples: ['evRevenueLtm', 'evEbitdaLtm', 'evEbitdaNtm', 'peNtm'],
  }
}

export function compsOptionsProblem(o: CompsOptions): string | null {
  if (!o.targetName.trim()) return 'Enter the target’s name.'
  if (o.targetName.length > 80) return 'The target’s name can be at most 80 characters.'
  if (!/^[A-Za-z]{3}$/.test(o.currency.trim())) return 'Enter the currency as a three-letter code, such as USD.'
  if (o.peers.length < 2) return 'Add at least two peers.'
  if (o.peers.length > 60) return 'At most 60 peers.'
  if (!o.multiples.length) return 'Choose at least one multiple to apply to the target.'
  for (const [i, p] of o.peers.entries()) {
    const who = p.company.trim() || `Peer ${i + 1}`
    if (!p.company.trim()) return `Peer ${i + 1} needs a company name.`
    if (p.company.length > 80 || p.ticker.length > 20) return `${who}: the name or ticker is too long.`
    if (p.price === null && !p.stockCell) return `${who}: enter a share price.`
    const problem = (p.price === null ? null : rangeProblem(p.price, `${who}: the share price`, 0, 1e9, false))
      ?? rangeProblem(p.shares, `${who}: diluted shares`, 0.000001, 1e12, false)
      ?? rangeProblem(p.netDebt, `${who}: net debt`, -1e13, 1e13, false)
    if (problem) return problem
    for (const [value, label] of [[p.revenueLtm, 'revenue LTM'], [p.revenueNtm, 'revenue NTM'], [p.ebitdaLtm, 'EBITDA LTM'], [p.ebitdaNtm, 'EBITDA NTM'], [p.epsLtm, 'EPS LTM'], [p.epsNtm, 'EPS NTM']] as const) {
      const bad = rangeProblem(value, `${who}: ${label}`, -1e13, 1e13, false)
      if (bad) return bad
    }
  }
  const t = o.target
  const problem = rangeProblem(t.shares, 'The target’s diluted shares', 0.000001, 1e12, false) ?? rangeProblem(t.netDebt, 'The target’s net debt', -1e13, 1e13, false)
    ?? (t.price === null ? null : rangeProblem(t.price, 'The target’s share price', 0, 1e9, false))
  if (problem) return problem
  for (const [value, label] of [[t.revenueLtm, 'revenue LTM'], [t.revenueNtm, 'revenue NTM'], [t.ebitdaLtm, 'EBITDA LTM'], [t.ebitdaNtm, 'EBITDA NTM'], [t.epsLtm, 'EPS LTM'], [t.epsNtm, 'EPS NTM']] as const) {
    const bad = rangeProblem(value, `The target’s ${label}`, -1e13, 1e13, false)
    if (bad) return bad
  }
  return null
}

// ------------------------------------------------------------------ layout

/** Columns of the peer table, left to right (inputs first, then what is calculated). */
const COLUMNS = [
  'company', 'ticker', 'price', 'shares', 'netDebt', 'revenueLtm', 'revenueNtm', 'ebitdaLtm', 'ebitdaNtm', 'epsLtm', 'epsNtm',
  'marketCap', 'ev', ...MULTIPLE_KEYS,
] as const
type ColumnKey = typeof COLUMNS[number]
const HEADERS: Record<ColumnKey, string> = {
  company: 'Company', ticker: 'Ticker', price: 'Share price', shares: 'Diluted shares', netDebt: 'Net debt', revenueLtm: 'Revenue LTM', revenueNtm: 'Revenue NTM',
  ebitdaLtm: 'EBITDA LTM', ebitdaNtm: 'EBITDA NTM', epsLtm: 'EPS LTM', epsNtm: 'EPS NTM', marketCap: 'Market cap', ev: 'Enterprise value', ...MULTIPLE_LABELS,
}
const STATS = [
  ['max', 'Maximum', (r: string) => `MAX(${r})`],
  ['p75', '75th percentile', (r: string) => `PERCENTILE.INC(${r},0.75)`],
  ['median', 'Median', (r: string) => `MEDIAN(${r})`],
  ['mean', 'Mean', (r: string) => `AVERAGE(${r})`],
  ['p25', '25th percentile', (r: string) => `PERCENTILE.INC(${r},0.25)`],
  ['min', 'Minimum', (r: string) => `MIN(${r})`],
] as const
export type StatKey = typeof STATS[number][0] | 'count'

const COMPS_NAMES = ['Comps_Median', 'Comps_PerShare_Low', 'Comps_PerShare_Mid', 'Comps_PerShare_High'] as const

export interface CompsPlan extends ValuationPlan {
  /** Row of each peer (0-based), the target's row, the statistics rows and the implied rows by multiple. */
  peerRows: number[]
  targetRow: number
  statRows: Record<StatKey, number>
  impliedRows: Partial<Record<MultipleKey, number>>
  /** Column of every table column by key (peer table), and of the implied table's columns. */
  columns: Record<ColumnKey, number>
  implied: { metric: number; multiple: [number, number, number]; ev: [number, number, number]; perShare: [number, number, number] }
  names: PlannedName[]
}

/** The metric a multiple divides by, and whether it is an EV multiple. */
const BASIS: Record<MultipleKey, { metric: ColumnKey; ev: boolean }> = {
  evRevenueLtm: { metric: 'revenueLtm', ev: true }, evRevenueNtm: { metric: 'revenueNtm', ev: true },
  evEbitdaLtm: { metric: 'ebitdaLtm', ev: true }, evEbitdaNtm: { metric: 'ebitdaNtm', ev: true },
  peLtm: { metric: 'epsLtm', ev: false }, peNtm: { metric: 'epsNtm', ev: false },
}

export function planComps(o: CompsOptions, sheetName: string, suffix: string): CompsPlan {
  const col = Object.fromEntries(COLUMNS.map((k, i) => [k, i])) as Record<ColumnKey, number>
  const cells: Cells = {}
  const put = (row: number, column: number, cell: Cells[number][number]) => {
    ;(cells[row] ??= {})[column] = cell
  }
  const ref = (key: ColumnKey, row: number) => `${columnLabel(col[key])}${row + 1}`
  const unit = `${o.currency.trim().toUpperCase()} ${o.units === 'thousands' ? '000' : 'm'}`
  put(0, 0, { v: `${o.targetName.trim()} — trading comparables`, t: 1, s: styled('title') })
  put(1, 0, { v: `(${unit}, except share prices and EPS per share). Blue cells are inputs; n.m. = not meaningful (a denominator of zero or less), left out of the statistics.`, t: 1, s: styled('note') })

  // ---- peer table
  const headerRow = 3
  for (const key of COLUMNS) put(headerRow, col[key], { v: HEADERS[key], t: 1, s: { ...styled('header', undefined, true), ht: key === 'company' || key === 'ticker' ? 1 : 3, tb: 3 } })
  const firstPeer = headerRow + 1
  const peerRows = o.peers.map((_, i) => firstPeer + i)
  const lastPeer = firstPeer + o.peers.length - 1

  /** Calculated columns of a row (peer or target). */
  const calculated = (row: number) => {
    const out: Partial<Record<ColumnKey, Spec>> = {
      marketCap: F(`${ref('price', row)}*${ref('shares', row)}`),
      ev: F(`${ref('marketCap', row)}+${ref('netDebt', row)}`),
    }
    for (const key of MULTIPLE_KEYS) {
      const { metric, ev } = BASIS[key]
      const numerator = ev ? ref('ev', row) : ref('price', row)
      out[key] = F(`IF(AND(ISNUMBER(${ref(metric, row)}),${ref(metric, row)}>0),${numerator}/${ref(metric, row)},"n.m.")`)
    }
    return out
  }
  const formatOf = (key: ColumnKey): string | undefined => {
    if (key === 'company' || key === 'ticker') return undefined
    if (key === 'price' || key === 'epsLtm' || key === 'epsNtm') return PER_SHARE
    if ((MULTIPLE_KEYS as readonly string[]).includes(key)) return MULT
    return MONEY
  }
  const writeRow = (row: number, values: Partial<Record<ColumnKey, Spec>>, bold = false) => {
    for (const key of COLUMNS) {
      const spec = values[key]
      if (!spec) continue
      const cell = cellOf(spec, formatOf(key), bold)
      if ((MULTIPLE_KEYS as readonly string[]).includes(key)) cell.s = { ...(cell.s as IStyleData), ht: 3 }
      put(row, col[key], cell)
    }
  }
  o.peers.forEach((p, i) => {
    const row = peerRows[i]
    writeRow(row, {
      company: I(p.company.trim()),
      ticker: I(p.ticker.trim()),
      price: p.stockCell ? F(`${p.stockCell}.Price`) : I(p.price),
      shares: I(p.shares), netDebt: I(p.netDebt),
      revenueLtm: I(p.revenueLtm), revenueNtm: I(p.revenueNtm), ebitdaLtm: I(p.ebitdaLtm), ebitdaNtm: I(p.ebitdaNtm), epsLtm: I(p.epsLtm), epsNtm: I(p.epsNtm),
      ...calculated(row),
    })
  })

  // ---- statistics (n.m. is text: MAX, PERCENTILE.INC, MEDIAN, AVERAGE, MIN and COUNT leave it out)
  const statsTop = lastPeer + 2
  const statRows = {} as Record<StatKey, number>
  put(statsTop, 0, { v: 'Peer statistics (n.m. left out)', t: 1, s: styled('label', undefined, true) })
  ;[...STATS, ['count', 'Peers counted', (r: string) => `COUNT(${r})`] as const].forEach(([key, label, make], i) => {
    const row = statsTop + 1 + i
    statRows[key as StatKey] = row
    put(row, 0, { v: label, t: 1, s: styled('label', undefined, key === 'median') })
    for (const m of MULTIPLE_KEYS) {
      const range = `${columnLabel(col[m])}$${firstPeer + 1}:${columnLabel(col[m])}$${lastPeer + 1}`
      const formula = key === 'count' ? make(range) : `IF(COUNT(${range})=0,"n.m.",${make(range)})`
      put(row, col[m], { f: `=${formula}`, s: { ...styled('formula', key === 'count' ? '0' : MULT, key === 'median'), ht: 3 } })
    }
  })

  // ---- the target
  const targetTop = statRows.count + 2
  put(targetTop, 0, { v: `Target: ${o.targetName.trim()}`, t: 1, s: styled('label', undefined, true) })
  for (const key of COLUMNS) put(targetTop + 1, col[key], { v: HEADERS[key], t: 1, s: { ...styled('header', undefined, true), ht: key === 'company' || key === 'ticker' ? 1 : 3, tb: 3 } })
  const targetRow = targetTop + 2
  const t = o.target
  writeRow(targetRow, {
    company: I(o.targetName.trim()), ticker: I(t.ticker.trim()), price: I(t.price), shares: I(t.shares), netDebt: I(t.netDebt),
    revenueLtm: I(t.revenueLtm), revenueNtm: I(t.revenueNtm), ebitdaLtm: I(t.ebitdaLtm), ebitdaNtm: I(t.ebitdaNtm), epsLtm: I(t.epsLtm), epsNtm: I(t.epsNtm),
    ...calculated(targetRow),
  })
  put(targetRow + 1, 0, { v: 'The target’s share price is for comparison only (its multiples at today’s price); the implied values below do not use it.', t: 1, s: styled('note') })

  // ---- implied valuation
  const impliedTop = targetRow + 3
  put(impliedTop, 0, { v: `Implied valuation of ${o.targetName.trim()}`, t: 1, s: styled('label', undefined, true) })
  const ih = impliedTop + 1
  const implied = { metric: 1, multiple: [2, 3, 4] as [number, number, number], ev: [5, 6, 7] as [number, number, number], perShare: [8, 9, 10] as [number, number, number] }
  const impliedHeaders: Array<[number, string]> = [
    [0, 'Multiple'], [implied.metric, 'Target metric'],
    [2, 'Multiple: 25th pct'], [3, 'Multiple: median'], [4, 'Multiple: 75th pct'],
    [5, 'Implied EV: 25th pct'], [6, 'Implied EV: median'], [7, 'Implied EV: 75th pct'],
    [8, 'Value per share: 25th pct'], [9, 'Value per share: median'], [10, 'Value per share: 75th pct'],
  ]
  for (const [c, text] of impliedHeaders) put(ih, c, { v: text, t: 1, s: { ...styled('header', undefined, true), ht: c === 0 ? 1 : 3, tb: 3 } })
  const impliedRows: Partial<Record<MultipleKey, number>> = {}
  const tRef = (key: ColumnKey) => a1(targetRow, col[key])
  o.multiples.forEach((m, i) => {
    const row = ih + 1 + i
    impliedRows[m] = row
    const { metric, ev } = BASIS[m]
    put(row, 0, { v: MULTIPLE_LABELS[m], t: 1, s: styled('label') })
    put(row, implied.metric, cellOf(F(tRef(metric)), metric.startsWith('eps') ? PER_SHARE : MONEY))
    const stat = (key: StatKey) => a1(statRows[key], col[m])
    ;(['p25', 'median', 'p75'] as const).forEach((key, k) => {
      const mult = `${columnLabel(implied.multiple[k])}${row + 1}`
      const metricCell = `${columnLabel(implied.metric)}${row + 1}`
      put(row, implied.multiple[k], { ...cellOf(F(stat(key)), MULT), s: { ...styled('formula', MULT), ht: 3 } })
      if (ev) {
        // EV multiples: EV = metric × multiple; per share = (EV − net debt) ÷ shares. n.m. when the metric is not positive.
        put(row, implied.ev[k], cellOf(F(`IF(AND(ISNUMBER(${mult}),${metricCell}>0),${metricCell}*${mult},"n.m.")`), MONEY))
        const evCell = `${columnLabel(implied.ev[k])}${row + 1}`
        put(row, implied.perShare[k], cellOf(F(`IF(ISNUMBER(${evCell}),(${evCell}-${tRef('netDebt')})/${tRef('shares')},"n.m.")`), PER_SHARE))
      } else {
        // P/E: per share = EPS × multiple; EV = per share × shares + net debt.
        put(row, implied.perShare[k], cellOf(F(`IF(AND(ISNUMBER(${mult}),${metricCell}>0),${metricCell}*${mult},"n.m.")`), PER_SHARE))
        const ps = `${columnLabel(implied.perShare[k])}${row + 1}`
        put(row, implied.ev[k], cellOf(F(`IF(ISNUMBER(${ps}),${ps}*${tRef('shares')}+${tRef('netDebt')},"n.m.")`), MONEY))
      }
    })
  })
  const lastImplied = ih + o.multiples.length
  const summaryRow = lastImplied + 2
  const range = (k: number) => `${a1(ih + 1, implied.perShare[k])}:${a1(lastImplied, implied.perShare[k])}`
  put(summaryRow, 0, { v: 'Value per share range (football field: low 25th pct, mid median, high 75th pct)', t: 1, s: styled('label', undefined, true) })
  put(summaryRow + 1, 0, { v: 'Lowest of the chosen methods', t: 1, s: styled('label') })
  put(summaryRow + 1, implied.perShare[0], cellOf(F(`IF(COUNT(${range(0)})=0,"n.m.",MIN(${range(0)}))`), PER_SHARE))
  put(summaryRow + 2, 0, { v: 'Median of the chosen methods', t: 1, s: styled('label') })
  put(summaryRow + 2, implied.perShare[1], cellOf(F(`IF(COUNT(${range(1)})=0,"n.m.",MEDIAN(${range(1)}))`), PER_SHARE, true))
  put(summaryRow + 3, 0, { v: 'Highest of the chosen methods', t: 1, s: styled('label') })
  put(summaryRow + 3, implied.perShare[2], cellOf(F(`IF(COUNT(${range(2)})=0,"n.m.",MAX(${range(2)}))`), PER_SHARE))
  const auditRow = summaryRow + 5
  put(auditRow, 0, { v: 'Audit this model: Claude runs the checks and proposes fixes (the button, or Formulas › AI Review › Audit Model)', t: 1, s: styled('label') })

  // ---- names
  const sheetRef = (row: number, column: number) => `${quoteSheet(sheetName)}!${a1(row, column)}`
  const names: PlannedName[] = MULTIPLE_KEYS.map((m) => ({
    key: `median_${m}`,
    name: medianName(m, suffix),
    ref: sheetRef(statRows.median, col[m]),
    comment: `Median ${MULTIPLE_LABELS[m]} of the peers (trading comps)`,
  }))
  names.push(
    { key: 'perShareLow', name: `Comps_PerShare_Low${suffix}`, ref: sheetRef(summaryRow + 1, implied.perShare[0]), comment: 'Implied value per share, low (trading comps)' },
    { key: 'perShareMid', name: `Comps_PerShare_Mid${suffix}`, ref: sheetRef(summaryRow + 2, implied.perShare[1]), comment: 'Implied value per share, median (trading comps)' },
    { key: 'perShareHigh', name: `Comps_PerShare_High${suffix}`, ref: sheetRef(summaryRow + 3, implied.perShare[2]), comment: 'Implied value per share, high (trading comps)' },
  )

  const widths: Record<number, number> = { 0: 230 }
  for (let c = 1; c < COLUMNS.length; c++) widths[c] = 96
  widths[col.ticker] = 70
  const sheet = {
    key: 'comps',
    name: sheetName,
    cells,
    widths,
    freeze: { rows: headerRow + 1, columns: 1 },
    rowCount: Math.max(200, auditRow + 40),
    columnCount: Math.max(30, COLUMNS.length + 6),
  }
  return {
    sheets: [sheet],
    names,
    highlights: [],
    grids: [],
    audit: { sheet: sheetName, row: auditRow, column: 5 },
    activeSheet: sheetName,
    peerRows,
    targetRow,
    statRows,
    impliedRows,
    columns: col,
    implied,
  }
}

/** The names of the medians (`Comps_Median_EV_EBITDA_NTM`…), by multiple. */
export function medianName(m: MultipleKey, suffix = ''): string {
  const stem = { evRevenueLtm: 'EV_Revenue_LTM', evRevenueNtm: 'EV_Revenue_NTM', evEbitdaLtm: 'EV_EBITDA_LTM', evEbitdaNtm: 'EV_EBITDA_NTM', peLtm: 'PE_LTM', peNtm: 'PE_NTM' }[m]
  return `Comps_Median_${stem}${suffix}`
}

export interface CompsModel {
  unitId: string
  sheet: { id: string; name: string }
  peerRows: number[]
  targetRow: number
  statRows: Record<StatKey, number>
  impliedRows: Partial<Record<MultipleKey, number>>
  /** Column of each peer-table column. */
  columns: CompsPlan['columns']
  implied: CompsPlan['implied']
  /** Defined names by key: `median_evEbitdaNtm`, `perShareLow`, `perShareMid`, `perShareHigh`. */
  names: Record<string, string>
  auditButton: boolean
}

/** Builds the comps sheet as one undo step. */
export async function buildComps(api: FUniver, options: CompsOptions, deps: WriteDependencies = {}): Promise<CompsModel> {
  const problem = compsOptionsProblem(options)
  if (problem) throw new Error(problem)
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, options.unitId)
  const unitId = workbook.getUnitId()
  const stems = [...COMPS_NAMES, ...MULTIPLE_KEYS.map((m) => medianName(m))]
  const free = freeNames(injector, workbook, { comps: 'Comps' }, stems)
  const sheetName = free.sheetNames.comps
  const sheetId = newSheetId('comps', 'sheet')
  const plan = planComps(options, sheetName, free.suffix)
  const written = await writeValuationPlan(api, unitId, COMPS_LABEL, plan, { comps: sheetId }, null, deps)
  return {
    unitId,
    sheet: { id: sheetId, name: sheetName },
    peerRows: plan.peerRows,
    targetRow: plan.targetRow,
    statRows: plan.statRows,
    impliedRows: plan.impliedRows,
    columns: plan.columns,
    implied: plan.implied,
    names: Object.fromEntries(plan.names.map((n) => [n.key, n.name])),
    auditButton: written.auditButton,
  }
}
