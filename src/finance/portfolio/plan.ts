/**
 * Portfolio tracker: the options and the pure layout (every cell, name, highlight, validation,
 * the lots table and the weights chart's place). ./build.ts writes it; no Univer services here.
 *
 * Sheets
 * - "Holdings": a table of lots (Date, Ticker, Side, Quantity, Price, Fees, Note: blue inputs,
 *   Side a Buy/Sell list) with room for LOT_ROWS lots, and FIFO helper columns beside it.
 * - "Portfolio": one row per ticker, `SORT(UNIQUE(FILTER(tickers)))` spilled down column A (up to
 *   MAX_TICKERS); quantity held, average cost, price, cost basis, market value, unrealised P&L,
 *   realised P&L, weight, unrealised %; a totals row; a checks row; the weights chart. Manual
 *   prices: a blue Ticker | Price | As of block below the checks, looked up by ticker (a column of
 *   prices beside a SORTED spill would shift when a ticker is added; a lookup cannot).
 * - "Performance" (optional, live prices only): a year of STOCKHISTORY closes for every held
 *   ticker and the benchmark, the portfolio's value at TODAY'S quantities, TA.RETURNS, and
 *   PERF.VOL / SHARPE / MAXDRAWDOWN / BETA plus total return. "Current holdings, last 12 months":
 *   an approximation that ignores when trades happened.
 *
 * FIFO by formulas (approach (a): helper columns, no LAMBDA). Lots are taken in row order. On
 * each row, for its ticker:
 *   Buy cost        q × price + fees (fees added to cost)                  buys only, else 0
 *   Bought to here  cumulative bought units through this row = the END of the lot's slice of the
 *                   ticker's "bought units" line; Bought before = END − q = its START
 *   Unit cost       buy cost ÷ q
 *   Sold before     units of the ticker sold in earlier rows (a sell's slice of the "sold units"
 *                   line starts there and ends q later)
 *   FIFO cost       for a sell: Σ over the buy rows above of unit cost × the overlap of the buy's
 *                   slice (start, end] with the sell's slice (sold before, sold before + q], i.e.
 *                   MAX(0, MIN(b, end) − MAX(a, start)). SUMPRODUCT cannot call MIN/MAX per
 *                   element, so the overlap is written with ABS: MIN(x,y) = (x+y−|x−y|)/2,
 *                   MAX(x,y) = (x+y+|x−y|)/2. Units sold first meet units bought first: FIFO.
 *   Proceeds        q × price − fees (fees deducted from proceeds); Realised = proceeds − FIFO cost
 *   Oversold        1 when the sell is larger than the units bought above less those sold before
 * Per ticker: held = Σ buys − Σ sells; cost basis = Σ buy cost − Σ FIFO cost (the cost of the
 * units still held); average cost = cost basis ÷ held; realised = Σ realised. A full exit and a
 * re-buy just continue both lines. src/finance/portfolio/fifo.ts is the reference implementation.
 */
import { columnLabel } from '../../audit/formula/parse'
import { quoteSheet } from '../../refs/mover'
import type { ICellData } from '@univerjs/presets'
import { styled } from '../templates/valuation-kit'
import type { Lot } from './fifo'

export const PORTFOLIO_LABEL = 'Insert portfolio'
export const undoLabel = (name: string) => `${PORTFOLIO_LABEL} ${name.trim()}`

/** Lots the Holdings table has room for (formulas reference all of them). */
export const LOT_ROWS = 300
/** Tickers the Portfolio sheet lists (the spill stops at the totals row). */
export const MAX_TICKERS = 20
/** Rows of the daily series on the Performance sheet (a year of trading days is ~252). */
export const SERIES_ROWS = 270

export type PriceSource = 'live' | 'manual'

export interface PortfolioOptions {
  unitId?: string
  name: string
  /** A label only: no currency conversion. */
  currency: string
  /** Benchmark ticker for the performance block ('' for none). */
  benchmark: string
  performance: boolean
  priceSource: PriceSource
  /** Start with the example lots. */
  examples: boolean
  /** Lots to write instead of the examples (API and tests). */
  lots?: Lot[]
  /** Manual prices by ticker (manual mode); the examples' when absent. */
  prices?: Record<string, number>
}

/** Three tickers, a sale across two lots and a partial sale, so realised P&L shows. */
export const EXAMPLE_LOTS: Lot[] = [
  { date: '2025-01-15', ticker: 'AAPL', side: 'Buy', quantity: 50, price: 185, fees: 1, note: 'Example lot: replace with your own' },
  { date: '2025-02-10', ticker: 'MSFT', side: 'Buy', quantity: 30, price: 410, fees: 1 },
  { date: '2025-03-05', ticker: 'GOOGL', side: 'Buy', quantity: 40, price: 170, fees: 1 },
  { date: '2025-06-20', ticker: 'AAPL', side: 'Buy', quantity: 25, price: 196, fees: 1 },
  { date: '2025-09-12', ticker: 'AAPL', side: 'Sell', quantity: 60, price: 230, fees: 1, note: 'Sells all of the first lot and 10 of the second (FIFO)' },
  { date: '2025-11-03', ticker: 'MSFT', side: 'Sell', quantity: 10, price: 505, fees: 1 },
]

export const EXAMPLE_PRICES: Record<string, number> = { AAPL: 250, GOOGL: 300, MSFT: 480 }

export function defaultPortfolioOptions(providerConfigured = true): PortfolioOptions {
  return { name: 'My portfolio', currency: 'USD', benchmark: 'SPY', performance: true, priceSource: providerConfigured ? 'live' : 'manual', examples: true }
}

const TICKER = /^[A-Za-z0-9.:^=-]{1,20}$/

export function portfolioOptionsProblem(o: PortfolioOptions): string | null {
  if (!o.name.trim()) return 'Enter the portfolio’s name.'
  if (o.name.length > 60) return 'The portfolio’s name can be at most 60 characters.'
  if (!/^[A-Za-z]{3}$/.test(o.currency.trim())) return 'Enter the base currency as a three-letter code, such as USD.'
  if (o.benchmark.trim() && !TICKER.test(o.benchmark.trim())) return 'The benchmark ticker can have letters, digits and . : ^ = - only (at most 20).'
  const lots = lotsOf(o)
  if (lots.length > LOT_ROWS) return `At most ${LOT_ROWS} lots.`
  for (const [i, lot] of lots.entries()) {
    if (!TICKER.test(lot.ticker)) return `Lot ${i + 1}: the ticker is not valid.`
    if (!Number.isFinite(lot.quantity) || !Number.isFinite(lot.price) || !Number.isFinite(lot.fees ?? 0)) return `Lot ${i + 1}: quantity, price and fees must be numbers.`
  }
  if (new Set(lots.map((l) => l.ticker.toUpperCase())).size > MAX_TICKERS) return `At most ${MAX_TICKERS} tickers.`
  return null
}

export const lotsOf = (o: PortfolioOptions): Lot[] => o.lots ?? (o.examples ? EXAMPLE_LOTS : [])

// ------------------------------------------------------------------ layout

/** Holdings columns (0-based). */
export const H = {
  date: 0, ticker: 1, side: 2, quantity: 3, price: 4, fees: 5, note: 6,
  buyCost: 7, boughtEnd: 8, boughtStart: 9, unitCost: 10, soldBefore: 11, fifoCost: 12, proceeds: 13, realised: 14, oversold: 15,
} as const
export const HOLDINGS_HEADER_ROW = 3
export const FIRST_LOT_ROW = 4
export const LAST_LOT_ROW = FIRST_LOT_ROW + LOT_ROWS - 1
const INPUT_HEADERS = ['Date', 'Ticker', 'Side', 'Quantity', 'Price', 'Fees', 'Note'] as const
const HELPER_HEADERS = ['Buy cost', 'Bought to here', 'Bought before', 'Unit cost', 'Sold before', 'FIFO cost of sale', 'Proceeds', 'Realised P&L', 'Oversold'] as const

/** Portfolio columns (0-based). */
export const P = { ticker: 0, quantity: 1, averageCost: 2, price: 3, cost: 4, value: 5, unrealised: 6, realised: 7, weight: 8, unrealisedPct: 9, manualTicker: 0, manualPrice: 1, manualAsOf: 2 } as const
export const PORTFOLIO_HEADER_ROW = 4
export const FIRST_TICKER_ROW = 5
export const LAST_TICKER_ROW = FIRST_TICKER_ROW + MAX_TICKERS - 1
export const TOTAL_ROW = LAST_TICKER_ROW + 1
export const CHECK_ROW = TOTAL_ROW + 2
/**
 * Manual prices block (manual mode), below the checks so that no row mixes typed numbers with the
 * table's formulas: its title row, the header, then MAX_TICKERS rows.
 */
export const MANUAL_TITLE_ROW = CHECK_ROW + 2
export const MANUAL_HEADER_ROW = MANUAL_TITLE_ROW + 1
export const FIRST_MANUAL_ROW = MANUAL_HEADER_ROW + 1
export const LAST_MANUAL_ROW = FIRST_MANUAL_ROW + MAX_TICKERS - 1
/** The weights chart sits right of the table. */
export const CHART_COLUMN = 11

/** Performance layout (0-based). */
export const PERF = {
  fromRow: 3, toRow: 4, benchmarkRow: 5, riskFreeRow: 6,
  statsHeaderRow: 8, totalReturnRow: 9, volRow: 10, sharpeRow: 11, drawdownRow: 12, betaRow: 13,
  tickerRow: 15, quantityRow: 16, seriesHeaderRow: 17, firstSeriesRow: 18,
  date: 0, value: 1, benchmark: 2, valueReturn: 3, benchmarkReturn: 4, firstTicker: 5,
  /** Raw STOCKHISTORY results: two columns per ticker from here, the benchmark's after them. */
  firstRaw: 26,
} as const
export const LAST_SERIES_ROW = PERF.firstSeriesRow + SERIES_ROWS - 1
const RAW_BENCHMARK = PERF.firstRaw + 2 * MAX_TICKERS + 1

const MONEY = '#,##0.00_);(#,##0.00)'
const HELPER = '#,##0.00_);(#,##0.00);'
const PCT = '0.0%'
const DATE = 'yyyy-mm-dd'
const RATIO = '0.00'

export type Cells = Record<number, Record<number, ICellData>>

export interface PlannedSheet {
  key: 'holdings' | 'portfolio' | 'performance'
  name: string
  cells: Cells
  widths: Record<number, number>
  freeze: { rows: number; columns: number }
  /** Row heights in pixels (header rows with wrapped labels). */
  heights: Record<number, number>
  rowCount: number
  columnCount: number
}

export interface PlannedName { key: string; name: string; ref: string; comment: string }

export interface PortfolioPlan {
  sheets: PlannedSheet[]
  names: PlannedName[]
  /** Red when a check fails: `nonzero` (Oversold flags) or `false` (the checks cell). */
  highlights: Array<{ sheet: PlannedSheet['key']; startRow: number; endRow: number; startColumn: number; endColumn: number; when: 'nonzero' | 'false' }>
  /** Side: a Buy/Sell list on the Holdings sheet. */
  sideList: { startRow: number; endRow: number; column: number; values: string[] }
  /** The lots table on Holdings (Excel-style table with a filter). */
  table: { startRow: number; endRow: number; startColumn: number; endColumn: number; header: string[] }
  /** Weights chart: categories = tickers, values = market value (a pie: the share of each). */
  chart: { categories: { startRow: number; endRow: number; column: number }; values: { startRow: number; endRow: number; column: number }; anchor: { row: number; column: number } }
  activeSheet: PlannedSheet['key']
}

const put = (cells: Cells, row: number, column: number, cell: ICellData) => {
  ;(cells[row] ??= {})[column] = cell
}
const text = (v: string, kind: 'label' | 'title' | 'note' = 'label', bold = false): ICellData => ({ v, t: 1, s: styled(kind, undefined, bold) })
const header = (v: string, right = true): ICellData => ({ v, t: 1, s: { ...styled('header', undefined, true), ht: right ? 3 : 1, tb: 3 } })
const formula = (f: string, format?: string, bold = false, total = false, kind: 'formula' | 'link' = 'formula'): ICellData => ({ f: `=${f}`, s: styled(kind, format, bold, total) })
const input = (v: string | number | null, format?: string): ICellData => (v === null || v === ''
  ? { s: styled('input', format) }
  : typeof v === 'number' ? { v, t: 2, s: styled('input', format) } : { v, t: 1, s: styled('input', format) })

/** A date as a spreadsheet serial (1900 system), from `YYYY-MM-DD`; other text stays text. */
export function dateSerial(value: string | number | undefined): number | string | null {
  if (value === undefined || value === '') return null
  if (typeof value === 'number') return value
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value)
  if (!m) return value
  return Math.round(Date.UTC(+m[1], +m[2] - 1, +m[3]) / 86_400_000) + 25_569
}

export function planPortfolio(o: PortfolioOptions, sheetNames: { holdings: string; portfolio: string; performance: string }, suffix: string): PortfolioPlan {
  const name = o.name.trim()
  const currency = o.currency.trim().toUpperCase()
  const benchmark = o.benchmark.trim().toUpperCase()
  const lots = lotsOf(o)
  const hs = quoteSheet(sheetNames.holdings)
  const col = (c: number) => columnLabel(c)
  const lotRange = (c: number) => `${hs}!$${col(c)}$${FIRST_LOT_ROW + 1}:$${col(c)}$${LAST_LOT_ROW + 1}`

  // ---------------------------------------------------------------- Holdings
  const h: Cells = {}
  put(h, 0, 0, text(`${name} — holdings (lots)`, 'title'))
  put(h, 1, 0, text(`One row per trade, in date order (FIFO follows row order). Blue cells are inputs; Side is Buy or Sell. Amounts in ${currency}. Room for ${LOT_ROWS} lots: the Portfolio sheet reads all of them.`, 'note'))
  put(h, 2, H.buyCost, text('FIFO helpers (formulas: do not type here). Fees add to a buy’s cost and come off a sale’s proceeds.', 'note'))
  // The table draws its own header band: bold text only, so its colours stay readable.
  INPUT_HEADERS.forEach((label, c) => put(h, HOLDINGS_HEADER_ROW, c, { v: label, t: 1, s: { bl: 1, ht: c >= H.quantity && c <= H.fees ? 3 : 1 } }))
  HELPER_HEADERS.forEach((label, i) => put(h, HOLDINGS_HEADER_ROW, H.buyCost + i, header(label)))
  for (let i = 0; i < LOT_ROWS; i++) {
    const row = FIRST_LOT_ROW + i
    const lot = lots[i]
    put(h, row, H.date, input(lot ? dateSerial(lot.date) : null, DATE))
    put(h, row, H.ticker, input(lot?.ticker ?? null))
    put(h, row, H.side, input(lot?.side ?? null))
    put(h, row, H.quantity, input(lot?.quantity ?? null, MONEY))
    put(h, row, H.price, input(lot?.price ?? null, MONEY))
    put(h, row, H.fees, input(lot ? lot.fees ?? 0 : null, MONEY))
    put(h, row, H.note, input(lot?.note ?? null))
    const R = row + 1
    const first = FIRST_LOT_ROW + 1
    const c = (k: keyof typeof H, absRow = false) => `${absRow ? '$' : ''}${col(H[k])}${absRow ? '$' : ''}${R}`
    const tk = `$${col(H.ticker)}${R}`
    const sd = `$${col(H.side)}${R}`
    const q = `$${col(H.quantity)}${R}`
    const pr = `$${col(H.price)}${R}`
    const fe = `$${col(H.fees)}${R}`
    const upTo = (k: keyof typeof H) => `$${col(H[k])}$${first}:$${col(H[k])}${R}`
    const isBuy = `AND(${tk}<>"",${sd}="Buy")`
    const isSell = `AND(${tk}<>"",${sd}="Sell")`
    const buys = `SUMIFS(${upTo('quantity')},${upTo('ticker')},${tk},${upTo('side')},"Buy")`
    const sells = `SUMIFS(${upTo('quantity')},${upTo('ticker')},${tk},${upTo('side')},"Sell")`
    const helper = (k: keyof typeof H, f: string, format = HELPER) => put(h, row, H[k], { f: `=${f}`, s: { ...styled('formula', format), cl: { rgb: '#555555' } } })
    helper('buyCost', `IF(${isBuy},${q}*${pr}+${fe},0)`)
    helper('boughtEnd', `IF(${isBuy},${buys},0)`)
    helper('boughtStart', `IF(${isBuy},${c('boughtEnd')}-${q},0)`)
    helper('unitCost', `IF(AND(${isBuy},${q}>0),${c('buyCost')}/${q},0)`)
    helper('soldBefore', `IF(${isSell},${sells}-${q},0)`)
    // Overlap of each buy's slice (start, end] with this sale's (a, b]: MAX(0, MIN(b,end) − MAX(a,start)).
    const a = c('soldBefore')
    const b = `(${a}+${q})`
    const end = upTo('boughtEnd')
    const start = upTo('boughtStart')
    const minB = `(${b}+${end}-ABS(${b}-${end}))/2`
    const maxA = `(${a}+${start}+ABS(${a}-${start}))/2`
    const x = `(${minB}-${maxA})`
    helper('fifoCost', `IF(${isSell},SUMPRODUCT((${upTo('ticker')}=${tk})*${upTo('unitCost')}*(${x}+ABS(${x}))/2),0)`)
    helper('proceeds', `IF(${isSell},${q}*${pr}-${fe},0)`)
    helper('realised', `IF(${isSell},${c('proceeds')}-${c('fifoCost')},0)`)
    helper('oversold', `IF(${isSell},IF(${q}>${buys}-${a}+0.000001,1,0),0)`, '0;-0;')
  }
  const hWidths: Record<number, number> = { [H.date]: 96, [H.ticker]: 80, [H.side]: 64, [H.quantity]: 90, [H.price]: 90, [H.fees]: 72, [H.note]: 220 }
  for (let c = H.buyCost; c <= H.oversold; c++) hWidths[c] = 100
  const holdings: PlannedSheet = {
    key: 'holdings', name: sheetNames.holdings, cells: h, widths: hWidths,
    freeze: { rows: HOLDINGS_HEADER_ROW + 1, columns: 0 }, heights: { [HOLDINGS_HEADER_ROW]: 36 },
    rowCount: Math.max(1000, LAST_LOT_ROW + 200), columnCount: 26,
  }

  // ---------------------------------------------------------------- Portfolio
  const p: Cells = {}
  const manual = o.priceSource === 'manual'
  put(p, 0, 0, text(`${name} — portfolio`, 'title'))
  put(p, 1, 0, text(`Base currency ${currency}: a label only. Every lot is assumed to be in ${currency}; there is no currency conversion in this version.`, 'note'))
  put(p, 2, 0, text(manual
    ? 'Prices: manual. Type each ticker’s price in the blue Manual prices block below the checks; a ticker held without one shows #N/A.'
    : 'Prices: live (STOCKQUOTE, from the market-data provider; Finance › Refresh Market Data fetches them again).', 'note'))
  put(p, 3, 0, text(`Tickers come from the ${sheetNames.holdings} sheet (sorted, up to ${MAX_TICKERS}); cost basis and realised P&L are FIFO.`, 'note'))
  const pHeaders: Array<[number, string]> = [
    [P.ticker, 'Ticker'], [P.quantity, 'Quantity held'], [P.averageCost, 'Average cost (FIFO)'], [P.price, 'Price'], [P.cost, 'Cost basis (FIFO)'],
    [P.value, 'Market value'], [P.unrealised, 'Unrealised P&L'], [P.realised, 'Realised P&L (FIFO)'], [P.weight, 'Weight'], [P.unrealisedPct, 'Unrealised %'],
  ]
  for (const [c, label] of pHeaders) put(p, PORTFOLIO_HEADER_ROW, c, header(label, c !== P.ticker))
  const totalValue = `$${col(P.value)}$${TOTAL_ROW + 1}`
  const tickers = lotRange(H.ticker)
  // The k-th ticker of SORT(UNIQUE(FILTER(…))) in each row (an ordinary cell per row rather than one spill, so
  // charts, checks and readers that see stored cells see every ticker; more than MAX_TICKERS are not listed).
  for (let k = 0; k < MAX_TICKERS; k++) put(p, FIRST_TICKER_ROW + k, P.ticker, formula(`IFERROR(INDEX(SORT(UNIQUE(FILTER(${tickers},${tickers}<>""))),${k + 1}),"")`, undefined, true, false, 'link'))
  const manualTickers = `$${col(P.manualTicker)}$${FIRST_MANUAL_ROW + 1}:$${col(P.manualTicker)}$${LAST_MANUAL_ROW + 1}`
  const manualPrices = `$${col(P.manualPrice)}$${FIRST_MANUAL_ROW + 1}:$${col(P.manualPrice)}$${LAST_MANUAL_ROW + 1}`
  for (let row = FIRST_TICKER_ROW; row <= LAST_TICKER_ROW; row++) {
    const R = row + 1
    const t = `$${col(P.ticker)}${R}`
    const at = (c: number) => `${col(c)}${R}`
    const guard = (f: string) => `IF(${t}="","",${f})`
    put(p, row, P.quantity, formula(guard(`SUMIFS(${lotRange(H.quantity)},${tickers},${t},${lotRange(H.side)},"Buy")-SUMIFS(${lotRange(H.quantity)},${tickers},${t},${lotRange(H.side)},"Sell")`), MONEY, false, false, 'link'))
    put(p, row, P.averageCost, formula(guard(`IF(${at(P.quantity)}>0,${at(P.cost)}/${at(P.quantity)},"")`), MONEY))
    put(p, row, P.price, manual
      ? formula(guard(`IF(COUNTIFS(${manualTickers},${t},${manualPrices},"<>")=0,IF(${at(P.quantity)}=0,"",NA()),INDEX(${manualPrices},MATCH(${t},${manualTickers},0)))`), MONEY)
      : formula(guard(`STOCKQUOTE(${t})`), MONEY))
    put(p, row, P.cost, formula(guard(`SUMIFS(${lotRange(H.buyCost)},${tickers},${t})-SUMIFS(${lotRange(H.fifoCost)},${tickers},${t})`), MONEY, false, false, 'link'))
    put(p, row, P.value, formula(guard(`IF(${at(P.quantity)}=0,0,${at(P.quantity)}*${at(P.price)})`), MONEY))
    put(p, row, P.unrealised, formula(guard(`${at(P.value)}-${at(P.cost)}`), MONEY))
    put(p, row, P.realised, formula(guard(`SUMIFS(${lotRange(H.realised)},${tickers},${t})`), MONEY, false, false, 'link'))
    put(p, row, P.weight, formula(guard(`IF(${totalValue}=0,0,${at(P.value)}/${totalValue})`), PCT))
    put(p, row, P.unrealisedPct, formula(guard(`IF(${at(P.cost)}>0,${at(P.unrealised)}/${at(P.cost)},"")`), PCT))
  }
  put(p, TOTAL_ROW, P.ticker, { v: 'Total', t: 1, s: styled('label', undefined, true, true) })
  for (const c of [P.quantity, P.averageCost, P.price]) put(p, TOTAL_ROW, c, { s: styled('label', undefined, false, true) })
  const sumOf = (c: number) => `SUM(${col(c)}${FIRST_TICKER_ROW + 1}:${col(c)}${LAST_TICKER_ROW + 1})`
  for (const c of [P.cost, P.value, P.unrealised, P.realised]) put(p, TOTAL_ROW, c, formula(sumOf(c), MONEY, true, true))
  put(p, TOTAL_ROW, P.weight, formula(sumOf(P.weight), PCT, true, true))
  put(p, TOTAL_ROW, P.unrealisedPct, formula(`IF(${col(P.cost)}${TOTAL_ROW + 1}>0,${col(P.unrealised)}${TOTAL_ROW + 1}/${col(P.cost)}${TOTAL_ROW + 1},"")`, PCT, true, true))
  put(p, CHECK_ROW, 0, text('Checks', 'label', true))
  put(p, CHECK_ROW, 2, text('TRUE when the weights add to 100% and no lot sells more than is held (Finance › Check Model lists what fails).', 'note'))
  put(p, CHECK_ROW, 1, { f: `=AND(OR(${totalValue}=0,ABS($${col(P.weight)}$${TOTAL_ROW + 1}-1)<0.000001),SUM(${lotRange(H.oversold)})=0)`, s: styled('check') })
  if (manual) {
    put(p, MANUAL_TITLE_ROW, 0, text('Manual prices (blue: type the latest price of each ticker; add a row for a new ticker)', 'label', true))
    put(p, MANUAL_HEADER_ROW, P.manualTicker, header('Ticker', false))
    put(p, MANUAL_HEADER_ROW, P.manualPrice, header('Price'))
    put(p, MANUAL_HEADER_ROW, P.manualAsOf, header('As of'))
    const prices = o.prices ?? (o.lots ? {} : EXAMPLE_PRICES)
    const known = [...new Set(lots.map((l) => l.ticker.toUpperCase()))].sort()
    for (let i = 0; i < MAX_TICKERS; i++) {
      const row = FIRST_MANUAL_ROW + i
      const ticker = known[i] ?? null
      const price = ticker ? prices[ticker] ?? null : null
      put(p, row, P.manualTicker, input(ticker))
      put(p, row, P.manualPrice, input(price, MONEY))
      put(p, row, P.manualAsOf, input(null, DATE))
    }
  }
  const pWidths: Record<number, number> = { 0: 90 }
  for (let c = 1; c <= P.unrealisedPct; c++) pWidths[c] = 112
  pWidths[P.weight] = 80
  const portfolio: PlannedSheet = {
    key: 'portfolio', name: sheetNames.portfolio, cells: p, widths: pWidths,
    freeze: { rows: PORTFOLIO_HEADER_ROW + 1, columns: 1 }, heights: { [PORTFOLIO_HEADER_ROW]: 36, ...(manual ? { [MANUAL_HEADER_ROW]: 24 } : {}) },
    rowCount: 200, columnCount: 26,
  }

  // ---------------------------------------------------------------- Performance (optional)
  const sheets = [holdings, portfolio]
  let performance: PlannedSheet | null = null
  if (o.performance) {
    const f: Cells = {}
    put(f, 0, 0, text(`${name} — performance: current holdings, last 12 months`, 'title'))
    if (manual) {
      put(f, 1, 0, text('This block needs live market data (STOCKHISTORY): set up a provider in Finance › Market Data…, then build the portfolio again with Live prices.', 'note'))
    } else {
      put(f, 1, 0, text('An approximation: today’s quantities applied to each day’s closing prices over the last 12 months. It ignores when the trades happened (and cash), so it is not a time-weighted return.', 'note'))
      put(f, 2, 0, text(`Daily closes from STOCKHISTORY for up to ${MAX_TICKERS} tickers, lined up on the benchmark’s trading days (the last close on or before each day). Volatility and Sharpe are annualised over 252 days.`, 'note'))
      put(f, PERF.fromRow, 0, text('From'))
      put(f, PERF.fromRow, 1, formula('EDATE(TODAY(),-12)', DATE))
      put(f, PERF.toRow, 0, text('To'))
      put(f, PERF.toRow, 1, formula('TODAY()', DATE))
      put(f, PERF.benchmarkRow, 0, text('Benchmark ticker'))
      put(f, PERF.benchmarkRow, 1, input(benchmark || null))
      put(f, PERF.riskFreeRow, 0, text('Risk-free rate (annual, for Sharpe)'))
      put(f, PERF.riskFreeRow, 1, input(0, PCT))
      const from = `$B$${PERF.fromRow + 1}`
      const to = `$B$${PERF.toRow + 1}`
      const bench = `$B$${PERF.benchmarkRow + 1}`
      const s1 = PERF.firstSeriesRow + 1
      const sN = LAST_SERIES_ROW + 1
      const series = (c: number, fromRow = s1) => `$${col(c)}$${fromRow}:$${col(c)}$${sN}`
      put(f, PERF.statsHeaderRow, 0, header('Last 12 months', false))
      put(f, PERF.statsHeaderRow, 1, header('Portfolio'))
      put(f, PERF.statsHeaderRow, 2, header('Benchmark'))
      const stat = (row: number, label: string, portfolioF: string, benchmarkF: string | null, format: string) => {
        put(f, row, 0, text(label))
        put(f, row, 1, formula(portfolioF, format))
        if (benchmarkF) put(f, row, 2, formula(`IF(${bench}="","",${benchmarkF})`, format))
      }
      const totalReturn = (c: number) => `INDEX(${series(c)},COUNT(${series(c)}))/$${col(c)}$${s1}-1`
      stat(PERF.totalReturnRow, 'Total return', totalReturn(PERF.value), totalReturn(PERF.benchmark), PCT)
      stat(PERF.volRow, 'Volatility (annualised)', `PERF.VOL(${series(PERF.valueReturn, s1 + 1)})`, `PERF.VOL(${series(PERF.benchmarkReturn, s1 + 1)})`, PCT)
      stat(PERF.sharpeRow, 'Sharpe ratio', `PERF.SHARPE(${series(PERF.valueReturn, s1 + 1)},$B$${PERF.riskFreeRow + 1})`, `PERF.SHARPE(${series(PERF.benchmarkReturn, s1 + 1)},$B$${PERF.riskFreeRow + 1})`, RATIO)
      stat(PERF.drawdownRow, 'Maximum drawdown', `PERF.MAXDRAWDOWN(${series(PERF.value)})`, `PERF.MAXDRAWDOWN(${series(PERF.benchmark)})`, PCT)
      stat(PERF.betaRow, 'Beta against the benchmark', `IF(${bench}="","",PERF.BETA(${series(PERF.valueReturn, s1 + 1)},${series(PERF.benchmarkReturn, s1 + 1)}))`, null, RATIO)

      put(f, PERF.tickerRow, 0, text('Ticker (from Portfolio)', 'label', true))
      put(f, PERF.quantityRow, 0, text('Quantity held now', 'label', true))
      const headers: Array<[number, string]> = [[PERF.date, 'Date'], [PERF.value, 'Portfolio value'], [PERF.benchmark, 'Benchmark close'], [PERF.valueReturn, 'Portfolio return'], [PERF.benchmarkReturn, 'Benchmark return']]
      for (const [c, label] of headers) put(f, PERF.seriesHeaderRow, c, header(label, c !== PERF.date))
      put(f, PERF.tickerRow, PERF.firstRaw, text('Raw daily closes (STOCKHISTORY: date, close per ticker; the benchmark last)', 'label', true))
      const ps = quoteSheet(sheetNames.portfolio)
      const firstTickerCol = col(PERF.firstTicker)
      const lastTickerCol = col(PERF.firstTicker + MAX_TICKERS - 1)
      for (let k = 0; k < MAX_TICKERS; k++) {
        const c = PERF.firstTicker + k
        const raw = PERF.firstRaw + 2 * k
        const tickerCell = `${col(c)}$${PERF.tickerRow + 1}`
        const portfolioRow = FIRST_TICKER_ROW + k + 1
        put(f, PERF.tickerRow, c, formula(`${ps}!$${col(P.ticker)}$${portfolioRow}&""`, undefined, true, false, 'link'))
        put(f, PERF.quantityRow, c, formula(`IF(${tickerCell}="",0,N(${ps}!$${col(P.quantity)}$${portfolioRow}))`, HELPER, false, false, 'link'))
        put(f, PERF.seriesHeaderRow, c, formula(tickerCell, undefined, true))
        put(f, PERF.seriesHeaderRow, raw, formula(tickerCell, undefined, true))
        put(f, PERF.firstSeriesRow, raw, formula(`IF(${tickerCell}="","",STOCKHISTORY(${tickerCell},${from},${to},0,0,0,1))`, DATE))
        const dates = `$${col(raw)}$${s1}:$${col(raw)}$${sN}`
        const closes = `$${col(raw + 1)}$${s1}:$${col(raw + 1)}$${sN}`
        for (let row = PERF.firstSeriesRow; row <= LAST_SERIES_ROW; row++) {
          put(f, row, c, formula(`IF(OR($A${row + 1}="",${tickerCell}=""),0,XLOOKUP($A${row + 1},${dates},${closes},NA(),-1))`, HELPER))
          // Formats for the cells the raw STOCKHISTORY result spills into.
          if (row > PERF.firstSeriesRow) {
            put(f, row, raw, { s: styled('formula', DATE) })
            put(f, row, raw + 1, { s: styled('formula', MONEY) })
          }
        }
        put(f, PERF.seriesHeaderRow, raw + 1, { v: 'Close', t: 1, s: styled('note') })
      }
      put(f, PERF.seriesHeaderRow, RAW_BENCHMARK, formula(`${bench}&""`, undefined, true))
      put(f, PERF.seriesHeaderRow, RAW_BENCHMARK + 1, { v: 'Close', t: 1, s: styled('note') })
      put(f, PERF.firstSeriesRow, RAW_BENCHMARK, formula(`IF(${bench}="","",STOCKHISTORY(${bench},${from},${to},0,0,0,1))`, DATE))
      const firstRawDate = col(PERF.firstRaw)
      for (let row = PERF.firstSeriesRow; row <= LAST_SERIES_ROW; row++) {
        const R = row + 1
        const benchDate = `${col(RAW_BENCHMARK)}${R}`
        put(f, row, PERF.date, formula(`IF(${bench}<>"",IF(${benchDate}="","",${benchDate}),IF(${firstRawDate}${R}="","",${firstRawDate}${R}))`, DATE))
        put(f, row, PERF.value, formula(`IF($A${R}="","",SUMPRODUCT($${firstTickerCol}$${PERF.quantityRow + 1}:$${lastTickerCol}$${PERF.quantityRow + 1},${firstTickerCol}${R}:${lastTickerCol}${R}))`, MONEY))
        put(f, row, PERF.benchmark, formula(`IF(OR($A${R}="",${bench}=""),"",${col(RAW_BENCHMARK + 1)}${R})`, MONEY))
        if (row > PERF.firstSeriesRow) {
          // Formats for the cells TA.RETURNS and the benchmark's STOCKHISTORY spill into.
          put(f, row, PERF.valueReturn, { s: styled('formula', PCT) })
          put(f, row, PERF.benchmarkReturn, { s: styled('formula', PCT) })
          put(f, row, RAW_BENCHMARK, { s: styled('formula', DATE) })
          put(f, row, RAW_BENCHMARK + 1, { s: styled('formula', MONEY) })
        }
      }
      put(f, PERF.firstSeriesRow, PERF.valueReturn, formula(`TA.RETURNS(${series(PERF.value)})`, PCT))
      put(f, PERF.firstSeriesRow, PERF.benchmarkReturn, formula(`IF(${bench}="","",TA.RETURNS(${series(PERF.benchmark)}))`, PCT))
    }
    const fWidths: Record<number, number> = { 0: 250, 1: 112, 2: 112, 3: 104, 4: 112 }
    for (let k = 0; k < MAX_TICKERS; k++) fWidths[PERF.firstTicker + k] = 80
    performance = {
      key: 'performance', name: sheetNames.performance, cells: f, widths: fWidths,
      freeze: manual ? { rows: 0, columns: 0 } : { rows: PERF.seriesHeaderRow + 1, columns: 1 }, heights: manual ? {} : { [PERF.seriesHeaderRow]: 36 },
      rowCount: Math.max(400, LAST_SERIES_ROW + 40), columnCount: RAW_BENCHMARK + 6,
    }
    sheets.push(performance)
  }

  // ---------------------------------------------------------------- names
  const pRef = (r1: number, c1: number, r2 = r1, c2 = c1) => `${quoteSheet(sheetNames.portfolio)}!$${col(c1)}$${r1 + 1}${r1 === r2 && c1 === c2 ? '' : `:$${col(c2)}$${r2 + 1}`}`
  const names: PlannedName[] = [
    { key: 'weights', name: `Pf_Weights${suffix}`, ref: pRef(FIRST_TICKER_ROW, P.weight, LAST_TICKER_ROW, P.weight), comment: `Weights of the tickers in ${name} (portfolio tracker; should add to 100%)` },
    { key: 'rows', name: `Pf_Rows${suffix}`, ref: pRef(FIRST_TICKER_ROW, P.cost, LAST_TICKER_ROW, P.weight), comment: `Cost basis to weight of each ticker in ${name} (portfolio tracker)` },
    { key: 'totals', name: `Pf_Totals${suffix}`, ref: pRef(TOTAL_ROW, P.cost, TOTAL_ROW, P.weight), comment: `Totals row of ${name}: cost basis, market value, unrealised and realised P&L, weight (portfolio tracker)` },
    { key: 'value', name: `Pf_MarketValue${suffix}`, ref: pRef(TOTAL_ROW, P.value), comment: `Market value of ${name} (portfolio tracker)` },
    { key: 'oversold', name: `Pf_Oversold${suffix}`, ref: lotRange(H.oversold), comment: `1 on a lot of ${name} that sells more than is held (portfolio tracker)` },
  ]
  if (performance && !manual) {
    const fRef = (row: number, c = 1) => `${quoteSheet(sheetNames.performance)}!$${col(c)}$${row + 1}`
    names.push(
      { key: 'totalReturn', name: `Pf_TotalReturn${suffix}`, ref: fRef(PERF.totalReturnRow), comment: `Total return of ${name} over the last 12 months at current holdings` },
      { key: 'volatility', name: `Pf_Volatility${suffix}`, ref: fRef(PERF.volRow), comment: `Annualised volatility of ${name} (last 12 months, current holdings)` },
      { key: 'sharpe', name: `Pf_Sharpe${suffix}`, ref: fRef(PERF.sharpeRow), comment: `Sharpe ratio of ${name} (last 12 months, current holdings)` },
      { key: 'maxDrawdown', name: `Pf_MaxDrawdown${suffix}`, ref: fRef(PERF.drawdownRow), comment: `Maximum drawdown of ${name} (last 12 months, current holdings)` },
      { key: 'beta', name: `Pf_Beta${suffix}`, ref: fRef(PERF.betaRow), comment: `Beta of ${name} against its benchmark (last 12 months, current holdings)` },
    )
  }

  return {
    sheets,
    names,
    highlights: [
      { sheet: 'holdings', startRow: FIRST_LOT_ROW, endRow: LAST_LOT_ROW, startColumn: H.oversold, endColumn: H.oversold, when: 'nonzero' },
      { sheet: 'portfolio', startRow: CHECK_ROW, endRow: CHECK_ROW, startColumn: 1, endColumn: 1, when: 'false' },
    ],
    sideList: { startRow: FIRST_LOT_ROW, endRow: LAST_LOT_ROW, column: H.side, values: ['Buy', 'Sell'] },
    table: { startRow: HOLDINGS_HEADER_ROW, endRow: LAST_LOT_ROW, startColumn: H.date, endColumn: H.note, header: [...INPUT_HEADERS] },
    chart: {
      categories: { startRow: PORTFOLIO_HEADER_ROW, endRow: LAST_TICKER_ROW, column: P.ticker },
      values: { startRow: PORTFOLIO_HEADER_ROW, endRow: LAST_TICKER_ROW, column: P.value },
      anchor: { row: PORTFOLIO_HEADER_ROW, column: CHART_COLUMN },
    },
    activeSheet: 'portfolio',
  }
}

/** The stems of the names a portfolio writes (for finding a free suffix). */
export const NAME_STEMS = ['Pf_Weights', 'Pf_Rows', 'Pf_Totals', 'Pf_MarketValue', 'Pf_Oversold', 'Pf_TotalReturn', 'Pf_Volatility', 'Pf_Sharpe', 'Pf_MaxDrawdown', 'Pf_Beta']
