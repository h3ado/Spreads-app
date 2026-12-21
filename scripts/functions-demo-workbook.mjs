/**
 * Writes examples/workbooks/functions-demo.xlsx: a tour of the finance functions, to open in
 * Spreads and play with (change a blue input and everything follows).
 *
 *   Stock indicators   a year of made-up daily prices for a stock and an index, with TA.* columns
 *                      (returns, SMA, EMA, RSI, Bollinger, MACD, drawdown) and a PERF.* risk block
 *   Options            Black-Scholes price, Greeks, implied volatility, put-call parity
 *   Loans & cash flows PMT/IPMT/PPMT schedule, NPV, IRR, XIRR, MIRR, payback, CAGR, WACC, CAPM
 *   Bonds              PRICE, YIELD, DURATION, MDURATION, convexity, accrued interest, day counts
 *
 * TA.*, PERF.*, BS.*, CAGR, PAYBACK, WACC, CAPM, BOND.CONVEXITY and DAYCOUNT are Spreads' own
 * functions: Excel shows #NAME? for them. The prices are generated (fixed seed), not market data.
 * Usage: node scripts/functions-demo-workbook.mjs [output.xlsx]
 */
import { mkdirSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import ExcelJS from 'exceljs'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const out = resolve(process.argv[2] ?? join(root, 'examples', 'workbooks', 'functions-demo.xlsx'))
mkdirSync(dirname(out), { recursive: true })

const wb = new ExcelJS.Workbook()
wb.creator = 'Spreads'
wb.calcProperties.fullCalcOnLoad = true

const BLUE = { argb: 'FF0000FF' }
const HEAD_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDDEBF7' } }
const SECTION_FILL = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1F4E78' } }
const f = (formula) => ({ formula: formula.replace(/^=/, '') })

function title(ws, ref, text, sub) {
  ws.getCell(ref).value = text
  ws.getCell(ref).font = { bold: true, size: 16 }
  ws.getRow(ws.getCell(ref).row).height = 26
  if (sub) {
    const row = ws.getCell(ref).row + 1
    const cell = ws.getCell(row, ws.getCell(ref).col)
    cell.value = sub
    cell.font = { italic: true, color: { argb: 'FF595959' } }
  }
}
function section(ws, row, col, text, width = 3) {
  for (let c = col; c < col + width; c++) ws.getCell(row, c).fill = SECTION_FILL
  const cell = ws.getCell(row, col)
  cell.value = text
  cell.font = { bold: true, color: { argb: 'FFFFFFFF' } }
}
function header(ws, row, col, titles) {
  titles.forEach((t, i) => {
    const cell = ws.getCell(row, col + i)
    cell.value = t
    cell.font = { bold: true }
    cell.fill = HEAD_FILL
    cell.alignment = { wrapText: true, vertical: 'middle' }
  })
}
/** label | value-or-formula | note rows; inputs are blue. */
function rows(ws, startRow, col, items) {
  items.forEach(([label, value, note, fmt, input], i) => {
    const r = startRow + i
    ws.getCell(r, col).value = label
    const v = ws.getCell(r, col + 1)
    v.value = typeof value === 'string' && value.startsWith('=') ? f(value) : value
    if (fmt) v.numFmt = fmt
    if (input) v.font = { color: BLUE }
    if (note) {
      ws.getCell(r, col + 2).value = note
      ws.getCell(r, col + 2).font = { color: { argb: 'FF595959' } }
    }
  })
  return startRow + items.length
}

// ------------------------------------------------------------------ made-up prices (fixed seed)
let seed = 20261221
const rand = () => ((seed = (seed * 1664525 + 1013904223) >>> 0) / 2 ** 32)
const gauss = () => {
  const u = Math.max(rand(), 1e-12)
  return Math.sqrt(-2 * Math.log(u)) * Math.cos(2 * Math.PI * rand())
}
const days = []
for (let d = new Date(Date.UTC(2025, 11, 31)); days.length < 252; ) {
  d = new Date(d.getTime() + 86_400_000)
  if (d.getUTCDay() !== 0 && d.getUTCDay() !== 6) days.push(d)
}
let stock = 150
let index = 5000
const prices = days.map((date, i) => {
  if (i > 0) {
    const market = 0.0004 + 0.011 * gauss()
    index *= Math.exp(market)
    stock *= Math.exp(0.0002 + 1.2 * market + 0.012 * gauss() + (i > 120 && i < 150 ? -0.004 : 0))
  }
  return { date, close: Math.round(stock * 100) / 100, index: Math.round(index * 100) / 100 }
})

// ------------------------------------------------------------------ Stock indicators
{
  const ws = wb.addWorksheet('Stock indicators', { views: [{ state: 'frozen', ySplit: 5, xSplit: 1 }] })
  title(ws, 'A1', 'Technical indicators and risk', 'Made-up daily prices for 2026 (not market data). TA.* fill a column each; PERF.* in the box on the right.')
  const first = 6
  const last = first + prices.length - 1
  const col = (c) => `${c}${first}:${c}${last}`
  header(ws, 5, 1, ['Date', 'Close', 'Index', 'Daily return', 'SMA 20', 'EMA 20', 'RSI 14', 'Bollinger mid', 'Upper', 'Lower', 'MACD', 'Signal', 'Histogram', 'Drawdown', 'Index return'])
  ws.getRow(5).height = 30
  prices.forEach((p, i) => {
    const r = first + i
    ws.getCell(r, 1).value = p.date
    ws.getCell(r, 1).numFmt = 'yyyy-mm-dd'
    ws.getCell(r, 2).value = p.close
    ws.getCell(r, 3).value = p.index
  })
  // One formula at the top of each column; Spreads spills it down the whole year. IFERROR blanks the
  // warm-up rows (#N/A until there are enough prices for the window).
  ws.getCell(`D${first}`).value = f(`=IFERROR(TA.RETURNS(${col('B')}),"")`)
  ws.getCell(`E${first}`).value = f(`=IFERROR(TA.SMA(${col('B')},$S$8),"")`)
  ws.getCell(`F${first}`).value = f(`=IFERROR(TA.EMA(${col('B')},$S$8),"")`)
  ws.getCell(`G${first}`).value = f(`=IFERROR(TA.RSI(${col('B')},$S$9),"")`)
  ws.getCell(`H${first}`).value = f(`=IFERROR(TA.BOLLINGER(${col('B')},$S$8,$S$10),"")`)
  ws.getCell(`K${first}`).value = f(`=IFERROR(TA.MACD(${col('B')}),"")`)
  ws.getCell(`N${first}`).value = f(`=PERF.DRAWDOWN(${col('B')})`)
  ws.getCell(`O${first}`).value = f(`=IFERROR(TA.RETURNS(${col('C')}),"")`)
  for (let r = first; r <= last; r++) {
    for (const c of ['B', 'C', 'E', 'F', 'H', 'I', 'J']) ws.getCell(`${c}${r}`).numFmt = '#,##0.00'
    for (const c of ['D', 'N', 'O']) ws.getCell(`${c}${r}`).numFmt = '0.00%'
    ws.getCell(`G${r}`).numFmt = '0.0'
    for (const c of ['K', 'L', 'M']) ws.getCell(`${c}${r}`).numFmt = '0.000'
    ws.getCell(`B${r}`).font = { color: BLUE }
    ws.getCell(`C${r}`).font = { color: BLUE }
  }
  ws.getColumn('A').width = 12
  for (const c of 'BCDEFGHIJKLMNO') ws.getColumn(c).width = 11

  section(ws, 5, 18, 'Inputs', 3)
  rows(ws, 6, 18, [
    ['Risk-free rate (yearly)', 0.04, 'used by Sharpe', '0.0%', true],
    ['Trading days per year', 252, 'annualises volatility, Sharpe, Sortino', '0', true],
    ['Moving-average window', 20, 'SMA, EMA and Bollinger', '0', true],
    ['RSI period', 14, 'Wilder smoothing', '0', true],
    ['Bollinger width (std devs)', 2, '', '0.0', true],
  ])
  section(ws, 12, 18, 'Performance and risk (PERF.*)', 3)
  const ret = `D${first + 1}:D${last}`
  const iret = `O${first + 1}:O${last}`
  rows(ws, 13, 18, [
    ['Total return', `=B${last}/B${first}-1`, 'last close / first close - 1', '0.0%'],
    ['CAGR', `=CAGR(B${first},B${last},(A${last}-A${first})/365)`, 'CAGR(begin, end, years)', '0.0%'],
    ['Volatility (annualised)', `=PERF.VOL(${ret},S7)`, 'PERF.VOL(returns, per_year)', '0.0%'],
    ['Sharpe ratio', `=PERF.SHARPE(${ret},S6,S7)`, 'PERF.SHARPE(returns, risk_free, per_year)', '0.00'],
    ['Sortino ratio', `=PERF.SORTINO(${ret},0,S7)`, 'only downside moves count as risk', '0.00'],
    ['Max drawdown', `=PERF.MAXDRAWDOWN(${col('B')})`, 'worst fall from a peak', '0.0%'],
    ['Beta vs index', `=PERF.BETA(${ret},${iret})`, 'PERF.BETA(stock returns, index returns)', '0.00'],
    ['1-day VaR 95% (historical)', `=PERF.VAR(${ret},0.95,"hist")`, 'loss not exceeded on 95% of days', '0.00%'],
    ['1-day VaR 95% (normal)', `=PERF.VAR(${ret},0.95,"normal")`, 'same, assuming a bell curve', '0.00%'],
    ['1-day CVaR 95%', `=PERF.CVAR(${ret},0.95)`, 'average loss on the worst 5% of days', '0.00%'],
    ['Latest RSI', `=INDEX(G${first}:G${last},ROWS(G${first}:G${last}))`, 'above 70 often read as overbought, below 30 oversold', '0.0'],
    ['Close vs SMA', `=IF(B${last}>INDEX(E${first}:E${last},ROWS(E${first}:E${last})),"above","below")`, 'trend check on the last day', ''],
  ])
  section(ws, 26, 18, 'Try this', 3)
  ws.getCell('R27').value = 'Change the window in S8 to 50: SMA, EMA and the bands redraw.'
  ws.getCell('R28').value = 'Select A5:B257 and Insert › Chart › Line to see the price; add E and F for the averages.'
  ws.getColumn('R').width = 28
  ws.getColumn('S').width = 12
  ws.getColumn('T').width = 44
}

// ------------------------------------------------------------------ Options
{
  const ws = wb.addWorksheet('Options')
  title(ws, 'A1', 'Option pricing (Black-Scholes)', 'European options. Change the blue inputs.')
  section(ws, 4, 1, 'Inputs')
  rows(ws, 5, 1, [
    ['Spot price', 100, 'price of the stock today', '#,##0.00', true],
    ['Strike', 105, '', '#,##0.00', true],
    ['Years to expiry', 0.5, '0.5 = six months', '0.00', true],
    ['Volatility', 0.25, 'yearly', '0.0%', true],
    ['Risk-free rate', 0.04, 'yearly, continuous', '0.00%', true],
    ['Dividend yield', 0.01, 'yearly, continuous', '0.00%', true],
  ])
  const args = 'B5,B6,B7,B8,B9,B10'
  header(ws, 12, 1, ['', 'Call', 'Put', 'What it means'])
  const greeks = [
    ['Price', 'BS.PRICE', 'fair value of the option', '#,##0.00'],
    ['Delta', 'BS.DELTA', 'price change per $1 move in the stock', '0.000'],
    ['Gamma', 'BS.GAMMA', 'change in delta per $1 move', '0.0000'],
    ['Vega', 'BS.VEGA', 'price change per 1 point of volatility', '0.000'],
    ['Theta (per day)', 'BS.THETA', 'value lost per calendar day', '0.000'],
    ['Rho', 'BS.RHO', 'price change per 1% in interest rates', '0.000'],
  ]
  greeks.forEach(([label, fn, note, fmt], i) => {
    const r = 13 + i
    ws.getCell(r, 1).value = label
    const extra = fn === 'BS.THETA' ? ',365' : ''
    ws.getCell(r, 2).value = f(`=${fn}("call",${args}${extra})`)
    ws.getCell(r, 3).value = f(`=${fn}("put",${args}${extra})`)
    ws.getCell(r, 2).numFmt = fmt
    ws.getCell(r, 3).numFmt = fmt
    ws.getCell(r, 4).value = note
  })
  section(ws, 20, 1, 'Checks')
  rows(ws, 21, 1, [
    ['Put-call parity gap', '=(B13-C13)-(B5*EXP(-B10*B7)-B6*EXP(-B9*B7))', 'call - put = S·e^(-qT) - K·e^(-rT), so this is ~0', '0.0E+0'],
    ['Market price of the call', 6, 'type a quoted price', '#,##0.00', true],
    ['Implied volatility', '=BS.IMPLIEDVOL("call",B22,B5,B6,B7,B9,B10)', 'the volatility that gives that price', '0.00%'],
  ])
  ws.getColumn('A').width = 26
  ws.getColumn('B').width = 13
  ws.getColumn('C').width = 13
  ws.getColumn('D').width = 46
}

// ------------------------------------------------------------------ Loans & cash flows
{
  const ws = wb.addWorksheet('Loans & cash flows')
  title(ws, 'A1', 'Loans, investments and cost of capital')
  section(ws, 3, 1, 'Car loan')
  rows(ws, 4, 1, [
    ['Amount', 30000, '', '#,##0', true],
    ['Yearly rate', 0.069, '', '0.00%', true],
    ['Months', 60, '', '0', true],
    ['Monthly payment', '=-PMT(B5/12,B6,B4)', 'PMT(rate, periods, amount)', '#,##0.00'],
    ['Total interest', '=B7*B6-B4', '', '#,##0.00'],
  ])
  header(ws, 10, 1, ['Month', 'Interest', 'Principal', 'Balance'])
  for (let m = 1; m <= 12; m++) {
    const r = 10 + m
    ws.getCell(r, 1).value = m
    ws.getCell(r, 2).value = f(`=-IPMT($B$5/12,A${r},$B$6,$B$4)`)
    ws.getCell(r, 3).value = f(`=-PPMT($B$5/12,A${r},$B$6,$B$4)`)
    ws.getCell(r, 4).value = f(m === 1 ? `=$B$4-C${r}` : `=D${r - 1}-C${r}`)
    for (const c of [2, 3, 4]) ws.getCell(r, c).numFmt = '#,##0.00'
  }
  ws.getCell('A23').value = 'First 12 months shown (IPMT and PPMT split each payment).'
  ws.getCell('A23').font = { italic: true, color: { argb: 'FF595959' } }

  section(ws, 3, 6, 'An investment', 4)
  header(ws, 4, 6, ['Date', 'Cash flow'])
  const flows = [['2026-01-15', -50000], ['2026-07-01', 8000], ['2027-03-10', 15000], ['2028-01-20', 18000], ['2029-06-30', 22000]]
  flows.forEach(([d, v], i) => {
    ws.getCell(5 + i, 6).value = new Date(`${d}T00:00:00Z`)
    ws.getCell(5 + i, 6).numFmt = 'yyyy-mm-dd'
    ws.getCell(5 + i, 7).value = v
    ws.getCell(5 + i, 7).numFmt = '#,##0'
    ws.getCell(5 + i, 7).font = { color: BLUE }
  })
  rows(ws, 11, 6, [
    ['Discount rate', 0.08, '', '0.0%', true],
    ['XNPV (exact dates)', '=XNPV(G11,G5:G9,F5:F9)', 'value today at 8%', '#,##0'],
    ['XIRR (exact dates)', '=XIRR(G5:G9,F5:F9)', 'yearly return', '0.00%'],
    ['NPV (yearly steps)', '=NPV(G11,G6:G9)+G5', 'treats flows as one year apart', '#,##0'],
    ['IRR (yearly steps)', '=IRR(G5:G9)', '', '0.00%'],
    ['MIRR', '=MIRR(G5:G9,G11,0.05)', 'reinvests at 5%', '0.00%'],
    ['Payback (periods)', '=PAYBACK(G5:G9)', 'when cumulative cash turns positive', '0.00'],
    ['Discounted payback', '=DISCOUNTED.PAYBACK(G5:G9,G11)', '', '0.00'],
    ['Growth 100 → 180 over 5 years', '=CAGR(100,180,5)', 'CAGR(begin, end, years)', '0.00%'],
  ])

  section(ws, 22, 6, 'Cost of capital', 4)
  rows(ws, 23, 6, [
    ['Risk-free rate', 0.04, '', '0.00%', true],
    ['Beta', 1.2, '', '0.00', true],
    ['Market risk premium', 0.055, '', '0.00%', true],
    ['Cost of equity (CAPM)', '=CAPM(G23,G24,G25)', 'risk-free + beta × premium', '0.00%'],
    ['Equity value', 800, '', '#,##0', true],
    ['Debt value', 200, '', '#,##0', true],
    ['Cost of debt', 0.06, '', '0.00%', true],
    ['Tax rate', 0.25, '', '0%', true],
    ['WACC', '=WACC(G27,G28,G26,G29,G30)', 'weighted average cost of capital', '0.00%'],
  ])
  ws.getColumn('A').width = 18
  for (const c of 'BCD') ws.getColumn(c).width = 13
  ws.getColumn('F').width = 28
  ws.getColumn('G').width = 13
  ws.getColumn('H').width = 34
}

// ------------------------------------------------------------------ Bonds
{
  const ws = wb.addWorksheet('Bonds')
  title(ws, 'A1', 'Bond maths', 'A 10-year bond paying a 4.5% coupon twice a year.')
  section(ws, 4, 1, 'Inputs')
  rows(ws, 5, 1, [
    ['Settlement', new Date('2026-03-15T00:00:00Z'), 'when you buy it', 'yyyy-mm-dd', true],
    ['Maturity', new Date('2036-02-15T00:00:00Z'), '', 'yyyy-mm-dd', true],
    ['Coupon', 0.045, 'yearly', '0.000%', true],
    ['Yield', 0.05, 'yearly', '0.000%', true],
    ['Coupons per year', 2, '', '0', true],
    ['Day-count basis', 0, '0 = 30/360 US', '0', true],
  ])
  section(ws, 12, 1, 'Results')
  rows(ws, 13, 1, [
    ['Clean price (per 100)', '=PRICE(B5,B6,B7,B8,100,B9,B10)', 'below 100 because the yield is above the coupon', '0.0000'],
    ['Yield back from the price', '=YIELD(B5,B6,B7,B13,100,B9,B10)', 'should equal B8', '0.000%'],
    ['Accrued interest', '=ACCRINT(COUPPCD(B5,B6,B9,B10),COUPNCD(B5,B6,B9,B10),B5,B7,100,B9,B10)', 'coupon earned since the last payment', '0.0000'],
    ['Dirty price', '=B13+B15', 'what you actually pay', '0.0000'],
    ['Macaulay duration (years)', '=DURATION(B5,B6,B7,B8,B9,B10)', 'average time to the cash flows', '0.00'],
    ['Modified duration', '=MDURATION(B5,B6,B7,B8,B9,B10)', '% price change per 1% yield move', '0.00'],
    ['Convexity', '=BOND.CONVEXITY(B5,B6,B7,B8,B9,B10)', 'how duration itself changes', '0.00'],
    ['Price if yield +1%', '=PRICE(B5,B6,B7,B8+0.01,100,B9,B10)', 'exact', '0.0000'],
    ['Estimate from duration + convexity', '=B13*(1-B18*0.01+0.5*B19*0.01^2)', 'close to the exact figure above', '0.0000'],
    ['Coupons left', '=COUPNUM(B5,B6,B9,B10)', '', '0'],
    ['Next coupon date', '=COUPNCD(B5,B6,B9,B10)', '', 'yyyy-mm-dd'],
  ])
  section(ws, 25, 1, 'Day-count conventions (B5 → B6)')
  rows(ws, 26, 1, [
    ['30/360 US', '=DAYCOUNT(B5,B6,"30/360")', 'days counted', '#,##0'],
    ['ACT/360', '=DAYCOUNT(B5,B6,"ACT/360")', '', '#,##0'],
    ['ACT/365F', '=DAYCOUNT(B5,B6,"ACT/365F")', '', '#,##0'],
    ['Year fraction ACT/ACT', '=YEARFRAC(B5,B6,1)', '', '0.0000'],
  ])
  ws.getColumn('A').width = 32
  ws.getColumn('B').width = 14
  ws.getColumn('C').width = 46
}

await wb.xlsx.writeFile(out)
console.log(out)
