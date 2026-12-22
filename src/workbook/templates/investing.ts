/**
 * Templates for the gallery's Investing group, built in code with sheet-builder.ts: stock
 * analysis, option pricer, bond calculator, portfolio risk and return, retirement planner,
 * portfolio rebalancing, trading journal and dividend planner. Pure.
 *
 * They use this app's own finance functions where those do the job (TA.*, PERF.*, BS.*,
 * BOND.CONVEXITY: Excel has none of them and shows #NAME?), and say so on the sheet. Nothing
 * here fetches data: every price and return is a made-up series from a fixed seed.
 */
import type { IWorkbookData } from '@univerjs/presets'
import type { GeneralTemplate } from './general'
import {
  BAD, book, type Cell, colorScale, DATE, dateIn, dateOut, DEC, formulaIs, GOOD, HEAD, header, INPUT, KPI, LABEL, money, NOTE, NUM, numberIs, PCT1, pctIn, SECTION, sheet, SUB, TITLE, TOTAL, WARN,
} from './sheet-builder'
import { chart } from './template-charts'

const PCT2 = { n: { pattern: '0.00%' } }
const GAIN = { cl: { rgb: '#006100' } }
const LOSS = { cl: { rgb: '#9C0006' } }
const APP_FUNCTIONS = 'functions of this app: Excel does not have them.'

/** A repeatable stream of numbers from 0 to 1 (mulberry32), so sample data never changes. */
function random(seed: number): () => number {
  let a = seed >>> 0
  return () => {
    a = (a + 0x6d2b79f5) >>> 0
    let t = Math.imul(a ^ (a >>> 15), 1 | a)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}

/** Roughly bell-shaped noise around 0 with a spread of about 1. */
const noise = (next: () => number): number => (next() + next() + next() + next() - 2) * 1.7

/** Day serial numbers: 2026-01-01 is 46023 (a Thursday). */
const JAN1_2026 = 46023

/** `count` weekdays from a Monday. */
function weekdays(monday: number, count: number): number[] {
  const days: number[] = []
  for (let d = monday; days.length < count; d++) if ((d - monday) % 7 < 5) days.push(d)
  return days
}

// ---------------------------------------------------------------- Stock analysis

function stockAnalysis(): Partial<IWorkbookData> {
  const ID = 'stock'
  const FIRST = 14
  const DAYS = 120
  const LAST = FIRST + DAYS - 1
  const closes = `B${FIRST}:B${LAST}`
  const count = `COUNT(${closes})`
  const cells: Record<string, Cell> = {
    A1: { v: 'Stock Analysis', s: TITLE },
    A2: { v: `Paste your own closing prices over column B (the sample is made up). Averages, bands, RSI and risk use ${APP_FUNCTIONS}`, s: SUB },
    A4: { v: 'Fast average (days)', s: LABEL }, B4: { v: 20, s: INPUT },
    A5: { v: 'Slow average (days)', s: LABEL }, B5: { v: 50, s: INPUT },
    A6: { v: 'RSI period (days)', s: LABEL }, B6: { v: 14, s: INPUT },
    A7: { v: 'Band width (std devs)', s: LABEL }, B7: { v: 2, s: INPUT },
    A8: { v: 'Risk-free rate (yearly)', s: LABEL }, B8: { v: 0.04, s: pctIn('0.0%') },

    D4: { v: 'Last close', s: KPI }, F4: { f: `=INDEX(${closes},${count})`, s: { ...KPI, ...DEC } },
    D5: { v: 'Change over the period', s: LABEL }, F5: { f: `=F4/B${FIRST}-1`, s: PCT1 },
    D6: { v: 'Volatility (yearly)', s: LABEL }, F6: { f: `=PERF.VOL(I${FIRST + 1}:I${LAST})`, s: PCT1 },
    D7: { v: 'Sharpe ratio', s: LABEL }, F7: { f: `=PERF.SHARPE(I${FIRST + 1}:I${LAST},B8)`, s: DEC },
    D8: { v: 'Deepest fall from a peak', s: LABEL }, F8: { f: `=PERF.MAXDRAWDOWN(${closes})`, s: PCT1 },
    D9: { v: 'RSI now', s: LABEL }, F9: { f: `=IFERROR(ROUND(INDEX(H${FIRST}:H${LAST},${count}),1),"")` },
    D10: { v: 'RSI says', s: LABEL }, F10: { f: '=IF(F9="","",IF(F9>70,"Overbought",IF(F9<30,"Oversold","Neutral")))', s: LABEL },
    D11: { v: 'Trend', s: LABEL }, F11: { f: `=IFERROR(IF(F4>INDEX(D${FIRST}:D${LAST},${count}),"Above the slow average","Below the slow average"),"")`, s: LABEL },
  }
  header(cells, FIRST - 1, ['Date', 'Close', 'Fast average', 'Slow average', 'Middle band', 'Upper band', 'Lower band', 'RSI', 'Return', 'Fall from peak'])
  const next = random(3)
  let price = 84
  weekdays(JAN1_2026 + 4, DAYS).forEach((day, i) => {
    const r = FIRST + i
    price = Math.max(5, price * (1 + 0.0011 + 0.016 * noise(next)))
    cells[`A${r}`] = { v: day, s: dateOut }
    cells[`B${r}`] = { v: Math.round(price * 100) / 100, s: { ...INPUT, ...DEC } }
    // The first day has no day before it.
    if (i > 0) cells[`I${r}`] = { f: `=IF(OR(B${r}="",B${r - 1}=""),"",B${r}/B${r - 1}-1)`, s: PCT2 }
  })
  // One formula each, spilling down the column: the warm-up rows are left blank.
  cells[`C${FIRST}`] = { f: `=IFERROR(TA.SMA(${closes},B4),"")`, s: DEC }
  cells[`D${FIRST}`] = { f: `=IFERROR(TA.SMA(${closes},B5),"")`, s: DEC }
  cells[`E${FIRST}`] = { f: `=IFERROR(TA.BOLLINGER(${closes},B4,B7),"")`, s: DEC }
  cells[`H${FIRST}`] = { f: `=IFERROR(TA.RSI(${closes},B6),"")`, s: { n: { pattern: '0.0' } } }
  cells[`J${FIRST}`] = { f: `=IFERROR(PERF.DRAWDOWN(${closes}),"")`, s: PCT1 }
  for (let r = FIRST + 1; r <= LAST; r++) {
    for (const c of 'CDEFG') cells[`${c}${r}`] = { s: DEC }
    cells[`H${r}`] = { s: { n: { pattern: '0.0' } } }
    cells[`J${r}`] = { s: PCT1 }
  }
  for (const c of 'FG') cells[`${c}${FIRST}`] = { s: DEC }
  return book('Stock Analysis', [sheet(ID, 'Analysis', cells, { 0: 170, 1: 90, 2: 100, 3: 100, 4: 100, 5: 100, 6: 100, 7: 70, 8: 80, 9: 110, 10: 24 }, { rows: FIRST - 1, columns: 0 }, {
    // Formula rules, not number rules: the blank warm-up rows must stay uncoloured.
    formats: [formulaIs(`H${FIRST}:H${LAST}`, `=AND(ISNUMBER(H${FIRST}),H${FIRST}>70)`, BAD), formulaIs(`H${FIRST}:H${LAST}`, `=AND(ISNUMBER(H${FIRST}),H${FIRST}<30)`, GOOD)],
    drawings: [
      chart(ID, 'stock-price', 'line', `A${FIRST - 1}:D${LAST}`, 'Close with its fast and slow averages', { at: 'L3', width: 640, height: 320 },
        'Line chart of the closing price with the fast and the slow moving average over 120 trading days.', { headers: true, categories: true }),
      chart(ID, 'stock-rsi', 'line', `H${FIRST - 1}:H${LAST}`, 'RSI (above 70 overbought, below 30 oversold)', { at: 'L17', width: 640, height: 240 },
        'Line chart of the relative strength index over the same days.', { headers: true, categories: false }),
    ],
  })])
}

// ---------------------------------------------------------------- Option pricer

function optionPricer(): Partial<IWorkbookData> {
  const ID = 'options'
  const args = (spot: string, vol = '$B$8') => `$B$4,${spot},$B$6,$B$12,${vol},$B$9,$B$10`
  const cells: Record<string, Cell> = {
    A1: { v: 'Option Pricer', s: TITLE },
    A2: { v: `Black-Scholes price and Greeks of a European call or put, with what it pays at expiry. BS.* are ${APP_FUNCTIONS}`, s: SUB },
    A4: { v: 'Call or put', s: LABEL }, B4: { v: 'call', s: INPUT },
    A5: { v: 'Stock price', s: LABEL }, B5: { v: 100, s: money(INPUT) },
    A6: { v: 'Strike', s: LABEL }, B6: { v: 105, s: money(INPUT) },
    A7: { v: 'Days to expiry', s: LABEL }, B7: { v: 45, s: INPUT },
    A8: { v: 'Volatility (yearly)', s: LABEL }, B8: { v: 0.25, s: pctIn('0.0%') },
    A9: { v: 'Risk-free rate', s: LABEL }, B9: { v: 0.045, s: pctIn('0.0%') },
    A10: { v: 'Dividend yield', s: LABEL }, B10: { v: 0, s: pctIn('0.0%') },
    A11: { v: 'Contracts (100 shares each)', s: LABEL }, B11: { v: 1, s: INPUT },
    A12: { v: 'Years to expiry', s: NOTE }, B12: { f: '=B7/365', s: { n: { pattern: '0.000' } } },
    A14: { v: 'Price the market asks', s: LABEL }, B14: { v: 3.1, s: money(INPUT) },
    A15: { v: 'Volatility that price implies', s: LABEL }, B15: { f: '=IFERROR(BS.IMPLIEDVOL(B4,B14,B5,B6,B12,B9,B10),"No volatility gives that price")', s: PCT1 },

    D4: { v: 'Option price (per share)', s: KPI }, F4: { f: `=BS.PRICE(${args('$B$5')})`, s: money(KPI) },
    D5: { v: 'Cost of the position', s: LABEL }, F5: { f: '=F4*100*B11', s: money() },
    D6: { v: 'Worth if exercised now', s: LABEL }, F6: { f: '=MAX(0,IF(B4="call",B5-B6,B6-B5))', s: money() },
    D7: { v: 'Paid for time and volatility', s: LABEL }, F7: { f: '=F4-F6', s: money() },
    D8: { v: 'Break-even stock price at expiry', s: LABEL }, F8: { f: '=IF(B4="call",B6+F4,B6-F4)', s: money() },
    D9: { v: 'Chance of finishing in the money', s: LABEL }, F9: { f: '=LET(d,(LN(B5/B6)+(B9-B10-B8^2/2)*B12)/(B8*SQRT(B12)),IF(B4="call",NORM.S.DIST(d,TRUE),NORM.S.DIST(-d,TRUE)))', s: PCT1 },
    D11: { v: 'Delta (per 1 of stock price)', s: LABEL }, F11: { f: `=BS.DELTA(${args('$B$5')})`, s: { n: { pattern: '0.000' } } },
    D12: { v: 'Gamma (change in delta)', s: LABEL }, F12: { f: `=BS.GAMMA(${args('$B$5')})`, s: { n: { pattern: '0.0000' } } },
    D13: { v: 'Vega (per 1 point of volatility)', s: LABEL }, F13: { f: `=BS.VEGA(${args('$B$5')})`, s: { n: { pattern: '0.000' } } },
    D14: { v: 'Theta (per day)', s: LABEL }, F14: { f: `=BS.THETA(${args('$B$5')},365)`, s: { n: { pattern: '0.000' } } },
    D15: { v: 'Rho (per 1 point of interest)', s: LABEL }, F15: { f: `=BS.RHO(${args('$B$5')})`, s: { n: { pattern: '0.000' } } },
  }
  header(cells, 18, ['Stock price at expiry', 'Option pays', 'Profit per share', 'Profit on the position', 'Option value today at that price'])
  for (let i = 0; i < 21; i++) {
    const r = 19 + i
    // From 70% to 130% of the stock price, in steps of 3%.
    cells[`A${r}`] = { f: i === 0 ? '=ROUND($B$5*0.7,2)' : `=ROUND(A${r - 1}+$B$5*0.03,2)`, s: money() }
    cells[`B${r}`] = { f: `=MAX(0,IF($B$4="call",A${r}-$B$6,$B$6-A${r}))`, s: money() }
    cells[`C${r}`] = { f: `=B${r}-$F$4`, s: money() }
    cells[`D${r}`] = { f: `=C${r}*100*$B$11`, s: money() }
    cells[`E${r}`] = { f: `=BS.PRICE(${args(`A${r}`)})`, s: money() }
  }
  header(cells, 42, ['If volatility were', 'Option price', 'Delta'])
  ;[0.1, 0.15, 0.2, 0.25, 0.3, 0.4, 0.5, 0.6].forEach((vol, i) => {
    const r = 43 + i
    cells[`A${r}`] = { v: vol, s: { n: { pattern: '0%' }, ht: 1 } }
    cells[`B${r}`] = { f: `=BS.PRICE(${args('$B$5', `A${r}`)})`, s: money() }
    cells[`C${r}`] = { f: `=BS.DELTA(${args('$B$5', `A${r}`)})`, s: { n: { pattern: '0.000' } } }
  })
  return book('Option Pricer', [sheet(ID, 'Option', cells, { 0: 230, 1: 130, 2: 130, 3: 250, 4: 230, 5: 130, 6: 24 }, undefined, {
    lists: [['B4', ['call', 'put']]],
    formats: [numberIs('C19:D39', 'lessThan', 0, LOSS), numberIs('C19:D39', 'greaterThan', 0, GAIN)],
    drawings: [chart(ID, 'option-payoff', 'line', 'A18:C39', 'At expiry: what the option pays and your profit', { at: 'H3', width: 600, height: 340 },
      'Line chart of the option payoff and the profit per share at expiry, for stock prices from 70% to 130% of today\'s.', { headers: true, categories: true })],
  })])
}

// ---------------------------------------------------------------- Bond calculator

function bondCalculator(): Partial<IWorkbookData> {
  const ID = 'bond'
  const bond = (yld: string) => `$B$4,$B$5,$B$6,${yld},100,$B$9,$B$10`
  const cells: Record<string, Cell> = {
    A1: { v: 'Bond Calculator', s: TITLE },
    A2: { v: 'Price a bond from its yield (or its yield from a price), and see how the price moves when yields change.', s: SUB },
    // 2026-01-15 and 2036-01-15.
    A4: { v: 'Settlement date', s: LABEL }, B4: { v: 46037, s: dateIn },
    A5: { v: 'Maturity date', s: LABEL }, B5: { v: 49689, s: dateIn },
    A6: { v: 'Coupon rate (yearly)', s: LABEL }, B6: { v: 0.045, s: pctIn('0.00%') },
    A7: { v: 'Yield to maturity', s: LABEL }, B7: { v: 0.052, s: pctIn('0.00%') },
    A8: { v: 'Face value you hold', s: LABEL }, B8: { v: 10000, s: money(INPUT) },
    A9: { v: 'Coupons a year (1, 2 or 4)', s: LABEL }, B9: { v: 2, s: INPUT },
    A10: { v: 'Day count (0 = 30/360, 1 = actual)', s: LABEL }, B10: { v: 0, s: INPUT },
    A12: { v: 'A price you are quoted (per 100)', s: LABEL }, B12: { v: 96.5, s: money(INPUT) },
    A13: { v: 'Yield at that price', s: LABEL }, B13: { f: '=IFERROR(YIELD(B4,B5,B6,B12,100,B9,B10),"")', s: PCT2 },

    D4: { v: 'Price per 100 of face value', s: KPI }, F4: { f: `=PRICE(${bond('$B$7')})`, s: { ...KPI, n: { pattern: '0.000' } } },
    D5: { v: 'Value of your holding', s: LABEL }, F5: { f: '=F4/100*B8', s: money() },
    D6: { v: 'Coupon income a year', s: LABEL }, F6: { f: '=B6*B8', s: money() },
    D7: { v: 'Current yield (coupon over price)', s: LABEL }, F7: { f: '=B6*100/F4', s: PCT2 },
    D8: { v: 'Coupons still to come', s: LABEL }, F8: { f: '=COUPNUM(B4,B5,B9,B10)' },
    D9: { v: 'Duration (years)', s: LABEL }, F9: { f: '=DURATION(B4,B5,B6,B7,B9,B10)', s: DEC },
    D10: { v: 'Modified duration', s: LABEL }, F10: { f: '=MDURATION(B4,B5,B6,B7,B9,B10)', s: DEC },
    D11: { v: 'Convexity', s: LABEL }, F11: { f: '=BOND.CONVEXITY(B4,B5,B6,B7,B9,B10)', s: DEC },
    D12: { v: 'Holding gains or loses per 0.01% of yield', s: LABEL }, F12: { f: '=F10*F5*0.0001', s: money() },
    D13: { v: `BOND.CONVEXITY is one of the ${APP_FUNCTIONS}`, s: NOTE },
  }
  header(cells, 16, ['If the yield were', 'Price per 100', 'Change in price', 'Duration alone says', 'With convexity'])
  for (let i = 0; i < 13; i++) {
    const r = 17 + i
    // Three points either side of the yield above, in half points.
    cells[`A${r}`] = { f: i === 0 ? '=$B$7-0.03' : `=A${r - 1}+0.005`, s: PCT2 }
    cells[`B${r}`] = { f: `=IFERROR(PRICE(${bond(`A${r}`)}),"")`, s: { n: { pattern: '0.000' } } }
    cells[`C${r}`] = { f: `=IF(B${r}="","",B${r}/$F$4-1)`, s: PCT2 }
    cells[`D${r}`] = { f: `=-$F$10*(A${r}-$B$7)`, s: PCT2 }
    cells[`E${r}`] = { f: `=D${r}+$F$11/2*(A${r}-$B$7)^2`, s: PCT2 }
  }
  return book('Bond Calculator', [sheet(ID, 'Bond', cells, { 0: 250, 1: 130, 2: 130, 3: 290, 4: 130, 5: 130, 6: 24 }, undefined, {
    numbers: [['B9', 1, 4]],
    // The row of today's yield.
    formats: [formulaIs('A17:E29', '=ROUND($A17-$B$7,6)=0', GOOD), numberIs('C17:E29', 'lessThan', 0, LOSS)],
    drawings: [chart(ID, 'bond-curve', 'line', 'A16:B29', 'Price falls as the yield rises', { at: 'H3', width: 560, height: 320 },
      'Line chart of the bond price for yields from three points below to three points above the current yield.', { headers: true, categories: true })],
  })])
}

export const INVESTING_TEMPLATES: GeneralTemplate[] = [
  { id: 'stock-analysis', title: 'Stock analysis', description: 'Moving averages, Bollinger bands, RSI, volatility and drawdown for a price series, with charts.', build: stockAnalysis },
  { id: 'option-pricer', title: 'Option pricer', description: 'Black-Scholes price, the Greeks, implied volatility and the payoff at expiry of a call or put.', build: optionPricer },
  { id: 'bond-calculator', title: 'Bond calculator', description: 'Price, yield, duration and convexity of a bond, and how its price moves with yields.', build: bondCalculator },
]

// Kept for the templates still to come in this file.
void [colorScale, NUM, SECTION, TOTAL, WARN, DATE]
