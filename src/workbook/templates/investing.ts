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
      chart(ID, 'stock-rsi', 'line', `A${FIRST - 1}:A${LAST}`, 'RSI (above 70 overbought, below 30 oversold)', { at: 'L17', width: 640, height: 240 },
        'Line chart of the relative strength index over the same days.', { headers: true, categories: true, also: [`H${FIRST - 1}:H${LAST}`] }),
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

// ---------------------------------------------------------------- Portfolio risk and return

function portfolioRisk(): Partial<IWorkbookData> {
  const ID = 'risk'
  const FIRST = 11
  const MONTHS = 36
  const LAST = FIRST + MONTHS - 1
  const cells: Record<string, Cell> = {
    A1: { v: 'Portfolio Risk and Return', s: TITLE },
    A2: { v: `Monthly returns in, risk numbers out: for each holding, for your mix of them, and against a benchmark. PERF.* are ${APP_FUNCTIONS}`, s: SUB },
    A4: { v: 'Holding', s: HEAD }, F4: { v: 'Portfolio', s: HEAD }, G4: { v: 'Benchmark', s: HEAD },
    A5: { v: 'Weight', s: LABEL },
    A6: { v: 'Start value', s: LABEL }, B6: { v: 10000, s: money(INPUT) },
    A7: { v: 'Risk-free rate (yearly)', s: LABEL }, B7: { v: 0.02, s: pctIn('0.0%') },
    // 2024-01-01
    A8: { v: 'First month', s: LABEL }, B8: { v: 45292, s: { ...INPUT, n: { pattern: 'mmm yyyy' } } },
    A10: { v: 'Month', s: HEAD }, F10: { v: 'Portfolio', s: HEAD }, G10: { v: 'Benchmark', s: HEAD }, H10: { v: 'Portfolio value', s: HEAD }, I10: { v: 'Benchmark value', s: HEAD },
    K4: { v: 'Over the whole period', s: HEAD }, P4: { v: 'Portfolio', s: HEAD }, Q4: { v: 'Benchmark', s: HEAD },
  }
  const holdings: Array<[string, number]> = [['Shares fund', 0.5], ['Bond fund', 0.3], ['Property fund', 0.1], ['Gold', 0.1]]
  holdings.forEach(([name, weight], i) => {
    const c = 'BCDE'[i]
    cells[`${c}4`] = { v: name, s: { ...INPUT, bl: 1 } }
    cells[`${c}5`] = { v: weight, s: pctIn() }
    cells[`${c}10`] = { f: `=${c}$4`, s: HEAD }
    cells[`${'LMNO'[i]}4`] = { f: `=${c}4`, s: HEAD }
  })
  const next = random(21)
  for (let m = 0; m < MONTHS; m++) {
    const r = FIRST + m
    const shares = 0.008 + 0.04 * noise(next)
    const bonds = 0.003 + 0.012 * noise(next)
    const property = 0.005 + 0.6 * (shares - 0.008) + 0.02 * noise(next)
    const gold = 0.004 + 0.035 * noise(next)
    const benchmark = 0.6 * shares + 0.4 * bonds + 0.004 * noise(next)
    cells[`A${r}`] = { f: `=TEXT(EDATE($B$8,${m}),"mmm yyyy")` }
    ;[shares, bonds, property, gold].forEach((value, i) => (cells[`${'BCDE'[i]}${r}`] = { v: Math.round(value * 10000) / 10000, s: pctIn('0.0%') }))
    // The portfolio sits right after the holdings and the benchmark after it, so neither row range has a number beside it that the formula leaves out.
    cells[`F${r}`] = { f: `=SUMPRODUCT($B$5:$E$5,B${r}:E${r})`, s: PCT1 }
    cells[`G${r}`] = { v: Math.round(benchmark * 10000) / 10000, s: pctIn('0.0%') }
    cells[`H${r}`] = { f: m === 0 ? `=$B$6*(1+F${r})` : `=H${r - 1}*(1+F${r})`, s: money() }
    cells[`I${r}`] = { f: m === 0 ? `=$B$6*(1+G${r})` : `=I${r - 1}*(1+G${r})`, s: money() }
  }
  // One row per measure; every column reads the returns column ten to its left, so the formulas match across.
  const measures: Array<[string, (c: string) => string, typeof PCT1]> = [
    ['Return a year', (c) => `=PRODUCT(1+${c}${FIRST}:${c}${LAST})^(12/COUNT(${c}${FIRST}:${c}${LAST}))-1`, PCT1],
    ['Volatility a year', (c) => `=PERF.VOL(${c}${FIRST}:${c}${LAST},12)`, PCT1],
    ['Sharpe ratio', (c) => `=PERF.SHARPE(${c}${FIRST}:${c}${LAST},$B$7,12)`, DEC],
    ['Sortino ratio', (c) => `=PERF.SORTINO(${c}${FIRST}:${c}${LAST},0,12)`, DEC],
    ['Best month', (c) => `=MAX(${c}${FIRST}:${c}${LAST})`, PCT1],
    ['Worst month', (c) => `=MIN(${c}${FIRST}:${c}${LAST})`, PCT1],
    ['Monthly loss not exceeded 19 times in 20', (c) => `=PERF.VAR(${c}${FIRST}:${c}${LAST},0.95)`, PCT1],
    ['Average loss in the worst months', (c) => `=PERF.CVAR(${c}${FIRST}:${c}${LAST},0.95)`, PCT1],
    ['Beta against the benchmark', (c) => `=PERF.BETA(${c}${FIRST}:${c}${LAST},$G$${FIRST}:$G$${LAST})`, DEC],
  ]
  measures.forEach(([label, formula, format], i) => {
    const r = 5 + i
    cells[`K${r}`] = { v: label, s: LABEL }
    'BCDEFG'.split('').forEach((source, j) => (cells[`${'LMNOPQ'[j]}${r}`] = { f: formula(source), s: format }))
  })
  cells.K14 = { v: 'Deepest fall from a peak', s: LABEL }
  cells.P14 = { f: `=PERF.MAXDRAWDOWN(H${FIRST}:H${LAST})`, s: PCT1 }
  cells.Q14 = { f: `=PERF.MAXDRAWDOWN(I${FIRST}:I${LAST})`, s: PCT1 }

  cells.K17 = { v: 'How the holdings move together (correlation, 1 = in step)', s: SECTION }
  holdings.forEach((_, i) => {
    const row = 19 + i
    cells[`${'LMNO'[i]}18`] = { f: `=${'BCDE'[i]}4`, s: HEAD }
    cells[`K${row}`] = { f: `=${'BCDE'[i]}4`, s: LABEL }
    holdings.forEach((__, j) => (cells[`${'LMNO'[j]}${row}`] = { f: `=CORREL($${'BCDE'[i]}$${FIRST}:$${'BCDE'[i]}$${LAST},${'BCDE'[j]}$${FIRST}:${'BCDE'[j]}$${LAST})`, s: DEC }))
  })
  cells.K18 = { v: '', s: HEAD }
  cells.K25 = { v: 'Weights add up to', s: LABEL }
  cells.L25 = { f: '=SUM(B5:E5)', s: PCT1 }
  cells.M25 = { f: '=IF(ROUND(L25,4)=1,"✓","They should add up to 100%")', s: NOTE }
  cells.K26 = { v: 'Portfolio value now', s: KPI }
  cells.L26 = { f: `=INDEX(H${FIRST}:H${LAST},COUNT(H${FIRST}:H${LAST}))`, s: money(KPI) }
  cells.K27 = { v: 'Benchmark value now', s: LABEL }
  cells.L27 = { f: `=INDEX(I${FIRST}:I${LAST},COUNT(I${FIRST}:I${LAST}))`, s: money() }
  return book('Portfolio Risk and Return', [sheet(ID, 'Risk', cells, { 0: 180, 1: 100, 2: 100, 3: 110, 4: 90, 5: 90, 6: 90, 7: 120, 8: 125, 9: 24, 10: 300, 11: 100, 12: 100, 13: 110, 14: 90, 15: 90, 16: 95 }, { rows: 10, columns: 0 }, {
    // Pale to blue: a low correlation is not bad news (it is what spreads risk), so no red.
    formats: [colorScale('L19:O22', ['#FFFFFF', '#7FB2E5'])],
    drawings: [chart(ID, 'risk-growth', 'line', `A10:A${LAST}`, 'Growth of the start value: portfolio and benchmark', { at: 'K29', width: 700, height: 300 },
      'Line chart of the portfolio value and the benchmark value over 36 months.', { headers: true, categories: true, also: [`H10:I${LAST}`] })],
  })])
}

// ---------------------------------------------------------------- Retirement planner

function retirementPlanner(): Partial<IWorkbookData> {
  const ID = 'retire'
  const FIRST = 18
  const LAST = 83
  const col = (c: string) => `${c}${FIRST}:${c}${LAST}`
  const cells: Record<string, Cell> = {
    A1: { v: 'Retirement Planner', s: TITLE },
    A2: { v: 'Year by year: what you save, how it grows, what you spend once retired, and whether the money lasts.', s: SUB },
    A4: { v: 'Age now', s: LABEL }, B4: { v: 35, s: INPUT },
    A5: { v: 'Age you retire', s: LABEL }, B5: { v: 65, s: INPUT },
    A6: { v: 'Plan until age', s: LABEL }, B6: { v: 95, s: INPUT },
    A7: { v: 'Saved so far', s: LABEL }, B7: { v: 60000, s: money(INPUT) },
    A8: { v: 'You save each year', s: LABEL }, B8: { v: 10000, s: money(INPUT) },
    A9: { v: 'Your saving rises each year by', s: LABEL }, B9: { v: 0.02, s: pctIn('0.0%') },
    A10: { v: 'Return while saving', s: LABEL }, B10: { v: 0.06, s: pctIn('0.0%') },
    A11: { v: 'Return once retired', s: LABEL }, B11: { v: 0.04, s: pctIn('0.0%') },
    A12: { v: 'Inflation', s: LABEL }, B12: { v: 0.025, s: pctIn('0.0%') },
    A13: { v: 'Income you want, in today\'s money', s: LABEL }, B13: { v: 38000, s: money(INPUT) },
    A14: { v: 'Other income then, in today\'s money', s: LABEL }, B14: { v: 12000, s: money(INPUT) },

    D4: { v: 'Pot when you retire', s: KPI }, F4: { f: `=IFERROR(INDEX(${col('C')},MATCH(B5,${col('A')},0)),"")`, s: money(KPI) },
    D5: { v: 'The same in today\'s money', s: LABEL }, F5: { f: '=IF(F4="","",F4/(1+B12)^(B5-B4))', s: money() },
    D6: { v: 'First-year income from the pot', s: LABEL }, F6: { f: '=(B13-B14)*(1+B12)^(B5-B4)', s: money() },
    D7: { v: 'That income as a share of the pot', s: LABEL }, F7: { f: '=IF(OR(F4="",F4=0),"",F6/F4)', s: PCT1 },
    D8: { v: 'Will the money last?', s: LABEL }, F8: { f: `=IF(COUNTIF(${col('G')},"<0")=0,"Yes, past age "&B6,"No: it runs out at age "&MINIFS(${col('A')},${col('G')},"<0"))`, s: LABEL },
    D9: { v: 'Left at the end', s: LABEL }, F9: { f: `=IFERROR(INDEX(${col('G')},MATCH(B6,${col('A')},0)),"")`, s: money() },
    D11: { v: 'A common rule of thumb: take no more than about 4% of the pot in the first year.', s: NOTE },
    D12: { v: 'The table runs to age 100 at most. Rows after the age you plan to are blank.', s: NOTE },
  }
  header(cells, FIRST - 1, ['Age', 'Phase', 'Start of year', 'You save', 'Growth', 'You spend', 'End of year', 'In today\'s money'])
  for (let r = FIRST; r <= LAST; r++) {
    const first = r === FIRST
    cells[`A${r}`] = { f: first ? '=B4' : `=IF(A${r - 1}="","",IF(A${r - 1}>=$B$6,"",A${r - 1}+1))` }
    cells[`B${r}`] = { f: `=IF(A${r}="","",IF(A${r}<$B$5,"Saving","Retired"))` }
    cells[`C${r}`] = { f: first ? '=B7' : `=IF(A${r}="","",G${r - 1})`, s: money() }
    cells[`D${r}`] = { f: `=IF(A${r}="","",IF(B${r}="Saving",$B$8*(1+$B$9)^(A${r}-$B$4),0))`, s: money() }
    // Growth on what is there after the year's saving or spending; a pot that has run out earns nothing.
    cells[`E${r}`] = { f: `=IF(A${r}="","",MAX(0,C${r}+D${r}-F${r})*IF(B${r}="Saving",$B$10,$B$11))`, s: money() }
    cells[`F${r}`] = { f: `=IF(A${r}="","",IF(B${r}="Retired",($B$13-$B$14)*(1+$B$12)^(A${r}-$B$4),0))`, s: money() }
    cells[`G${r}`] = { f: `=IF(A${r}="","",C${r}+D${r}-F${r}+E${r})`, s: money() }
    cells[`H${r}`] = { f: `=IF(A${r}="","",G${r}/(1+$B$12)^(A${r}-$B$4+1))`, s: money() }
  }
  return book('Retirement Planner', [sheet(ID, 'Plan', cells, { 0: 290, 1: 120, 2: 130, 3: 130, 4: 130, 5: 130, 6: 140, 7: 150, 8: 24 }, { rows: FIRST - 1, columns: 0 }, {
    formats: [numberIs(col('G'), 'lessThan', 0, BAD), formulaIs(`A${FIRST}:H${LAST}`, `=$A${FIRST}=$B$5`, GOOD)],
    drawings: [chart(ID, 'retire-pot', 'line', `A${FIRST - 1}:A${LAST}`, 'The pot by age, as it is and in today\'s money', { at: 'J3', width: 640, height: 340 },
      'Line chart of the savings pot at the end of each year, in future money and in today\'s money, from now to the end of the plan.', { headers: true, categories: true, also: [`G${FIRST - 1}:H${LAST}`] })],
  })])
}

// ---------------------------------------------------------------- Portfolio rebalancing

function rebalancing(): Partial<IWorkbookData> {
  const ID = 'rebalance'
  const cells: Record<string, Cell> = {
    A1: { v: 'Portfolio Rebalancing', s: TITLE },
    A2: { v: 'Set a target mix; see how far you have drifted and what to buy or sell to get back, with or without new money.', s: SUB },
    A4: { v: 'New money to invest', s: LABEL }, B4: { v: 2000, s: money(INPUT) },
    A5: { v: 'Only buy, never sell', s: LABEL }, B5: { v: 'No', s: INPUT },
    D4: { v: 'Portfolio value now', s: KPI }, F4: { f: '=SUM(D9:D16)', s: money(KPI) },
    D5: { v: 'After the new money', s: LABEL }, F5: { f: '=F4+B4', s: money() },
    D6: { v: 'Targets add up to', s: LABEL }, F6: { f: '=SUM(B9:B16)', s: PCT1 }, G6: { f: '=IF(ROUND(F6,4)=1,"✓","They should add up to 100%")', s: NOTE },
    D7: { v: 'Biggest gap from a target', s: LABEL }, F7: { f: '=MAX(MAX(I9:I16),-MIN(I9:I16))', s: PCT1 },
  }
  header(cells, 8, ['Holding', 'Target', 'Share now', 'Value now', 'Value wanted', 'Buy (+) or sell (−)', 'Value after', 'Share after', 'Gap from target', 'Short of target'])
  const holdings: Array<[string, number, number]> = [['World shares fund', 0.4, 23500], ['Home shares fund', 0.2, 14200], ['Government bonds', 0.2, 7400], ['Corporate bonds', 0.1, 4100], ['Property fund', 0.05, 3900], ['Cash', 0.05, 1900]]
  for (let i = 0; i < 8; i++) {
    const r = 9 + i
    const row = holdings[i]
    const held = `IF(D${r}="",0,D${r})`
    cells[`A${r}`] = row ? { v: row[0], s: INPUT } : { s: INPUT }
    cells[`B${r}`] = row ? { v: row[1], s: pctIn() } : { s: pctIn() }
    cells[`C${r}`] = { f: `=IF(D${r}="","",D${r}/SUM($D$9:$D$16))`, s: PCT1 }
    cells[`D${r}`] = row ? { v: row[2], s: money(INPUT) } : { s: money(INPUT) }
    cells[`E${r}`] = { f: `=IF(B${r}="","",B${r}*($F$4+$B$4))`, s: money() }
    // Buying only: the new money goes to the holdings below target, in proportion to how far below they are.
    cells[`F${r}`] = { f: `=IF(E${r}="","",IF($B$5="Yes",IF(SUM($J$9:$J$16)=0,0,MAX(0,$B$4)*J${r}/SUM($J$9:$J$16)),E${r}-${held}))`, s: money() }
    cells[`G${r}`] = { f: `=IF(F${r}="","",${held}+F${r})`, s: money() }
    cells[`H${r}`] = { f: `=IF(G${r}="","",IF(SUM($G$9:$G$16)=0,0,G${r}/SUM($G$9:$G$16)))`, s: PCT1 }
    cells[`I${r}`] = { f: `=IF(OR(B${r}="",C${r}=""),"",C${r}-B${r})`, s: { n: { pattern: '+0.0%;-0.0%' } } }
    cells[`J${r}`] = { f: `=IF(E${r}="","",MAX(0,E${r}-${held}))`, s: money() }
  }
  cells.A18 = { v: 'Gap from target is in percentage points: +2.7% means the holding is 2.7 points above its target share.', s: NOTE }
  return book('Portfolio Rebalancing', [sheet(ID, 'Rebalance', cells, { 0: 210, 1: 90, 2: 100, 3: 120, 4: 120, 5: 150, 6: 120, 7: 100, 8: 120, 9: 120, 10: 24 }, undefined, {
    lists: [['B5', ['Yes', 'No']]],
    formats: [numberIs('F9:F16', 'greaterThan', 0, GAIN), numberIs('F9:F16', 'lessThan', 0, LOSS), formulaIs('I9:I16', '=AND(ISNUMBER(I9),ABS(I9)>0.05)', WARN)],
    drawings: [chart(ID, 'rebalance-mix', 'column', 'A8:C16', 'Target against where you are now', { at: 'A20', width: 780, height: 320 },
      'Column chart comparing each holding\'s target share with its share of the portfolio now.', { headers: true, categories: true })],
  })])
}

// ---------------------------------------------------------------- Trading journal

function tradingJournal(): Partial<IWorkbookData> {
  const ID = 'journal'
  const FIRST = 9
  const LAST = 38
  const col = (c: string) => `${c}${FIRST}:${c}${LAST}`
  const cells: Record<string, Cell> = {
    A1: { v: 'Trading Journal', s: TITLE },
    A2: { v: 'Log each trade with its entry, stop and exit. The journal works out profit, R multiples, win rate and your balance.', s: SUB },
    A4: { v: 'Starting balance', s: LABEL }, D4: { v: 10000, s: money(INPUT) },
    A5: { v: 'Most you mean to risk per trade', s: LABEL }, D5: { v: 0.01, s: pctIn('0.0%') },
    Q4: { v: 'Trades closed', s: LABEL }, R4: { f: `=COUNT(${col('L')})` },
    Q5: { v: 'Win rate', s: LABEL }, R5: { f: `=IF(R4=0,"",COUNTIF(${col('L')},">0")/R4)`, s: PCT1 },
    Q6: { v: 'Average win', s: LABEL }, R6: { f: `=IFERROR(AVERAGEIF(${col('L')},">0"),"")`, s: money() },
    Q7: { v: 'Average loss', s: LABEL }, R7: { f: `=IFERROR(AVERAGEIF(${col('L')},"<0"),"")`, s: money() },
    Q8: { v: 'Won per 1 lost (profit factor)', s: LABEL }, R8: { f: `=IFERROR(SUMIF(${col('L')},">0")/-SUMIF(${col('L')},"<0"),"")`, s: DEC },
    Q9: { v: 'Average per trade', s: LABEL }, R9: { f: `=IFERROR(AVERAGE(${col('L')}),"")`, s: money() },
    Q10: { v: 'Average R multiple', s: LABEL }, R10: { f: `=IFERROR(AVERAGE(${col('M')}),"")`, s: DEC },
    Q11: { v: 'Net profit', s: KPI }, R11: { f: `=SUM(${col('L')})`, s: money(KPI) },
    Q12: { v: 'Return on the starting balance', s: LABEL }, R12: { f: '=IF(D4=0,"",R11/D4)', s: PCT1 },
    Q13: { v: 'Balance now', s: LABEL }, R13: { f: '=D4+R11', s: money() },
    Q14: { v: 'Deepest fall from a peak', s: LABEL }, R14: { f: `=IFERROR(PERF.MAXDRAWDOWN(FILTER(${col('O')},${col('O')}<>"")),"")`, s: PCT1 },
    Q15: { v: 'An R multiple is the profit divided by what the stop put at risk.', s: NOTE },
    Q16: { v: `PERF.MAXDRAWDOWN is one of the ${APP_FUNCTIONS}`, s: NOTE },
  }
  header(cells, FIRST - 1, ['No.', 'Opened', 'Closed', 'Asset', 'Side', 'Setup', 'Entry', 'Stop', 'Exit', 'Size', 'Fees', 'Profit', 'R multiple', 'Risk taken', 'Balance'])
  // side, setup, entry, stop, exit, size, fees, days held
  const trades: Array<[string, string, string, number, number, number, number, number, number]> = [
    ['Tech fund', 'Long', 'Breakout', 50, 48.5, 53.1, 60, 4, 3], ['Bank shares', 'Long', 'Pullback', 120, 116, 117.2, 25, 4, 5], ['Oil fund', 'Short', 'Reversal', 80, 82.5, 76.4, 40, 4, 4],
    ['Retail shares', 'Long', 'Breakout', 32.4, 31.4, 31.4, 100, 4, 2], ['Index fund', 'Long', 'Pullback', 210, 204, 221.5, 15, 5, 8], ['Airline shares', 'Short', 'News', 65, 67, 67, 50, 4, 1],
    ['Mining shares', 'Long', 'Breakout', 18.2, 17.6, 19.9, 150, 4, 6], ['Tech fund', 'Long', 'Reversal', 95, 92, 93.1, 30, 4, 3], ['Property trust', 'Short', 'Pullback', 150, 154, 143, 25, 5, 7],
    ['Bank shares', 'Long', 'News', 44, 42.8, 42.8, 80, 4, 2], ['Gold fund', 'Long', 'Breakout', 77.5, 75, 82, 40, 4, 5], ['Index fund', 'Long', 'Pullback', 132, 128, 139.4, 25, 5, 9],
    ['Oil fund', 'Short', 'Reversal', 58, 59.8, 59.8, 55, 4, 2], ['Utility shares', 'Long', 'Breakout', 26, 25.1, 27.9, 110, 4, 6],
  ]
  let opened = JAN1_2026 + 4
  for (let i = 0; i < LAST - FIRST + 1; i++) {
    const r = FIRST + i
    const trade = trades[i]
    const price = money(INPUT)
    // Centred, so a date does not sit hard against the asset's name beside it.
    const day = { ...dateIn, ht: 2 }
    if (trade) {
      const [asset, side, setup, entry, stop, exit, size, fees, held] = trade
      cells[`A${r}`] = i + 1
      cells[`B${r}`] = { v: opened, s: day }
      cells[`C${r}`] = { v: opened + held, s: day }
      cells[`D${r}`] = { v: asset, s: INPUT }
      cells[`E${r}`] = { v: side, s: INPUT }
      cells[`F${r}`] = { v: setup, s: INPUT }
      cells[`G${r}`] = { v: entry, s: price }
      cells[`H${r}`] = { v: stop, s: price }
      cells[`I${r}`] = { v: exit, s: price }
      cells[`J${r}`] = { v: size, s: INPUT }
      cells[`K${r}`] = { v: fees, s: price }
      opened += held + 1 + (i % 3)
    } else {
      for (const c of 'BC') cells[`${c}${r}`] = { s: day }
      for (const c of 'DEFJ') cells[`${c}${r}`] = { s: INPUT }
      for (const c of 'GHIK') cells[`${c}${r}`] = { s: price }
    }
    const before = r === FIRST ? '$D$4' : `O${r - 1}`
    cells[`L${r}`] = { f: `=IF(OR(G${r}="",I${r}="",J${r}=""),"",(I${r}-G${r})*J${r}*IF(E${r}="Short",-1,1)-IF(K${r}="",0,K${r}))`, s: money() }
    cells[`M${r}`] = { f: `=IF(OR(L${r}="",H${r}="",G${r}=H${r}),"",L${r}/(ABS(G${r}-H${r})*J${r}))`, s: DEC }
    cells[`N${r}`] = { f: r === FIRST ? `=IF(OR(G${r}="",H${r}="",J${r}=""),"",ABS(G${r}-H${r})*J${r}/$D$4)` : `=IF(OR(G${r}="",H${r}="",J${r}="",O${r - 1}=""),"",ABS(G${r}-H${r})*J${r}/O${r - 1})`, s: PCT2 }
    cells[`O${r}`] = { f: r === FIRST ? `=IF(L${r}="","",${before}+L${r})` : `=IF(OR(L${r}="",${before}=""),"",${before}+L${r})`, s: money() }
  }
  header(cells, 17, ['By setup', 'Trades', 'Win rate', 'Net profit'], 16)
  ;['Breakout', 'Pullback', 'Reversal', 'News'].forEach((setup, i) => {
    const r = 18 + i
    cells[`Q${r}`] = { v: setup, s: INPUT }
    cells[`R${r}`] = { f: `=COUNTIF($F$${FIRST}:$F$${LAST},Q${r})` }
    cells[`S${r}`] = { f: `=IF(R${r}=0,"",COUNTIFS($F$${FIRST}:$F$${LAST},Q${r},$L$${FIRST}:$L$${LAST},">0")/R${r})`, s: PCT1 }
    cells[`T${r}`] = { f: `=SUMIFS($L$${FIRST}:$L$${LAST},$F$${FIRST}:$F$${LAST},Q${r})`, s: money() }
  })
  return book('Trading Journal', [sheet(ID, 'Journal', cells, { 0: 50, 1: 100, 2: 100, 3: 120, 4: 70, 5: 100, 6: 80, 7: 80, 8: 80, 9: 60, 10: 70, 11: 95, 12: 90, 13: 90, 14: 110, 15: 24, 16: 250, 17: 110, 18: 90, 19: 110 }, { rows: FIRST - 1, columns: 0 }, {
    lists: [[`E${FIRST}:E${LAST}`, ['Long', 'Short']], [`F${FIRST}:F${LAST}`, '=$Q$18:$Q$21', false]],
    formats: [numberIs(col('L'), 'greaterThan', 0, GAIN), numberIs(col('L'), 'lessThan', 0, LOSS), formulaIs(col('N'), `=AND(ISNUMBER(N${FIRST}),N${FIRST}>$D$5)`, WARN)],
    drawings: [chart(ID, 'journal-balance', 'line', `O${FIRST - 1}:O${LAST}`, 'Balance after each trade', { at: 'Q24', width: 620, height: 300 },
      'Line chart of the account balance after each closed trade.', { headers: true, categories: false })],
  })])
}

// ---------------------------------------------------------------- Dividend planner

function dividendPlanner(): Partial<IWorkbookData> {
  const ID = 'dividends'
  const cells: Record<string, Cell> = {
    A1: { v: 'Dividend Planner', s: TITLE },
    A2: { v: 'What your holdings pay you now, and how that income could grow over fifteen years.', s: SUB },
    A4: { v: 'Portfolio value', s: KPI }, B4: { f: '=SUM(I10:I21)', s: money(KPI) },
    A5: { v: 'Dividend income a year', s: LABEL }, B5: { f: '=SUM(F10:F21)', s: money() },
    A6: { v: 'That is, a month', s: LABEL }, B6: { f: '=B5/12', s: money() },
    A7: { v: 'Yield of the portfolio', s: LABEL }, B7: { f: '=IF(B4=0,0,B5/B4)', s: PCT2 },
    A8: { v: 'Yield on what you paid', s: LABEL }, B8: { f: '=IFERROR(B5/SUMPRODUCT(B10:B21,G10:G21),"")', s: PCT2 },
    L4: { v: 'Dividend growth a year', s: LABEL }, N4: { v: 0.05, s: pctIn('0.0%') },
    L5: { v: 'Price growth a year', s: LABEL }, N5: { v: 0.04, s: pctIn('0.0%') },
    L6: { v: 'Reinvest the dividends', s: LABEL }, N6: { v: 'Yes', s: INPUT },
  }
  header(cells, 9, ['Holding', 'Shares', 'Price', 'Dividend a share', 'Yield', 'Income a year', 'Cost a share', 'Yield on cost', 'Value', 'Share of income'])
  const holdings: Array<[string, number, number, number, number]> = [
    ['Utility company', 180, 42.5, 2.1, 36], ['Consumer goods maker', 60, 148, 4.4, 112], ['Bank', 220, 31.2, 1.75, 27.5], ['Telecom operator', 300, 18.4, 1.2, 21],
    ['Property trust', 150, 54, 3.3, 49], ['Medicines maker', 45, 162, 4.9, 130], ['Dividend fund', 400, 27.8, 1.05, 24.6], ['Energy company', 90, 96, 5.1, 78],
  ]
  for (let i = 0; i < 12; i++) {
    const r = 10 + i
    const row = holdings[i]
    cells[`A${r}`] = row ? { v: row[0], s: INPUT } : { s: INPUT }
    cells[`B${r}`] = row ? { v: row[1], s: INPUT } : { s: INPUT }
    cells[`C${r}`] = row ? { v: row[2], s: money(INPUT) } : { s: money(INPUT) }
    cells[`D${r}`] = row ? { v: row[3], s: money(INPUT) } : { s: money(INPUT) }
    cells[`E${r}`] = { f: `=IF(OR(C${r}="",D${r}="",C${r}=0),"",D${r}/C${r})`, s: PCT2 }
    cells[`F${r}`] = { f: `=IF(OR(B${r}="",D${r}=""),"",B${r}*D${r})`, s: money() }
    cells[`G${r}`] = row ? { v: row[4], s: money(INPUT) } : { s: money(INPUT) }
    cells[`H${r}`] = { f: `=IF(OR(G${r}="",D${r}="",G${r}=0),"",D${r}/G${r})`, s: PCT2 }
    cells[`I${r}`] = { f: `=IF(OR(B${r}="",C${r}=""),"",B${r}*C${r})`, s: money() }
    cells[`J${r}`] = { f: `=IF(OR(F${r}="",$B$5=0),"",F${r}/$B$5)`, s: PCT1 }
  }
  // The projection treats the whole portfolio as one unit of a fund. Column N is what one unit
  // pays, which is also the income of someone who never reinvests; the chart reads L:N.
  header(cells, 9, ['Year', 'Your income', 'Income if not reinvested', 'Units held', 'Price of a unit', 'Value'], 11)
  for (let year = 0; year <= 15; year++) {
    const r = 10 + year
    const p = r - 1
    cells[`L${r}`] = year
    cells[`M${r}`] = { f: year === 0 ? '=$B$5' : `=O${p}*N${r}`, s: money() }
    cells[`N${r}`] = { f: year === 0 ? '=$B$5' : `=N${p}*(1+$N$4)`, s: money() }
    cells[`O${r}`] = year === 0 ? { v: 1, s: { n: { pattern: '0.000' } } } : { f: `=O${p}+IF($N$6="Yes",IF(P${r}=0,0,M${r}/P${r}),0)`, s: { n: { pattern: '0.000' } } }
    cells[`P${r}`] = { f: year === 0 ? '=$B$4' : `=P${p}*(1+$N$5)`, s: money() }
    cells[`Q${r}`] = { f: `=O${r}*P${r}`, s: money() }
  }
  cells.L27 = { v: 'Year 0 is today. The portfolio counts as one unit of a fund: reinvested income buys more units, and more units pay more income.', s: NOTE }
  return book('Dividend Planner', [sheet(ID, 'Dividends', cells, { 0: 200, 1: 110, 2: 90, 3: 140, 4: 80, 5: 110, 6: 100, 7: 110, 8: 110, 9: 120, 10: 24, 11: 90, 12: 120, 13: 190, 14: 100, 15: 120, 16: 120 }, undefined, {
    lists: [['N6', ['Yes', 'No']]],
    drawings: [chart(ID, 'dividend-income', 'column', 'L9:N25', 'Dividend income by year, with and without reinvesting', { at: 'A24', width: 700, height: 300 },
      'Column chart of yearly dividend income over fifteen years, with dividends reinvested and without.', { headers: true, categories: true })],
  })])
}

export const INVESTING_TEMPLATES: GeneralTemplate[] = [
  { id: 'stock-analysis', title: 'Stock analysis', description: 'Moving averages, Bollinger bands, RSI, volatility and drawdown for a price series, with charts.', build: stockAnalysis },
  { id: 'option-pricer', title: 'Option pricer', description: 'Black-Scholes price, the Greeks, implied volatility and the payoff at expiry of a call or put.', build: optionPricer },
  { id: 'bond-calculator', title: 'Bond calculator', description: 'Price, yield, duration and convexity of a bond, and how its price moves with yields.', build: bondCalculator },
  { id: 'portfolio-risk', title: 'Portfolio risk and return', description: 'Return, volatility, Sharpe, drawdown, value at risk, beta and correlations from monthly returns.', build: portfolioRisk },
  { id: 'retirement', title: 'Retirement planner', description: 'Year by year to retirement and through it: the pot, the income it must pay, and whether it lasts.', build: retirementPlanner },
  { id: 'rebalancing', title: 'Portfolio rebalancing', description: 'Drift from your target mix and the trades that fix it, with new money or by buying only.', build: rebalancing },
  { id: 'trading-journal', title: 'Trading journal', description: 'Trades with entry, stop and exit: profit, R multiples, win rate, balance curve and results by setup.', build: tradingJournal },
  { id: 'dividends', title: 'Dividend planner', description: 'Income and yield of each holding today, and fifteen years of income with or without reinvesting.', build: dividendPlanner },
]
