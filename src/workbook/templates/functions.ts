/**
 * The "Functions" template: a tour of the most useful functions. A small Sales table feeds
 * sheets for math and statistics, logic and lookup, dynamic arrays, text and dates, and
 * finance. Each row shows the function, what it does, its formula and the live result, and the
 * yellow cells at the top of each sheet are inputs to change. Pure.
 */
import type { IStyleData, IWorkbookData } from '@univerjs/presets'
import { book, DATE, HEAD, INPUT, money, sheet, SUB, TITLE, TOTAL, type Cell } from './sheet-builder'

/**
 * One row of a tour: function, what it does, the formula, an optional number format, and for
 * dynamic arrays the size of the spill ([rows, columns]) so the rows below are left for it.
 */
type Row = [name: string, what: string, formula: string, format?: string, spill?: [number, number]]
type Input = [label: string, value: string | number, format?: string]

const PCT = '0.00%'
const MONEY0 = '#,##0.00'
const NAME: IStyleData = { bl: 1, ff: 'Menlo, Consolas, monospace', cl: { rgb: '#1D6F42' } }
const CODE: IStyleData = { ff: 'Menlo, Consolas, monospace', cl: { rgb: '#44546A' } }
const SECTION: IStyleData = { bl: 1, fs: 12, cl: { rgb: '#1D6F42' }, bd: { b: { s: 1, cl: { rgb: '#1D6F42' } } } }
const RESULT: IStyleData = { bl: 1, bg: { rgb: '#E2EFDA' } }
const NOTE: IStyleData = { it: 1, cl: { rgb: '#595959' } }

const SALES = 'Sales!'
const R = (column: string) => `${SALES}${column}5:${column}16`
const [DATES, REGION, REP, PRODUCT, UNITS, PRICE, REVENUE] = ['A', 'B', 'C', 'D', 'E', 'F', 'G'].map(R)

const WIDTHS = { 0: 150, 1: 400, 2: 480, 3: 150, 4: 110, 5: 90 }

/** A tour sheet: title, inputs (column B, from row 5), then sections of function rows. */
function tour(id: string, name: string, title: string, sub: string, inputs: Array<Input | null>, sections: Array<[string, Row[]]>, note?: string) {
  const cells: Record<string, Cell> = {
    A1: { v: title, s: TITLE },
    A2: { v: sub, s: SUB },
    A4: { v: 'Try changing', s: HEAD },
    B4: { v: 'Input', s: HEAD },
  }
  // null leaves a blank row, so a range of inputs (the cash flows) has no numbers right next to it.
  inputs.forEach((input, i) => {
    if (!input) return
    const [label, value, format] = input
    const r = 5 + i
    cells[`A${r}`] = label
    cells[`B${r}`] = { v: value, s: { ...INPUT, ...(format ? { n: { pattern: format } } : {}) } }
  })
  let r = 5 + inputs.length + 1
  cells[`A${r}`] = { v: 'Function', s: HEAD }
  cells[`B${r}`] = { v: 'What it does', s: HEAD }
  cells[`C${r}`] = { v: 'Formula', s: HEAD }
  cells[`D${r}`] = { v: 'Result', s: HEAD }
  const header = r
  for (const [heading, rows] of sections) {
    r += 2
    cells[`A${r}`] = { v: heading, s: SECTION }
    for (const [fn, what, formula, format, spill] of rows) {
      r += 1
      cells[`A${r}`] = { v: fn, s: NAME }
      cells[`B${r}`] = what
      // Shown as text: the formula itself, as typed.
      cells[`C${r}`] = { v: formula, s: CODE }
      const style: IStyleData = { ...RESULT, ...(format ? { n: { pattern: format } } : {}) }
      cells[`D${r}`] = { f: formula, s: style }
      if (spill) {
        // The cells the result spills into share its look; the next row starts below them.
        const [height, width] = spill
        for (let dr = 0; dr < height; dr++) for (let dc = 0; dc < width; dc++) if (dr || dc) cells[`${'DEFGH'[dc]}${r + dr}`] = { s: { ...style, bl: 0 } }
        r += height
      }
    }
  }
  if (note) cells[`A${r + 2}`] = { v: note, s: NOTE }
  return sheet(id, name, cells, WIDTHS, { rows: header, columns: 0 })
}

function sales() {
  const cells: Record<string, Cell> = {
    A1: { v: 'Sales (sample data)', s: TITLE },
    A2: { v: 'Every other sheet works from this table. Change a number and watch the results follow.', s: SUB },
  }
  ;['Date', 'Region', 'Rep', 'Product', 'Units', 'Price', 'Revenue'].forEach((h, i) => (cells[`${'ABCDEFG'[i]}4`] = { v: h, s: HEAD }))
  // Dates as serial numbers (2026-01-01 is 46023).
  const rows: Array<[number, string, string, string, number, number]> = [
    [46027, 'North', 'Maya', 'Widget', 24, 12.5], [46031, 'South', 'Leo', 'Gadget', 15, 30], [46036, 'East', 'Ava', 'Widget', 40, 12.5],
    [46040, 'West', 'Noah', 'Gizmo', 8, 75], [46055, 'North', 'Maya', 'Gadget', 22, 30], [46060, 'South', 'Leo', 'Widget', 35, 12.5],
    [46065, 'East', 'Ava', 'Gizmo', 6, 75], [46073, 'West', 'Noah', 'Widget', 28, 12.5], [46084, 'North', 'Liam', 'Gizmo', 11, 75],
    [46091, 'South', 'Leo', 'Gadget', 19, 30], [46097, 'East', 'Ava', 'Widget', 31, 12.5], [46105, 'North', 'Maya', 'Gizmo', 9, 75],
  ]
  rows.forEach(([date, region, rep, product, units, price], i) => {
    const r = 5 + i
    cells[`A${r}`] = { v: date, s: { n: { pattern: DATE } } }
    cells[`B${r}`] = region
    cells[`C${r}`] = rep
    cells[`D${r}`] = product
    cells[`E${r}`] = { v: units, s: INPUT }
    cells[`F${r}`] = { v: price, s: money(INPUT) }
    cells[`G${r}`] = { f: `=E${r}*F${r}`, s: money() }
  })
  cells.A17 = { v: 'Total', s: TOTAL }
  for (const c of 'BCDF') cells[`${c}17`] = { v: '', s: TOTAL }
  cells.E17 = { f: '=SUM(E5:E16)', s: TOTAL }
  cells.G17 = { f: '=SUM(G5:G16)', s: money(TOTAL) }
  return sheet('fn-sales', 'Sales', cells, { 0: 100, 1: 80, 2: 80, 3: 90, 4: 70, 5: 80, 6: 100 }, { rows: 4, columns: 0 })
}

function start() {
  const cells: Record<string, Cell> = {
    A1: { v: 'Functions', s: TITLE },
    A2: { v: 'A tour of the most useful functions. Every result is a live formula: change a yellow cell and it updates.', s: SUB },
    A4: { v: 'Sheet', s: HEAD },
    B4: { v: 'What is on it', s: HEAD },
  }
  const sheets: Array<[string, string]> = [
    ['Sales', 'The sample table the other sheets use: dates, regions, reps, products, units and prices.'],
    ['Math & Stats', 'SUM, SUMIFS, COUNTIFS, AVERAGE, MEDIAN, LARGE, RANK, rounding and arithmetic.'],
    ['Logic & Lookup', 'IF, IFS, SWITCH, IFERROR, XLOOKUP, VLOOKUP, INDEX and MATCH, LET.'],
    ['Arrays', 'Dynamic arrays that spill: UNIQUE, SORT, FILTER, SORTBY, SEQUENCE.'],
    ['Text & Dates', 'TRIM, PROPER, LEFT/MID/FIND, SUBSTITUTE, TEXTJOIN, TEXT, EDATE, WORKDAY, NETWORKDAYS.'],
    ['Finance', 'Loans (PMT, IPMT), investing (NPV, IRR, FV), and Spreads extras like CAGR and Black-Scholes.'],
  ]
  sheets.forEach(([name, what], i) => {
    cells[`A${5 + i}`] = { v: name, s: NAME }
    cells[`B${5 + i}`] = what
  })
  cells.A12 = { v: 'Tip: click a result cell to see its formula in the formula bar, or press Ctrl+` (Cmd+` on a Mac) to show every formula.', s: NOTE }
  return sheet('fn-start', 'Start', cells, { 0: 150, 1: 620 })
}

function mathStats() {
  return tour('fn-math', 'Math & Stats', 'Math & Stats', 'Adding, counting, averaging and rounding, over the Sales table.', [
    ['A number', 1234.5678],
    ['A negative number', -42],
    ['Region to count', 'South'],
  ], [
    ['Sums and counts', [
      ['SUM', 'Adds numbers: total revenue.', `=SUM(${REVENUE})`, MONEY0],
      ['SUMIFS', 'Adds cells that meet conditions: revenue in region B7.', `=SUMIFS(${REVENUE},${REGION},B7)`, MONEY0],
      ['SUMPRODUCT', 'Multiplies ranges pair by pair, then adds: units × price.', `=SUMPRODUCT(${UNITS},${PRICE})`, MONEY0],
      ['COUNT', 'Counts the cells holding numbers.', `=COUNT(${UNITS})`],
      ['COUNTA', 'Counts the cells that are not empty.', `=COUNTA(${REP})`],
      ['COUNTIFS', 'Counts rows meeting every condition: B7, over 20 units.', `=COUNTIFS(${REGION},B7,${UNITS},">20")`],
      ['SUBTOTAL', 'A total that skips hidden rows (9 = sum).', `=SUBTOTAL(9,${UNITS})`],
    ]],
    ['Statistics', [
      ['AVERAGE', 'The mean: average revenue per sale.', `=AVERAGE(${REVENUE})`, MONEY0],
      ['AVERAGEIFS', 'Average of cells meeting conditions: Widget units.', `=AVERAGEIFS(${UNITS},${PRODUCT},"Widget")`, '0.0'],
      ['MEDIAN', 'The middle value.', `=MEDIAN(${REVENUE})`, MONEY0],
      ['MAX', 'The largest value.', `=MAX(${REVENUE})`, MONEY0],
      ['MIN', 'The smallest value.', `=MIN(${REVENUE})`, MONEY0],
      ['LARGE', 'The k-th largest value: the second biggest sale.', `=LARGE(${REVENUE},2)`, MONEY0],
      ['RANK.EQ', 'Where a value ranks in a list: the first sale.', `=RANK.EQ(Sales!G5,${REVENUE})`],
      ['STDEV.S', 'Sample standard deviation: how spread out units are.', `=STDEV.S(${UNITS})`, '0.00'],
      ['PERCENTILE.INC', 'The value below which 90% of sales fall.', `=PERCENTILE.INC(${REVENUE},0.9)`, MONEY0],
    ]],
    ['Rounding and arithmetic', [
      ['ROUND', 'Rounds to 2 decimal places.', '=ROUND(B5,2)'],
      ['ROUNDUP', 'Always rounds away from zero.', '=ROUNDUP(B5,0)'],
      ['ROUNDDOWN', 'Always rounds toward zero (−2 = to the hundreds).', '=ROUNDDOWN(B5,-2)'],
      ['MROUND', 'Rounds to the nearest multiple of 25.', '=MROUND(B5,25)'],
      ['INT', 'Rounds down to a whole number.', '=INT(B5)'],
      ['MOD', 'The remainder after dividing by 7.', '=MOD(INT(B5),7)'],
      ['ABS', 'Drops the sign.', '=ABS(B6)'],
      ['POWER', '2 to the 10th power.', '=POWER(2,10)'],
      ['SQRT', 'Square root.', '=SQRT(B5)', '0.0000'],
      ['PRODUCT', 'Multiplies all its arguments.', '=PRODUCT(3,4,5)'],
    ]],
  ])
}

function logicLookup() {
  return tour('fn-lookup', 'Logic & Lookup', 'Logic & Lookup', 'Decisions and finding things in a table.', [
    ['Rep', 'Leo'],
    ['Score', 82],
    ['Product', 'Gizmo'],
  ], [
    ['Logic', [
      ['IF', 'One result if a test is true, another if not.', '=IF(B6>=70,"Pass","Fail")'],
      ['IFS', 'The first result whose test is true: a letter grade.', '=IFS(B6>=90,"A",B6>=80,"B",B6>=70,"C",TRUE,"F")'],
      ['AND', 'TRUE when every test is true.', '=AND(B6>=50,B6<=100)'],
      ['OR', 'TRUE when any test is true.', '=OR(B5="Maya",B5="Leo")'],
      ['NOT', 'Flips TRUE and FALSE.', '=NOT(B6>90)'],
      ['SWITCH', 'Matches a value against a list of cases.', '=SWITCH(B7,"Widget","Small","Gadget","Medium","Gizmo","Large","Unknown")'],
      ['IFERROR', 'A fallback when a formula errors.', '=IFERROR(1/0,"Can\'t divide by zero")'],
      ['IFNA', 'A fallback only for #N/A (a lookup that found nothing).', `=IFNA(MATCH("Zoe",${REP},0),"Not on the team")`],
    ]],
    ['Lookup', [
      ['XLOOKUP', 'Finds a value, returns its match: the rep\'s first sale.', `=XLOOKUP(B5,${REP},${REVENUE},"Not found")`, MONEY0],
      ['XLOOKUP', 'From the bottom (−1): the rep\'s latest sale date.', `=XLOOKUP(B5,${REP},${DATES},"Not found",0,-1)`, DATE],
      ['VLOOKUP', 'Looks down the first column, returns column 5.', '=VLOOKUP(B5,Sales!C5:G16,5,FALSE)', MONEY0],
      ['MATCH', 'Position of a value: first row with product B7.', `=MATCH(B7,${PRODUCT},0)`],
      ['INDEX + MATCH', 'Who made the biggest sale.', `=INDEX(${REP},MATCH(MAX(${REVENUE}),${REVENUE},0))`],
      ['CHOOSE', 'Picks the n-th value from a list.', '=CHOOSE(2,"Red","Green","Blue")'],
      ['LET', 'Names parts of a formula: units × average price.', `=LET(units,SUMIFS(${UNITS},${REP},B5),price,AVERAGEIFS(${PRICE},${REP},B5),units*price)`, MONEY0],
    ]],
  ])
}

/** Dynamic arrays: one formula fills as many cells as its result needs (the rows below are left free). */
function arrays() {
  return tour('fn-arrays', 'Arrays', 'Arrays', 'Dynamic array formulas spill: one formula fills as many cells as its result needs.', [
    ['Region', 'North'],
  ], [
    ['Dynamic arrays', [
      ['UNIQUE', 'Each region once.', `=UNIQUE(${REGION})`, undefined, [4, 1]],
      ['SORT', 'The products, A to Z.', `=SORT(UNIQUE(${PRODUCT}))`, undefined, [3, 1]],
      ['FILTER', 'Rep, product and units of the sales in the region in B5.', `=FILTER(Sales!C5:E16,${REGION}=B5,"None")`, undefined, [4, 3]],
      ['SORTBY', 'Reps by revenue, biggest sale first.', `=SORTBY(${REP},${REVENUE},-1)`, undefined, [12, 1]],
      ['SORT', 'Revenue, largest first.', `=SORT(${REVENUE},1,-1)`, MONEY0, [12, 1]],
      ['SEQUENCE', 'The numbers 1 to 5.', '=SEQUENCE(5)', undefined, [5, 1]],
    ]],
  ])
}

function textDates() {
  return tour('fn-text', 'Text & Dates', 'Text & Dates', 'Cleaning up text, and working with dates (a date is a number of days, so you can add to it).', [
    ['Messy name', '  ada LOVELACE  '],
    ['Email', 'ada@example.com'],
    ['A date', 46095, DATE],
    ['An amount', 1234.5],
  ], [
    ['Text', [
      ['TRIM', 'Removes extra spaces.', '=TRIM(B5)'],
      ['PROPER', 'Capitalises each word.', '=PROPER(TRIM(B5))'],
      ['UPPER', 'All capitals.', '=UPPER(TRIM(B5))'],
      ['LEN', 'Number of characters.', '=LEN(B6)'],
      ['FIND', 'Position of one text inside another.', '=FIND("@",B6)'],
      ['LEFT', 'Characters from the start: the part before @.', '=LEFT(B6,FIND("@",B6)-1)'],
      ['RIGHT', 'Characters from the end: the domain.', '=RIGHT(B6,LEN(B6)-FIND("@",B6))'],
      ['MID', 'Characters from the middle.', '=MID(B6,5,7)'],
      ['SUBSTITUTE', 'Replaces text.', '=SUBSTITUTE(B6,"example.com","spreads.app")'],
      ['CONCAT', 'Joins text together.', '=CONCAT(PROPER(TRIM(B5))," <",B6,">")'],
      ['TEXTJOIN', 'Joins a range with a separator: every rep once.', `=TEXTJOIN(", ",TRUE,UNIQUE(${REP}))`],
      ['TEXT', 'Formats a number as text.', '=TEXT(B8,"$#,##0.00")'],
      ['TEXT', 'Formats a date as text.', '=TEXT(B7,"dddd, mmmm d, yyyy")'],
      ['VALUE', 'Turns text into a number.', '=VALUE("41")+1'],
      ['REPT', 'Repeats text: a tiny bar chart.', '=REPT("■",ROUND(B8/250,0))'],
      ['EXACT', 'Compares text, case and all.', '=EXACT("Ada","ada")'],
    ]],
    ['Dates', [
      ['TODAY', 'Today\'s date (updates every day).', '=TODAY()', DATE],
      ['YEAR', 'The year of a date.', '=YEAR(B7)'],
      ['MONTH', 'The month (1–12).', '=MONTH(B7)'],
      ['DAY', 'The day of the month.', '=DAY(B7)'],
      ['WEEKDAY', 'Day of the week (2 = Monday is 1).', '=WEEKDAY(B7,2)'],
      ['DATE', 'Builds a date: the first of next month.', '=DATE(YEAR(B7),MONTH(B7)+1,1)', DATE],
      ['EDATE', 'The same day 3 months later.', '=EDATE(B7,3)', DATE],
      ['EOMONTH', 'The last day of the month.', '=EOMONTH(B7,0)', DATE],
      ['WORKDAY', '10 working days later (skips weekends).', '=WORKDAY(B7,10)', DATE],
      ['NETWORKDAYS', 'Working days left in the month.', '=NETWORKDAYS(B7,EOMONTH(B7,0))'],
      ['DAYS', 'Days between two dates.', '=DAYS(EOMONTH(B7,0),B7)'],
      ['DATEDIF', 'Whole years since 1 Jan 2000.', '=DATEDIF(DATE(2000,1,1),B7,"y")'],
      ['YEARFRAC', 'The fraction of the year gone by.', '=YEARFRAC(DATE(YEAR(B7),1,1),B7)', '0.000'],
    ]],
  ])
}

function finance() {
  return tour('fn-finance', 'Finance', 'Finance', 'Loans, investments and valuation. Rates are per period, so a yearly rate is divided by 12 for monthly payments.', [
    ['Loan amount', 250000, MONEY0],
    ['Interest rate (yearly)', 0.06, PCT],
    ['Years', 30],
    null,
    ['Cash flow, year 0', -10000, MONEY0],
    ['Cash flow, year 1', 2500, MONEY0],
    ['Cash flow, year 2', 3000, MONEY0],
    ['Cash flow, year 3', 3500, MONEY0],
    ['Cash flow, year 4', 4000, MONEY0],
    ['Cash flow, year 5', 4500, MONEY0],
    null,
    ['Stock price', 100, MONEY0],
    ['Option strike', 105, MONEY0],
    ['Volatility (yearly)', 0.25, PCT],
    ['Years to expiry', 0.5],
  ], [
    ['Loans', [
      ['PMT', 'The monthly payment.', '=PMT(B6/12,B7*12,-B5)', MONEY0],
      ['IPMT', 'Interest in the first payment.', '=IPMT(B6/12,1,B7*12,-B5)', MONEY0],
      ['PPMT', 'Principal repaid in the first payment.', '=PPMT(B6/12,1,B7*12,-B5)', MONEY0],
      ['CUMIPMT', 'All the interest over the loan.', '=-CUMIPMT(B6/12,B7*12,B5,1,B7*12,0)', MONEY0],
      ['NPER', 'Months to repay paying 2,000 a month.', '=NPER(B6/12,-2000,B5)', '0.0'],
      ['RATE', 'The rate at which 10 payments of 1,000 repay 8,000.', '=RATE(10,-1000,8000)', PCT],
    ]],
    ['Investing', [
      ['FV', 'Saving 500 a month for 10 years.', '=FV(B6/12,10*12,-500)', MONEY0],
      ['PV', 'What 12,000 a year for 10 years is worth today.', '=PV(B6,10,-12000)', MONEY0],
      ['NPV', 'Net present value (year 0 is not discounted).', '=B9+NPV(B6,B10:B14)', MONEY0],
      ['IRR', 'The rate that makes NPV zero.', '=IRR(B9:B14)', PCT],
      ['MIRR', 'IRR with a finance and a reinvestment rate.', '=MIRR(B9:B14,B6,B6)', PCT],
      ['EFFECT', 'The yearly rate after monthly compounding.', '=EFFECT(B6,12)', PCT],
      ['SLN', 'Straight-line depreciation per year.', '=SLN(12000,2000,5)', MONEY0],
    ]],
    ['Spreads extras', [
      ['CAGR', 'Compound annual growth from 100 to 180 in 5 years.', '=CAGR(100,180,5)', PCT],
      ['PAYBACK', 'Years until the cash flows pay back.', '=PAYBACK(B9:B14)', '0.00'],
      ['WACC', 'Weighted average cost of capital.', '=WACC(600,400,0.1,0.05,0.25)', PCT],
      ['CAPM', 'Expected return for a beta of 1.2.', '=CAPM(0.04,1.2,0.055)', PCT],
      ['BS.PRICE', 'Black-Scholes price of a call option.', '=BS.PRICE("call",B16,B17,B19,B18,B6)', MONEY0],
      ['BS.DELTA', 'How much the call moves per 1 of stock price.', '=BS.DELTA("call",B16,B17,B19,B18,B6)', '0.000'],
    ]],
  ], 'Spreads extras are Spreads\' own functions: Excel shows #NAME? for them.')
}

export function functionsTour(): Partial<IWorkbookData> {
  return book('Functions', [start(), sales(), mathStats(), logicLookup(), arrays(), textDates(), finance()])
}
