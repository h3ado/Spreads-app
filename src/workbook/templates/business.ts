/**
 * More templates for the gallery's Business group, built in code with sheet-builder.ts:
 * cash flow forecast, profit and loss, quote, staff rota, leave tracker, OKR tracker, risk
 * register, issue tracker, billable hours, price list, KPI scorecard and asset register.
 * Yellow cells are inputs; everything else is formulas over them. Pure.
 *
 * The two month grids (cash flow, profit and loss) chart a small table of formulas beside the
 * grid rather than the grid's own rows: a chart of several one-row areas joins them side by
 * side (charts/data.ts combineAreas), and the xlsx export keeps only a chart's first area.
 * Neither grid freezes its header rows: a chart that crosses frozen rows is cut in two when
 * the sheet scrolls.
 */
import type { IStyleData, IWorkbookData } from '@univerjs/presets'
import type { GeneralTemplate } from './general'
import {
  BAD, book, type Cell, col, dataBar, dateIn, dateOut, DONE, formulaIs, GOOD, HEAD, INPUT, JAN1, KPI, LABEL, money, NOTE, NUM, numberIs, PCT, PCT1, pctIn, sheet, SUB, textIs, TITLE, TOTAL, WARN,
} from './sheet-builder'
import { chart } from './template-charts'

type Cells = Record<string, Cell>

/** A yellow input cell: the sample value, or empty when there is none. */
const input = (v?: string | number, s: IStyleData = INPUT): Cell => (v === undefined ? { s } : { v, s })

/** Looks beside the shared Good, Bad and Warn (all pass 4.5:1). */
const INFO: IStyleData = { bg: { rgb: '#DDEBF7' }, cl: { rgb: '#1F4E78' } }
const CRITICAL: IStyleData = { bg: { rgb: '#C00000' }, cl: { rgb: '#FFFFFF' }, bl: 1 }
const STRONG: IStyleData = { bg: { rgb: '#1D6F42' }, cl: { rgb: '#FFFFFF' }, bl: 1 }
const GREY: IStyleData = { cl: { rgb: '#595959' } }
const RED_TEXT: IStyleData = { cl: { rgb: '#9C0006' } }
const GREEN_TEXT: IStyleData = { cl: { rgb: '#006100' } }
/** A key row of a grid: the KPI fill at the grid's own text size. */
const KEY: IStyleData = { bl: 1, bg: { rgb: '#E2EFDA' } }
/** A group label inside a grid ("Cash in", "Operating expenses"). */
const GROUP: IStyleData = { bl: 1, cl: { rgb: '#1D6F42' } }
const ONE_DECIMAL: IStyleData = { n: { pattern: '0.0' } }
const RIGHT = 3
const CENTRE = 2

/** A header row from the column `first`: ">Label" sits to the right, over numbers, and "^Label" in the centre. */
function heads(cells: Cells, row: number, labels: string[], first = 0): void {
  labels.forEach((label, i) => {
    const ht = label.startsWith('>') ? RIGHT : label.startsWith('^') ? CENTRE : undefined
    cells[`${col(first + i)}${row}`] = { v: ht ? label.slice(1) : label, s: ht ? { ...HEAD, ht } : HEAD }
  })
}

/** A day of 2026 as a serial number. */
const day = (month: number, d: number): number => JAN1 + [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334][month - 1] + d - 1

/** The columns of a twelve-month grid: B to M. */
const MONTHS = Array.from({ length: 12 }, (_, i) => col(1 + i))
/**
 * The name of the month `i` months after the date in B4, as text: the sums below a header must
 * not find a number above them. "Jan '26", because Univer marks text it could read as a date
 * ("Jan 26") as a number stored as text.
 */
const monthName = (i: number): string => `=IF($B$4="","",TEXT(EDATE($B$4,${i}),"mmm 'yy"))`

// ---------------------------------------------------------------- Cash flow forecast

function cashFlow(): Partial<IWorkbookData> {
  const ID = 'cash-flow'
  const whole = (s: IStyleData = {}): IStyleData => ({ ...s, ...NUM })
  const cells: Cells = {
    A1: { v: 'Cash Flow Forecast', s: TITLE },
    A2: { v: 'Type what you expect to come in and go out each month. The balance carries forward, and a month that ends below zero turns red.', s: SUB },
    A4: { v: 'First month', s: LABEL }, B4: { v: JAN1, s: dateIn },
    A5: { v: 'Opening cash', s: LABEL }, B5: { v: 12000, s: whole(INPUT) },
    D4: { v: 'Lowest closing balance', s: LABEL }, F4: { f: '=MIN(B23:M23)', s: whole(KPI) },
    D5: { v: 'which is in', s: LABEL }, F5: { f: '=INDEX(B7:M7,MATCH(MIN(B23:M23),B23:M23,0))', s: { ...KPI, ht: RIGHT } },
    H4: { v: 'Months below zero', s: LABEL }, J4: { f: '=COUNTIF(B23:M23,"<0")', s: KPI },
    H5: { v: 'Balance at year end', s: LABEL }, J5: { f: '=M23', s: whole(KPI) },
    A7: { v: 'Month', s: HEAD }, N7: { v: 'Total', s: { ...HEAD, ht: RIGHT } },
    A8: { v: 'Opening balance', s: LABEL },
    A9: { v: 'Cash in', s: GROUP },
    A13: { v: 'Total cash in', s: TOTAL },
    A14: { v: 'Cash out', s: GROUP },
    A21: { v: 'Total cash out', s: TOTAL },
    A22: { v: 'Net cash flow', s: LABEL },
    A23: { v: 'Closing balance', s: KEY },
    P30: { v: 'The chart reads this table.', s: NOTE },
  }
  // A healthy year: the balance never goes below zero. Equipment bought in February is partly
  // paid for by a loan, and tax falls due each quarter.
  const lines: Array<[row: number, label: string, values: number[]]> = [
    [10, 'Sales', [18000, 17500, 19500, 21000, 22500, 24000, 22000, 20500, 23000, 26000, 28000, 31000]],
    [11, 'Other income', [0, 0, 1200, 0, 0, 1200, 0, 0, 1200, 0, 0, 1200]],
    [12, 'Loans and investment', [0, 8000, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]],
    [15, 'Stock and materials', [7200, 7000, 7800, 8400, 9000, 9600, 8800, 8200, 9200, 10400, 11200, 12400]],
    [16, 'Wages', [6800, 6800, 6800, 6800, 6800, 6800, 7200, 7200, 7200, 7200, 7200, 7200]],
    [17, 'Rent and utilities', [2400, 2400, 2400, 2400, 2400, 2400, 2400, 2400, 2400, 2400, 2400, 2400]],
    [18, 'Marketing', [900, 900, 1800, 900, 900, 1800, 900, 900, 1800, 900, 2400, 2400]],
    [19, 'Tax', [0, 0, 0, 3600, 0, 0, 3900, 0, 0, 4200, 0, 0]],
    [20, 'Equipment and other', [500, 9500, 500, 500, 500, 500, 500, 3500, 500, 500, 500, 500]],
  ]
  for (const [r, label, values] of lines) {
    cells[`A${r}`] = input(label)
    MONTHS.forEach((c, i) => (cells[`${c}${r}`] = input(values[i], whole(INPUT))))
  }
  MONTHS.forEach((c, i) => {
    cells[`${c}7`] = { f: monthName(i), s: { ...HEAD, ht: RIGHT } }
    cells[`${c}8`] = { f: i === 0 ? '=B5' : `=${MONTHS[i - 1]}23`, s: whole() }
    cells[`${c}13`] = { f: `=SUM(${c}10:${c}12)`, s: whole(TOTAL) }
    cells[`${c}21`] = { f: `=SUM(${c}15:${c}20)`, s: whole(TOTAL) }
    cells[`${c}22`] = { f: `=${c}13-${c}21`, s: whole(LABEL) }
    cells[`${c}23`] = { f: `=${c}8+${c}22`, s: whole(KEY) }
    // The chart's table: one month a row.
    cells[`P${18 + i}`] = { f: `=${c}7` }
    cells[`Q${18 + i}`] = { f: `=${c}23`, s: whole() }
  })
  // Totals of the flows only: a year's total of the balances would mean nothing, and N23 stays
  // empty so that the formulas reading B23:M23 have no number beside the range.
  for (const r of [10, 11, 12, 13, 15, 16, 17, 18, 19, 20, 21, 22]) {
    cells[`N${r}`] = { f: `=SUM(B${r}:M${r})`, s: whole(r === 13 || r === 21 ? TOTAL : r === 22 ? LABEL : {}) }
  }
  heads(cells, 17, ['Month', '>Closing balance'], 15)
  return book('Cash Flow Forecast', [sheet(ID, 'Cash flow', cells, { 0: 200, 13: 100, 14: 24, 15: 90, 16: 130 }, undefined, {
    formats: [
      numberIs('B23:M23', 'lessThan', 0, BAD), numberIs('Q18:Q29', 'lessThan', 0, BAD), numberIs('B22:N22', 'lessThan', 0, RED_TEXT),
      numberIs('F4', 'lessThan', 0, BAD), numberIs('J5', 'lessThan', 0, BAD), numberIs('J4', 'greaterThan', 0, BAD),
    ],
    drawings: [chart(ID, 'cash-chart', 'column', 'P17:Q29', 'Closing balance by month', { at: 'P4', width: 620, height: 280 },
      'Column chart of the closing cash balance at the end of each of the twelve months.', { headers: true, categories: true })],
  })])
}

// ---------------------------------------------------------------- Profit and loss

function profitAndLoss(): Partial<IWorkbookData> {
  const ID = 'pnl'
  const whole = (s: IStyleData = {}): IStyleData => ({ ...s, ...NUM })
  const cells: Cells = {
    A1: { v: 'Profit and Loss', s: TITLE },
    A2: { v: 'Type each month\'s revenue and costs in the yellow cells. Profit, margins, tax and the year\'s totals calculate; a loss turns red.', s: SUB },
    A4: { v: 'First month', s: LABEL }, B4: { v: JAN1, s: dateIn },
    A5: { v: 'Tax rate', s: LABEL }, B5: { v: 0.2, s: pctIn() },
    D4: { v: 'Revenue this year', s: LABEL }, F4: { f: '=N12', s: whole(KPI) },
    D5: { v: 'Net profit this year', s: LABEL }, F5: { f: '=N32', s: whole(KPI) },
    H4: { v: 'Gross margin', s: LABEL }, J4: { f: '=N18', s: { ...KPI, ...PCT1 } },
    H5: { v: 'Net margin', s: LABEL }, J5: { f: '=N33', s: { ...KPI, ...PCT1 } },
    A7: { v: 'Month', s: HEAD }, N7: { v: 'Total', s: { ...HEAD, ht: RIGHT } }, O7: { v: '% of revenue', s: { ...HEAD, ht: RIGHT } },
    A8: { v: 'Revenue', s: GROUP },
    A12: { v: 'Total revenue', s: TOTAL },
    A13: { v: 'Cost of sales', s: GROUP },
    A16: { v: 'Total cost of sales', s: TOTAL },
    A17: { v: 'Gross profit', s: KEY },
    A18: { v: 'Gross margin', s: NOTE },
    A19: { v: 'Operating expenses', s: GROUP },
    A27: { v: 'Total operating expenses', s: TOTAL },
    A28: { v: 'Operating profit', s: KEY },
    A29: { v: 'Operating margin', s: NOTE },
    A31: { v: 'Tax', s: LABEL },
    A32: { v: 'Net profit', s: KEY },
    A33: { v: 'Net margin', s: NOTE },
    Q30: { v: 'The chart reads this table.', s: NOTE },
  }
  // A healthy year: every month makes a profit, the quiet month of August only just.
  const lines: Array<[row: number, label: string, values: number[]]> = [
    [9, 'Product sales', [42000, 39500, 44000, 46500, 48000, 51000, 47500, 45000, 52500, 56000, 61000, 68000]],
    [10, 'Services', [8500, 8500, 9000, 9000, 9500, 9500, 9000, 7500, 10000, 10500, 11000, 11500]],
    [11, 'Other revenue', [600, 450, 700, 500, 650, 800, 550, 400, 750, 900, 1000, 1200]],
    [14, 'Materials', [16000, 15000, 16700, 17700, 18200, 19400, 18000, 17100, 20000, 21300, 23200, 25800]],
    [15, 'Direct labour', [9200, 9200, 9200, 9600, 9600, 9600, 9600, 9600, 10400, 10400, 10400, 10400]],
    [20, 'Salaries', [14500, 14500, 14500, 14500, 14500, 14500, 15800, 15800, 15800, 15800, 15800, 15800]],
    [21, 'Rent', [3200, 3200, 3200, 3200, 3200, 3200, 3200, 3200, 3200, 3200, 3200, 3200]],
    [22, 'Utilities', [780, 760, 690, 610, 540, 520, 560, 570, 590, 640, 720, 800]],
    [23, 'Marketing', [2500, 2500, 6000, 2500, 2500, 4000, 2500, 2500, 6000, 2500, 5000, 7500]],
    [24, 'Software and subscriptions', [640, 640, 640, 640, 640, 640, 720, 720, 720, 720, 720, 720]],
    [25, 'Insurance', [450, 450, 450, 450, 450, 450, 450, 450, 450, 450, 450, 450]],
    [26, 'Other expenses', [900, 1100, 850, 3200, 950, 1000, 900, 1400, 1050, 950, 1100, 1300]],
  ]
  for (const [r, label, values] of lines) {
    cells[`A${r}`] = input(label)
    MONTHS.forEach((c, i) => (cells[`${c}${r}`] = input(values[i], whole(INPUT))))
  }
  MONTHS.forEach((c, i) => {
    cells[`${c}7`] = { f: monthName(i), s: { ...HEAD, ht: RIGHT } }
    cells[`${c}12`] = { f: `=SUM(${c}9:${c}11)`, s: whole(TOTAL) }
    cells[`${c}16`] = { f: `=SUM(${c}14:${c}15)`, s: whole(TOTAL) }
    cells[`${c}17`] = { f: `=${c}12-${c}16`, s: whole(KEY) }
    cells[`${c}27`] = { f: `=SUM(${c}20:${c}26)`, s: whole(TOTAL) }
    cells[`${c}28`] = { f: `=${c}17-${c}27`, s: whole(KEY) }
    cells[`${c}31`] = { f: `=MAX(0,${c}28*$B$5)`, s: whole() }
    cells[`${c}32`] = { f: `=${c}28-${c}31`, s: whole(KEY) }
    // The chart's table: one month a row.
    cells[`Q${18 + i}`] = { f: `=${c}7` }
    cells[`R${18 + i}`] = { f: `=${c}12`, s: whole() }
    cells[`S${18 + i}`] = { f: `=${c}32`, s: whole() }
  })
  // The year: sums for the amounts, and the months' own ratio for the three margins. Row 30 is
  // blank so that the operating margin in N29 does not sit between two sums.
  for (const r of [9, 10, 11, 12, 14, 15, 16, 17, 20, 21, 22, 23, 24, 25, 26, 27, 28, 31, 32]) {
    const style = [12, 16, 27].includes(r) ? TOTAL : [17, 28, 32].includes(r) ? KEY : {}
    cells[`N${r}`] = { f: `=SUM(B${r}:M${r})`, s: whole(style) }
    cells[`O${r}`] = { f: `=IF($N$12=0,0,N${r}/$N$12)`, s: { ...style, ...PCT1 } }
  }
  for (const [r, profit] of [[18, 17], [29, 28], [33, 32]]) {
    for (const c of [...MONTHS, 'N']) cells[`${c}${r}`] = { f: `=IF(${c}12=0,0,${c}${profit}/${c}12)`, s: { ...NOTE, ...PCT1 } }
  }
  heads(cells, 17, ['Month', '>Revenue', '>Net profit'], 16)
  const widths: Record<number, number> = { 0: 220, 13: 100, 14: 105, 15: 24, 16: 90, 17: 110, 18: 110 }
  MONTHS.forEach((_, i) => (widths[1 + i] = 84))
  return book('Profit and Loss', [sheet(ID, 'Profit and loss', cells, widths, undefined, {
    formats: [
      numberIs('B17:N17', 'lessThan', 0, BAD), numberIs('B28:N28', 'lessThan', 0, BAD), numberIs('B32:N32', 'lessThan', 0, BAD),
      numberIs('S18:S29', 'lessThan', 0, BAD), numberIs('F5', 'lessThan', 0, BAD), numberIs('J5', 'lessThan', 0, BAD),
    ],
    drawings: [chart(ID, 'pnl-chart', 'combo', 'Q17:S29', 'Revenue and net profit by month', { at: 'Q4', width: 620, height: 280 },
      'Chart of revenue as columns and net profit as a line, for each of the twelve months.', { headers: true, categories: true })],
  })])
}

// ---------------------------------------------------------------- Quote

function quote(): Partial<IWorkbookData> {
  // Quantity × price × discount, summed over the items.
  const discounts = 'SUMPRODUCT(B15:B22,D15:D22,E15:E22)'
  const cells: Cells = {
    A1: { v: 'Quote', s: TITLE },
    A2: { v: 'Fill in the yellow cells. Amounts, tax, the deposit and the valid-until date calculate.', s: SUB },
    A4: { v: 'From', s: LABEL }, A5: input('Your company'), A6: input('123 Street, City'), A7: input('email@example.com'),
    A9: { v: 'For', s: LABEL }, A10: input('Customer name'), A11: input('Customer address'), A12: input('customer@example.com'),
    D4: { v: 'Quote number', s: LABEL }, F4: input('Q-1001', { ...INPUT, ht: RIGHT }),
    D5: { v: 'Date', s: LABEL }, F5: { f: '=TODAY()', s: dateIn },
    D6: { v: 'Valid for (days)', s: LABEL }, F6: input(30),
    D7: { v: 'Valid until', s: LABEL }, F7: { f: '=IF(F5="","",F5+F6)', s: { ...dateOut, bl: 1 } },
    // Row 23 stays empty between the items and the subtotal.
    A24: { f: `=IF(${discounts}=0,"","Includes discounts of "&TEXT(${discounts},"#,##0.00"))`, s: NOTE },
    D24: { v: 'Subtotal', s: LABEL }, F24: { f: '=SUM(F15:F22)', s: money() },
    D25: { v: 'Tax rate', s: LABEL }, F25: { v: 0.2, s: pctIn('0.0%') },
    D26: { v: 'Tax', s: LABEL }, F26: { f: '=F24*F25', s: money() },
    D27: { v: 'Total', s: KPI }, E27: { s: KPI }, F27: { f: '=F24+F26', s: money(KPI) },
    D28: { v: 'Deposit %', s: LABEL }, F28: { v: 0.3, s: pctIn() },
    D29: { v: 'Deposit due', s: LABEL }, F29: { f: '=F27*F28', s: money() },
    D30: { v: 'Balance on completion', s: LABEL }, F30: { f: '=F27-F29', s: money(LABEL) },
    A26: { v: 'Terms', s: LABEL },
    A27: input('Valid until the date shown above.'),
    A28: input('The deposit confirms the order.'),
    A29: input('The balance is due on completion.'),
    A30: input('Prices exclude anything not listed here.'),
  }
  heads(cells, 14, ['Description', '^Qty', 'Unit', '>Unit price', '>Discount %', '>Amount'])
  const items: Array<[string, number, string, number, number?]> = [
    ['Discovery workshop', 1, 'days', 950], ['Design and prototyping', 6, 'days', 780, 0.1], ['Development', 80, 'hours', 95, 0.05],
    ['Testing and handover', 16, 'hours', 85], ['Hosting and support', 12, 'months', 120, 0.15], ['Training session', 2, 'each', 450],
  ]
  for (let i = 0; i < 8; i++) {
    const r = 15 + i
    const [description, qty, unit, price, discount] = items[i] ?? []
    cells[`A${r}`] = input(description)
    cells[`B${r}`] = input(qty, { ...INPUT, ht: CENTRE })
    cells[`C${r}`] = input(unit)
    cells[`D${r}`] = input(price, money(INPUT))
    cells[`E${r}`] = input(discount, pctIn())
    cells[`F${r}`] = { f: `=IF(OR(B${r}="",D${r}=""),"",B${r}*D${r}*(1-E${r}))`, s: money() }
  }
  return book('Quote', [sheet('quote', 'Quote', cells, { 0: 290, 1: 70, 2: 95, 3: 110, 4: 100, 5: 130 }, undefined, {
    lists: [['C15:C22', ['hours', 'days', 'each', 'months'], false]],
    // A quote that has run out.
    formats: [formulaIs('F7', '=AND(ISNUMBER($F$7),$F$7<TODAY())', BAD)],
  })])
}

// ---------------------------------------------------------------- Staff rota

function rota(): Partial<IWorkbookData> {
  const cells: Cells = {
    A1: { v: 'Staff Rota', s: TITLE },
    A2: { v: 'Type the hours each person works each day. Hours, pay and the cover for each day calculate; a day short of staff turns red.', s: SUB },
    A4: { v: 'Week starting', s: LABEL }, B4: { v: day(1, 5), s: dateIn },
    A5: { v: 'Minimum staff per day', s: LABEL }, B5: input(4),
    D4: { v: 'Hours this week', s: LABEL }, G4: { f: '=J20', s: KPI },
    D5: { v: 'Days short of staff', s: LABEL }, G5: { f: '=COUNTIF(C19:I19,"<"&B5)', s: KPI },
    I4: { v: 'Pay this week', s: LABEL }, K4: { f: '=L20', s: money(KPI) },
    A19: { v: 'Staff on shift', s: LABEL },
    A20: { v: 'Hours per day', s: TOTAL }, B20: { s: TOTAL }, K20: { s: TOTAL },
    J20: { f: '=SUM(J8:J17)', s: TOTAL }, L20: { f: '=SUM(L8:L17)', s: money(TOTAL) },
  }
  heads(cells, 7, ['Employee', 'Role'])
  heads(cells, 7, ['>Hours', '>Hourly rate', '>Pay'], 9)
  const people: Array<[string, string, Array<number | undefined>, number]> = [
    ['Alex Kim', 'Manager', [8, 8, 8, 8, 8, undefined, undefined], 24],
    ['Bea Novak', 'Supervisor', [undefined, 8, 8, 8, 8, 8, undefined], 19.5],
    ['Chris Duarte', 'Barista', [6, 6, 6, undefined, 8, 8, 8], 15],
    ['Dana Okafor', 'Barista', [8, undefined, 8, 8, undefined, 8, 6], 15],
    ['Eli Brandt', 'Kitchen', [7, 7, undefined, 7, 7, 7, undefined], 16.5],
    ['Farah Haddad', 'Kitchen', [undefined, undefined, 7, 7, 7, 8, 8], 16.5],
    ['Gus Lindqvist', 'Server', [undefined, undefined, undefined, 5, 6, 8, 8], 14],
    ['Hana Sato', 'Server', [5, 5, 5, undefined, undefined, 6, undefined], 14],
  ]
  for (let i = 0; i < 10; i++) {
    const r = 8 + i
    const [name, role, hours, rate] = people[i] ?? []
    cells[`A${r}`] = input(name)
    cells[`B${r}`] = input(role)
    for (let d = 0; d < 7; d++) cells[`${col(2 + d)}${r}`] = input(hours?.[d], { ...INPUT, ht: CENTRE })
    // The only formula over the seven days: a second one would have this total beside its range.
    cells[`J${r}`] = { f: `=IF(A${r}="","",SUM(C${r}:I${r}))`, s: LABEL }
    cells[`K${r}`] = input(rate, money(INPUT))
    cells[`L${r}`] = { f: `=IF(OR(J${r}="",K${r}=""),"",J${r}*K${r})`, s: money() }
  }
  for (let d = 0; d < 7; d++) {
    const c = col(2 + d)
    cells[`${c}7`] = { f: `=IF($B$4="","",TEXT($B$4${d ? `+${d}` : ''},"ddd d"))`, s: { ...HEAD, ht: CENTRE } }
    // Row 18 is blank, so neither of these has a number at the end of the hours it reads.
    cells[`${c}19`] = { f: `=COUNTIF(${c}8:${c}17,">0")`, s: { ...LABEL, ht: CENTRE } }
    cells[`${c}20`] = { f: `=SUM(${c}8:${c}17)`, s: { ...TOTAL, ht: CENTRE } }
  }
  const widths: Record<number, number> = { 0: 170, 1: 110, 9: 70, 10: 95, 11: 100 }
  for (let d = 0; d < 7; d++) widths[2 + d] = 66
  return book('Staff Rota', [sheet('rota', 'Rota', cells, widths, undefined, {
    lists: [['B8:B17', ['Manager', 'Supervisor', 'Barista', 'Kitchen', 'Server'], false]],
    // A formula, not "greater than 40": that rule also colours the empty text of a spare row.
    formats: [formulaIs('J8:J17', '=AND(ISNUMBER($J8),$J8>40)', WARN), formulaIs('C19:I19', '=C19<$B$5', BAD), numberIs('G5', 'greaterThan', 0, BAD)],
  })])
}

// ---------------------------------------------------------------- Leave tracker

function leave(): Partial<IWorkbookData> {
  const requestsOf = (kind: string, status: string, r: number) =>
    `=IF(A${r}="","",SUMIFS(Requests!$E$5:$E$30,Requests!$A$5:$A$30,A${r},Requests!$B$5:$B$30,"${kind}",Requests!$F$5:$F$30,"${status}"))`
  const team: Cells = {
    A1: { v: 'Leave Tracker', s: TITLE },
    A2: { v: 'List the team and their allowance here, and log every request on the Requests sheet. Days taken and days remaining calculate.', s: SUB },
    A4: { v: 'Holiday days taken', s: LABEL }, B4: { f: '=SUM(C9:C18)', s: KPI },
    A5: { v: 'Requests to decide', s: LABEL }, B5: { f: '=COUNTIF(Requests!$F$5:$F$30,"Pending")', s: KPI },
    A6: { v: 'Over their allowance', s: LABEL }, B6: { f: '=COUNTIF(E9:E18,"<0")', s: KPI },
    H19: { v: 'Working days leave out weekends and these dates.', s: NOTE },
  }
  heads(team, 8, ['Employee', '>Allowance (days)', '>Taken', '>Pending', '>Remaining', '>Sick days'])
  heads(team, 8, ['Public holiday', '>Date'], 7)
  const people: Array<[string, number]> = [['Alex Kim', 25], ['Bea Novak', 25], ['Chris Duarte', 22], ['Dana Okafor', 28], ['Eli Brandt', 25], ['Farah Haddad', 20], ['Gus Lindqvist', 25], ['Hana Sato', 22]]
  const holidays: Array<[string, number]> = [['New Year\'s Day', day(1, 1)], ['Spring holiday', day(4, 6)], ['May Day', day(5, 1)], ['Summer holiday', day(8, 31)], ['Winter holiday', day(12, 25)]]
  for (let i = 0; i < 10; i++) {
    const r = 9 + i
    const [name, allowance] = people[i] ?? []
    const [holiday, date] = holidays[i] ?? []
    team[`A${r}`] = input(name)
    team[`B${r}`] = input(allowance)
    team[`C${r}`] = { f: requestsOf('Holiday', 'Approved', r) }
    team[`D${r}`] = { f: requestsOf('Holiday', 'Pending', r) }
    team[`E${r}`] = { f: `=IF(A${r}="","",B${r}-C${r})`, s: LABEL }
    team[`F${r}`] = { f: requestsOf('Sick', '<>Declined', r) }
    team[`H${r}`] = input(holiday)
    team[`I${r}`] = input(date, dateIn)
  }

  const requests: Cells = {
    A1: { v: 'Leave Requests', s: TITLE },
    A2: { v: 'One row for each request. Pick the employee, the type and the status; working days leave out weekends and the public holidays on the Team sheet.', s: SUB },
  }
  heads(requests, 4, ['Employee', 'Type', '>From', '>To', '^Working days', 'Status', 'Note'])
  const rows: Array<[string, string, number, number, string, string?]> = [
    ['Alex Kim', 'Holiday', day(2, 16), day(2, 20), 'Approved', 'Half-term week'],
    ['Bea Novak', 'Sick', day(3, 3), day(3, 4), 'Approved', 'Flu'],
    ['Chris Duarte', 'Holiday', day(4, 6), day(4, 17), 'Approved', 'Spring break'],
    ['Dana Okafor', 'Holiday', day(5, 18), day(5, 22), 'Declined', 'Clashes with the stocktake'],
    ['Farah Haddad', 'Holiday', day(6, 1), day(6, 12), 'Approved', 'Family visit'],
    ['Eli Brandt', 'Other', day(6, 15), day(6, 15), 'Approved', 'Moving house'],
    ['Farah Haddad', 'Holiday', day(7, 20), day(7, 31), 'Approved'],
    ['Chris Duarte', 'Holiday', day(8, 3), day(8, 14), 'Approved', 'Summer holiday'],
    ['Gus Lindqvist', 'Holiday', day(8, 24), day(9, 4), 'Pending'],
    ['Hana Sato', 'Sick', day(9, 9), day(9, 11), 'Approved'],
    ['Farah Haddad', 'Holiday', day(10, 26), day(10, 28), 'Pending', 'Would go over the allowance'],
    ['Alex Kim', 'Holiday', day(12, 21), day(12, 31), 'Pending', 'Year-end break'],
  ]
  for (let i = 0; i < 26; i++) {
    const r = 5 + i
    const [name, kind, from, to, status, note] = rows[i] ?? []
    requests[`A${r}`] = input(name)
    requests[`B${r}`] = input(kind)
    requests[`C${r}`] = input(from, dateIn)
    requests[`D${r}`] = input(to, dateIn)
    requests[`E${r}`] = { f: `=IF(OR(C${r}="",D${r}=""),"",NETWORKDAYS(C${r},D${r},Team!$I$9:$I$18))`, s: { ...LABEL, ht: CENTRE } }
    requests[`F${r}`] = input(status)
    requests[`G${r}`] = input(note)
  }
  return book('Leave Tracker', [
    sheet('team', 'Team', team, { 0: 170, 1: 140, 2: 80, 3: 80, 4: 100, 5: 90, 6: 24, 7: 170, 8: 110 }, undefined, {
      formats: [
        formulaIs('E9:E18', '=AND(ISNUMBER($E9),$E9<0)', BAD), formulaIs('E9:E18', '=AND(ISNUMBER($E9),$E9<=3)', WARN),
        numberIs('B6', 'greaterThan', 0, BAD),
      ],
    }),
    sheet('requests', 'Requests', requests, { 0: 170, 1: 100, 2: 105, 3: 105, 4: 120, 5: 110, 6: 280 }, { rows: 4, columns: 0 }, {
      lists: [['A5:A30', '=Team!$A$9:$A$18'], ['B5:B30', ['Holiday', 'Sick', 'Other']], ['F5:F30', ['Approved', 'Pending', 'Declined']]],
      formats: [textIs('F5:F30', 'Approved', GOOD), textIs('F5:F30', 'Pending', WARN), textIs('F5:F30', 'Declined', BAD)],
    }),
  ])
}

// ---------------------------------------------------------------- OKR tracker

function okr(): Partial<IWorkbookData> {
  const status = (cell: string) => `IFS(${cell}>=1,"Done",${cell}>=0.7,"On track",${cell}>=0.4,"At risk",TRUE,"Off track")`
  const cells: Cells = {
    A1: { v: 'OKR Tracker', s: TITLE },
    A2: { v: 'Objectives and their key results for the quarter. Type where each key result started, its target and where it is now; progress and status calculate.', s: SUB },
    A4: { v: 'Quarter', s: LABEL }, B4: input('Q1 2026'),
    A5: { v: 'Overall progress', s: KPI }, B5: { f: '=IFERROR(AVERAGE(F8,F14,F20),"")', s: { ...KPI, ...PCT } },
    C5: { f: `=IF(B5="","",${status('B5')})`, s: { ...LABEL, ht: CENTRE } },
  }
  heads(cells, 7, ['Objective and its key results', 'Owner', '>Start', '>Target', '>Current', '>Progress', '^Status'])
  type KeyResult = [name: string, owner: string, start: number, target: number, current: number, format: IStyleData]
  const objectives: Array<[string, KeyResult[]]> = [
    ['Objective 1: Grow recurring revenue', [
      ['Monthly recurring revenue', 'Maya', 80000, 100000, 93500, NUM],
      ['New customers signed', 'Leo', 0, 40, 31, {}],
      ['Customers lost each month', 'Maya', 0.05, 0.03, 0.034, PCT1],
    ]],
    ['Objective 2: Delight our customers', [
      ['Customer satisfaction score (out of 5)', 'Ava', 4.1, 4.6, 4.6, ONE_DECIMAL],
      ['Hours to the first reply', 'Ava', 12, 4, 9, {}],
      ['Help articles published', 'Noah', 0, 25, 14, {}],
    ]],
    ['Objective 3: Ship a faster product', [
      ['Page load time (seconds)', 'Noah', 3.2, 1.5, 2.1, ONE_DECIMAL],
      ['Sessions without a crash', 'Leo', 0.97, 0.995, 0.991, PCT1],
      ['Releases shipped', 'Leo', 0, 6, 5, {}],
    ]],
  ]
  objectives.forEach(([objective, results], block) => {
    // Five rows a block and a blank row after it: the average must not border the next objective.
    const top = 8 + block * 6
    cells[`A${top}`] = input(objective, { ...INPUT, bl: 1 })
    cells[`F${top}`] = { f: `=IFERROR(AVERAGE(F${top + 1}:F${top + 4}),"")`, s: { ...LABEL, ...PCT } }
    cells[`G${top}`] = { f: `=IF(F${top}="","",${status(`F${top}`)})`, s: { ...LABEL, ht: CENTRE } }
    for (let i = 0; i < 4; i++) {
      const r = top + 1 + i
      const [name, owner, start, target, current, format] = results[i] ?? []
      cells[`A${r}`] = input(name)
      cells[`B${r}`] = input(owner)
      cells[`C${r}`] = input(start, { ...INPUT, ...format })
      cells[`D${r}`] = input(target, { ...INPUT, ...format })
      cells[`E${r}`] = input(current, { ...INPUT, ...format })
      // The share of the way from start to target, whichever way the target lies; rounded so
      // that a key result exactly at a threshold is not thrown off it by the arithmetic.
      cells[`F${r}`] = { f: `=IF(OR(C${r}="",D${r}="",E${r}="",C${r}=D${r}),"",ROUND(MAX(0,MIN(1,(E${r}-C${r})/(D${r}-C${r}))),4))`, s: PCT }
      cells[`G${r}`] = { f: `=IF(F${r}="","",${status(`F${r}`)})`, s: { ht: CENTRE } }
    }
  })
  const colours = (range: string) => [textIs(range, 'Done', STRONG), textIs(range, 'On track', GOOD), textIs(range, 'At risk', WARN), textIs(range, 'Off track', BAD)]
  return book('OKR Tracker', [sheet('okr', 'OKRs', cells, { 0: 330, 1: 110, 2: 100, 3: 100, 4: 100, 5: 130, 6: 100 }, { rows: 7, columns: 0 }, {
    formats: [dataBar('F8:F24', '#63BE7B', 0, 1), ...colours('G8:G24'), ...colours('C5')],
  })])
}

// ---------------------------------------------------------------- Risk register

function risks(): Partial<IWorkbookData> {
  const cells: Cells = {
    A1: { v: 'Risk Register', s: TITLE },
    A2: { v: 'Score each risk from 1 to 5 for how likely it is and how much it would hurt. The rating, the summary and the heat map calculate.', s: SUB },
    A4: { v: 'Open risks', s: LABEL }, C4: { f: '=M12', s: KPI },
    A5: { v: 'Critical or high', s: LABEL }, C5: { f: '=M8+M9', s: KPI },
    L12: { v: 'Total open', s: TOTAL }, M12: { f: '=SUM(M8:M11)', s: { ...TOTAL, ht: CENTRE } },
    L14: { v: 'Open risks: likelihood down, impact across', s: LABEL },
    L15: { v: 'Likelihood ↓   Impact →', s: HEAD },
    L22: { v: 'Score = likelihood × impact: 15 or more is critical, 10 high, 5 medium.', s: NOTE },
    L23: { v: 'Likelihood: 1 rare, 2 unlikely, 3 possible, 4 likely, 5 almost certain.', s: NOTE },
    L24: { v: 'Impact: 1 negligible, 2 minor, 3 moderate, 4 major, 5 severe.', s: NOTE },
  }
  heads(cells, 7, ['ID', 'Risk', 'Category', '^Likelihood', '^Impact', '^Score', '^Rating', 'Owner', 'Mitigation', 'Status'])
  heads(cells, 7, ['Open risks', '^Count'], 11)
  const sample: Array<[string, string, number, number, string, string, string]> = [
    ['A key supplier delivers late', 'Supplier', 3, 4, 'Maya', 'Qualify a second supplier and hold more stock', 'Mitigating'],
    ['Customer data is lost or leaked', 'Technical', 2, 5, 'Leo', 'Encrypt backups; test a restore every quarter', 'Open'],
    ['A lead developer leaves mid-project', 'People', 3, 3, 'Ava', 'Document the system and pair on critical work', 'Open'],
    ['Costs run over the approved budget', 'Financial', 4, 4, 'Noah', 'Review spending monthly and keep a reserve', 'Open'],
    ['A new rule changes what we report', 'Legal', 2, 3, 'Maya', 'Follow the consultation and brief the team', 'Open'],
    ['The website fails in the busy season', 'Technical', 3, 5, 'Leo', 'Add a standby server and rehearse the switch', 'Mitigating'],
    ['A large customer pays late', 'Financial', 4, 2, 'Noah', 'Invoice on delivery and chase after two weeks', 'Open'],
    ['The office is closed by flood or fire', 'Operational', 1, 4, 'Ava', 'Work from home, with files kept in the cloud', 'Closed'],
    ['Training falls behind the launch', 'People', 2, 2, 'Maya', 'Book the sessions now and record them', 'Open'],
    ['Exchange rates raise import costs', 'Financial', 3, 2, 'Noah', 'Quote in our own currency where we can', 'Closed'],
  ]
  for (let i = 0; i < 20; i++) {
    const r = 8 + i
    const [risk, category, likelihood, impact, owner, mitigation, state] = sample[i] ?? []
    cells[`A${r}`] = input(risk ? `R-${String(i + 1).padStart(2, '0')}` : undefined)
    cells[`B${r}`] = input(risk)
    cells[`C${r}`] = input(category)
    cells[`D${r}`] = input(likelihood, { ...INPUT, ht: CENTRE })
    cells[`E${r}`] = input(impact, { ...INPUT, ht: CENTRE })
    cells[`F${r}`] = { f: `=IF(OR(D${r}="",E${r}=""),"",D${r}*E${r})`, s: { ...LABEL, ht: CENTRE } }
    cells[`G${r}`] = { f: `=IF(F${r}="","",IFS(F${r}>=15,"Critical",F${r}>=10,"High",F${r}>=5,"Medium",TRUE,"Low"))`, s: { ht: CENTRE } }
    cells[`H${r}`] = input(owner)
    cells[`I${r}`] = input(mitigation)
    cells[`J${r}`] = input(state)
  }
  const ratings: Array<[string, IStyleData]> = [['Critical', CRITICAL], ['High', BAD], ['Medium', WARN], ['Low', GOOD]]
  ratings.forEach(([rating, look], i) => {
    cells[`L${8 + i}`] = { v: rating, s: look }
    cells[`M${8 + i}`] = { f: `=COUNTIFS($G$8:$G$27,L${8 + i},$J$8:$J$27,"<>Closed")`, s: { ht: CENTRE } }
  })
  // The heat map: likelihood 5 to 1 down column L, impact 1 to 5 across row 15, and in each
  // square the number of open risks there (nothing when there are none).
  for (let i = 0; i < 5; i++) {
    cells[`${col(12 + i)}15`] = { v: i + 1, s: { ...HEAD, ht: CENTRE } }
    cells[`L${16 + i}`] = { v: 5 - i, s: { ...HEAD, ht: CENTRE } }
    for (let j = 0; j < 5; j++) {
      const c = col(12 + j)
      cells[`${c}${16 + i}`] = { f: `=LET(n,COUNTIFS($D$8:$D$27,$L${16 + i},$E$8:$E$27,${c}$15,$J$8:$J$27,"<>Closed"),IF(n=0,"",n))`, s: { bl: 1, ht: CENTRE } }
    }
  }
  const open = (rating: string) => `=AND($G8="${rating}",$J8<>"Closed")`
  const zone = (test: string) => `=$L16*M$15${test}`
  const widths: Record<number, number> = { 0: 60, 1: 290, 2: 125, 3: 90, 4: 75, 5: 65, 6: 85, 7: 90, 8: 340, 9: 110, 10: 24, 11: 180 }
  for (let i = 0; i < 5; i++) widths[12 + i] = 56
  return book('Risk Register', [sheet('risks', 'Risks', cells, widths, { rows: 7, columns: 0 }, {
    lists: [['C8:C27', ['Operational', 'Financial', 'Technical', 'Legal', 'People', 'Supplier'], false], ['J8:J27', ['Open', 'Mitigating', 'Closed']]],
    numbers: [['D8:E27', 1, 5]],
    formats: [
      // Closed rows first, so their rating keeps no colour.
      formulaIs('A8:J27', '=$J8="Closed"', GREY),
      formulaIs('G8:G27', open('Critical'), CRITICAL), formulaIs('G8:G27', open('High'), BAD), formulaIs('G8:G27', open('Medium'), WARN), formulaIs('G8:G27', open('Low'), GOOD),
      textIs('J8:J27', 'Open', WARN), textIs('J8:J27', 'Mitigating', INFO),
      // The heat map's zones, by the score of each square.
      formulaIs('M16:Q20', zone('>=15'), CRITICAL), formulaIs('M16:Q20', zone('>=10'), BAD), formulaIs('M16:Q20', zone('>=5'), WARN), formulaIs('M16:Q20', zone('<5'), GOOD),
    ],
  })])
}

// ---------------------------------------------------------------- Issue tracker

function issues(): Partial<IWorkbookData> {
  const cells: Cells = {
    A1: { v: 'Issue Tracker', s: TITLE },
    A2: { v: 'One row for each issue. Days open, the target for its priority and whether it is late calculate; set the targets in the table on the right.', s: SUB },
    A4: { v: 'Open and late', s: LABEL }, C4: { f: '=COUNTIFS($D$8:$D$27,"<>Done",$J$8:$J$27,"Late")', s: KPI },
    A5: { v: 'Average days to close', s: LABEL }, C5: { f: '=IFERROR(ROUND(AVERAGEIFS($H$8:$H$27,$D$8:$D$27,"Done"),1),"")', s: KPI },
  }
  heads(cells, 7, ['ID', 'Title', 'Priority', 'Status', 'Owner', '>Opened', '>Closed', '>Days open', '>Target days', '^Late?'])
  heads(cells, 7, ['Priority', '>Target days'], 11)
  heads(cells, 14, ['Status', '>Issues'], 11)
  const targets: Array<[string, number]> = [['P1', 2], ['P2', 5], ['P3', 15], ['P4', 30]]
  targets.forEach(([priority, days], i) => {
    cells[`L${8 + i}`] = priority
    cells[`M${8 + i}`] = input(days)
  })
  ;['Open', 'In progress', 'Blocked', 'Done'].forEach((state, i) => {
    cells[`L${15 + i}`] = state
    cells[`M${15 + i}`] = { f: `=COUNTIF($D$8:$D$27,L${15 + i})` }
  })
  // Opened and closed so many days ago: every offset differs, so no formula sits between two alike.
  const sample: Array<[string, string, string, string, number, number?]> = [
    ['The checkout button fails on small screens', 'P1', 'Done', 'Leo', 40, 39],
    ['The invoice PDF shows the wrong tax rate', 'P2', 'Done', 'Ava', 36, 28],
    ['Search ignores accented letters', 'P3', 'Done', 'Noah', 30, 19],
    ['Export to CSV drops the last row', 'P2', 'Done', 'Ava', 26, 23],
    ['Add a dark theme to the settings page', 'P4', 'Open', 'Maya', 22],
    ['The dashboard is slow with a year of data', 'P3', 'Blocked', 'Noah', 18],
    ['The password reset email arrives twice', 'P2', 'Done', 'Leo', 14, 11],
    ['Dates show in the wrong time zone', 'P3', 'In progress', 'Maya', 12],
    ['Tidy up the wording of the error messages', 'P4', 'Open', 'Ava', 9],
    ['Payments fail for one card type', 'P1', 'In progress', 'Leo', 2],
    ['The upload stops at large files', 'P2', 'Open', 'Noah', 1],
    ['Sign-in loops on the mobile app', 'P1', 'Open', 'Maya', 0],
  ]
  for (let i = 0; i < 20; i++) {
    const r = 8 + i
    const [title, priority, state, owner, opened, closed] = sample[i] ?? []
    cells[`A${r}`] = input(title ? `BUG-${101 + i}` : undefined)
    cells[`B${r}`] = input(title)
    cells[`C${r}`] = input(priority)
    cells[`D${r}`] = input(state)
    cells[`E${r}`] = input(owner)
    cells[`F${r}`] = opened === undefined ? { s: dateIn } : { f: opened ? `=TODAY()-${opened}` : '=TODAY()', s: dateIn }
    cells[`G${r}`] = closed === undefined ? { s: dateIn } : { f: `=TODAY()-${closed}`, s: dateIn }
    cells[`H${r}`] = { f: `=IF(F${r}="","",IF(G${r}="",TODAY(),G${r})-F${r})` }
    cells[`I${r}`] = { f: `=IF(C${r}="","",XLOOKUP(C${r},$L$8:$L$11,$M$8:$M$11,""))` }
    cells[`J${r}`] = { f: `=IF(OR(H${r}="",I${r}=""),"",IF(H${r}>I${r},"Late","OK"))`, s: { ht: CENTRE } }
  }
  return book('Issue Tracker', [sheet('issues', 'Issues', cells, { 0: 80, 1: 320, 2: 80, 3: 110, 4: 90, 5: 100, 6: 100, 7: 90, 8: 100, 9: 70, 10: 24, 11: 120, 12: 100 }, { rows: 7, columns: 0 }, {
    lists: [['C8:C27', ['P1', 'P2', 'P3', 'P4']], ['D8:D27', ['Open', 'In progress', 'Blocked', 'Done']]],
    formats: [
      // Finished rows first: what is done is no longer late or urgent.
      formulaIs('A8:J27', '=$D8="Done"', DONE),
      formulaIs('J8:J27', '=AND($J8="Late",$D8<>"Done")', BAD),
      formulaIs('C8:C27', '=AND($C8="P1",$D8<>"Done")', { bl: 1, cl: { rgb: '#9C0006' } }),
      textIs('D8:D27', 'Blocked', BAD), textIs('D8:D27', 'In progress', WARN), textIs('D8:D27', 'Open', INFO),
      numberIs('C4', 'greaterThan', 0, BAD),
    ],
  })])
}

// ---------------------------------------------------------------- Billable hours

function billable(): Partial<IWorkbookData> {
  const hours: IStyleData = ONE_DECIMAL
  const cells: Cells = {
    A1: { v: 'Billable Hours', s: TITLE },
    A2: { v: 'Log your time and pick the client; the rate comes from the client table on the right. Hours and amounts for each client, and what is still to invoice, calculate.', s: SUB },
    A4: { v: 'Hours logged', s: LABEL }, B4: { f: '=K15', s: { ...KPI, ...hours } },
    A5: { v: 'Amount logged', s: LABEL }, B5: { f: '=L15', s: money(KPI) },
    A6: { v: 'Still to invoice', s: LABEL }, B6: { f: '=M15', s: money(KPI) },
    I15: { v: 'Total', s: TOTAL }, J15: { s: TOTAL },
    K15: { f: '=SUM(K9:K14)', s: { ...TOTAL, ...hours } }, L15: { f: '=SUM(L9:L14)', s: money(TOTAL) }, M15: { f: '=SUM(M9:M14)', s: money(TOTAL) },
  }
  heads(cells, 8, ['Date', 'Client', 'Task', '>Hours', '>Rate', '>Amount', '^Billed?'])
  heads(cells, 8, ['Client', '>Hourly rate', '>Hours', '>Amount', '>Unbilled'], 8)
  const clients: Array<[string, number]> = [['Juniper Bakery', 85], ['Larkspur Dental', 110], ['Fernhill Studio', 95], ['Quayside Motors', 75]]
  for (let i = 0; i < 6; i++) {
    const r = 9 + i
    const [client, rate] = clients[i] ?? []
    cells[`I${r}`] = input(client)
    cells[`J${r}`] = input(rate, money(INPUT))
    cells[`K${r}`] = { f: `=IF(I${r}="","",SUMIFS($D$9:$D$28,$B$9:$B$28,I${r}))`, s: hours }
    cells[`L${r}`] = { f: `=IF(I${r}="","",SUMIFS($F$9:$F$28,$B$9:$B$28,I${r}))`, s: money() }
    cells[`M${r}`] = { f: `=IF(I${r}="","",SUMIFS($F$9:$F$28,$B$9:$B$28,I${r},$G$9:$G$28,"<>Yes"))`, s: money() }
  }
  const entries: Array<[number, string, string, number, string]> = [
    [day(1, 5), 'Juniper Bakery', 'Website updates', 3.5, 'Yes'], [day(1, 6), 'Larkspur Dental', 'Booking system setup', 6, 'Yes'],
    [day(1, 7), 'Larkspur Dental', 'Staff training', 2.5, 'Yes'], [day(1, 8), 'Fernhill Studio', 'Review of the brand guidelines', 4, 'Yes'],
    [day(1, 9), 'Quayside Motors', 'Stock spreadsheet', 5, 'Yes'], [day(1, 12), 'Juniper Bakery', 'Online ordering form', 7.5, 'Yes'],
    [day(1, 13), 'Fernhill Studio', 'Portfolio photo editing', 3, 'No'], [day(1, 14), 'Larkspur Dental', 'Reminder emails', 4.5, 'No'],
    [day(1, 15), 'Quayside Motors', 'Invoice template', 2, 'Yes'], [day(1, 19), 'Juniper Bakery', 'Menu redesign', 5, 'No'],
    [day(1, 20), 'Fernhill Studio', 'Client workshop', 6.5, 'No'], [day(1, 21), 'Quayside Motors', 'Service reminders', 3.5, 'No'],
    [day(1, 22), 'Larkspur Dental', 'Monthly support', 2, 'No'], [day(1, 23), 'Juniper Bakery', 'Newsletter', 1.5, 'No'],
  ]
  for (let i = 0; i < 20; i++) {
    const r = 9 + i
    const [date, client, task, time, billed] = entries[i] ?? []
    cells[`A${r}`] = input(date, { ...dateIn, ht: 1 })
    cells[`B${r}`] = input(client)
    cells[`C${r}`] = input(task)
    cells[`D${r}`] = input(time, { ...INPUT, ...hours })
    cells[`E${r}`] = { f: `=IF(B${r}="","",XLOOKUP(B${r},$I$9:$I$14,$J$9:$J$14,0))`, s: money() }
    cells[`F${r}`] = { f: `=IF(OR(D${r}="",E${r}=""),"",D${r}*E${r})`, s: money() }
    cells[`G${r}`] = input(billed)
  }
  // No totals row under the entries: the client table's sums read those columns to row 28.
  return book('Billable Hours', [sheet('billable', 'Hours', cells, { 0: 125, 1: 160, 2: 250, 3: 70, 4: 90, 5: 100, 6: 80, 7: 24, 8: 160, 9: 100, 10: 80, 11: 100, 12: 100 }, { rows: 8, columns: 0 }, {
    lists: [['B9:B28', '=$I$9:$I$14'], ['G9:G28', ['Yes', 'No']]],
    formats: [textIs('G9:G28', 'No', WARN)],
  })])
}

// ---------------------------------------------------------------- Price list

function priceList(): Partial<IWorkbookData> {
  const cells: Cells = {
    A1: { v: 'Price List', s: TITLE },
    A2: { v: 'Markup is the profit as a share of the cost; margin is the same profit as a share of the price. Set a markup for each product, or work back from the margin you want.', s: SUB },
    A4: { v: 'Monthly profit', s: KPI }, B4: { f: '=H21', s: money(KPI) },
    A5: { v: 'Blended margin', s: KPI }, B5: { f: '=IFERROR(SUMPRODUCT(F8:F19,G8:G19)/SUMPRODUCT(D8:D19,G8:G19),0)', s: { ...KPI, ...PCT1 } },
    D5: { v: 'The profit on everything you sell in a month, as a share of those sales.', s: NOTE },
    A21: { v: 'Total', s: TOTAL }, G21: { f: '=SUM(G8:G19)', s: { ...TOTAL, ...NUM } }, H21: { f: '=SUM(H8:H19)', s: money(TOTAL) },
    J7: { v: 'Price for a target margin', s: HEAD }, K7: { s: HEAD },
    J8: { v: 'Cost', s: LABEL }, K8: { v: 12, s: money(INPUT) },
    J9: { v: 'Target margin', s: LABEL }, K9: { v: 0.4, s: pctIn() },
    J10: { v: 'Price to charge', s: KPI }, K10: { f: '=IF(K9>=1,"",ROUND(K8/(1-K9),2))', s: money(KPI) },
    J11: { v: 'which is a markup of', s: LABEL }, K11: { f: '=IF(K9>=1,"",K9/(1-K9))', s: PCT1 },
  }
  for (const c of 'BCDEF') cells[`${c}21`] = { s: TOTAL }
  heads(cells, 7, ['Product', '>Cost', '>Markup %', '>Price', '>Margin %', '>Profit per unit', '>Units a month', '>Monthly profit'])
  heads(cells, 13, ['>A margin of', '>needs a markup of'], 9)
  const products: Array<[string, number, number, number]> = [
    ['Ceramic mug', 3.2, 1.5, 140], ['Cotton tote bag', 2.1, 1.8, 160], ['Notebook, A5', 1.85, 1.6, 120], ['Scented candle', 4.5, 1.2, 95],
    ['Greeting card', 0.6, 3, 420], ['Enamel pin', 1.1, 2.5, 210], ['Framed print', 14, 0.2, 18], ['Gift box, large', 22, 0.15, 12],
  ]
  for (let i = 0; i < 12; i++) {
    const r = 8 + i
    const [product, cost, markup, units] = products[i] ?? []
    cells[`A${r}`] = input(product)
    cells[`B${r}`] = input(cost, money(INPUT))
    cells[`C${r}`] = input(markup, pctIn())
    cells[`D${r}`] = { f: `=IF(B${r}="","",ROUND(B${r}*(1+C${r}),2))`, s: money(LABEL) }
    cells[`E${r}`] = { f: `=IF(OR(D${r}="",D${r}=0),"",(D${r}-B${r})/D${r})`, s: PCT1 }
    cells[`F${r}`] = { f: `=IF(D${r}="","",D${r}-B${r})`, s: money() }
    cells[`G${r}`] = input(units, { ...INPUT, ...NUM })
    cells[`H${r}`] = { f: `=IF(OR(F${r}="",G${r}=""),"",F${r}*G${r})`, s: money() }
  }
  ;[0.1, 0.2, 0.3, 0.4, 0.5, 0.6].forEach((share, i) => {
    cells[`J${14 + i}`] = { v: share, s: PCT }
    cells[`K${14 + i}`] = { f: `=J${14 + i}/(1-J${14 + i})`, s: PCT1 }
  })
  // Row 20 is blank: the blended margin reads the columns that the totals add up.
  return book('Price List', [sheet('price-list', 'Prices', cells, { 0: 220, 1: 100, 2: 100, 3: 100, 4: 100, 5: 120, 6: 120, 7: 130, 8: 24, 9: 180, 10: 150 }, undefined, {
    formats: [formulaIs('E8:E19', '=AND(ISNUMBER($E8),$E8<0.2)', WARN), dataBar('H8:H19')],
  })])
}

// ---------------------------------------------------------------- KPI scorecard

function scorecard(): Partial<IWorkbookData> {
  const count: IStyleData = { bl: 1, fs: 13, ht: CENTRE }
  const cells: Cells = {
    A1: { v: 'KPI Scorecard', s: TITLE },
    A2: { v: 'Type a target and the actual for each KPI, and say whether higher is better. The score, the status and the trend against last period calculate.', s: SUB },
    A4: { v: 'Close when the score is at least', s: LABEL }, B4: { v: 0.9, s: pctIn() },
    A5: { v: 'Average score', s: KPI }, B5: { f: '=IFERROR(AVERAGE(G9:G20),"")', s: { ...KPI, ...PCT } },
    D4: { v: 'On target', s: LABEL }, E4: { f: '=COUNTIF(H9:H20,"On target")', s: { ...GOOD, ...count } },
    D5: { v: 'Close', s: LABEL }, E5: { f: '=COUNTIF(H9:H20,"Close")', s: { ...WARN, ...count } },
    D6: { v: 'Off target', s: LABEL }, E6: { f: '=COUNTIF(H9:H20,"Off target")', s: { ...BAD, ...count } },
  }
  heads(cells, 8, ['KPI', '>Target', '>Actual', '^Higher is better?', '>Variance', '>Variance %', '>Score', '^Status', '>Previous', '^Trend'])
  const amount: IStyleData = { n: { pattern: '#,##0.00' } }
  const sample: Array<[string, number, number, string, number, IStyleData]> = [
    ['Revenue', 250000, 262400, 'Yes', 241000, NUM],
    ['Gross margin', 0.45, 0.432, 'Yes', 0.441, PCT1],
    ['New customers', 120, 110, 'Yes', 104, NUM],
    ['Customers lost', 0.025, 0.021, 'No', 0.026, PCT1],
    ['Hours to resolve a support request', 8, 8.6, 'No', 9.4, ONE_DECIMAL],
    ['Cost of each new lead', 40, 52.5, 'No', 47, amount],
    ['Customer satisfaction (out of 5)', 4.5, 4.6, 'Yes', 4.6, ONE_DECIMAL],
    ['Orders delivered on time', 0.95, 0.915, 'Yes', 0.89, PCT1],
  ]
  for (let i = 0; i < 12; i++) {
    const r = 9 + i
    const [name, target, actual, higher, previous, format = {}] = sample[i] ?? []
    const change = `(C${r}-I${r})/ABS(I${r})`
    cells[`A${r}`] = input(name)
    cells[`B${r}`] = input(target, { ...INPUT, ...format })
    cells[`C${r}`] = input(actual, { ...INPUT, ...format })
    cells[`D${r}`] = input(higher)
    cells[`E${r}`] = { f: `=IF(OR(B${r}="",C${r}=""),"",C${r}-B${r})`, s: format }
    cells[`F${r}`] = { f: `=IF(OR(B${r}="",C${r}="",B${r}=0),"",(C${r}-B${r})/ABS(B${r}))`, s: { n: { pattern: '+0.0%;-0.0%' } } }
    // Actual over target, or the other way up when a lower number is the better one; rounded so
    // that a KPI exactly on a threshold is not thrown off it by the arithmetic.
    cells[`G${r}`] = { f: `=IF(OR(B${r}="",C${r}=""),"",IF(D${r}="No",IF(C${r}=0,"",ROUND(B${r}/C${r},4)),IF(B${r}=0,"",ROUND(C${r}/B${r},4))))`, s: { ...LABEL, ...PCT } }
    cells[`H${r}`] = { f: `=IF(G${r}="","",IF(G${r}>=1,"On target",IF(G${r}>=$B$4,"Close","Off target")))`, s: { ht: CENTRE } }
    cells[`I${r}`] = input(previous, { ...INPUT, ...format })
    cells[`J${r}`] = { f: `=IF(OR(C${r}="",I${r}=""),"",IF(I${r}=0,"►",IF(ROUND(${change},2)=0,"►",IF(C${r}>I${r},"▲ ","▼ ")&TEXT(ABS(${change}),"0%"))))`, s: { ...LABEL, ht: CENTRE } }
  }
  const moved = '$J9<>"",$J9<>"►"'
  return book('KPI Scorecard', [sheet('kpi', 'Scorecard', cells, { 0: 250, 1: 110, 2: 110, 3: 140, 4: 110, 5: 100, 6: 80, 7: 100, 8: 110, 9: 90 }, { rows: 8, columns: 0 }, {
    lists: [['D9:D20', ['Yes', 'No']]],
    formats: [
      textIs('H9:H20', 'On target', GOOD), textIs('H9:H20', 'Close', WARN), textIs('H9:H20', 'Off target', BAD),
      // A trend is good when it moves the way the KPI wants.
      formulaIs('J9:J20', `=AND(${moved},OR(AND($C9>$I9,$D9<>"No"),AND($C9<$I9,$D9="No")))`, GREEN_TEXT),
      formulaIs('J9:J20', `=AND(${moved},OR(AND($C9<$I9,$D9<>"No"),AND($C9>$I9,$D9="No")))`, RED_TEXT),
    ],
  })])
}

// ---------------------------------------------------------------- Asset register

function assets(): Partial<IWorkbookData> {
  const cells: Cells = {
    A1: { v: 'Asset Register', s: TITLE },
    A2: { v: 'What you own, what it cost and what it is worth today. Depreciation is straight-line: the cost less the salvage value, spread evenly over the asset\'s life.', s: SUB },
    A4: { v: 'As of', s: LABEL }, B4: { f: '=TODAY()', s: { ...dateIn, ht: 1 } },
    D4: { v: 'Total cost', s: LABEL }, F4: { f: '=SUM(F8:F27)', s: money(KPI) },
    D5: { v: 'Book value today', s: LABEL }, F5: { f: '=SUM(L8:L27)', s: money(KPI) },
    H4: { v: 'Depreciation this year', s: LABEL }, J4: { f: '=SUMIFS(I8:I27,M8:M27,"In use")', s: money(KPI) },
    O13: { v: 'Total', s: TOTAL }, P13: { f: '=SUM(P8:P12)', s: money(TOTAL) }, Q13: { f: '=SUM(Q8:Q12)', s: money(TOTAL) },
    O15: { v: 'The Category list in the register takes its choices from this table.', s: NOTE },
  }
  heads(cells, 7, ['ID', 'Asset', 'Category', 'Location', '>Purchased', '>Cost', '>Salvage value', '^Life (years)', '>Yearly depreciation', '>Age in years', '>Accumulated', '>Book value', '^Status'])
  heads(cells, 7, ['Category', '>Cost', '>Book value'], 14)
  ;['Vehicles', 'Machinery', 'Furniture', 'IT equipment', 'Other'].forEach((category, i) => {
    const r = 8 + i
    cells[`O${r}`] = input(category)
    cells[`P${r}`] = { f: `=IF(O${r}="","",SUMIFS($F$8:$F$27,$C$8:$C$27,O${r}))`, s: money() }
    cells[`Q${r}`] = { f: `=IF(O${r}="","",SUMIFS($L$8:$L$27,$C$8:$C$27,O${r}))`, s: money() }
  })
  // Bought so many days ago (every number differs), so the sample ages the same whenever it is opened.
  const sample: Array<[string, string, string, number, number, number, number]> = [
    ['Delivery van', 'Vehicles', 'Depot', 1500, 28000, 4000, 6],
    ['Forklift', 'Machinery', 'Warehouse', 1320, 18500, 2500, 8],
    ['Packing machine', 'Machinery', 'Warehouse', 1150, 12400, 1000, 10],
    ['Office desks, set of 8', 'Furniture', 'Head office', 1000, 3600, 0, 7],
    ['Meeting room chairs', 'Furniture', 'Head office', 2200, 2400, 0, 5],
    ['Laptops, batch of 6', 'IT equipment', 'Head office', 1280, 7800, 600, 3],
    ['Server and network rack', 'IT equipment', 'Head office', 700, 9200, 800, 5],
    ['Shop tills, set of 4', 'IT equipment', 'Shop', 420, 3200, 200, 4],
    ['Shop fittings and shelving', 'Furniture', 'Shop', 260, 6500, 500, 10],
    ['Electric cargo bike', 'Vehicles', 'Shop', 90, 4200, 600, 5],
  ]
  for (let i = 0; i < 20; i++) {
    const r = 8 + i
    const [asset, category, location, bought, cost, salvage, life] = sample[i] ?? []
    cells[`A${r}`] = input(asset ? `A-${String(i + 1).padStart(3, '0')}` : undefined)
    cells[`B${r}`] = input(asset)
    cells[`C${r}`] = input(category)
    cells[`D${r}`] = input(location)
    cells[`E${r}`] = bought === undefined ? { s: dateIn } : { f: `=TODAY()-${bought}`, s: dateIn }
    cells[`F${r}`] = input(cost, money(INPUT))
    cells[`G${r}`] = input(salvage, money(INPUT))
    cells[`H${r}`] = input(life, { ...INPUT, ht: CENTRE })
    cells[`I${r}`] = { f: `=IF(OR(F${r}="",H${r}="",H${r}=0),"",SLN(F${r},G${r},H${r}))`, s: money() }
    cells[`J${r}`] = { f: `=IF(E${r}="","",IF(E${r}>$B$4,0,YEARFRAC(E${r},$B$4)))`, s: ONE_DECIMAL }
    cells[`K${r}`] = { f: `=IF(OR(I${r}="",J${r}=""),"",MIN(F${r}-G${r},I${r}*J${r}))`, s: money() }
    cells[`L${r}`] = { f: `=IF(K${r}="","",F${r}-K${r})`, s: money(LABEL) }
    cells[`M${r}`] = { f: `=IF(K${r}="","",IF(K${r}>=F${r}-G${r},"Fully depreciated","In use"))`, s: { ht: CENTRE } }
  }
  const widths = { 0: 70, 1: 210, 2: 135, 3: 110, 4: 100, 5: 100, 6: 110, 7: 90, 8: 150, 9: 100, 10: 110, 11: 110, 12: 130, 13: 24, 14: 130, 15: 110, 16: 110 }
  return book('Asset Register', [sheet('assets', 'Assets', cells, widths, { rows: 7, columns: 0 }, {
    lists: [['C8:C27', '=$O$8:$O$12', false]],
    numbers: [['H8:H27', 1, 50]],
    formats: [formulaIs('A8:M27', '=$M8="Fully depreciated"', GREY), textIs('M8:M27', 'In use', GOOD)],
  })])
}

export const MORE_BUSINESS_TEMPLATES: GeneralTemplate[] = [
  { id: 'cash-flow', title: 'Cash flow forecast', description: 'Twelve months of cash in and out, the balance carried forward, the lowest month and a chart.', build: cashFlow },
  { id: 'pnl', title: 'Profit and loss', description: 'Monthly revenue, costs and expenses with gross, operating and net profit, margins and a chart.', build: profitAndLoss },
  { id: 'quote', title: 'Quote', description: 'Line items with discounts, tax, a deposit and the date the quote is valid until.', build: quote },
  { id: 'rota', title: 'Staff rota', description: 'A week of shifts: hours and pay for each person, and the cover for each day.', build: rota },
  { id: 'leave', title: 'Leave tracker', description: 'Holiday allowances and requests: working days taken, pending and remaining for each person.', build: leave },
  { id: 'okr', title: 'OKR tracker', description: 'Objectives and key results for a quarter, with progress bars and a status for each.', build: okr },
  { id: 'risks', title: 'Risk register', description: 'Risks scored by likelihood and impact, rated, counted and placed on a heat map.', build: risks },
  { id: 'issues', title: 'Issue tracker', description: 'Bugs and requests by priority and status, days open against a target, and what is late.', build: issues },
  { id: 'billable', title: 'Billable hours', description: 'A time log priced from a client rate table, with hours, amounts and what is still to invoice.', build: billable },
  { id: 'price-list', title: 'Price list', description: 'Prices from cost and markup, the margin on each product, and the price for a target margin.', build: priceList },
  { id: 'kpi', title: 'KPI scorecard', description: 'Targets against actuals with a score, a status and the trend since last period.', build: scorecard },
  { id: 'assets', title: 'Asset register', description: 'Equipment with straight-line depreciation, book value today and totals by category.', build: assets },
]
