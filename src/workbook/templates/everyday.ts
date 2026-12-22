/**
 * Everyday templates built in code, in two gallery groups:
 *   Personal  expense report, weekly timesheet, net worth, savings goals, debt payoff, habit tracker
 *   Business  inventory, sales pipeline, grade book, break-even analysis
 * Yellow cells are inputs; everything else is formulas over them. Pure.
 */
import type { IStyleData, IWorkbookData } from '@univerjs/presets'
import { book, DATE, HEAD, INPUT, money, sheet, SUB, TITLE, TOTAL, type Cell } from './sheet-builder'
import type { GeneralTemplate } from './general'

const PCT: IStyleData = { n: { pattern: '0%' } }
const PCT1: IStyleData = { n: { pattern: '0.0%' } }
const NUM: IStyleData = { n: { pattern: '#,##0' } }
const DEC: IStyleData = { n: { pattern: '0.00' } }
const TIME = 'h:mm'
const LABEL: IStyleData = { bl: 1 }
const KPI: IStyleData = { bl: 1, fs: 13, bg: { rgb: '#E2EFDA' } }
const NOTE: IStyleData = { it: 1, cl: { rgb: '#595959' } }
const dateIn: IStyleData = { ...INPUT, n: { pattern: DATE } }
const dateOut: IStyleData = { n: { pattern: DATE } }
const pctIn = (pattern = '0%'): IStyleData => ({ ...INPUT, n: { pattern } })

/** Spreadsheet column letters: 0 → A, 26 → AA. */
function col(n: number): string {
  let s = ''
  for (let x = n + 1; x > 0; x = Math.floor((x - 1) / 26)) s = String.fromCharCode(65 + ((x - 1) % 26)) + s
  return s
}

/** A header row from `first` (column index) at `row`. */
function header(cells: Record<string, Cell>, row: number, labels: string[], first = 0) {
  labels.forEach((label, i) => (cells[`${col(first + i)}${row}`] = { v: label, s: HEAD }))
}

/** Day serial numbers: 2026-01-01 is 46023. */
const JAN1 = 46023

// ---------------------------------------------------------------- Personal

function expenseReport(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { v: 'Expense Report', s: TITLE },
    A2: { v: 'Enter each receipt; mark whether it is reimbursable. Totals and the category summary calculate.', s: SUB },
    A4: { v: 'Name', s: LABEL }, B4: { v: 'Your name', s: INPUT },
    A5: { v: 'Purpose', s: LABEL }, B5: { v: 'Client visit, Chicago', s: INPUT },
    A6: { v: 'Report date', s: LABEL }, B6: { v: JAN1 + 23, s: dateIn },
  }
  header(cells, 8, ['Date', 'Category', 'Description', 'Amount', 'Reimbursable?', 'To reimburse'])
  const rows: Array<[number, string, string, number, string]> = [
    [JAN1 + 12, 'Travel', 'Flight to Chicago', 386.4, 'Yes'], [JAN1 + 12, 'Transport', 'Taxi to hotel', 42.5, 'Yes'],
    [JAN1 + 12, 'Lodging', 'Hotel, 2 nights', 412, 'Yes'], [JAN1 + 13, 'Meals', 'Client dinner', 168.75, 'Yes'],
    [JAN1 + 13, 'Meals', 'Breakfast', 18.2, 'Yes'], [JAN1 + 13, 'Other', 'Conference Wi-Fi', 15, 'Yes'],
    [JAN1 + 14, 'Meals', 'Minibar', 22, 'No'], [JAN1 + 14, 'Travel', 'Flight home', 352.9, 'Yes'],
  ]
  for (let i = 0; i < 12; i++) {
    const r = 9 + i
    const [date, category, description, amount, reimb] = rows[i] ?? [undefined, undefined, undefined, undefined, undefined]
    cells[`A${r}`] = date === undefined ? { s: dateIn } : { v: date, s: dateIn }
    cells[`B${r}`] = category === undefined ? { s: INPUT } : { v: category, s: INPUT }
    cells[`C${r}`] = description === undefined ? { s: INPUT } : { v: description, s: INPUT }
    cells[`D${r}`] = amount === undefined ? { s: money(INPUT) } : { v: amount, s: money(INPUT) }
    cells[`E${r}`] = reimb === undefined ? { s: INPUT } : { v: reimb, s: INPUT }
    cells[`F${r}`] = { f: `=IF(E${r}="Yes",D${r},0)`, s: money() }
  }
  // A blank row before the totals keeps them out of the summary's ranges (no "omits adjacent cells").
  cells.A22 = { v: 'Total', s: TOTAL }
  for (const c of 'BCE') cells[`${c}22`] = { s: TOTAL }
  cells.D22 = { f: '=SUM(D9:D20)', s: money(TOTAL) }
  cells.F22 = { f: '=SUM(F9:F20)', s: money(TOTAL) }
  header(cells, 8, ['Category', 'Total', 'Share'], 7)
  const categories = ['Travel', 'Lodging', 'Meals', 'Transport', 'Other']
  categories.forEach((c, i) => {
    const r = 9 + i
    cells[`H${r}`] = c
    cells[`I${r}`] = { f: `=SUMIFS($D$9:$D$20,$B$9:$B$20,H${r})`, s: money() }
    cells[`J${r}`] = { f: `=IF($D$22=0,0,I${r}/$D$22)`, s: PCT }
  })
  cells.H14 = { v: 'Total', s: TOTAL }
  cells.I14 = { f: '=SUM(I9:I13)', s: money(TOTAL) }
  cells.J14 = { f: '=SUM(J9:J13)', s: { ...TOTAL, ...PCT } }
  cells.H16 = { v: 'Categories: Travel, Lodging, Meals, Transport, Other. Reimbursable: Yes or No.', s: NOTE }
  return book('Expense Report', [sheet('expenses', 'Expenses', cells, { 0: 100, 1: 100, 2: 200, 3: 100, 4: 110, 5: 110, 6: 24, 7: 100, 8: 100, 9: 70 }, { rows: 8, columns: 0 })])
}

function timesheet(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { v: 'Weekly Timesheet', s: TITLE },
    A2: { v: 'Type start and end times (e.g. 9:00 and 17:30). Hours, overtime and pay calculate.', s: SUB },
    A4: { v: 'Employee', s: LABEL }, B4: { v: 'Your name', s: INPUT },
    A5: { v: 'Week starting', s: LABEL }, B5: { v: JAN1 + 4, s: dateIn },
    A6: { v: 'Hourly rate', s: LABEL }, B6: { v: 25, s: money(INPUT) },
    A7: { v: 'Overtime after (hours)', s: LABEL }, B7: { v: 40, s: INPUT },
    A8: { v: 'Overtime rate ×', s: LABEL }, B8: { v: 1.5, s: INPUT },
  }
  header(cells, 10, ['Day', 'Date', 'Start', 'End', 'Break (min)', 'Hours'])
  const times: Array<[number, number, number] | null> = [[9 / 24, 17.5 / 24, 30], [8.5 / 24, 17 / 24, 45], [9 / 24, 18.5 / 24, 30], [9 / 24, 17 / 24, 30], [8 / 24, 16.5 / 24, 30], [10 / 24, 13 / 24, 0], null]
  times.forEach((t, i) => {
    const r = 11 + i
    cells[`A${r}`] = { f: `=TEXT(B${r},"dddd")` }
    cells[`B${r}`] = { f: `=$B$5+${i}`, s: dateOut }
    cells[`C${r}`] = t ? { v: t[0], s: { ...INPUT, n: { pattern: TIME } } } : { s: { ...INPUT, n: { pattern: TIME } } }
    cells[`D${r}`] = t ? { v: t[1], s: { ...INPUT, n: { pattern: TIME } } } : { s: { ...INPUT, n: { pattern: TIME } } }
    cells[`E${r}`] = t ? { v: t[2], s: INPUT } : { s: INPUT }
    cells[`F${r}`] = { f: `=IF(OR(C${r}="",D${r}=""),0,MAX(0,(D${r}-C${r})*24-E${r}/60))`, s: DEC }
  })
  cells.A18 = { v: 'Total hours', s: TOTAL }
  for (const c of 'BCDE') cells[`${c}18`] = { s: TOTAL }
  cells.F18 = { f: '=SUM(F11:F17)', s: { ...TOTAL, ...DEC } }
  cells.A20 = { v: 'Regular hours', s: LABEL }; cells.B20 = { f: '=MIN(F18,B7)', s: DEC }
  cells.A21 = { v: 'Overtime hours', s: LABEL }; cells.B21 = { f: '=MAX(0,F18-B7)', s: DEC }
  cells.A22 = { v: 'Regular pay', s: LABEL }; cells.B22 = { f: '=B20*B6', s: money() }
  cells.A23 = { v: 'Overtime pay', s: LABEL }; cells.B23 = { f: '=B21*B6*B8', s: money() }
  cells.A24 = { v: 'Total pay', s: KPI }; cells.B24 = { f: '=B22+B23', s: money(KPI) }
  return book('Weekly Timesheet', [sheet('timesheet', 'Timesheet', cells, { 0: 160, 1: 110, 2: 80, 3: 80, 4: 90, 5: 80 })])
}

function netWorth(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { v: 'Net Worth', s: TITLE },
    A2: { v: 'What you own minus what you owe. Update the values every month or quarter.', s: SUB },
    A4: { v: 'Assets', s: HEAD }, B4: { v: 'Value', s: HEAD }, C4: { v: 'Liquid?', s: HEAD },
    E4: { v: 'Liabilities', s: HEAD }, F4: { v: 'Balance', s: HEAD },
  }
  const assets: Array<[string, number, string]> = [['Checking account', 4200, 'Yes'], ['Savings account', 15000, 'Yes'], ['Brokerage account', 18500, 'Yes'], ['Retirement accounts', 62000, 'No'], ['Home', 350000, 'No'], ['Car', 14000, 'No'], ['Other', 2000, 'No']]
  assets.forEach(([name, value, liquid], i) => {
    cells[`A${5 + i}`] = { v: name, s: INPUT }
    cells[`B${5 + i}`] = { v: value, s: money(INPUT) }
    cells[`C${5 + i}`] = { v: liquid, s: INPUT }
  })
  const debts: Array<[string, number]> = [['Mortgage', 280000], ['Car loan', 9000], ['Student loan', 21000], ['Credit card', 1800]]
  debts.forEach(([name, value], i) => {
    cells[`E${5 + i}`] = { v: name, s: INPUT }
    cells[`F${5 + i}`] = { v: value, s: money(INPUT) }
  })
  cells.A14 = { v: 'Total assets', s: TOTAL }; cells.B14 = { f: '=SUM(B5:B12)', s: money(TOTAL) }; cells.C14 = { s: TOTAL }
  cells.E14 = { v: 'Total liabilities', s: TOTAL }; cells.F14 = { f: '=SUM(F5:F12)', s: money(TOTAL) }
  cells.A17 = { v: 'Net worth', s: KPI }; cells.B17 = { f: '=B14-F14', s: money(KPI) }
  cells.A18 = { v: 'Debt to assets', s: LABEL }; cells.B18 = { f: '=IF(B14=0,0,F14/B14)', s: PCT1 }
  cells.A19 = { v: 'Liquid assets', s: LABEL }; cells.B19 = { f: '=SUMIFS(B5:B12,C5:C12,"Yes")', s: money() }
  cells.A20 = { v: 'Monthly expenses', s: LABEL }; cells.B20 = { v: 3500, s: money(INPUT) }
  cells.A21 = { v: 'Months covered by liquid assets', s: LABEL }; cells.B21 = { f: '=IF(B20=0,0,B19/B20)', s: { n: { pattern: '0.0' } } }
  return book('Net Worth', [sheet('net-worth', 'Net Worth', cells, { 0: 220, 1: 120, 2: 70, 3: 24, 4: 160, 5: 120 })])
}

function savingsGoals(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { v: 'Savings Goals', s: TITLE },
    A2: { v: 'Set a target and a monthly amount for each goal; see when you will get there.', s: SUB },
    A4: { v: 'Starting from', s: LABEL }, B4: { f: '=TODAY()', s: dateIn },
  }
  header(cells, 6, ['Goal', 'Target', 'Saved', 'Monthly saving', 'Progress', 'Still to save', 'Months to go', 'Reached by', 'Progress bar'])
  const goals: Array<[string, number, number, number]> = [['Emergency fund', 10000, 6500, 500], ['Vacation', 3000, 800, 250], ['New laptop', 1800, 1200, 150], ['House deposit', 40000, 9000, 800], ['Car', 12000, 0, 300]]
  goals.forEach(([goal, target, saved, monthly], i) => {
    const r = 7 + i
    cells[`A${r}`] = { v: goal, s: INPUT }
    cells[`B${r}`] = { v: target, s: money(INPUT) }
    cells[`C${r}`] = { v: saved, s: money(INPUT) }
    cells[`D${r}`] = { v: monthly, s: money(INPUT) }
    cells[`E${r}`] = { f: `=IF(B${r}=0,0,MIN(1,C${r}/B${r}))`, s: PCT }
    cells[`F${r}`] = { f: `=MAX(0,B${r}-C${r})`, s: money() }
    cells[`G${r}`] = { f: `=IF(F${r}=0,0,IF(D${r}<=0,"Never",ROUNDUP(F${r}/D${r},0)))` }
    cells[`H${r}`] = { f: `=IF(ISNUMBER(G${r}),EDATE($B$4,G${r}),"")`, s: dateOut }
    cells[`I${r}`] = { f: `=REPT("█",ROUND(E${r}*20,0))&REPT("░",20-ROUND(E${r}*20,0))`, s: { cl: { rgb: '#1D6F42' } } }
  })
  cells.A12 = { v: 'Total', s: TOTAL }
  cells.B12 = { f: '=SUM(B7:B11)', s: money(TOTAL) }
  cells.C12 = { f: '=SUM(C7:C11)', s: money(TOTAL) }
  cells.D12 = { f: '=SUM(D7:D11)', s: money(TOTAL) }
  cells.E12 = { s: TOTAL }
  cells.F12 = { f: '=SUM(F7:F11)', s: money(TOTAL) }
  for (const c of 'GHI') cells[`${c}12`] = { s: TOTAL }
  cells.A14 = { v: 'Overall progress', s: LABEL }
  cells.B14 = { f: '=IF(B12=0,0,C12/B12)', s: { ...KPI, ...PCT } }
  return book('Savings Goals', [sheet('savings', 'Goals', cells, { 0: 150, 1: 100, 2: 100, 3: 110, 4: 80, 5: 100, 6: 100, 7: 100, 8: 240 })])
}

function debtPayoff(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { v: 'Debt Payoff Planner', s: TITLE },
    A2: { v: 'Avalanche method: any extra payment goes to the highest-interest debt first.', s: SUB },
    A4: { v: 'Extra payment per month', s: LABEL }, B4: { v: 200, s: money(INPUT) },
  }
  header(cells, 6, ['Debt', 'Balance', 'APR', 'Minimum', 'Months (min)', 'Interest (min)', 'With extra', 'Months (extra)', 'Interest saved'])
  const debts: Array<[string, number, number, number]> = [['Credit card', 4500, 0.229, 135], ['Car loan', 9000, 0.065, 280], ['Student loan', 21000, 0.05, 230], ['Personal loan', 3000, 0.11, 120]]
  debts.forEach(([name, balance, rate, min], i) => {
    const r = 7 + i
    cells[`A${r}`] = { v: name, s: INPUT }
    cells[`B${r}`] = { v: balance, s: money(INPUT) }
    cells[`C${r}`] = { v: rate, s: pctIn('0.0%') }
    cells[`D${r}`] = { v: min, s: money(INPUT) }
    cells[`E${r}`] = { f: `=IFERROR(ROUNDUP(NPER(C${r}/12,-D${r},B${r}),0),"Never")` }
    cells[`F${r}`] = { f: `=IFERROR(D${r}*NPER(C${r}/12,-D${r},B${r})-B${r},"")`, s: money() }
    cells[`G${r}`] = { f: `=D${r}+IF(C${r}=MAX($C$7:$C$10),$B$4,0)`, s: money() }
    cells[`H${r}`] = { f: `=IFERROR(ROUNDUP(NPER(C${r}/12,-G${r},B${r}),0),"Never")` }
    cells[`I${r}`] = { f: `=IFERROR(F${r}-(G${r}*NPER(C${r}/12,-G${r},B${r})-B${r}),"")`, s: money() }
  })
  cells.A12 = { v: 'Total', s: TOTAL }
  cells.B12 = { f: '=SUM(B7:B10)', s: money(TOTAL) }
  cells.C12 = { s: TOTAL }
  cells.D12 = { f: '=SUM(D7:D10)', s: money(TOTAL) }
  cells.E12 = { s: TOTAL }
  cells.F12 = { f: '=SUM(F7:F10)', s: money(TOTAL) }
  cells.G12 = { f: '=SUM(G7:G10)', s: money(TOTAL) }
  cells.H12 = { s: TOTAL }
  cells.I12 = { f: '=SUM(I7:I10)', s: money(TOTAL) }
  cells.A14 = { v: 'Months until every debt is paid, at the minimum', s: LABEL }
  cells.E14 = { f: '=MAX(E7:E10)', s: KPI }
  cells.A15 = { v: 'Months to clear the highest-rate debt, with the extra', s: LABEL }
  cells.E15 = { f: '=INDEX(H7:H10,MATCH(MAX(C7:C10),C7:C10,0))', s: KPI }
  cells.A16 = { v: 'Once a debt is paid off, roll its payment into the next-highest rate to speed things up.', s: NOTE }
  return book('Debt Payoff Planner', [sheet('debt', 'Debts', cells, { 0: 200, 1: 100, 2: 70, 3: 90, 4: 100, 5: 110, 6: 90, 7: 110, 8: 110 })])
}

function habitTracker(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { v: 'Habit Tracker', s: TITLE },
    A2: { v: 'Type x on the days you kept a habit. Change the month in A3; the days follow.', s: SUB },
    A3: { v: JAN1, s: { ...INPUT, bl: 1, n: { pattern: 'mmmm yyyy' } } },
    A5: { v: 'Habit', s: HEAD },
  }
  for (let d = 0; d < 31; d++) {
    const c = col(1 + d)
    cells[`${c}4`] = { f: `=IF(MONTH($A$3+${d})=MONTH($A$3),LEFT(TEXT($A$3+${d},"ddd"),1),"")`, s: { ht: 2, cl: { rgb: '#595959' } } }
    // Day numbers as text, so the daily counts below do not count them as adjacent numbers.
    cells[`${c}5`] = { f: `=IF(MONTH($A$3+${d})=MONTH($A$3),TEXT(DAY($A$3+${d}),"0"),"")`, s: { ...HEAD, ht: 2 } }
  }
  const done = col(32)
  const rate = col(33)
  cells[`${done}5`] = { v: 'Done', s: HEAD }
  cells[`${rate}5`] = { v: 'Rate', s: HEAD }
  const habits = ['Exercise', 'Read 20 minutes', 'Drink 8 glasses of water', 'Meditate', 'No phone after 10 pm', 'Journal']
  const seed = [0.8, 0.6, 0.9, 0.4, 0.5, 0.3]
  habits.forEach((habit, i) => {
    const r = 6 + i
    cells[`A${r}`] = { v: habit, s: INPUT }
    // Sample ticks for the first 12 days (a fixed pattern, not random).
    for (let d = 0; d < 31; d++) {
      const c = col(1 + d)
      const ticked = d < 12 && ((d * 7 + i * 3) % 10) / 10 < seed[i]
      cells[`${c}${r}`] = ticked ? { v: 'x', s: { ht: 2, cl: { rgb: '#1D6F42' }, bl: 1 } } : { s: { ht: 2 } }
    }
    cells[`${done}${r}`] = { f: `=COUNTIF(B${r}:AF${r},"x")` }
    cells[`${rate}${r}`] = { f: `=${done}${r}/DAY(EOMONTH($A$3,0))`, s: PCT }
  })
  cells.A13 = { v: 'Habits kept that day', s: TOTAL }
  for (let d = 0; d < 31; d++) cells[`${col(1 + d)}13`] = { f: `=IF(${col(1 + d)}5="","",COUNTIF(${col(1 + d)}6:${col(1 + d)}11,"x"))`, s: { ...TOTAL, ht: 2 } }
  cells[`${done}13`] = { f: `=SUM(${done}6:${done}11)`, s: TOTAL }
  cells[`${rate}13`] = { f: `=AVERAGE(${rate}6:${rate}11)`, s: { ...TOTAL, ...PCT } }
  const widths: Record<number, number> = { 0: 190, 32: 60, 33: 60 }
  for (let d = 0; d < 31; d++) widths[1 + d] = 30
  return book('Habit Tracker', [sheet('habits', 'Habits', cells, widths, { rows: 5, columns: 0 })])
}

// ---------------------------------------------------------------- Business

function inventory(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { v: 'Inventory', s: TITLE },
    A2: { v: 'Stock on hand, its value, and what to reorder. Status turns to Reorder at or below the reorder level.', s: SUB },
  }
  header(cells, 4, ['SKU', 'Item', 'Category', 'In stock', 'Reorder at', 'Reorder qty', 'Unit cost', 'Stock value', 'Status', 'Reorder cost'])
  const items: Array<[string, string, string, number, number, number, number]> = [
    ['A-100', 'Printer paper (ream)', 'Office', 42, 20, 50, 4.5], ['A-101', 'Ballpoint pens (box)', 'Office', 8, 10, 25, 6.25],
    ['A-102', 'Sticky notes (pack)', 'Office', 15, 12, 30, 3.1], ['B-200', 'Toner cartridge', 'Printing', 3, 4, 6, 72],
    ['B-201', 'Ink cartridge, colour', 'Printing', 9, 4, 6, 38.5], ['C-300', 'USB-C cable', 'Tech', 25, 10, 20, 9.9],
    ['C-301', 'Wireless mouse', 'Tech', 4, 5, 10, 24], ['D-400', 'Coffee beans (kg)', 'Kitchen', 6, 5, 10, 18.75],
  ]
  items.forEach(([sku, item, cat, stock, at, qty, cost], i) => {
    const r = 5 + i
    cells[`A${r}`] = { v: sku, s: INPUT }
    cells[`B${r}`] = { v: item, s: INPUT }
    cells[`C${r}`] = { v: cat, s: INPUT }
    cells[`D${r}`] = { v: stock, s: INPUT }
    cells[`E${r}`] = { v: at, s: INPUT }
    cells[`F${r}`] = { v: qty, s: INPUT }
    cells[`G${r}`] = { v: cost, s: money(INPUT) }
    cells[`H${r}`] = { f: `=D${r}*G${r}`, s: money() }
    cells[`I${r}`] = { f: `=IF(D${r}<=E${r},"Reorder","OK")`, s: LABEL }
    cells[`J${r}`] = { f: `=IF(I${r}="Reorder",F${r}*G${r},0)`, s: money() }
  })
  cells.A13 = { v: 'Total', s: TOTAL }
  for (const c of 'BCEFGI') cells[`${c}13`] = { s: TOTAL }
  cells.D13 = { f: '=SUM(D5:D12)', s: { ...TOTAL, ...NUM } }
  cells.H13 = { f: '=SUM(H5:H12)', s: money(TOTAL) }
  cells.J13 = { f: '=SUM(J5:J12)', s: money(TOTAL) }
  cells.A15 = { v: 'Items to reorder', s: LABEL }; cells.C15 = { f: '=COUNTIF(I5:I12,"Reorder")', s: KPI }
  cells.A16 = { v: 'Value of stock', s: LABEL }; cells.C16 = { f: '=H13', s: money() }
  cells.A17 = { v: 'Cost of the reorder', s: LABEL }; cells.C17 = { f: '=J13', s: money() }
  return book('Inventory', [sheet('inventory', 'Inventory', cells, { 0: 70, 1: 180, 2: 90, 3: 80, 4: 85, 5: 90, 6: 85, 7: 100, 8: 80, 9: 100 }, { rows: 4, columns: 0 })])
}

function salesPipeline(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { v: 'Sales Pipeline', s: TITLE },
    A2: { v: 'Each deal\'s value weighted by the chance of winning at its stage. Edit the stage chances on the right.', s: SUB },
  }
  header(cells, 4, ['Deal', 'Company', 'Owner', 'Stage', 'Value', 'Chance', 'Weighted value', 'Close date', 'Days to close'])
  const stages: Array<[string, number]> = [['Lead', 0.1], ['Qualified', 0.25], ['Proposal', 0.5], ['Negotiation', 0.75], ['Won', 1], ['Lost', 0]]
  header(cells, 4, ['Stage', 'Chance'], 10)
  stages.forEach(([stage, p], i) => {
    cells[`K${5 + i}`] = stage
    cells[`L${5 + i}`] = { v: p, s: pctIn() }
  })
  const deals: Array<[string, string, string, string, number, number]> = [
    ['Website redesign', 'Northwind', 'Maya', 'Proposal', 24000, 60], ['Annual support', 'Contoso', 'Leo', 'Negotiation', 18000, 20],
    ['Data migration', 'Fabrikam', 'Ava', 'Qualified', 32000, 90], ['Training days', 'Tailspin', 'Maya', 'Won', 6500, -10],
    ['Mobile app', 'Litware', 'Noah', 'Lead', 55000, 150], ['Security audit', 'Adatum', 'Leo', 'Proposal', 14000, 45],
    ['Cloud setup', 'Proseware', 'Ava', 'Lost', 21000, -30], ['Dashboard build', 'Wingtip', 'Noah', 'Negotiation', 12500, 15],
    ['Integration', 'Coho', 'Maya', 'Qualified', 27000, 75], ['Consulting', 'Woodgrove', 'Leo', 'Lead', 9000, 120],
  ]
  deals.forEach(([deal, company, owner, stage, value, days], i) => {
    const r = 5 + i
    cells[`A${r}`] = { v: deal, s: INPUT }
    cells[`B${r}`] = { v: company, s: INPUT }
    cells[`C${r}`] = { v: owner, s: INPUT }
    cells[`D${r}`] = { v: stage, s: INPUT }
    cells[`E${r}`] = { v: value, s: money(INPUT) }
    cells[`F${r}`] = { f: `=XLOOKUP(D${r},$K$5:$K$10,$L$5:$L$10,0)`, s: PCT }
    cells[`G${r}`] = { f: `=E${r}*F${r}`, s: money() }
    // Close dates relative to today, so the sample always looks current.
    cells[`H${r}`] = { f: `=TODAY()+${days}`, s: dateIn }
    cells[`I${r}`] = { f: `=IF(OR(D${r}="Won",D${r}="Lost"),"",H${r}-TODAY())` }
  })
  cells.A16 = { v: 'Total', s: TOTAL }
  for (const c of 'BCDFHI') cells[`${c}16`] = { s: TOTAL }
  cells.E16 = { f: '=SUM(E5:E14)', s: money(TOTAL) }
  cells.G16 = { f: '=SUM(G5:G14)', s: money(TOTAL) }
  header(cells, 13, ['By stage', 'Deals', 'Value', 'Weighted'], 10)
  stages.forEach(([stage], i) => {
    const r = 14 + i
    cells[`K${r}`] = stage
    cells[`L${r}`] = { f: `=COUNTIF($D$5:$D$14,K${r})` }
    cells[`M${r}`] = { f: `=SUMIFS($E$5:$E$14,$D$5:$D$14,K${r})`, s: money() }
    cells[`N${r}`] = { f: `=SUMIFS($G$5:$G$14,$D$5:$D$14,K${r})`, s: money() }
  })
  cells.K21 = { v: 'Open pipeline (weighted)', s: LABEL }
  cells.N21 = { f: '=G16-N18', s: money(KPI) }
  cells.K22 = { v: 'Win rate (won ÷ closed)', s: LABEL }
  cells.N22 = { f: '=IF(L18+L19=0,0,L18/(L18+L19))', s: PCT }
  return book('Sales Pipeline', [sheet('pipeline', 'Pipeline', cells, { 0: 150, 1: 100, 2: 70, 3: 100, 4: 100, 5: 70, 6: 110, 7: 100, 8: 95, 9: 24, 10: 160, 11: 60, 12: 100, 13: 100 }, { rows: 4, columns: 0 })])
}

function gradeBook(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { v: 'Grade Book', s: TITLE },
    A2: { v: 'Scores out of 100. Set each assignment\'s weight in row 6; averages, letters and ranks calculate.', s: SUB },
  }
  const work = ['Homework', 'Quiz 1', 'Quiz 2', 'Midterm', 'Project', 'Final']
  const weights = [0.2, 0.1, 0.1, 0.25, 0.15, 0.2]
  header(cells, 5, ['Student', ...work, 'Weighted', 'Letter', 'Rank'])
  cells.A6 = { v: 'Weight', s: LABEL }
  weights.forEach((w, i) => (cells[`${col(1 + i)}6`] = { v: w, s: pctIn() }))
  // The weights' total sits apart (J6), so the weighted formulas don't border another number.
  cells.I6 = { v: 'Sum', s: { ...LABEL, ht: 3 } }
  cells.J6 = { f: '=SUM(B6:G6)', s: { ...PCT, bl: 1 } }
  const students: Array<[string, number[]]> = [
    ['Alex Kim', [92, 88, 95, 90, 94, 91]], ['Bea Novak', [78, 72, 80, 74, 85, 79]], ['Chris Duarte', [85, 90, 82, 88, 80, 86]],
    ['Dana Okafor', [65, 70, 58, 62, 75, 68]], ['Eli Brandt', [98, 95, 97, 96, 99, 97]], ['Farah Haddad', [88, 84, 86, 79, 90, 83]],
    ['Gus Lindqvist', [55, 60, 52, 58, 64, 57]], ['Hana Sato', [81, 79, 85, 83, 78, 84]], ['Ivo Petrov', [72, 68, 75, 70, 80, 74]],
    ['Jules Moreau', [90, 93, 88, 91, 87, 92]],
  ]
  students.forEach(([name, scores], i) => {
    // Row 7 stays blank between the weights and the scores.
    const r = 8 + i
    cells[`A${r}`] = { v: name, s: INPUT }
    scores.forEach((s, j) => (cells[`${col(1 + j)}${r}`] = { v: s, s: INPUT }))
    cells[`H${r}`] = { f: `=SUMPRODUCT(B${r}:G${r},$B$6:$G$6)/SUM($B$6:$G$6)`, s: { n: { pattern: '0.0' }, bl: 1 } }
    cells[`I${r}`] = { f: `=IFS(H${r}>=90,"A",H${r}>=80,"B",H${r}>=70,"C",H${r}>=60,"D",TRUE,"F")`, s: { ...LABEL, ht: 2 } }
    cells[`J${r}`] = { f: `=RANK.EQ(H${r},$H$8:$H$17)`, s: { ht: 2 } }
  })
  const stats: Array<[string, string, string]> = [['Class average', 'AVERAGE', '0.0'], ['Highest', 'MAX', '0'], ['Lowest', 'MIN', '0']]
  stats.forEach(([label, fn, pattern], i) => {
    const r = 19 + i
    cells[`A${r}`] = { v: label, s: i === 0 ? TOTAL : LABEL }
    for (let j = 0; j < 7; j++) cells[`${col(1 + j)}${r}`] = { f: `=${fn}(${col(1 + j)}8:${col(1 + j)}17)`, s: { ...(i === 0 ? TOTAL : {}), n: { pattern } } }
  })
  header(cells, 23, ['Letter', 'Students'])
  ;['A', 'B', 'C', 'D', 'F'].forEach((letter, i) => {
    cells[`A${24 + i}`] = { v: letter, s: LABEL }
    cells[`B${24 + i}`] = { f: `=COUNTIF($I$8:$I$17,A${24 + i})` }
  })
  return book('Grade Book', [sheet('grades', 'Grades', cells, { 0: 150, 1: 90, 2: 70, 3: 70, 4: 80, 5: 75, 6: 70, 7: 85, 8: 60, 9: 55 }, { rows: 6, columns: 0 })])
}

function breakEven(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { v: 'Break-even Analysis', s: TITLE },
    A2: { v: 'How many units you must sell to cover your costs, and the profit at each volume.', s: SUB },
    A4: { v: 'Price per unit', s: LABEL }, B4: { v: 45, s: money(INPUT) },
    A5: { v: 'Variable cost per unit', s: LABEL }, B5: { v: 18, s: money(INPUT) },
    A6: { v: 'Fixed costs per month', s: LABEL }, B6: { v: 27000, s: money(INPUT) },
    A7: { v: 'Profit you want per month', s: LABEL }, B7: { v: 10000, s: money(INPUT) },
    A8: { v: 'Units step in the table', s: LABEL }, B8: { v: 250, s: INPUT },
    D4: { v: 'Contribution per unit', s: LABEL }, E4: { f: '=B4-B5', s: money() },
    D5: { v: 'Contribution margin', s: LABEL }, E5: { f: '=IF(B4=0,0,E4/B4)', s: PCT1 },
    D6: { v: 'Break-even units', s: KPI }, E6: { f: '=IF(E4<=0,"Never",ROUNDUP(B6/E4,0))', s: { ...KPI, ...NUM } },
    D7: { v: 'Break-even revenue', s: LABEL }, E7: { f: '=IF(ISNUMBER(E6),E6*B4,"")', s: money() },
    D8: { v: 'Units for the target profit', s: LABEL }, E8: { f: '=IF(E4<=0,"Never",ROUNDUP((B6+B7)/E4,0))', s: NUM },
  }
  header(cells, 10, ['Units sold', 'Revenue', 'Variable costs', 'Fixed costs', 'Total costs', 'Profit'])
  for (let i = 0; i < 13; i++) {
    const r = 11 + i
    cells[`A${r}`] = { f: `=$B$8*${i}`, s: NUM }
    cells[`B${r}`] = { f: `=A${r}*$B$4`, s: money() }
    cells[`C${r}`] = { f: `=A${r}*$B$5`, s: money() }
    cells[`D${r}`] = { f: '=$B$6', s: money() }
    cells[`E${r}`] = { f: `=C${r}+D${r}`, s: money() }
    cells[`F${r}`] = { f: `=B${r}-E${r}`, s: money(LABEL) }
  }
  cells.A25 = { v: 'Negative profit is shown in brackets: below break-even you make a loss.', s: NOTE }
  return book('Break-even Analysis', [sheet('break-even', 'Break-even', cells, { 0: 190, 1: 110, 2: 110, 3: 190, 4: 110, 5: 110 })])
}

export const PERSONAL_TEMPLATES: GeneralTemplate[] = [
  { id: 'expenses', title: 'Expense report', description: 'Receipts by date and category, what to reimburse, and a category summary.', build: expenseReport },
  { id: 'timesheet', title: 'Weekly timesheet', description: 'Start and end times per day, breaks, overtime and pay.', build: timesheet },
  { id: 'net-worth', title: 'Net worth', description: 'Assets and liabilities, net worth, debt ratio and months of expenses covered.', build: netWorth },
  { id: 'savings', title: 'Savings goals', description: 'Targets, monthly savings, progress bars and the date you reach each goal.', build: savingsGoals },
  { id: 'debt', title: 'Debt payoff planner', description: 'Months and interest at the minimum, and what an extra payment saves (avalanche).', build: debtPayoff },
  { id: 'habits', title: 'Habit tracker', description: 'A month of daily habits: tick the days, see counts and rates.', build: habitTracker },
]

export const BUSINESS_TEMPLATES: GeneralTemplate[] = [
  { id: 'inventory', title: 'Inventory', description: 'Stock levels and value, with reorder status and the cost of restocking.', build: inventory },
  { id: 'pipeline', title: 'Sales pipeline', description: 'Deals by stage, weighted by the chance of winning, with a stage summary and win rate.', build: salesPipeline },
  { id: 'grades', title: 'Grade book', description: 'Weighted scores, letter grades, ranks and class statistics.', build: gradeBook },
  { id: 'break-even', title: 'Break-even analysis', description: 'Break-even units and revenue, units for a target profit, and a profit table.', build: breakEven },
]
