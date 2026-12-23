/**
 * More templates for the gallery's Personal group, built in code with sheet-builder.ts:
 * annual budget, subscription tracker, trip planner, split expenses, workout log, meal planner
 * and grocery list, fuel log, job search tracker, event planner. Yellow cells are inputs;
 * everything else is formulas over them. Pure.
 *
 * Each follows the layout rules in sheet-builder.ts. Where a summary reads a column of the
 * table, the totals are KPI cells above it (or a blank row away), never right under the data.
 */
import type { IStyleData, IWorkbookData } from '@univerjs/presets'
import type { GeneralTemplate } from './general'
import {
  BAD, book, type Cell, col, colorScale, dataBar, dateIn, dateOut, DEC, DONE, formulaIs, GOOD, HEAD, header, INPUT, KPI, LABEL, money, NOTE, NUM, numberIs, PCT, SECTION, sheet, SUB,
  textIs, TITLE, TOTAL, WARN,
} from './sheet-builder'
import { chart } from './template-charts'

type Cells = Record<string, Cell>

/** An input cell: the sample value where there is one, an empty yellow cell otherwise. */
const input = (value: string | number | null | undefined, style: IStyleData = INPUT): Cell => (value === undefined || value === null || value === '' ? { s: style } : { v: value, s: style })
/** A tick box: the cell holds 1 when ticked. */
const TICK: IStyleData = { ...INPUT, ht: 2 }
const tick = (on: unknown): Cell => (on ? { v: 1, s: TICK } : { s: TICK })
/** The day serial number of an ISO date ('2026-01-01' is 46023). */
const serial = (iso: string): number => Math.round(Date.parse(iso) / 86_400_000) + 25569
/** Dates beside a column of text read from the left like it; between columns of numbers they stay on the right. */
const DATE_IN: IStyleData = { ...dateIn, ht: 1 }
const DATE_OUT: IStyleData = { ...dateOut, ht: 1 }
const ONE_DECIMAL: IStyleData = { n: { pattern: '0.0' } }
const THREE_DECIMALS: IStyleData = { n: { pattern: '0.000' } }
/** Rows that are over: readable grey (4.5:1 on white and on the input yellow). */
const GREY: IStyleData = { cl: { rgb: '#595959' } }

// ---------------------------------------------------------------- Annual budget

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']

function annualBudget(): Partial<IWorkbookData> {
  const ID = 'annual'
  const months = MONTHS.map((_, i) => col(1 + i))
  const amount: IStyleData = { ...INPUT, ...NUM }
  const cells: Cells = {
    A1: { v: 'Annual Budget', s: TITLE },
    A2: { v: 'Type what comes in and what goes out each month in the yellow cells. The summary, the savings rate and the chart follow.', s: SUB },
    A5: { v: 'Income', s: LABEL }, A6: { v: 'Expenses', s: LABEL }, A7: { v: 'Left over', s: LABEL }, A8: { v: 'Savings rate', s: LABEL }, A9: { v: 'Running balance', s: LABEL },
  }
  // Month names as text: the sums along each row would count a date as an adjacent number.
  header(cells, 4, ['Summary', ...MONTHS, 'Total', 'Monthly average'])

  /** A heading across the table, a yellow line per entry, then their total. Returns the total's row. */
  const section = (top: number, title: string, lines: Array<[string, Array<number | null>]>, total: string): number => {
    for (let c = 0; c < 15; c++) cells[`${col(c)}${top}`] = c === 0 ? { v: title, s: SECTION } : { s: SECTION }
    lines.forEach(([name, values], i) => {
      const r = top + 1 + i
      cells[`A${r}`] = { v: name, s: INPUT }
      months.forEach((c, m) => (cells[`${c}${r}`] = input(values[m], amount)))
      cells[`N${r}`] = { f: `=SUM(B${r}:M${r})`, s: NUM }
      // Not AVERAGE(B:M): the total in N would be a number next to that range.
      cells[`O${r}`] = { f: `=N${r}/12`, s: NUM }
    })
    const r = top + 1 + lines.length
    cells[`A${r}`] = { v: total, s: TOTAL }
    for (const c of months) cells[`${c}${r}`] = { f: `=SUM(${c}${top + 1}:${c}${r - 1})`, s: { ...TOTAL, ...NUM } }
    cells[`N${r}`] = { f: `=SUM(B${r}:M${r})`, s: { ...TOTAL, ...NUM } }
    cells[`O${r}`] = { f: `=N${r}/12`, s: { ...TOTAL, ...NUM } }
    return r
  }
  const _ = null
  const income = section(11, 'Income', [
    ['Salary', [3900, 3900, 3900, 3900, 3900, 3900, 4050, 4050, 4050, 4050, 4050, 4050]],
    ['Side income', [250, 180, 300, 220, 400, 350, 150, _, 300, 420, 380, 500]],
    ['Other income', [_, _, _, 650, _, _, _, _, _, _, _, 800]],
  ], 'Total income')
  const spending = section(income + 2, 'Expenses', [
    ['Housing', [1650, 1650, 1650, 1650, 1650, 1650, 1650, 1650, 1650, 1650, 1650, 1650]],
    ['Utilities', [245, 232, 205, 172, 140, 128, 150, 155, 142, 168, 210, 248]],
    ['Groceries', [620, 580, 605, 590, 610, 600, 640, 560, 615, 625, 650, 760]],
    ['Transport', [230, 215, 225, 240, 235, 260, 200, 170, 245, 230, 225, 210]],
    ['Insurance', [165, 165, 165, 165, 165, 165, 165, 165, 165, 165, 165, 165]],
    ['Health', [60, 45, 120, 40, 40, 85, 40, 40, 150, 60, 45, 70]],
    ['Dining out', [140, 165, 150, 180, 210, 230, 260, 310, 190, 170, 160, 280]],
    ['Entertainment', [80, 95, 70, 110, 120, 140, 160, 90, 85, 100, 95, 150]],
    ['Clothing', [_, 60, 150, 90, 40, 120, 80, _, 220, 110, 60, 180]],
    ['Travel', [_, _, _, 240, _, 180, 650, 1850, _, _, 130, 520]],
    ['Gifts', [30, 85, 40, 25, 110, 45, 20, 30, 60, 35, 90, 640]],
    ['Other', [75, 60, 90, 55, 80, 65, 70, 95, 60, 85, 70, 110]],
  ], 'Total expenses')

  // The summary sits right under the frozen header: its first three rows are also the chart's data.
  months.forEach((c, i) => {
    cells[`${c}5`] = { f: `=${c}${income}`, s: NUM }
    cells[`${c}6`] = { f: `=${c}${spending}`, s: NUM }
    cells[`${c}7`] = { f: `=${c}5-${c}6`, s: { ...LABEL, ...NUM } }
    cells[`${c}8`] = { f: `=IF(${c}5=0,0,${c}7/${c}5)`, s: PCT }
    // Last month's balance plus this month's: a SUM from January would leave out the months after.
    cells[`${c}9`] = { f: i === 0 ? '=B7' : `=${months[i - 1]}9+${c}7`, s: NUM }
  })
  for (const r of [5, 6, 7]) {
    cells[`N${r}`] = { f: `=SUM(B${r}:M${r})`, s: r === 7 ? { ...KPI, ...NUM } : { ...LABEL, ...NUM } }
    cells[`O${r}`] = { f: `=N${r}/12`, s: NUM }
  }
  cells.N8 = { f: '=IF(N5=0,0,N7/N5)', s: { ...KPI, ...PCT } }
  cells[`A${spending + 2}`] = { v: 'To add a line, copy a whole row and insert it between two others: the totals, the summary and the chart pick it up.', s: NOTE }

  const widths: Record<number, number> = { 0: 170, 13: 96, 14: 124, 15: 24 }
  months.forEach((_month, i) => (widths[1 + i] = 74))
  return book('Annual Budget', [sheet(ID, 'Budget', cells, widths, { rows: 4, columns: 0 }, {
    formats: [numberIs('B7:O7', 'lessThan', 0, BAD), numberIs('B9:M9', 'lessThan', 0, BAD)],
    // The series are rows: the header and the two rows under it.
    drawings: [chart(ID, 'annual-chart', 'column', 'A4:M6', 'Income and expenses by month', { at: 'Q5', width: 640, height: 336 },
      'Clustered column chart of total income and total expenses for each month of the year.', { orientation: 'rows', headers: true, categories: true })],
  })])
}

// ---------------------------------------------------------------- Subscription tracker

function subscriptions(): Partial<IWorkbookData> {
  const FIRST = 11
  const LAST = 25
  const all = (c: string) => `${c}${FIRST}:${c}${LAST}`
  const fixed = (c: string) => `$${c}$${FIRST}:$${c}$${LAST}`
  const cells: Cells = {
    A1: { v: 'Subscription Tracker', s: TITLE },
    A2: { v: 'List everything you pay for regularly. See what it adds up to, what renews soon and what you could cancel.', s: SUB },
    A4: { v: 'Cost per month', s: KPI }, B4: { f: `=SUM(${all('E')})`, s: money(KPI) },
    A5: { v: 'Cost per year', s: KPI }, B5: { f: `=SUM(${all('F')})`, s: money(KPI) },
    A6: { v: 'Subscriptions', s: KPI }, B6: { f: `=COUNTA(${all('A')})`, s: KPI },
    A7: { v: 'Marked No, per year', s: KPI }, B7: { f: `=SUMIFS(${all('F')},${all('J')},"No")`, s: money(KPI) },
    A8: { v: 'Renews next', s: LABEL },
    B8: { f: `=IF(COUNT(${all('I')})=0,"",INDEX(${all('A')},MATCH(MIN(${all('I')}),${all('I')},0))&" ("&TEXT(MIN(${all('H')}),"d mmm")&")")`, s: LABEL },
  }
  header(cells, 10, ['Service', 'Category', 'Cost', 'Billing', 'Per month', 'Per year', 'Started', 'Next renewal', 'Days left', 'Keep?'])
  // Monthly ones start on days spread through the month, so one of them always renews within a week.
  const subs: Array<[string, string, number, string, string, string]> = [
    ['Video streaming', 'Entertainment', 15.99, 'Monthly', '2024-03-03', 'Yes'],
    ['Music streaming', 'Entertainment', 10.99, 'Monthly', '2023-09-08', 'Yes'],
    ['Cloud storage', 'Software', 2.99, 'Monthly', '2022-11-13', 'Yes'],
    ['Gym membership', 'Health and fitness', 39, 'Monthly', '2025-01-18', 'Maybe'],
    ['Mobile phone plan', 'Phone and internet', 18, 'Monthly', '2024-06-23', 'Yes'],
    ['Home broadband', 'Phone and internet', 32, 'Monthly', '2023-02-28', 'Yes'],
    ['Password manager', 'Software', 36, 'Yearly', '2024-05-14', 'Yes'],
    ['Online newspaper', 'News and magazines', 24, 'Quarterly', '2025-04-02', 'No'],
    ['Vegetable box', 'Food', 16.5, 'Weekly', '2025-09-05', 'Maybe'],
    ['Language learning app', 'Education', 83.99, 'Yearly', '2025-02-20', 'No'],
  ]
  for (let r = FIRST; r <= LAST; r++) {
    const sub = subs[r - FIRST]
    cells[`A${r}`] = input(sub?.[0])
    cells[`B${r}`] = input(sub?.[1])
    cells[`C${r}`] = input(sub?.[2], money(INPUT))
    cells[`D${r}`] = input(sub?.[3])
    cells[`E${r}`] = { f: `=IF(OR(C${r}="",D${r}=""),"",C${r}*SWITCH(D${r},"Weekly",52/12,"Monthly",1,"Quarterly",1/3,"Yearly",1/12,0))`, s: money() }
    cells[`F${r}`] = { f: `=IF(E${r}="","",E${r}*12)`, s: money() }
    cells[`G${r}`] = input(sub ? serial(sub[4]) : undefined, dateIn)
    // The next billing date after today: whole cycles from the start (7 days, or 1, 3 or 12 months). A start still to come is the next one.
    cells[`H${r}`] = { f: `=IF(OR(G${r}="",D${r}=""),"",IF(G${r}>TODAY(),G${r},IF(D${r}="Weekly",G${r}+CEILING(TODAY()-G${r}+1,7),EDATE(G${r},CEILING(DATEDIF(G${r},TODAY(),"m")+1,SWITCH(D${r},"Quarterly",3,"Yearly",12,1))))))`, s: dateOut }
    cells[`I${r}`] = { f: `=IF(H${r}="","",H${r}-TODAY())` }
    cells[`J${r}`] = input(sub?.[5])
  }
  cells[`A${LAST + 2}`] = { v: 'Weekly costs count as 52 weeks ÷ 12 months. Next renewal is the next billing date after today, worked out from the start date.', s: NOTE }

  header(cells, 10, ['By category', 'Per month', 'Per year', 'Share'], 11)
  const categories = ['Entertainment', 'Software', 'Health and fitness', 'Phone and internet', 'News and magazines', 'Food', 'Education']
  for (let r = 11; r <= 18; r++) {
    cells[`L${r}`] = input(categories[r - 11])
    cells[`M${r}`] = { f: `=IF(L${r}="","",SUMIFS(${fixed('E')},${fixed('B')},L${r}))`, s: money() }
    cells[`N${r}`] = { f: `=IF(L${r}="","",SUMIFS(${fixed('F')},${fixed('B')},L${r}))`, s: money() }
    cells[`O${r}`] = { f: `=IF(L${r}="","",IF($B$4=0,0,M${r}/$B$4))`, s: PCT }
  }
  cells.L19 = { v: 'Total', s: TOTAL }
  cells.M19 = { f: '=SUM(M11:M18)', s: money(TOTAL) }
  cells.N19 = { f: '=SUM(N11:N18)', s: money(TOTAL) }
  cells.O19 = { f: '=SUM(O11:O18)', s: { ...TOTAL, ...PCT } }
  cells.L21 = { v: 'Type a new category in the empty yellow cell: the dropdown offers it too.', s: NOTE }

  return book('Subscription Tracker', [sheet('subs', 'Subscriptions', cells, { 0: 230, 1: 195, 2: 90, 3: 110, 4: 100, 5: 100, 6: 105, 7: 115, 8: 85, 9: 85, 10: 24, 11: 170, 12: 100, 13: 100, 14: 90 }, undefined, {
    lists: [[all('B'), '=$L$11:$L$18', false], [all('D'), ['Weekly', 'Monthly', 'Quarterly', 'Yearly']], [all('J'), ['Yes', 'No', 'Maybe']]],
    formats: [
      formulaIs(`H${FIRST}:I${LAST}`, `=AND(ISNUMBER($I${FIRST}),$I${FIRST}<=7)`, WARN),
      textIs(all('J'), 'No', BAD), textIs(all('J'), 'Maybe', WARN),
      dataBar('O11:O18', '#63BE7B', 0),
    ],
  })])
}

// ---------------------------------------------------------------- Trip planner

function trip(): Partial<IWorkbookData> {
  const BUDGET = 'trip-budget'
  const budget: Cells = {
    A1: { v: 'Trip Planner', s: TITLE },
    A2: { v: 'Fill in where, when and who, then plan what the trip costs. The days are on Itinerary, your bag on Packing.', s: SUB },
    A4: { v: 'Destination', s: LABEL }, B4: { v: 'Lisbon, Portugal', s: INPUT },
    A5: { v: 'Start date', s: LABEL }, B5: { f: '=TODAY()+45', s: dateIn },
    A6: { v: 'Nights', s: LABEL }, B6: { v: 7, s: INPUT },
    A7: { v: 'Travellers', s: LABEL }, B7: { v: 2, s: INPUT },
    A8: { v: 'End date', s: LABEL }, B8: { f: '=IF(B5="","",B5+B6)', s: dateOut },
    A9: { v: 'Days to go', s: LABEL }, B9: { f: '=IF(B5="","",MAX(0,B5-TODAY()))' },
    A11: { v: 'Planned per person', s: KPI }, B11: { f: '=IF(B7=0,"",B27/B7)', s: money(KPI) },
    A12: { v: 'Planned per night', s: KPI }, B12: { f: '=IF(B6=0,"",B27/B6)', s: money(KPI) },
    A13: { v: 'Spent so far', s: KPI }, B13: { f: '=C27', s: money(KPI) },
    A14: { v: 'Budget used', s: KPI }, B14: { f: '=IF(B27=0,0,C27/B27)', s: { ...KPI, ...PCT } },
  }
  header(budget, 16, ['Category', 'Planned', 'Actual', 'Difference', 'Notes'])
  // A little room on the left of the notes: they follow a column of numbers that end at their right edge.
  const NOTES: IStyleData = { pd: { l: 8 } }
  budget.E16 = { v: 'Notes', s: { ...HEAD, ...NOTES } }
  const costs: Array<[string, number, number | null, string]> = [
    ['Flights', 640, 612.4, 'Booked, hand luggage only'],
    ['Accommodation', 900, 980, 'Seven nights, flat in the old town'],
    ['Local transport', 110, null, 'Airport transfers and day passes'],
    ['Food and drink', 560, null, 'About 40 a day each'],
    ['Activities and tickets', 280, 85, 'Walking tour booked'],
    ['Travel insurance', 70, 64.5, ''],
    ['Shopping and gifts', 150, null, ''],
    ['Other', 100, null, 'Just in case'],
  ]
  for (let r = 17; r <= 26; r++) {
    const cost = costs[r - 17]
    budget[`A${r}`] = input(cost?.[0])
    budget[`B${r}`] = input(cost?.[1], money(INPUT))
    budget[`C${r}`] = input(cost?.[2], money(INPUT))
    budget[`D${r}`] = { f: `=IF(AND(B${r}="",C${r}=""),"",B${r}-C${r})`, s: money() }
    budget[`E${r}`] = input(cost?.[3], { ...INPUT, ...NOTES })
  }
  // Nothing else reads the columns as ranges (the KPIs read these totals), so the totals sit right under the data.
  budget.A27 = { v: 'Total', s: TOTAL }
  for (const c of 'BCD') budget[`${c}27`] = { f: `=SUM(${c}17:${c}26)`, s: money(TOTAL) }
  budget.E27 = { s: TOTAL }
  budget.A29 = { v: 'Difference is planned minus actual: red means over the plan. Leave Actual empty until you have paid.', s: NOTE }

  const days: Cells = {
    A1: { f: '=IF(Budget!B4="","Itinerary","Itinerary: "&Budget!B4)', s: TITLE },
    A2: { v: 'One row for each day of the trip, from the start date and the nights on the Budget sheet. Type your plans in the yellow cells.', s: SUB },
  }
  header(days, 4, ['Day', 'Date', 'Weekday', 'Morning', 'Afternoon', 'Evening', 'Stay'])
  const plans: Array<[string, string, string, string]> = [
    ['Fly out, check in', 'Walk around the old town', 'Dinner near the flat', 'Flat in the old town'],
    ['Castle and viewpoints', 'Tram ride, riverside walk', 'Live music and dinner', 'Flat in the old town'],
    ['Food market', 'Tile museum', 'Sunset from the hill', 'Flat in the old town'],
    ['Train to the coast', 'Beach, lunch by the sea', 'Train back, light supper', 'Flat in the old town'],
    ['Slow morning, coffee', 'Monastery and gardens', 'Cooking class', 'Flat in the old town'],
    ['Day trip to the palace town', 'Walk in the hills', 'Seafood dinner', 'Flat in the old town'],
    ['Flea market', 'Last shopping, gifts', 'Farewell dinner', 'Flat in the old town'],
    ['Pack, check out', 'Fly home', '', ''],
  ]
  for (let r = 5; r <= 18; r++) {
    // The same formula in every row: the day number, or nothing past the last day (nights + 1).
    days[`A${r}`] = { f: '=IF(ROW()-4<=Budget!$B$6+1,ROW()-4,"")', s: { ht: 2 } }
    days[`B${r}`] = { f: `=IF(OR(A${r}="",Budget!$B$5=""),"",Budget!$B$5+A${r}-1)`, s: DATE_OUT }
    days[`C${r}`] = { f: `=IF(B${r}="","",TEXT(B${r},"dddd"))` }
    ;(plans[r - 5] ?? ['', '', '', '']).forEach((plan, i) => (days[`${col(3 + i)}${r}`] = input(plan)))
  }

  const packing: Cells = {
    A1: { v: 'Packing List', s: TITLE },
    A2: { v: 'Tick each thing as it goes in the bag. Packed items are struck through.', s: SUB },
    A4: { v: 'Packed', s: KPI }, B4: { f: '=COUNTIF(C7:C36,1)&" of "&COUNTA(A7:A36)', s: { ...KPI, ht: 3 } },
  }
  header(packing, 6, ['Item', 'Category', 'Packed?'])
  const things: Array<[string, string, number]> = [
    ['Passport', 'Documents', 1], ['Tickets and booking confirmations', 'Documents', 1], ['Travel insurance details', 'Documents', 1], ['Bank card and some cash', 'Documents', 0],
    ['T-shirts and tops', 'Clothes', 1], ['Trousers and shorts', 'Clothes', 1], ['Underwear and socks', 'Clothes', 1], ['Light jacket', 'Clothes', 0], ['Walking shoes', 'Clothes', 1], ['Swimwear', 'Clothes', 0],
    ['Toothbrush and toothpaste', 'Toiletries', 0], ['Sunscreen', 'Toiletries', 1], ['Shampoo and soap', 'Toiletries', 0],
    ['Phone and charger', 'Electronics', 0], ['Plug adapter', 'Electronics', 1], ['Headphones', 'Electronics', 0], ['Camera', 'Electronics', 0],
    ['Medication', 'Health', 1], ['Plasters and painkillers', 'Health', 0],
    ['Day bag', 'Other', 1], ['Water bottle', 'Other', 0], ['Sunglasses', 'Other', 0],
  ]
  for (let r = 7; r <= 36; r++) {
    const thing = things[r - 7]
    packing[`A${r}`] = input(thing?.[0])
    packing[`B${r}`] = input(thing?.[1])
    packing[`C${r}`] = tick(thing?.[2])
  }
  header(packing, 6, ['Category', 'Items', 'Packed'], 4)
  const kinds = ['Documents', 'Clothes', 'Toiletries', 'Electronics', 'Health', 'Other']
  for (let r = 7; r <= 14; r++) {
    packing[`E${r}`] = input(kinds[r - 7])
    packing[`F${r}`] = { f: `=IF(E${r}="","",COUNTIF($B$7:$B$36,E${r}))` }
    packing[`G${r}`] = { f: `=IF(E${r}="","",COUNTIFS($B$7:$B$36,E${r},$C$7:$C$36,1))` }
  }

  return book('Trip Planner', [
    sheet(BUDGET, 'Budget', budget, { 0: 210, 1: 130, 2: 120, 3: 120, 4: 290, 5: 24 }, undefined, {
      formats: [numberIs('D17:D27', 'lessThan', 0, BAD)],
      drawings: [chart(BUDGET, 'trip-chart', 'bar', 'A16:C26', 'Planned and actual by category', { at: 'G4', width: 600, height: 384 },
        'Bar chart comparing the planned and the actual cost of each trip category.', { headers: true, categories: true })],
    }),
    sheet('trip-days', 'Itinerary', days, { 0: 50, 1: 105, 2: 110, 3: 230, 4: 230, 5: 230, 6: 200 }, { rows: 4, columns: 0 }, {
      // Days past the end of the trip are greyed out.
      formats: [formulaIs('A5:G18', '=$A5=""', { bg: { rgb: '#F2F2F2' } })],
    }),
    sheet('trip-pack', 'Packing', packing, { 0: 270, 1: 150, 2: 85, 3: 24, 4: 150, 5: 70, 6: 70 }, undefined, {
      lists: [['B7:B36', '=$E$7:$E$14', false]],
      checks: ['C7:C36'],
      formats: [formulaIs('A7:B36', '=$C7=1', DONE)],
    }),
  ])
}

// ---------------------------------------------------------------- Split expenses

function split(): Partial<IWorkbookData> {
  const FIRST = 14
  const LAST = 33
  const fixed = (c: string) => `$${c}$${FIRST}:$${c}$${LAST}`
  const unshared = `COUNTIFS(D${FIRST}:D${LAST},">0",J${FIRST}:J${LAST},0)`
  const unpaid = `COUNTIFS(D${FIRST}:D${LAST},">0",C${FIRST}:C${LAST},"")`
  const cells: Cells = {
    A1: { v: 'Split Expenses', s: TITLE },
    A2: { v: 'Type the names, list who paid for what, and tick who shares each cost. The balances show who owes and who gets money back.', s: SUB },
    A10: { v: 'Total spent', s: LABEL }, B10: { f: `=SUM(D${FIRST}:D${LAST})`, s: money(KPI) },
    // What would make the balances wrong: an amount nobody shares, or one nobody paid.
    A11: { f: `=IF(${unshared}>0,"⚠ Expenses with an amount but nobody ticked: "&${unshared}&". Tick who shares them.",IF(${unpaid}>0,"⚠ Expenses with an amount but nobody under Paid by: "&${unpaid}&".","✓ Every expense has a payer and someone to share it."))`, s: { bl: 1, cl: { rgb: '#1D6F42' } } },
  }
  header(cells, 4, ['Person', 'Paid', 'Share of costs', 'Balance'])
  cells.F4 = { v: 'Result', s: HEAD }
  for (const c of 'EGHI') cells[`${c}4`] = { s: HEAD }
  const people = ['Alex', 'Sam', 'Jo', 'Kim']
  people.forEach((name, i) => {
    const r = 5 + i
    const ticks = col(5 + i)
    cells[`A${r}`] = { v: name, s: INPUT }
    cells[`B${r}`] = { f: `=IF(A${r}="","",SUMIFS(${fixed('D')},${fixed('C')},A${r}))`, s: money() }
    // Their ticks (1 or nothing) times what each sharer pays.
    cells[`C${r}`] = { f: `=IF(A${r}="","",SUMPRODUCT(${fixed(ticks)},${fixed('K')}))`, s: money() }
    cells[`D${r}`] = { f: `=IF(A${r}="","",ROUND(B${r}-C${r},2))`, s: money(LABEL) }
    cells[`F${r}`] = { f: `=IF(A${r}="","",IF(D${r}>0,"Gets back "&TEXT(D${r},"0.00"),IF(D${r}<0,"Owes "&TEXT(-D${r},"0.00"),"Settled")))`, s: LABEL }
    // The tick columns are headed with the names.
    cells[`${ticks}13`] = { f: `=$A$${r}&""`, s: HEAD }
  })
  header(cells, 13, ['Date', 'What', 'Paid by', 'Amount'])
  // E stays empty: the ticks are numbers, and the sum over them must not have the amount next to it.
  cells.E13 = { s: HEAD }
  header(cells, 13, ['Sharing', 'Each pays'], 9)
  const expenses: Array<[string, string, string, number, number[]]> = [
    ['2026-06-12', 'Cabin, two nights', 'Jo', 480, [1, 1, 1, 1]],
    ['2026-06-12', 'Fuel for the drive', 'Sam', 62, [1, 1, 1, 1]],
    ['2026-06-12', 'Groceries', 'Alex', 84.6, [1, 1, 1, 1]],
    ['2026-06-13', 'Boat hire', 'Sam', 90, [0, 1, 0, 1]],
    ['2026-06-13', 'Pizza night', 'Kim', 56.4, [1, 1, 1, 1]],
    ['2026-06-14', 'Museum tickets', 'Alex', 36, [1, 1, 1, 0]],
    ['2026-06-14', 'Breakfast pastries', 'Jo', 18.4, [1, 1, 1, 1]],
    ['2026-06-14', 'Taxi to the station', 'Kim', 27, [0, 0, 1, 1]],
  ]
  for (let r = FIRST; r <= LAST; r++) {
    const expense = expenses[r - FIRST]
    cells[`A${r}`] = input(expense ? serial(expense[0]) : undefined, DATE_IN)
    cells[`B${r}`] = input(expense?.[1])
    cells[`C${r}`] = input(expense?.[2])
    cells[`D${r}`] = input(expense?.[3], money(INPUT))
    for (let i = 0; i < 4; i++) cells[`${col(5 + i)}${r}`] = tick(expense?.[4][i])
    cells[`J${r}`] = { f: `=IF(D${r}="","",SUM(F${r}:I${r}))`, s: { ht: 2 } }
    cells[`K${r}`] = { f: `=IF(D${r}="","",IF(J${r}=0,0,D${r}/J${r}))`, s: money() }
  }
  cells[`A${LAST + 2}`] = { v: 'Whoever owes pays their amount to the people who get money back. Up to four people: leave a name empty if you are fewer.', s: NOTE }

  return book('Split Expenses', [sheet('split', 'Split', cells, { 0: 110, 1: 230, 2: 125, 3: 110, 4: 16, 5: 80, 6: 80, 7: 80, 8: 80, 9: 80, 10: 100 }, undefined, {
    lists: [[`C${FIRST}:C${LAST}`, '=$A$5:$A$8']],
    checks: [`F${FIRST}:I${LAST}`],
    formats: [
      // Not "greater than 0" as a number rule: text counts as greater than any number, so the empty balance of a row without a name would turn green.
      formulaIs('D5:D8', '=AND(ISNUMBER($D5),$D5>0)', GOOD), numberIs('D5:D8', 'lessThan', 0, BAD),
      formulaIs('A11', '=LEFT($A$11,1)="⚠"', { cl: { rgb: '#9C0006' } }),
    ],
  })])
}

// ---------------------------------------------------------------- Workout log

function workout(): Partial<IWorkbookData> {
  const ID = 'workout'
  const FIRST = 8
  const LAST = 37
  const all = (c: string) => `${c}${FIRST}:${c}${LAST}`
  const fixed = (c: string) => `$${c}$${FIRST}:$${c}$${LAST}`
  const cells: Cells = {
    A1: { v: 'Workout Log', s: TITLE },
    A2: { v: 'Log each exercise you do. Volume and the estimated one-rep max calculate; the summary keeps your best lifts.', s: SUB },
    // Days, not rows: each date counts once.
    A4: { v: 'Days trained', s: LABEL }, B4: { f: `=IF(COUNT(${all('A')})=0,0,COUNTA(UNIQUE(FILTER(${all('A')},${all('A')}<>""))))`, s: { ...KPI, ht: 1 } },
    A5: { v: 'Last workout', s: LABEL }, B5: { f: `=IF(COUNT(${all('A')})=0,"",MAX(${all('A')}))`, s: { ...KPI, ...dateOut, ht: 1 } },
  }
  header(cells, 7, ['Date', 'Exercise', 'Sets', 'Reps', 'Weight', 'Volume', 'Est. 1RM'])
  const log: Array<[string, string, number, number, number]> = [
    ['2026-01-05', 'Squat', 3, 5, 60], ['2026-01-05', 'Bench press', 3, 5, 45], ['2026-01-05', 'Barbell row', 3, 8, 40],
    ['2026-01-08', 'Deadlift', 2, 5, 80], ['2026-01-08', 'Overhead press', 3, 5, 30], ['2026-01-08', 'Squat', 3, 5, 62.5],
    ['2026-01-12', 'Squat', 3, 5, 65], ['2026-01-12', 'Bench press', 3, 5, 47.5], ['2026-01-12', 'Barbell row', 3, 8, 42.5],
    ['2026-01-15', 'Deadlift', 2, 5, 85], ['2026-01-15', 'Overhead press', 3, 5, 32.5],
    ['2026-01-19', 'Squat', 3, 5, 67.5], ['2026-01-19', 'Bench press', 3, 5, 50], ['2026-01-19', 'Barbell row', 3, 8, 45],
    ['2026-01-22', 'Deadlift', 2, 5, 90], ['2026-01-22', 'Overhead press', 3, 5, 35],
  ]
  for (let r = FIRST; r <= LAST; r++) {
    const entry = log[r - FIRST]
    cells[`A${r}`] = input(entry ? serial(entry[0]) : undefined, DATE_IN)
    cells[`B${r}`] = input(entry?.[1])
    cells[`C${r}`] = input(entry?.[2])
    cells[`D${r}`] = input(entry?.[3])
    cells[`E${r}`] = input(entry?.[4])
    cells[`F${r}`] = { f: `=IF(OR(C${r}="",D${r}="",E${r}=""),"",C${r}*D${r}*E${r})`, s: NUM }
    // Epley's estimate of the most you could lift once.
    cells[`G${r}`] = { f: `=IF(OR(D${r}="",E${r}=""),"",ROUND(E${r}*(1+D${r}/30),1))`, s: ONE_DECIMAL }
  }

  header(cells, 7, ['Exercise', 'Sessions', 'Best weight', 'Best est. 1RM', 'Total volume'], 8)
  const lifts = ['Squat', 'Bench press', 'Deadlift', 'Overhead press', 'Barbell row']
  for (let r = 8; r <= 15; r++) {
    cells[`I${r}`] = input(lifts[r - 8])
    cells[`J${r}`] = { f: `=IF(I${r}="","",COUNTIF(${fixed('B')},I${r}))` }
    cells[`K${r}`] = { f: `=IF(I${r}="","",MAXIFS(${fixed('E')},${fixed('B')},I${r}))` }
    cells[`L${r}`] = { f: `=IF(I${r}="","",MAXIFS(${fixed('G')},${fixed('B')},I${r}))`, s: ONE_DECIMAL }
    cells[`M${r}`] = { f: `=IF(I${r}="","",SUMIFS(${fixed('F')},${fixed('B')},I${r}))`, s: NUM }
  }
  cells.I4 = { v: 'Weights in kilograms or pounds: keep to one. Estimated 1RM is Epley\'s formula, weight × (1 + reps ÷ 30).', s: NOTE }
  cells.I5 = { v: 'Add an exercise in an empty yellow cell of the summary: the dropdown in the log offers it too.', s: NOTE }

  return book('Workout Log', [sheet(ID, 'Log', cells, { 0: 105, 1: 170, 2: 60, 3: 60, 4: 80, 5: 90, 6: 90, 7: 24, 8: 170, 9: 85, 10: 105, 11: 120, 12: 130 }, { rows: 7, columns: 0 }, {
    lists: [[all('B'), '=$I$8:$I$15']],
    numbers: [[`C${FIRST}:D${LAST}`, 1, 200]],
    formats: [dataBar('M8:M15', '#63BE7B', 0)],
    drawings: [chart(ID, 'workout-chart', 'column', 'I7:I15', 'Best weight and estimated 1RM', { at: 'I18', width: 610, height: 312 },
      'Column chart of the best weight lifted and the best estimated one-rep max for each of five lifts.', { headers: true, categories: true, also: ['K7:L15'] })],
  })])
}

// ---------------------------------------------------------------- Meal planner and grocery list

function meals(): Partial<IWorkbookData> {
  const plan: Cells = {
    A1: { v: 'Meal Planner', s: TITLE },
    A2: { v: 'Set the day your week starts on, then fill in the meals. The shopping is on the Groceries sheet.', s: SUB },
    // This week's Monday, so the sample is always the current week.
    A4: { v: 'Week starting', s: LABEL }, B4: { f: '=TODAY()-WEEKDAY(TODAY(),3)', s: { ...dateIn, ht: 1 } },
    A5: { v: 'Meals planned', s: LABEL }, B5: { f: '=COUNTA(B8:H11)&" of "&ROWS(B8:H11)*COLUMNS(B8:H11)', s: KPI },
    A7: { v: 'Meal', s: HEAD },
  }
  // Day headers are text made from the start date. "Mon · 5 Jan", not "Mon 5 Jan": that one reads as a date, and Univer marks it as a number stored as text.
  for (let d = 0; d < 7; d++) {
    const date = `$B$4${d ? `+${d}` : ''}`
    plan[`${col(1 + d)}7`] = { f: `=IF($B$4="","Day ${d + 1}",TEXT(${date},"ddd")&" · "&TEXT(${date},"d mmm"))`, s: HEAD }
  }
  const week: Array<[string, string[]]> = [
    ['Breakfast', ['Porridge with berries', 'Yoghurt and granola', 'Scrambled eggs on toast', 'Porridge with banana', 'Yoghurt and fruit', 'Pancakes', 'Mushroom omelette']],
    ['Lunch', ['Chicken salad wrap', 'Leftover stir-fry', 'Tomato soup and bread', 'Tuna sandwich', 'Leftover curry', 'Cheese toastie and salad', 'Roast vegetable bowl']],
    ['Dinner', ['Vegetable stir-fry with rice', 'Spaghetti bolognese', 'Chickpea curry', 'Baked salmon with greens', 'Homemade pizza', 'Burgers and salad', 'Roast chicken and vegetables']],
    ['Snacks', ['Apple and nuts', 'Carrot sticks and hummus', 'Banana', 'Rice cakes', 'Popcorn', 'Fruit salad', 'Cheese and crackers']],
  ]
  const mealCell: IStyleData = { ...INPUT, tb: 3, vt: 2 }
  week.forEach(([meal, dishes], i) => {
    const r = 8 + i
    plan[`A${r}`] = { v: meal, s: { ...LABEL, vt: 2 } }
    dishes.forEach((dish, d) => (plan[`${col(1 + d)}${r}`] = { v: dish, s: mealCell }))
  })
  plan.A13 = { v: 'Shopping', s: SECTION }
  plan.B13 = { s: SECTION }
  plan.A14 = { v: 'Still to buy', s: LABEL }; plan.B14 = { f: '=COUNTA(Groceries!A11:A35)-COUNTIF(Groceries!F11:F35,1)&" of "&COUNTA(Groceries!A11:A35)&" items"', s: { ht: 1 } }
  plan.A15 = { v: 'Cost of the list', s: LABEL }; plan.B15 = { f: '=Groceries!B5', s: { ...money(), ht: 1 } }
  plan.A16 = { v: 'Left in the budget', s: LABEL }; plan.B16 = { f: '=Groceries!B6', s: { ...money(), ht: 1 } }
  plan.A18 = { v: 'Cook double on the nights before a leftovers lunch, and add what you need to the Groceries sheet as you plan.', s: NOTE }
  const planSheet = sheet('meal-plan', 'Meal plan', plan, { 0: 150, 1: 186, 2: 186, 3: 186, 4: 186, 5: 186, 6: 186, 7: 186 }, undefined, {
    formats: [numberIs('B16', 'lessThan', 0, BAD)],
  })
  // Two lines of text for each meal, and the rows stay that tall (ia: 0) whatever is typed in them.
  planSheet.rowData = { ...planSheet.rowData, ...Object.fromEntries([7, 8, 9, 10].map((row) => [row, { h: 46, ia: 0 }])) }

  const FIRST = 11
  const LAST = 35
  const all = (c: string) => `${c}${FIRST}:${c}${LAST}`
  const fixed = (c: string) => `$${c}$${FIRST}:$${c}$${LAST}`
  const shop: Cells = {
    A1: { v: 'Grocery List', s: TITLE },
    A2: { v: 'List what you need and tick what is in the trolley. The total is checked against your budget for the week.', s: SUB },
    A4: { v: 'Weekly budget', s: LABEL }, B4: { v: 75, s: money(INPUT) },
    A5: { v: 'Total', s: KPI }, B5: { f: `=SUM(${all('E')})`, s: money(KPI) },
    A6: { v: 'Left in the budget', s: KPI }, B6: { f: '=B4-B5', s: money(KPI) },
    // Everything not ticked: an empty tick box and an unticked one (0) both count.
    A7: { v: 'Still to buy', s: KPI }, B7: { f: `=SUMIFS(${all('E')},${all('F')},"<>1")`, s: money(KPI) },
    A8: { v: 'Bought', s: KPI }, B8: { f: `=COUNTIF(${all('F')},1)&" of "&COUNTA(${all('A')})`, s: { ...KPI, ht: 3 } },
  }
  header(shop, 10, ['Item', 'Category', 'Qty', 'Unit price', 'Cost', 'Bought?'])
  const items: Array<[string, string, number, number, number]> = [
    ['Chicken breast fillets', 'Meat and fish', 2, 4.5, 1], ['Salmon fillets', 'Meat and fish', 1, 7.8, 0], ['Minced beef', 'Meat and fish', 1, 5.2, 1],
    ['Milk', 'Dairy and eggs', 2, 1.35, 1], ['Eggs, box of twelve', 'Dairy and eggs', 1, 3.2, 1], ['Natural yoghurt', 'Dairy and eggs', 2, 1.9, 0],
    ['Wholemeal bread', 'Bakery', 2, 1.8, 1],
    ['Rice', 'Cupboard', 1, 2.4, 0], ['Spaghetti', 'Cupboard', 2, 1.1, 1], ['Chopped tomatoes, tin', 'Cupboard', 4, 0.75, 1], ['Chickpeas, tin', 'Cupboard', 2, 0.85, 0],
    ['Stir-fry vegetables', 'Fruit and vegetables', 2, 2.5, 0], ['Bananas', 'Fruit and vegetables', 1, 1.4, 1], ['Berries, punnet', 'Fruit and vegetables', 2, 2.75, 0],
  ]
  for (let r = FIRST; r <= LAST; r++) {
    const item = items[r - FIRST]
    shop[`A${r}`] = input(item?.[0])
    shop[`B${r}`] = input(item?.[1])
    shop[`C${r}`] = input(item?.[2])
    shop[`D${r}`] = input(item?.[3], money(INPUT))
    shop[`E${r}`] = { f: `=IF(OR(C${r}="",D${r}=""),"",C${r}*D${r})`, s: money() }
    shop[`F${r}`] = tick(item?.[4])
  }
  header(shop, 10, ['By category', 'Cost'], 7)
  const aisles = ['Fruit and vegetables', 'Meat and fish', 'Dairy and eggs', 'Bakery', 'Cupboard', 'Frozen', 'Drinks', 'Household']
  aisles.forEach((aisle, i) => {
    const r = 11 + i
    shop[`H${r}`] = { v: aisle, s: INPUT }
    shop[`I${r}`] = { f: `=IF(H${r}="","",SUMIFS(${fixed('E')},${fixed('B')},H${r}))`, s: money() }
  })
  shop.H19 = { v: 'Total', s: TOTAL }
  shop.I19 = { f: '=SUM(I11:I18)', s: money(TOTAL) }

  return book('Meal Planner', [
    planSheet,
    sheet('groceries', 'Groceries', shop, { 0: 230, 1: 190, 2: 60, 3: 100, 4: 100, 5: 85, 6: 24, 7: 190, 8: 110 }, undefined, {
      lists: [[all('B'), '=$H$11:$H$18', false]],
      checks: [all('F')],
      formats: [formulaIs(`A${FIRST}:E${LAST}`, `=$F${FIRST}=1`, DONE), numberIs('B6', 'lessThan', 0, BAD), dataBar('I11:I18', '#63BE7B', 0)],
    }),
  ])
}

// ---------------------------------------------------------------- Fuel log

function fuel(): Partial<IWorkbookData> {
  const ID = 'fuel'
  const FIRST = 10
  const LAST = 29
  const all = (c: string) => `${c}${FIRST}:${c}${LAST}`
  const cells: Cells = {
    A1: { v: 'Fuel Log', s: TITLE },
    A2: { v: 'Fill the tank to the top each time and log it here. Consumption and cost per km are worked out from one fill to the next.', s: SUB },
    // The first fill has no distance yet, so its fuel is left out of the averages.
    A4: { v: 'Average L/100 km', s: KPI }, C4: { f: `=IF(SUM(${all('F')})=0,"",SUMIFS(${all('C')},${all('F')},">0")/SUM(${all('F')})*100)`, s: { ...KPI, ...ONE_DECIMAL } },
    A5: { v: 'Average cost per km', s: KPI }, C5: { f: `=IF(SUM(${all('F')})=0,"",SUMIFS(${all('E')},${all('F')},">0")/SUM(${all('F')}))`, s: { ...KPI, ...THREE_DECIMALS } },
    A6: { v: 'Total spent', s: KPI }, C6: { f: `=SUM(${all('E')})`, s: money(KPI) },
    A7: { v: 'Total distance, km', s: KPI }, C7: { f: `=SUM(${all('F')})`, s: { ...KPI, ...NUM } },
  }
  // The labels run over the empty cell in B.
  for (const r of [4, 5, 6, 7]) cells[`B${r}`] = { s: KPI }
  header(cells, 9, ['Date', 'Odometer, km', 'Fuel added, L', 'Price per litre', 'Cost', 'Distance, km', 'L/100 km', 'Cost per km'])
  const fills: Array<[string, number, number, number]> = [
    ['2026-01-04', 48210, 41.2, 1.629], ['2026-01-18', 48842, 40.45, 1.649], ['2026-01-31', 49431, 39.46, 1.619], ['2026-02-15', 50105, 41.79, 1.679], ['2026-02-28', 50698, 40.92, 1.699],
    ['2026-03-15', 51377, 42.1, 1.659], ['2026-03-30', 51992, 41.21, 1.709], ['2026-04-12', 52655, 40.44, 1.689], ['2026-04-27', 53248, 38.55, 1.729], ['2026-05-11', 53906, 42.11, 1.699],
  ]
  for (let r = FIRST; r <= LAST; r++) {
    const fill = fills[r - FIRST]
    cells[`A${r}`] = input(fill ? serial(fill[0]) : undefined, DATE_IN)
    cells[`B${r}`] = input(fill?.[1], { ...INPUT, ...NUM })
    cells[`C${r}`] = input(fill?.[2], { ...INPUT, ...DEC })
    cells[`D${r}`] = input(fill?.[3], { ...INPUT, ...THREE_DECIMALS })
    cells[`E${r}`] = { f: `=IF(OR(C${r}="",D${r}=""),"",ROUND(C${r}*D${r},2))`, s: money() }
    // The same formula in every row: above the first fill is the header, which is not a number.
    cells[`F${r}`] = { f: `=IF(AND(ISNUMBER(B${r}),ISNUMBER(B${r - 1})),B${r}-B${r - 1},"")`, s: NUM }
    cells[`G${r}`] = { f: `=IF(AND(ISNUMBER(F${r}),ISNUMBER(C${r})),IF(F${r}>0,C${r}/F${r}*100,""),"")`, s: ONE_DECIMAL }
    cells[`H${r}`] = { f: `=IF(AND(ISNUMBER(F${r}),ISNUMBER(E${r})),IF(F${r}>0,E${r}/F${r},""),"")`, s: THREE_DECIMALS }
  }
  cells.J19 = { v: 'Miles and gallons? Type them in the same columns: consumption then reads gallons per 100 miles.', s: NOTE }
  cells.J20 = { v: 'For miles per gallon, divide the distance by the fuel added.', s: NOTE }

  return book('Fuel Log', [sheet(ID, 'Fuel log', cells, { 0: 105, 1: 115, 2: 115, 3: 115, 4: 95, 5: 105, 6: 95, 7: 100, 8: 24 }, undefined, {
    // Low consumption green, high red.
    formats: [colorScale(all('G'), ['#63BE7B', '#FFEB84', '#F8696B'])],
    // Dates and consumption are apart: the second range joins the first as its second column. The empty rows are left out until they are filled.
    drawings: [chart(ID, 'fuel-chart', 'line', `A9:A${LAST}`, 'Consumption per fill, L/100 km', { at: 'J4', width: 620, height: 336 },
      'Line chart of fuel consumption in litres per 100 km for each fill, by date.', { subtype: 'markers', headers: true, categories: true, also: [`G9:G${LAST}`] })],
  })])
}

// ---------------------------------------------------------------- Job search tracker

const STAGES = ['Wishlist', 'Applied', 'Phone screen', 'Interview', 'Offer', 'Rejected', 'Withdrawn']

function jobSearch(): Partial<IWorkbookData> {
  const FIRST = 14
  const LAST = 43
  const cells: Cells = {
    A1: { v: 'Job Search Tracker', s: TITLE },
    A2: { v: 'One row per job. Keep the stage and the last update current: the Nudge column says when it is time to follow up.', s: SUB },
    // From the counts on the right, one by one: a range over some of them would leave its neighbours out.
    A4: { v: 'Applications sent', s: KPI }, B4: { f: '=E6+E7+E8+E9+E10+E11', s: KPI },
    A5: { v: 'Interviews reached', s: KPI }, B5: { f: '=E8+E9', s: KPI },
    A6: { v: 'Response rate', s: KPI }, B6: { f: '=IF(B4=0,0,(E7+E8+E9+E10)/B4)', s: { ...KPI, ...PCT } },
    A8: { v: 'A response is any answer: a phone screen, an interview,', s: NOTE },
    A9: { v: 'an offer or a rejection. Interviews reached counts offers too.', s: NOTE },
    D4: { v: 'Stage', s: HEAD }, E4: { v: 'Jobs', s: HEAD },
  }
  STAGES.forEach((stage, i) => {
    cells[`D${5 + i}`] = stage
    cells[`E${5 + i}`] = { f: `=COUNTIF($D$${FIRST}:$D$${LAST},D${5 + i})` }
  })
  header(cells, 13, ['Company', 'Role', 'Applied', 'Stage', 'Last update', 'Days since update', 'Nudge', 'Next step', 'Next step date', 'Contact', 'Notes'])
  // Days ago (applied, last update) and days ahead (next step): every offset in a column differs, so the sample formulas form no pattern.
  const jobs: Array<[company: string, role: string, applied: number | null, stage: string, updated: number, next: string, nextIn: number | null, contact: string, notes: string]> = [
    ['Acorn Ridge Software', 'Data analyst', 45, 'Rejected', 30, '', null, 'Priya, recruiter', 'Wanted more SQL experience'],
    ['Bluefinch Analytics', 'Senior data analyst', 40, 'Offer', 2, 'Reply to the offer', 4, 'Tom, hiring manager', 'Offer in writing; ask about the start date'],
    ['Cobalt Harbor Studio', 'Business intelligence analyst', 36, 'Interview', 12, 'Ask for feedback', 1, 'Mei, team lead', 'Second interview went well'],
    ['Dunmore Logistics', 'Operations analyst', 33, 'Withdrawn', 21, '', null, 'Careers page', 'The role moved to another city'],
    ['Elmstead Health', 'Data analyst', 28, 'Interview', 5, 'Prepare the case study', 3, 'Daniel, recruiter', 'On-site interview booked'],
    ['Foxglove Media', 'Insights analyst', 25, 'Phone screen', 14, 'Chase the recruiter', 2, 'Sara, recruiter', 'Said two weeks for a decision'],
    ['Granite Bay Systems', 'Analytics engineer', 24, 'Applied', 24, 'Send a follow-up email', 6, 'Jobs inbox', 'Applied through the website'],
    ['Hollowbrook Energy', 'Reporting analyst', 9, 'Applied', 9, '', null, 'Careers page', ''],
    ['Ivywell Labs', 'Product analyst', 4, 'Applied', 4, '', null, 'Referred by a friend', 'Referral sent in'],
    ['Juniper Quay Consulting', 'Junior data scientist', null, 'Wishlist', 1, 'Tailor the CV and apply', 5, '', 'Closes at the end of next week'],
  ]
  for (let r = FIRST; r <= LAST; r++) {
    const job = jobs[r - FIRST]
    cells[`A${r}`] = input(job?.[0])
    cells[`B${r}`] = input(job?.[1])
    cells[`C${r}`] = job && job[2] !== null ? { f: `=TODAY()-${job[2]}`, s: DATE_IN } : { s: DATE_IN }
    cells[`D${r}`] = input(job?.[3])
    cells[`E${r}`] = job ? { f: `=TODAY()-${job[4]}`, s: DATE_IN } : { s: DATE_IN }
    cells[`F${r}`] = { f: `=IF(E${r}="","",TODAY()-E${r})`, s: { ht: 2 } }
    cells[`G${r}`] = { f: `=IF(AND(OR(D${r}="Applied",D${r}="Phone screen",D${r}="Interview"),ISNUMBER(F${r})),IF(F${r}>10,"Follow up",""),"")`, s: LABEL }
    cells[`H${r}`] = input(job?.[5])
    cells[`I${r}`] = job && job[6] !== null ? { f: `=TODAY()+${job[6]}`, s: DATE_IN } : { s: DATE_IN }
    cells[`J${r}`] = input(job?.[7])
    cells[`K${r}`] = input(job?.[8])
  }

  return book('Job Search Tracker', [sheet('jobs', 'Applications', cells, { 0: 200, 1: 210, 2: 100, 3: 130, 4: 105, 5: 145, 6: 95, 7: 200, 8: 120, 9: 170, 10: 280 }, undefined, {
    lists: [[`D${FIRST}:D${LAST}`, STAGES]],
    formats: [
      textIs(`G${FIRST}:G${LAST}`, 'Follow up', BAD),
      textIs(`D${FIRST}:D${LAST}`, 'Offer', GOOD),
      formulaIs(`A${FIRST}:K${LAST}`, `=OR($D${FIRST}="Rejected",$D${FIRST}="Withdrawn")`, GREY),
      dataBar('E5:E11', '#9DC3E6', 0),
    ],
  })])
}

// ---------------------------------------------------------------- Event planner

function event(): Partial<IWorkbookData> {
  const OVERVIEW = 'event-overview'
  const BUDGET = 'event-budget'
  const left = (style: IStyleData = {}): IStyleData => ({ ...style, ht: 1 })
  const overview: Cells = {
    A1: { v: 'Event Planner', s: TITLE },
    A2: { v: 'Name the event and set its date. Guests, Budget and Tasks have their own sheets; this page adds them up.', s: SUB },
    A4: { v: 'Event', s: LABEL }, B4: { v: 'Garden party', s: INPUT },
    A5: { v: 'Date', s: LABEL }, B5: { f: '=TODAY()+60', s: left(dateIn) },
    A6: { v: 'Days to go', s: KPI }, B6: { f: '=IF(B5="","",MAX(0,B5-TODAY()))', s: left(KPI) },

    A8: { v: 'Guests', s: SECTION }, B8: { s: SECTION },
    A9: { v: 'Invited', s: LABEL }, B9: { f: '=SUM(Guests!C5:C44)', s: left() },
    A10: { v: 'Confirmed', s: KPI }, B10: { f: '=SUM(Guests!E5:E44)', s: left(KPI) },
    A11: { v: 'Declined', s: LABEL }, B11: { f: '=SUMIFS(Guests!C5:C44,Guests!D5:D44,"No")', s: left() },
    A12: { v: 'Awaiting a reply', s: LABEL }, B12: { f: '=B9-B10-B11', s: left() },

    A14: { v: 'Budget', s: SECTION }, B14: { s: SECTION },
    A15: { v: 'Estimated', s: LABEL }, B15: { f: '=SUM(Budget!C5:C24)', s: left(money()) },
    A16: { v: 'Actual so far', s: LABEL }, B16: { f: '=SUM(Budget!D5:D24)', s: left(money()) },
    A17: { v: 'Still to pay', s: KPI }, B17: { f: '=SUM(Budget!G5:G24)', s: left(money(KPI)) },
    A18: { v: 'Estimate per confirmed guest', s: LABEL }, B18: { f: '=IF(B10=0,"",B15/B10)', s: left(money()) },

    A20: { v: 'Tasks', s: SECTION }, B20: { s: SECTION },
    A21: { v: 'Done', s: KPI }, B21: { f: '=COUNTIF(Tasks!E5:E34,1)&" of "&COUNTA(Tasks!A5:A34)', s: left(KPI) },
    A22: { v: 'Overdue', s: LABEL }, B22: { f: '=COUNTIFS(Tasks!C5:C34,"<"&TODAY(),Tasks!E5:E34,"<>1")', s: left() },
  }

  const guests: Cells = {
    A1: { v: 'Guest List', s: TITLE },
    A2: { v: 'One row per invitation. Party size counts everyone on it; Coming fills in when the reply is Yes.', s: SUB },
  }
  header(guests, 4, ['Name', 'Group', 'Party size', 'RSVP', 'Coming', 'Meal', 'Notes'])
  const invited: Array<[string, string, number, string, string, string]> = [
    ['Grandma Rose', 'Family', 1, 'Yes', 'Standard', 'Needs a lift'],
    ['Uncle Dan and Aunt Mei', 'Family', 2, 'Yes', 'Standard', ''],
    ['The Okafor family', 'Friends', 4, 'Yes', 'Standard', 'Two children'],
    ['Priya and Tom', 'Friends', 2, 'Yes', 'Vegetarian', ''],
    ['Lena', 'Friends', 1, 'Maybe', 'Vegan', 'Back from travelling that week'],
    ['Marcus', 'Work', 1, 'No', '', 'Away'],
    ['Sofia and Ben', 'Work', 2, 'Yes', 'Standard', ''],
    ['The Lindqvists', 'Neighbours', 3, 'Yes', 'Standard', ''],
    ['Mr and Mrs Haddad', 'Neighbours', 2, '', '', 'Invitation sent'],
    ['Cousin Jo', 'Family', 1, 'Yes', 'Gluten-free', ''],
    ['Nina and Paolo', 'Friends', 2, 'No', '', ''],
    ['Coach Bea', 'Friends', 1, 'Maybe', 'Standard', ''],
    ['The Novak family', 'Family', 5, 'Yes', 'Standard', 'Bringing a dessert'],
    ['Ravi', 'Work', 1, '', '', ''],
    ['Ella and Sam', 'Friends', 2, 'Yes', 'Vegetarian', ''],
    ['Aunt Carol', 'Family', 1, 'Yes', 'Standard', ''],
  ]
  for (let r = 5; r <= 44; r++) {
    const guest = invited[r - 5]
    guests[`A${r}`] = input(guest?.[0])
    guests[`B${r}`] = input(guest?.[1])
    guests[`C${r}`] = input(guest?.[2])
    guests[`D${r}`] = input(guest?.[3])
    guests[`E${r}`] = { f: `=IF(A${r}="","",IF(D${r}="Yes",C${r},0))` }
    guests[`F${r}`] = input(guest?.[4])
    guests[`G${r}`] = input(guest?.[5])
  }
  header(guests, 4, ['Meals to order', 'Coming'], 8)
  const mealKinds = ['Standard', 'Vegetarian', 'Vegan', 'Gluten-free', 'Children\'s']
  for (let r = 5; r <= 10; r++) {
    guests[`I${r}`] = input(mealKinds[r - 5])
    guests[`J${r}`] = { f: `=IF(I${r}="","",SUMIFS($E$5:$E$44,$F$5:$F$44,I${r}))` }
  }
  header(guests, 13, ['Group', 'Invited', 'Coming'], 8)
  const groups = ['Family', 'Friends', 'Work', 'Neighbours']
  for (let r = 14; r <= 18; r++) {
    guests[`I${r}`] = input(groups[r - 14])
    guests[`J${r}`] = { f: `=IF(I${r}="","",SUMIFS($C$5:$C$44,$B$5:$B$44,I${r}))` }
    guests[`K${r}`] = { f: `=IF(I${r}="","",SUMIFS($E$5:$E$44,$B$5:$B$44,I${r}))` }
  }

  const budget: Cells = {
    A1: { v: 'Event Budget', s: TITLE },
    A2: { v: 'Estimate each cost, fill in the actual amount when you know it, and tick it when it is paid.', s: SUB },
  }
  header(budget, 4, ['Item', 'Category', 'Estimate', 'Actual', 'Paid?', 'Difference', 'Still to pay'])
  const costs: Array<[string, string, number, number | null, number]> = [
    ['Venue hire', 'Venue', 600, 600, 1],
    ['Marquee, tables and chairs', 'Venue', 350, 335, 1],
    ['Buffet', 'Food and drink', 900, null, 0],
    ['Drinks and ice', 'Food and drink', 320, null, 0],
    ['Cake', 'Food and drink', 120, 135, 0],
    ['Flowers', 'Decoration', 150, null, 0],
    ['Lights and bunting', 'Decoration', 90, 76.5, 1],
    ['Music', 'Entertainment', 250, 250, 0],
    ['Games for the children', 'Entertainment', 60, null, 0],
    ['Photographer', 'Entertainment', 300, null, 0],
    ['Invitations and postage', 'Stationery', 45, 52.8, 1],
    ['Contingency', 'Other', 150, null, 0],
  ]
  for (let r = 5; r <= 24; r++) {
    const cost = costs[r - 5]
    budget[`A${r}`] = input(cost?.[0])
    budget[`B${r}`] = input(cost?.[1])
    budget[`C${r}`] = input(cost?.[2], money(INPUT))
    budget[`D${r}`] = input(cost?.[3], money(INPUT))
    budget[`E${r}`] = tick(cost?.[4])
    budget[`F${r}`] = { f: `=IF(OR(C${r}="",D${r}=""),"",C${r}-D${r})`, s: money() }
    // Nothing once it is paid; otherwise the actual amount, or the estimate until that is known.
    budget[`G${r}`] = { f: `=IF(A${r}="","",IF(E${r}=1,0,IF(D${r}="",C${r},D${r})))`, s: money() }
  }
  // A blank row first: the category summary reads the same columns, and a total right under them would be a number it leaves out.
  budget.A26 = { v: 'Total', s: TOTAL }
  for (const c of 'BE') budget[`${c}26`] = { s: TOTAL }
  for (const c of 'CDFG') budget[`${c}26`] = { f: `=SUM(${c}5:${c}24)`, s: money(TOTAL) }
  header(budget, 4, ['By category', 'Estimate', 'Actual'], 8)
  const costKinds = ['Venue', 'Food and drink', 'Decoration', 'Entertainment', 'Stationery', 'Other']
  for (let r = 5; r <= 11; r++) {
    budget[`I${r}`] = input(costKinds[r - 5])
    budget[`J${r}`] = { f: `=IF(I${r}="","",SUMIFS($C$5:$C$24,$B$5:$B$24,I${r}))`, s: money() }
    budget[`K${r}`] = { f: `=IF(I${r}="","",SUMIFS($D$5:$D$24,$B$5:$B$24,I${r}))`, s: money() }
  }

  const tasks: Cells = {
    A1: { v: 'Task List', s: TITLE },
    A2: { v: 'Work back from the event date: say how many weeks before each task is due, then tick it off.', s: SUB },
    G4: { v: 'Progress', s: HEAD }, H4: { s: HEAD },
    G5: { v: 'Done', s: KPI }, H5: { f: '=COUNTIF(E5:E34,1)&" of "&COUNTA(A5:A34)', s: { ...KPI, ht: 3 } },
    G6: { v: 'Overdue', s: LABEL }, H6: { f: '=COUNTIFS(C5:C34,"<"&TODAY(),E5:E34,"<>1")' },
    G7: { v: 'Due in the next 14 days', s: LABEL }, H7: { f: '=COUNTIFS(C5:C34,">="&TODAY(),C5:C34,"<="&TODAY()+14,E5:E34,"<>1")' },
  }
  header(tasks, 4, ['Task', 'Weeks before', 'Due', 'Owner', 'Done?'])
  // With the event 60 days away, the tasks due nine weeks before or more are already in the past.
  const todo: Array<[string, number, string, number]> = [
    ['Set the date and the budget', 12, 'Me', 1],
    ['Book the venue', 10, 'Me', 1],
    ['Send the invitations', 9, 'Sam', 0],
    ['Choose the caterer and the menu', 8, 'Me', 0],
    ['Book the music', 7, 'Jo', 1],
    ['Order the cake', 6, 'Sam', 0],
    ['Plan the decorations', 5, 'Jo', 0],
    ['Hire the marquee, tables and chairs', 4, 'Me', 0],
    ['Chase replies and confirm numbers', 3, 'Sam', 0],
    ['Give final numbers to the caterer', 2, 'Me', 0],
    ['Buy drinks and ice', 1, 'Jo', 0],
    ['Make a playlist and a running order', 1, 'Sam', 0],
    ['Set up and decorate', 0, 'Everyone', 0],
  ]
  for (let r = 5; r <= 34; r++) {
    const task = todo[r - 5]
    tasks[`A${r}`] = input(task?.[0])
    tasks[`B${r}`] = input(task?.[1], { ...INPUT, ht: 2 })
    tasks[`C${r}`] = { f: `=IF(OR(B${r}="",Overview!$B$5=""),"",Overview!$B$5-7*B${r})`, s: DATE_OUT }
    tasks[`D${r}`] = input(task?.[2])
    tasks[`E${r}`] = tick(task?.[3])
  }

  return book('Event Planner', [
    sheet(OVERVIEW, 'Overview', overview, { 0: 250, 1: 210, 2: 24 }, undefined, {
      formats: [numberIs('B22', 'greaterThan', 0, BAD)],
      drawings: [chart(OVERVIEW, 'event-replies', 'pie', 'A10:B12', 'Replies so far', { at: 'D4', width: 440, height: 336 },
        'Doughnut chart of the guests who confirmed, declined and have not replied yet.', { subtype: 'doughnut', headers: false, categories: true })],
    }),
    sheet('event-guests', 'Guests', guests, { 0: 210, 1: 125, 2: 95, 3: 90, 4: 80, 5: 130, 6: 250, 7: 24, 8: 150, 9: 90, 10: 90 }, { rows: 4, columns: 0 }, {
      lists: [['B5:B44', '=$I$14:$I$18', false], ['D5:D44', ['Yes', 'No', 'Maybe']], ['F5:F44', '=$I$5:$I$10', false]],
      numbers: [['C5:C44', 1, 20]],
      formats: [textIs('D5:D44', 'Yes', GOOD), textIs('D5:D44', 'No', BAD), textIs('D5:D44', 'Maybe', WARN)],
    }),
    sheet(BUDGET, 'Budget', budget, { 0: 230, 1: 150, 2: 110, 3: 110, 4: 75, 5: 110, 6: 110, 7: 24, 8: 160, 9: 110, 10: 110 }, { rows: 4, columns: 0 }, {
      lists: [['B5:B24', '=$I$5:$I$11', false]],
      checks: ['E5:E24'],
      formats: [numberIs('F5:F26', 'lessThan', 0, BAD)],
      drawings: [chart(BUDGET, 'event-costs', 'bar', 'I4:K11', 'Estimate and actual by category', { at: 'I14', width: 560, height: 312 },
        'Bar chart comparing the estimated and the actual cost of each budget category.', { headers: true, categories: true })],
    }),
    sheet('event-tasks', 'Tasks', tasks, { 0: 290, 1: 120, 2: 105, 3: 110, 4: 75, 5: 24, 6: 200, 7: 100 }, { rows: 4, columns: 0 }, {
      numbers: [['B5:B34', 0, 104]],
      checks: ['E5:E34'],
      formats: [
        formulaIs('A5:D34', '=$E5=1', DONE),
        formulaIs('C5:C34', '=AND(ISNUMBER($C5),$C5<TODAY(),$E5<>1)', BAD),
        numberIs('H6', 'greaterThan', 0, BAD),
      ],
    }),
  ])
}

export const MORE_PERSONAL_TEMPLATES: GeneralTemplate[] = [
  { id: 'annual-budget', title: 'Annual budget', description: 'Income and twelve kinds of spending month by month, with what is left over, the savings rate and a chart.', build: annualBudget },
  { id: 'subscriptions', title: 'Subscription tracker', description: 'What you pay for regularly: cost per month and year, the next renewal dates and what to cancel.', build: subscriptions },
  { id: 'trip', title: 'Trip planner', description: 'A trip budget with planned and actual costs, a day-by-day itinerary and a packing list to tick off.', build: trip },
  { id: 'split', title: 'Split expenses', description: 'Shared costs for up to four people: who paid, who shares each one and who owes what.', build: split },
  { id: 'workout', title: 'Workout log', description: 'Sets, reps and weights with volume and estimated one-rep max, and a summary of your best lifts.', build: workout },
  { id: 'meals', title: 'Meal planner and grocery list', description: 'A week of meals day by day, and a grocery list with a budget, costs and items to tick off.', build: meals },
  { id: 'fuel', title: 'Fuel log', description: 'Fill-ups with consumption and cost per kilometre, the averages and a chart.', build: fuel },
  { id: 'job-search', title: 'Job search tracker', description: 'Applications by stage with follow-up nudges, next steps and your response rate.', build: jobSearch },
  { id: 'event', title: 'Event planner', description: 'Guests and replies, a budget and tasks counted back from the date, added up on one page.', build: event },
]
