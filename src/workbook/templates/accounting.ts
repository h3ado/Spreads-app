/**
 * Templates for the gallery's Accounting group: bookkeeping and small-business finance, built in code with sheet-builder.ts. Pure.
 *
 * General ledger, financial statements, bank reconciliation, receivables aging, payables schedule,
 * depreciation, payroll, sales tax, petty cash and job costing. Every figure, customer and employee
 * is made up; tax and contribution rates are samples, not those of any country.
 */
import type { IStyleData, IWorkbookData } from '@univerjs/presets'
import type { GeneralTemplate } from './general'
import {
  BAD, book, type Cell, dateIn, dateOut, type Drawing, formulaIs, GOOD, HEAD, INPUT, JAN1, KPI, LABEL, NOTE, NUM, PCT, PCT1, pctIn, SECTION, sheet, SUB, textIs, TITLE, TOTAL, WARN,
} from './sheet-builder'
import { chart } from './template-charts'

type Cells = Record<string, Cell>

/** Two decimals, negatives in brackets, a dash for nothing: how ledgers are written. */
const ACC: IStyleData = { n: { pattern: '#,##0.00_);(#,##0.00);"-"_)' } }
/** The same in whole amounts. */
const WHOLE: IStyleData = { n: { pattern: '#,##0_);(#,##0);"-"_)' } }
const CHANGE_PCT: IStyleData = { n: { pattern: '+0.0%;-0.0%;0.0%' } }
const RIGHT = 3
const CENTRE = 2
/** A subtotal line that stands out: bold on the KPI green. */
const RESULT: IStyleData = { bl: 1, bg: { rgb: '#E2EFDA' } }
const ACC_IN: IStyleData = { ...INPUT, ...ACC }
const WHOLE_IN: IStyleData = { ...INPUT, ...WHOLE }
/** Typed dates in a list, under a header at the left. */
const DATE_IN: IStyleData = { ...dateIn, ht: 1 }
const MIDDLE: IStyleData = { ht: CENTRE }
const HELPER: IStyleData = { cl: { rgb: '#595959' } }

/** A yellow cell, with its sample value or empty. */
const input = (value?: string | number, s: IStyleData = INPUT): Cell => (value === undefined ? { s } : { v: value, s })
const DAYS_BEFORE = [0, 31, 59, 90, 120, 151, 181, 212, 243, 273, 304, 334]
/** The serial number of a day in 2026. */
const day = (month: number, date: number): number => JAN1 + DAYS_BEFORE[month - 1] + date - 1

/** A header row: ">" puts a label to the right (over numbers), "^" in the centre. */
function heads(cells: Cells, row: number, labels: string[], first = 'A'): void {
  labels.forEach((label, i) => {
    const align = label[0] === '>' ? { ht: RIGHT } : label[0] === '^' ? { ht: CENTRE } : {}
    cells[`${String.fromCharCode(first.charCodeAt(0) + i)}${row}`] = { v: label.replace(/^[>^]/, ''), s: { ...HEAD, ...align } }
  })
}

/** One result: its label from column `from`, its formula in column `to`; `main` paints the whole strip as a KPI. */
function result(cells: Cells, row: number, from: string, to: string, label: string, f: string, s: IStyleData = {}, main = false): void {
  if (main) for (let c = from.charCodeAt(0) + 1; c < to.charCodeAt(0); c++) cells[`${String.fromCharCode(c)}${row}`] = { s: KPI }
  cells[`${from}${row}`] = { v: label, s: main ? KPI : LABEL }
  cells[`${to}${row}`] = { f, s: { ...(main ? KPI : LABEL), ht: RIGHT, ...s } }
}

/** Title and subtitle. */
const top = (title: string, subtitle: string): Cells => ({ A1: { v: title, s: TITLE }, A2: { v: subtitle, s: SUB } })

/** Paints ✓ green and anything else in the cell red. */
const verdict = (cell: string, address = cell.replace(/([A-Z]+)(\d+)/, '$$$1$$$2')) => [
  formulaIs(cell, `=LEFT(${address},1)="✓"`, GOOD),
  formulaIs(cell, `=AND(${address}<>"",LEFT(${address},1)<>"✓")`, BAD),
]

/** A chart whose value axis shows whole amounts, with its category names at an angle when there are many. */
function whole(drawing: Drawing, angle: number | null = null): Drawing {
  const { axes } = (drawing.data as { spec: { axes: { x: { labelRotation: number | null }; y: { format: string | null } } } }).spec
  axes.y.format = '#,##0'
  axes.x.labelRotation = angle
  return drawing
}

// ---------------------------------------------------------------- General ledger

function generalLedger(): Partial<IWorkbookData> {
  const COA = "'Chart of accounts'!"
  const [A1, A2] = [8, 37]
  const [J1, J2] = [9, 78]
  const journal = (c: string) => `Journal!$${c}$${J1}:$${c}$${J2}`

  const accounts: Cells = {
    ...top('Chart of Accounts', 'Every account the business uses, with its type and the side it normally sits on. The other sheets take their accounts from here.'),
  }
  result(accounts, 4, 'A', 'C', 'Accounts in the chart', `=COUNTA(B${A1}:B${A2})`)
  result(accounts, 5, 'A', 'C', 'Accounts to fix', `=COUNTIF(F${A1}:F${A2},"Incomplete")+COUNTIF(F${A1}:F${A2},"Duplicate")`)
  heads(accounts, 7, ['Number', 'Account', 'Type', 'Normal side', '>Balance now', '^Check'])
  heads(accounts, 7, ['Type', 'Normal side', 'What it holds'], 'H')
  const types: Array<[string, string, string]> = [
    ['Asset', 'Debit', 'What the business owns or is owed'], ['Liability', 'Credit', 'What it owes to others'], ['Equity', 'Credit', 'What belongs to the owners'],
    ['Income', 'Credit', 'What it earns'], ['Expense', 'Debit', 'What it spends to earn it'],
  ]
  types.forEach(([type, side, what], i) => Object.assign(accounts, { [`H${A1 + i}`]: type, [`I${A1 + i}`]: side, [`J${A1 + i}`]: what }))
  accounts[`H${A1 + 6}`] = { v: 'An account on the other side from its type is a contra account:', s: NOTE }
  accounts[`H${A1 + 7}`] = { v: 'accumulated depreciation is an asset with a credit balance.', s: NOTE }
  const chartOf: Array<[number, string, string, string]> = [
    [1000, 'Cash at bank', 'Asset', 'Debit'], [1100, 'Accounts receivable', 'Asset', 'Debit'], [1200, 'Inventory', 'Asset', 'Debit'], [1300, 'Prepaid insurance', 'Asset', 'Debit'],
    [1500, 'Equipment', 'Asset', 'Debit'], [1590, 'Accumulated depreciation', 'Asset', 'Credit'], [2000, 'Accounts payable', 'Liability', 'Credit'], [2100, 'Sales tax payable', 'Liability', 'Credit'],
    [2200, 'Wages payable', 'Liability', 'Credit'], [2500, 'Bank loan', 'Liability', 'Credit'], [3000, 'Owner\'s capital', 'Equity', 'Credit'], [3100, 'Owner\'s drawings', 'Equity', 'Debit'],
    [4000, 'Product sales', 'Income', 'Credit'], [4100, 'Service income', 'Income', 'Credit'], [5000, 'Cost of goods sold', 'Expense', 'Debit'], [6000, 'Wages', 'Expense', 'Debit'],
    [6100, 'Rent', 'Expense', 'Debit'], [6200, 'Utilities', 'Expense', 'Debit'], [6300, 'Insurance', 'Expense', 'Debit'], [6400, 'Marketing', 'Expense', 'Debit'],
    [6500, 'Office supplies', 'Expense', 'Debit'], [6600, 'Depreciation', 'Expense', 'Debit'], [6700, 'Loan interest', 'Expense', 'Debit'], [6800, 'Bank charges', 'Expense', 'Debit'],
  ]
  for (let r = A1; r <= A2; r++) {
    const [number, name, type, side] = chartOf[r - A1] ?? []
    accounts[`A${r}`] = input(number, { ...INPUT, n: { pattern: '0' }, ht: 1 })
    accounts[`B${r}`] = input(name)
    accounts[`C${r}`] = input(type)
    accounts[`D${r}`] = input(side)
    accounts[`E${r}`] = { f: `=IF(B${r}="","",IF(D${r}="Credit",-1,1)*(SUMIFS(${journal('E')},${journal('C')},B${r})-SUMIFS(${journal('F')},${journal('C')},B${r})))`, s: ACC }
    accounts[`F${r}`] = { f: `=IF(AND(A${r}="",B${r}=""),"",IF(OR(A${r}="",B${r}="",C${r}="",D${r}=""),"Incomplete",IF(COUNTIF($A$${A1}:$A$${A2},A${r})+COUNTIF($B$${A1}:$B$${A2},B${r})>2,"Duplicate",IF(D${r}=XLOOKUP(C${r},$H$${A1}:$H$${A1 + 4},$I$${A1}:$I$${A1 + 4},""),"✓","✓ Contra account"))))`, s: MIDDLE }
  }

  const entries: Array<[date: number, text: string, lines: Array<[account: string, debit: number, credit: number]>]> = [
    [day(1, 2), 'Owner starts the business', [['Cash at bank', 40000, 0], ['Owner\'s capital', 0, 40000]]],
    [day(1, 2), 'Five-year bank loan', [['Cash at bank', 20000, 0], ['Bank loan', 0, 20000]]],
    [day(1, 5), 'Workshop equipment bought', [['Equipment', 18000, 0], ['Cash at bank', 0, 18000]]],
    [day(1, 5), 'Rent for January', [['Rent', 2400, 0], ['Cash at bank', 0, 2400]]],
    [day(1, 6), 'Insurance for the year, paid ahead', [['Prepaid insurance', 3600, 0], ['Cash at bank', 0, 3600]]],
    [day(1, 7), 'Goods bought on credit', [['Inventory', 12500, 0], ['Accounts payable', 0, 12500]]],
    [day(1, 12), 'Cash sales, with sales tax', [['Cash at bank', 9600, 0], ['Product sales', 0, 8000], ['Sales tax payable', 0, 1600]]],
    [day(1, 12), 'Cost of the goods sold', [['Cost of goods sold', 3600, 0], ['Inventory', 0, 3600]]],
    [day(1, 16), 'Sales on credit, with sales tax', [['Accounts receivable', 14400, 0], ['Product sales', 0, 12000], ['Sales tax payable', 0, 2400]]],
    [day(1, 16), 'Cost of the goods sold', [['Cost of goods sold', 5400, 0], ['Inventory', 0, 5400]]],
    [day(1, 20), 'Installation work invoiced', [['Accounts receivable', 6000, 0], ['Service income', 0, 5000], ['Sales tax payable', 0, 1000]]],
    [day(1, 21), 'Supplier paid', [['Accounts payable', 7500, 0], ['Cash at bank', 0, 7500]]],
    [day(1, 23), 'Customer pays an invoice', [['Cash at bank', 10000, 0], ['Accounts receivable', 0, 10000]]],
    [day(1, 26), 'Leaflets and stationery', [['Marketing', 850, 0], ['Office supplies', 240, 0], ['Cash at bank', 0, 1090]]],
    [day(1, 28), 'Wages for January', [['Wages', 6200, 0], ['Cash at bank', 0, 4900], ['Wages payable', 0, 1300]]],
    [day(1, 29), 'Electricity bill received', [['Utilities', 310, 0], ['Accounts payable', 0, 310]]],
    [day(1, 30), 'Owner takes money out', [['Owner\'s drawings', 2000, 0], ['Cash at bank', 0, 2000]]],
    [day(1, 30), 'Loan repayment and interest', [['Bank loan', 500, 0], ['Loan interest', 100, 0], ['Cash at bank', 0, 600]]],
    [day(1, 30), 'Bank charges', [['Bank charges', 25, 0], ['Cash at bank', 0, 25]]],
    [day(1, 31), 'One month of insurance used', [['Insurance', 300, 0], ['Prepaid insurance', 0, 300]]],
    [day(1, 31), 'Depreciation for January', [['Depreciation', 300, 0], ['Accumulated depreciation', 0, 300]]],
  ]
  const lines = entries.flatMap(([date, text, parts], i) => parts.map(([account, debit, credit]) => ({ date, entry: `JE-${String(i + 1).padStart(3, '0')}`, account, text, debit, credit })))
  const book1: Cells = {
    ...top('Journal', 'Each entry is two or more lines with the same number, and its debits equal its credits. Pick the accounts from the list.'),
  }
  result(book1, 4, 'A', 'C', 'Total debits', `=SUM(E${J1}:E${J2})`, ACC)
  result(book1, 5, 'A', 'C', 'Total credits', `=SUM(F${J1}:F${J2})`, ACC)
  result(book1, 6, 'A', 'C', 'Difference', '=ROUND(C4-C5,2)', ACC)
  result(book1, 4, 'E', 'G', 'Is the journal in balance?', `=IF(COUNT(E${J1}:F${J2})=0,"",IF(AND(C6=0,G6=0),"✓ Balanced","✗ Not yet"))`, {}, true)
  result(book1, 5, 'E', 'G', 'Entries', `=SUMPRODUCT(--(G${J1}:G${J2}<>""))`)
  result(book1, 6, 'E', 'G', 'Entries to fix', `=COUNTIF(G${J1}:G${J2},"Out*")+COUNTIF(G${J1}:G${J2},"Incomplete")`)
  heads(book1, J1 - 1, ['Date', 'Entry no.', 'Account', 'Description', '>Debit', '>Credit', '^Entry balances?'])
  for (let r = J1; r <= J2; r++) {
    const line = lines[r - J1]
    book1[`A${r}`] = input(line?.date, DATE_IN)
    book1[`B${r}`] = input(line?.entry)
    book1[`C${r}`] = input(line?.account)
    book1[`D${r}`] = input(line?.text)
    book1[`E${r}`] = input(line?.debit || undefined, ACC_IN)
    book1[`F${r}`] = input(line?.credit || undefined, ACC_IN)
    // Said once, on the first line of the entry.
    const out = `ROUND(SUMIFS($E$${J1}:$E$${J2},$B$${J1}:$B$${J2},B${r})-SUMIFS($F$${J1}:$F$${J2},$B$${J1}:$B$${J2},B${r}),2)`
    book1[`G${r}`] = { f: `=IF(AND(B${r}="",C${r}="",E${r}="",F${r}=""),"",IF(OR(A${r}="",B${r}="",C${r}=""),"Incomplete",IF(COUNTIF(B$${J1 - 1}:B${r - 1},B${r})>0,"",IF(${out}=0,"✓","Out by "&TEXT(ABS(${out}),"#,##0.00")))))`, s: MIDDLE }
  }

  const L1 = 10
  const L2 = L1 + J2 - J1
  const ledger: Cells = {
    ...top('Ledger', 'Pick an account: every journal line posted to it, in order, with the balance after each one.'),
    A4: { v: 'Account', s: LABEL }, B4: input('Cash at bank'),
    A5: { v: 'Type', s: LABEL }, B5: { f: `=IF(B4="","",XLOOKUP(B4,${COA}$B$${A1}:$B$${A2},${COA}$C$${A1}:$C$${A2},""))` },
    A6: { v: 'Normal side', s: LABEL }, B6: { f: `=IF(B4="","",XLOOKUP(B4,${COA}$B$${A1}:$B$${A2},${COA}$D$${A1}:$D$${A2},""))` },
    A7: { v: 'Lines', s: LABEL }, B7: { f: `=COUNT(G${L1}:G${L2})`, s: { ht: 1 } },
  }
  result(ledger, 4, 'D', 'F', 'Closing balance', `=IF(B6="Credit",F6-F5,F5-F6)`, ACC, true)
  result(ledger, 5, 'D', 'F', 'Total debits', `=SUM(D${L1}:D${L2})`, ACC)
  result(ledger, 6, 'D', 'F', 'Total credits', `=SUM(E${L1}:E${L2})`, ACC)
  heads(ledger, L1 - 1, ['Date', 'Description', 'Entry no.', '>Debit', '>Credit', '>Balance', '>Journal line'])
  for (let r = L1; r <= L2; r++) {
    const take = (c: string) => `=IF($G${r}="","",INDEX(${journal(c)},$G${r}))`
    ledger[`A${r}`] = { f: take('A'), s: { ...dateOut, ht: 1 } }
    ledger[`B${r}`] = { f: take('D') }
    ledger[`C${r}`] = { f: take('B') }
    ledger[`D${r}`] = { f: `=IF($G${r}="","",N(INDEX(${journal('E')},$G${r})))`, s: ACC }
    ledger[`E${r}`] = { f: `=IF($G${r}="","",N(INDEX(${journal('F')},$G${r})))`, s: ACC }
    ledger[`F${r}`] = { f: `=IF($G${r}="","",N(F${r - 1})+IF($B$6="Credit",-1,1)*(D${r}-E${r}))`, s: { ...LABEL, ...ACC } }
    // Which line of the journal: the first, second, third… posted to this account.
    ledger[`G${r}`] = { f: `=IF($B$4="","",IFERROR(INDEX(FILTER(SEQUENCE(${J2 - J1 + 1}),${journal('C')}=$B$4),ROW()-ROW($G$${L1 - 1})),""))`, s: HELPER }
  }

  const [T1, T2] = [10, 10 + A2 - A1]
  const TOTAL_ROW = T2 + 2
  const trial: Cells = {
    ...top('Trial Balance', 'The balance of every account, on the side it falls. When the journal is right, the two columns add up to the same figure.'),
    [`A${TOTAL_ROW}`]: { v: 'Total', s: TOTAL }, [`B${TOTAL_ROW}`]: { s: TOTAL }, [`C${TOTAL_ROW}`]: { s: TOTAL },
    [`D${TOTAL_ROW}`]: { f: `=SUM(D${T1}:D${T2})`, s: { ...TOTAL, ...ACC } }, [`E${TOTAL_ROW}`]: { f: `=SUM(E${T1}:E${T2})`, s: { ...TOTAL, ...ACC } },
  }
  result(trial, 4, 'A', 'D', 'Do the columns agree?', `=IF(COUNT(D${T1}:E${T2})=0,"",IF(D5=0,"✓ They agree","✗ Out"))`, {}, true)
  result(trial, 5, 'A', 'D', 'Difference', `=ROUND(D${TOTAL_ROW}-E${TOTAL_ROW},2)`, ACC)
  result(trial, 6, 'A', 'D', 'Date of the last journal line', `=IF(COUNT(${journal('A')})=0,"",MAX(${journal('A')}))`, dateOut)
  heads(trial, T1 - 1, ['Number', 'Account', 'Type', '>Debit', '>Credit'])
  for (let r = T1; r <= T2; r++) {
    const source = r - T1 + A1
    for (const c of 'ABC') trial[`${c}${r}`] = { f: `=IF(${COA}${c}${source}="","",${COA}${c}${source})`, s: { ht: 1 } }
    const net = (a: string, b: string) => `=IF($B${r}="","",MAX(0,ROUND(SUMIFS(${journal(a)},${journal('C')},$B${r})-SUMIFS(${journal(b)},${journal('C')},$B${r}),2)))`
    trial[`D${r}`] = { f: net('E', 'F'), s: ACC }
    trial[`E${r}`] = { f: net('F', 'E'), s: ACC }
  }
  heads(trial, T1 - 1, ['The accounting equation', '>Amount'], 'G')
  const side = (type: string, plus: string, minus: string) => `=SUMIFS($${plus}$${T1}:$${plus}$${T2},$C$${T1}:$C$${T2},"${type}")-SUMIFS($${minus}$${T1}:$${minus}$${T2},$C$${T1}:$C$${T2},"${type}")`
  const equation: Array<[number, string, string, IStyleData]> = [
    [10, 'Assets', side('Asset', 'D', 'E'), RESULT],
    [12, 'Income', side('Income', 'E', 'D'), {}],
    [13, 'Expenses', side('Expense', 'D', 'E'), {}],
    [14, 'Profit so far', '=H12-H13', TOTAL],
    [16, 'Liabilities', side('Liability', 'E', 'D'), {}],
    [17, 'Equity', side('Equity', 'E', 'D'), {}],
    [18, 'Profit so far', '=H14', {}],
    [19, 'Liabilities, equity and profit', '=H16+H17+H18', RESULT],
  ]
  for (const [r, label, f, s] of equation) {
    trial[`G${r}`] = { v: label, s }
    trial[`H${r}`] = { f, s: { ...s, ...ACC } }
  }
  trial.G21 = { v: 'Assets equal the rest?', s: LABEL }
  trial.H21 = { f: `=IF(COUNT(D${T1}:E${T2})=0,"",IF(ROUND(H10-H19,2)=0,"✓ Yes","✗ No"))`, s: { ...LABEL, ht: RIGHT } }

  return book('General Ledger', [
    sheet('accounts', 'Chart of accounts', accounts, { 0: 90, 1: 210, 2: 110, 3: 110, 4: 125, 5: 150, 6: 24, 7: 110, 8: 110, 9: 260 }, { rows: 7, columns: 0 }, {
      lists: [[`C${A1}:C${A2}`, types.map(([type]) => type)], [`D${A1}:D${A2}`, ['Debit', 'Credit']]],
      formats: [textIs(`F${A1}:F${A2}`, 'Incomplete', WARN), textIs(`F${A1}:F${A2}`, 'Duplicate', BAD)],
    }),
    sheet('journal', 'Journal', book1, { 0: 105, 1: 90, 2: 235, 3: 250, 4: 115, 5: 130, 6: 150 }, { rows: 8, columns: 0 }, {
      lists: [[`C${J1}:C${J2}`, `=${COA}$B$${A1}:$B$${A2}`]],
      formats: [...verdict('G4'), formulaIs(`G${J1}:G${J2}`, `=LEFT($G${J1},3)="Out"`, BAD), textIs(`G${J1}:G${J2}`, 'Incomplete', WARN)],
    }),
    sheet('ledger', 'Ledger', ledger, { 0: 110, 1: 250, 2: 100, 3: 120, 4: 120, 5: 130, 6: 110 }, { rows: 9, columns: 0 }, { lists: [['B4', `=${COA}$B$${A1}:$B$${A2}`]] }),
    sheet('trial', 'Trial balance', trial, { 0: 90, 1: 210, 2: 110, 3: 140, 4: 130, 5: 24, 6: 230, 7: 130 }, { rows: 9, columns: 0 }, { formats: [...verdict('D4'), ...verdict('H21')] }),
  ])
}

// ---------------------------------------------------------------- Financial statements

/** Category, the statement it belongs to and how its balance is typed. */
const CATEGORIES: Array<[string, string, string]> = [
  ['Revenue', 'Income statement', 'Negative (credit)'], ['Cost of sales', 'Income statement', 'Positive (debit)'], ['Wages and salaries', 'Income statement', 'Positive (debit)'],
  ['Selling and marketing', 'Income statement', 'Positive (debit)'], ['Rent and utilities', 'Income statement', 'Positive (debit)'], ['Administration', 'Income statement', 'Positive (debit)'],
  ['Depreciation', 'Income statement', 'Positive (debit)'], ['Interest', 'Income statement', 'Positive (debit)'], ['Income tax', 'Income statement', 'Positive (debit)'],
  ['Cash', 'Balance sheet', 'Positive (debit)'], ['Trade receivables', 'Balance sheet', 'Positive (debit)'], ['Inventory', 'Balance sheet', 'Positive (debit)'], ['Prepayments', 'Balance sheet', 'Positive (debit)'],
  ['Property and equipment', 'Balance sheet', 'Positive (debit)'], ['Accumulated depreciation', 'Balance sheet', 'Negative (credit)'], ['Trade payables', 'Balance sheet', 'Negative (credit)'],
  ['Accrued liabilities', 'Balance sheet', 'Negative (credit)'], ['Tax payable', 'Balance sheet', 'Negative (credit)'], ['Long-term debt', 'Balance sheet', 'Negative (credit)'],
  ['Share capital', 'Balance sheet', 'Negative (credit)'], ['Retained earnings', 'Balance sheet', 'Negative (credit)'], ['Dividends', 'Balance sheet', 'Positive (debit)'],
]

function financialStatements(): Partial<IWorkbookData> {
  const TB = "'Trial balance'!"
  const [F, L] = [9, 48]
  const tb: Cells = {
    ...top('Trial Balance', 'Type each account\'s year-end balance, debits as positive and credits as negative, and pick its category. The three statements follow.'),
    A4: { v: 'Year end', s: LABEL }, C4: { v: day(12, 31), s: { ...dateIn, ht: 1 } },
    A5: { v: 'Does it balance?', s: KPI }, B5: { s: KPI }, C5: { s: KPI },
    A6: { v: 'Debits less credits', s: LABEL },
  }
  heads(tb, F - 1, ['Number', 'Account', 'Category'])
  heads(tb, F - 1, ['Category', 'Statement', 'Type its balance as'], 'H')
  ;['D', 'E', 'F'].forEach((c, i) => {
    tb[`${c}${F - 1}`] = { f: `=IF($C$4="","${['This year', 'Last year', 'Year before'][i]}",TEXT(EDATE($C$4,${-12 * i}),"mmm yyyy"))`, s: { ...HEAD, ht: RIGHT } }
    tb[`${c}5`] = { f: `=IF(COUNT(${c}${F}:${c}${L})=0,"",IF(SUMPRODUCT((${c}${F}:${c}${L}<>0)*($C$${F}:$C$${L}=""))>0,"✗ No category",IF(ROUND(${c}6,2)=0,"✓ Yes","✗ No")))`, s: { ...KPI, ht: RIGHT } }
    tb[`${c}6`] = { f: `=SUM(${c}${F}:${c}${L})`, s: { ...LABEL, ...WHOLE } }
  })
  // In thousands: this year, last year, the year before.
  const accounts: Array<[number, string, string, number, number, number]> = [
    [1000, 'Current account', 'Cash', 135.25, 96, 76], [1010, 'Savings account', 'Cash', 60, 30, 20], [1100, 'Trade receivables', 'Trade receivables', 208, 189, 172],
    [1200, 'Inventory', 'Inventory', 138, 129, 118], [1300, 'Prepaid expenses', 'Prepayments', 17, 15.5, 14], [1500, 'Equipment at cost', 'Property and equipment', 640, 545, 480],
    [1590, 'Accumulated depreciation', 'Accumulated depreciation', -284, -222, -168], [2000, 'Trade payables', 'Trade payables', -112, -104, -96], [2100, 'Accrued expenses', 'Accrued liabilities', -38.5, -34, -31],
    [2200, 'Income tax payable', 'Tax payable', -24, -17, -12], [2500, 'Bank loan', 'Long-term debt', -255, -300, -340], [3000, 'Share capital', 'Share capital', -170, -150, -150],
    [3200, 'Retained earnings, start of year', 'Retained earnings', -177.5, -83, -18.5], [3300, 'Dividends paid', 'Dividends', 60, 45, 30],
    [4000, 'Product sales', 'Revenue', -1480, -1310, -1165], [4100, 'Service income', 'Revenue', -320, -265, -230], [5000, 'Materials', 'Cost of sales', 610, 548, 492], [5100, 'Direct labour', 'Cost of sales', 205, 184, 168],
    [6000, 'Salaries', 'Wages and salaries', 392, 355, 325], [6100, 'Marketing', 'Selling and marketing', 84, 71, 66], [6200, 'Rent', 'Rent and utilities', 72, 69, 66], [6250, 'Utilities', 'Rent and utilities', 24, 23, 22],
    [6300, 'Office and IT', 'Administration', 48, 43, 40], [6350, 'Professional fees', 'Administration', 22, 21, 18], [6500, 'Depreciation', 'Depreciation', 62, 54, 48], [7000, 'Loan interest', 'Interest', 18, 21, 24],
    [8000, 'Income tax', 'Income tax', 65.75, 46.5, 31.5],
  ]
  for (let r = F; r <= L; r++) {
    const [number, name, category, ...years] = accounts[r - F] ?? []
    tb[`A${r}`] = input(number, { ...INPUT, n: { pattern: '0' }, ht: 1 })
    tb[`B${r}`] = input(name)
    tb[`C${r}`] = input(category)
    ;['D', 'E', 'F'].forEach((c, i) => (tb[`${c}${r}`] = input(years[i] === undefined ? undefined : years[i] * 1000, WHOLE_IN)))
  }
  CATEGORIES.forEach(([category, statement, sign], i) => Object.assign(tb, { [`H${F + i}`]: category, [`I${F + i}`]: statement, [`J${F + i}`]: sign }))

  /** The sum of a category in a column of the trial balance (D this year, E last year, F the year before). */
  const sum = (category: string, c: string) => `SUMIFS(${TB}${c}$${F}:${c}$${L},${TB}$C$${F}:$C$${L},${TB}$H$${F + CATEGORIES.findIndex(([name]) => name === category)})`
  const year = (c: string) => ({ f: `=${TB}${c}${F - 1}`, s: { ...HEAD, ht: RIGHT } })
  type Line = [row: number, label: string, formula: (c: 'B' | 'C') => string, look?: IStyleData]
  const TBCOL = { B: 'D', C: 'E' } as const
  const PRIOR = { B: 'E', C: 'F' } as const
  const write = (cells: Cells, header: number, lines: Line[]) => {
    cells[`A${header}`] = { v: 'In whole amounts', s: HEAD }
    cells[`B${header}`] = year('D')
    cells[`C${header}`] = year('E')
    cells[`D${header}`] = { v: 'Change', s: { ...HEAD, ht: RIGHT } }
    for (const [r, label, formula, look = {}] of lines) {
      cells[`A${r}`] = { v: label, s: look }
      for (const c of ['B', 'C'] as const) cells[`${c}${r}`] = { f: `=${formula(c)}`, s: { ...look, ...WHOLE } }
      cells[`D${r}`] = { f: `=B${r}-C${r}`, s: { ...look, ...WHOLE } }
    }
  }
  const debit = (category: string) => (c: 'B' | 'C') => sum(category, TBCOL[c])
  const credit = (category: string) => (c: 'B' | 'C') => `-${sum(category, TBCOL[c])}`
  const heading = (cells: Cells, r: number, label: string, to: string) => {
    for (let c = 65; c <= to.charCodeAt(0); c++) cells[`${String.fromCharCode(c)}${r}`] = { s: SECTION }
    cells[`A${r}`] = { v: label, s: SECTION }
  }

  const income: Cells = top('Income Statement', 'What the business earned and spent in the year, against the year before. Every figure comes from the trial balance.')
  result(income, 4, 'A', 'B', 'Net profit', '=B23', WHOLE, true)
  result(income, 5, 'A', 'B', 'Net margin', '=IF(B9=0,"",B23/B9)', PCT1)
  result(income, 4, 'D', 'F', 'Revenue growth', '=IF(C9=0,"",B9/C9-1)', CHANGE_PCT, true)
  result(income, 5, 'D', 'F', 'Gross margin', '=IF(B9=0,"",B11/B9)', PCT1)
  write(income, 8, [
    [9, 'Revenue', credit('Revenue'), LABEL], [10, 'Cost of sales', debit('Cost of sales')], [11, 'Gross profit', (c) => `${c}9-${c}10`, RESULT],
    [13, 'Wages and salaries', debit('Wages and salaries')], [14, 'Selling and marketing', debit('Selling and marketing')], [15, 'Rent and utilities', debit('Rent and utilities')],
    [16, 'Administration', debit('Administration')], [17, 'Depreciation', debit('Depreciation')], [18, 'Total operating expenses', (c) => `SUM(${c}13:${c}17)`, TOTAL],
    [19, 'Operating profit', (c) => `${c}11-${c}18`, RESULT], [20, 'Interest', debit('Interest')], [21, 'Profit before tax', (c) => `${c}19-${c}20`, TOTAL],
    [22, 'Income tax', debit('Income tax')], [23, 'Net profit', (c) => `${c}19-${c}20-${c}22`, RESULT],
  ])
  heading(income, 12, 'Operating expenses', 'F')
  income.E8 = { v: 'Change %', s: { ...HEAD, ht: RIGHT } }
  income.F8 = { v: '% of revenue', s: { ...HEAD, ht: RIGHT } }
  for (const r of [9, 10, 11, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23]) {
    const look = (income[`A${r}`] as { s: IStyleData }).s
    income[`E${r}`] = { f: `=IF(C${r}=0,"",D${r}/ABS(C${r}))`, s: { ...look, ...CHANGE_PCT } }
    income[`F${r}`] = { f: `=IF(B$9=0,"",B${r}/B$9)`, s: { ...look, ...PCT1 } }
  }
  heads(income, 8, ['For the chart'], 'H')
  income.I8 = year('E')
  income.J8 = year('D')
  ;[['Revenue', 9], ['Gross profit', 11], ['Operating profit', 19], ['Net profit', 23]].forEach(([label, r], i) => {
    income[`H${9 + i}`] = label as string
    income[`I${9 + i}`] = { f: `=C${r}`, s: WHOLE }
    income[`J${9 + i}`] = { f: `=B${r}`, s: WHOLE }
  })

  const balance: Cells = top('Balance Sheet', 'What the business owns, what it owes, and what is left for the owners at the year end.')
  result(balance, 4, 'A', 'B', 'Total assets', '=B18', WHOLE, true)
  result(balance, 5, 'A', 'B', 'Does it balance?', `=IF(COUNT(${TB}$D$${F}:$D$${L})=0,"",B35)`)
  result(balance, 4, 'F', 'H', 'Current ratio', '=IF(B23=0,"",B13/B23)', { n: { pattern: '0.00' } })
  result(balance, 5, 'F', 'H', 'Working capital', '=B13-B23', WHOLE)
  write(balance, 7, [
    [9, 'Cash', debit('Cash')], [10, 'Trade receivables', debit('Trade receivables')], [11, 'Inventory', debit('Inventory')], [12, 'Prepayments', debit('Prepayments')], [13, 'Total current assets', (c) => `SUM(${c}9:${c}12)`, TOTAL],
    [15, 'Property and equipment, at cost', debit('Property and equipment')], [16, 'Accumulated depreciation', debit('Accumulated depreciation')], [17, 'Net fixed assets', (c) => `${c}15+${c}16`, TOTAL],
    [18, 'Total assets', (c) => `${c}13+${c}17`, RESULT],
    [20, 'Trade payables', credit('Trade payables')], [21, 'Accrued liabilities', credit('Accrued liabilities')], [22, 'Tax payable', credit('Tax payable')], [23, 'Total current liabilities', (c) => `SUM(${c}20:${c}22)`, TOTAL],
    [24, 'Long-term debt', credit('Long-term debt')], [25, 'Total liabilities', (c) => `${c}23+${c}24`, TOTAL],
    [27, 'Share capital', credit('Share capital')], [28, 'Retained earnings, start of year', credit('Retained earnings')], [29, 'Net profit for the year', (c) => `'Income statement'!${c}23`], [30, 'Dividends paid', credit('Dividends')],
    [31, 'Total equity', (c) => `SUM(${c}27:${c}30)`, TOTAL], [32, 'Total liabilities and equity', (c) => `${c}25+${c}31`, RESULT],
    [34, 'Assets less liabilities and equity', (c) => `ROUND(${c}18-${c}32,2)`],
  ])
  delete balance.D34
  heading(balance, 8, 'Current assets', 'D')
  heading(balance, 14, 'Fixed assets', 'D')
  heading(balance, 19, 'Liabilities', 'D')
  heading(balance, 26, 'Equity', 'D')
  balance.A35 = { v: 'Balances?', s: LABEL }
  balance.A36 = { v: 'Opening retained earnings agree?', s: LABEL }
  for (const c of 'BC') {
    balance[`${c}35`] = { f: `=IF(${c}34=0,"✓ Yes","✗ No")`, s: { ...LABEL, ht: RIGHT } }
  }
  balance.B36 = { f: '=IF(ROUND(B28-C28-C29-C30,2)=0,"✓ Yes","✗ No")', s: { ...LABEL, ht: RIGHT } }

  const cash: Cells = top('Cash Flow Statement', 'Why cash moved, by the indirect method: start from profit, undo what was not cash, then investing and financing.')
  result(cash, 4, 'A', 'B', 'Net change in cash', '=B26', WHOLE, true)
  result(cash, 5, 'A', 'B', 'Agrees with the balance sheet?', `=IF(COUNT(${TB}$D$${F}:$D$${L})=0,"",B31)`)
  result(cash, 4, 'F', 'H', 'Free cash flow', '=B17+B20', WHOLE)
  /** What a balance-sheet category did to cash: last year's debit balance less this year's. */
  const moved = (category: string) => (c: 'B' | 'C') => `${sum(category, PRIOR[c])}-${sum(category, TBCOL[c])}`
  write(cash, 7, [
    [9, 'Net profit', (c) => `'Income statement'!${c}23`], [10, 'Depreciation (not a cash cost)', debit('Depreciation')], [11, 'Change in trade receivables', moved('Trade receivables')], [12, 'Change in inventory', moved('Inventory')],
    [13, 'Change in prepayments', moved('Prepayments')], [14, 'Change in trade payables', moved('Trade payables')], [15, 'Change in accrued liabilities', moved('Accrued liabilities')], [16, 'Change in tax payable', moved('Tax payable')],
    [17, 'Cash from operating activities', (c) => `SUM(${c}9:${c}16)`, RESULT],
    [19, 'Equipment bought, less any sold', (c) => `${moved('Property and equipment')(c)}+${moved('Accumulated depreciation')(c)}-${debit('Depreciation')(c)}`], [20, 'Cash from investing activities', (c) => `${c}19`, RESULT],
    [22, 'Long-term debt borrowed, less repaid', moved('Long-term debt')], [23, 'Shares issued', moved('Share capital')], [24, 'Dividends paid', credit('Dividends')], [25, 'Cash from financing activities', (c) => `SUM(${c}22:${c}24)`, RESULT],
    [26, 'Net change in cash', (c) => `${c}17+${c}20+${c}25`, TOTAL],
    [28, 'Cash at the start of the year', (c) => sum('Cash', PRIOR[c])], [29, 'Cash at the end of the year', (c) => `${c}28+${c}26`, TOTAL], [30, 'Cash on the balance sheet', (c) => `'Balance sheet'!${c}9`],
  ])
  heading(cash, 8, 'Operating activities', 'D')
  heading(cash, 18, 'Investing activities', 'D')
  heading(cash, 21, 'Financing activities', 'D')
  cash.A31 = { v: 'The two agree?', s: LABEL }
  for (const c of 'BC') cash[`${c}31`] = { f: `=IF(ROUND(${c}29-${c}30,2)=0,"✓ Yes","✗ No")`, s: { ...LABEL, ht: RIGHT } }
  cash.A33 = { v: 'A minus sign (brackets) is cash going out: receivables that grew are money not yet collected.', s: NOTE }

  const statement: Record<number, number> = { 0: 330, 1: 130, 2: 130, 3: 120 }
  return book('Financial Statements', [
    sheet('tb', 'Trial balance', tb, { 0: 90, 1: 230, 2: 240, 3: 130, 4: 130, 5: 130, 6: 24, 7: 200, 8: 140, 9: 160 }, { rows: 8, columns: 0 }, {
      lists: [[`C${F}:C${L}`, `=$H$${F}:$H$${F + CATEGORIES.length - 1}`]],
      formats: ['D5', 'E5', 'F5'].flatMap((c) => verdict(c)),
    }),
    sheet('income', 'Income statement', income, { ...statement, 0: 250, 4: 100, 5: 110, 6: 24, 7: 150, 8: 120, 9: 120 }, undefined, {
      drawings: [whole(chart('income', 'income-chart', 'column', 'H8:J12', 'Revenue and profit, last year and this year', { at: 'H14', width: 660, height: 300 },
        'Clustered column chart of revenue, gross profit, operating profit and net profit, with last year beside this year.', { headers: true, categories: true, orientation: 'columns' }))],
    }),
    sheet('balance', 'Balance sheet', balance, statement, undefined, { formats: ['B5', 'B35', 'C35', 'B36'].flatMap((c) => verdict(c)) }),
    sheet('cash', 'Cash flow statement', cash, statement, undefined, { formats: ['B5', 'B31', 'C31'].flatMap((c) => verdict(c)) }),
  ])
}

// ---------------------------------------------------------------- Bank reconciliation

function bankReconciliation(): Partial<IWorkbookData> {
  const [F, L] = [8, 47]
  const BOOKS = "'Book transactions'!"
  const BANK = "'Bank statement'!"
  const of = (sheetName: string, c: string) => `${sheetName}$${c}$${F}:$${c}$${L}`

  type Row = [month: number, date: number, reference: string, text: string, amount: number, extra?: string]
  const bookRows: Row[] = [
    [5, 28, 'CHQ 1037', 'Office furniture', -640, 'last month'], [6, 1, 'CHQ 1038', 'Rent for June', -2400], [6, 2, 'DEP 211', 'Customer receipts', 3850], [6, 4, 'TRF 5501', 'Printing', -1275.4],
    [6, 8, 'DEP 212', 'Customer receipts', 4120.75], [6, 10, 'CHQ 1039', 'Insurance premium', -980], [6, 12, 'TRF 5502', 'Materials', -2640], [6, 15, 'DEP 213', 'Customer receipts', 5300],
    [6, 16, 'CHQ 1040', 'Door repairs', -415.2], [6, 19, 'TRF 5503', 'Wages for June', -6150], [6, 22, 'DEP 214', 'Customer receipts', 2975.6], [6, 24, 'CHQ 1041', 'Stationery', -186.35],
    [6, 26, 'TRF 5504', 'Tax payment', -1890], [6, 29, 'CHQ 1042', 'Machine service', -725], [6, 30, 'DEP 215', 'Customer receipts', 3460],
  ]
  const bankRows: Row[] = [
    [6, 1, 'CHQ 1037', 'Cheque', -640], [6, 3, 'DEP 211', 'Deposit', 3850], [6, 3, 'CHQ 1038', 'Cheque', -2400], [6, 4, 'TRF 5501', 'Transfer out', -1275.4], [6, 9, 'DEP 212', 'Deposit', 4120.75],
    [6, 12, 'TRF 5502', 'Transfer out', -2640], [6, 15, 'CHQ 1039', 'Cheque', -980], [6, 16, 'DEP 213', 'Deposit', 5300], [6, 17, 'DD 77', 'Software subscription', -89, 'Direct debit'],
    [6, 19, 'TRF 5503', 'Transfer out', -6150], [6, 23, 'DEP 214', 'Deposit', 2975.6], [6, 26, 'TRF 5504', 'Transfer out', -1890], [6, 29, 'CHQ 1041', 'Cheque', -186.35],
    [6, 30, 'INT 06', 'Interest', 14.2, 'Interest'], [6, 30, 'FEE 06', 'Account fee', -32.5, 'Bank charge'],
  ]
  /** The two lists have the same shape; column F is what each adds, G the match, H the text the match compares. */
  const list = (cells: Cells, rows: Row[], other: string, status: (r: number) => string) => {
    for (let r = F; r <= L; r++) {
      const [month, date, reference, text, amount = 0] = rows[r - F] ?? []
      cells[`A${r}`] = input(month && date ? day(month, date) : undefined, DATE_IN)
      cells[`B${r}`] = input(reference)
      cells[`C${r}`] = input(text)
      cells[`D${r}`] = input(amount > 0 ? amount : undefined, ACC_IN)
      cells[`E${r}`] = input(amount < 0 ? -amount : undefined, ACC_IN)
      // The same reference and amount as many times as here, counted from the top.
      cells[`G${r}`] = { f: `=IF(H${r}="","",IF(COUNTIF(H$${F}:H${r},H${r})<=COUNTIF(${of(other, 'H')},H${r}),"✓ Matched",${status(r)}))` }
      cells[`H${r}`] = { f: `=IF(AND(D${r}="",E${r}=""),"",TRIM(B${r})&" | "&TEXT(D${r}-E${r},"0.00"))`, s: HELPER }
    }
  }
  const books: Cells = {
    ...top('Book Transactions', 'What your own books say about the bank account this month. Tick a line carried over from last month so that it is matched but not counted twice.'),
  }
  result(books, 4, 'A', 'C', 'Lines not on the statement yet', `=COUNTIF(G${F}:G${L},"Outstanding")+COUNTIF(G${F}:G${L},"In transit")`)
  heads(books, F - 1, ['Date', 'Reference', 'Description', '>Money in', '>Money out', '^From last month', 'Match', 'Compared by'])
  list(books, bookRows, BANK, (r) => `IF(D${r}-E${r}<0,"Outstanding","In transit")`)
  for (let r = F; r <= L; r++) books[`F${r}`] = input(bookRows[r - F]?.[5] ? 1 : undefined, { ...INPUT, ht: CENTRE })

  const bank: Cells = {
    ...top('Bank Statement', 'Copy the lines of the bank\'s statement here. A line that is not in the books needs recording: say what kind it is.'),
    A4: { v: 'Opening balance on the statement', s: LABEL }, D4: input(19060.5, ACC_IN),
  }
  result(bank, 5, 'A', 'D', 'Lines to record in the books', `=COUNTIF(G${F}:G${L},"To record")`)
  heads(bank, F - 1, ['Date', 'Reference', 'Description', '>Money in', '>Money out', '^Kind', 'Match', 'Compared by'])
  list(bank, bankRows, BOOKS, () => '"To record"')
  for (let r = F; r <= L; r++) bank[`F${r}`] = input(bankRows[r - F]?.[5])

  const cells: Cells = {
    ...top('Bank Reconciliation', 'Why the bank and the books show different balances, line by line, until nothing is left unexplained.'),
    A4: { v: 'Statement date', s: LABEL }, B4: input(day(6, 30), dateIn),
    A7: { v: 'According to the bank', s: SECTION }, B7: { s: SECTION },
    A8: 'Closing balance on the statement', B8: input(19037.8, ACC_IN),
    A9: 'Add deposits in transit', B9: { f: `=SUMIFS(${of(BOOKS, 'D')},${of(BOOKS, 'G')},"In transit")`, s: ACC },
    A10: 'Less outstanding cheques and payments', B10: { f: `=-SUMIFS(${of(BOOKS, 'E')},${of(BOOKS, 'G')},"Outstanding")`, s: ACC },
    A11: { v: 'Adjusted bank balance', s: RESULT }, B11: { f: '=SUM(B8:B10)', s: { ...RESULT, ...ACC } },
    A13: { v: 'According to the books', s: SECTION }, B13: { s: SECTION },
    A14: 'Opening balance in the books', B14: input(18420.5, ACC_IN),
    A15: 'Money in this month', B15: { f: `=SUMIFS(${of(BOOKS, 'D')},${of(BOOKS, 'F')},"<>1")`, s: ACC },
    A16: 'Money out this month', B16: { f: `=-SUMIFS(${of(BOOKS, 'E')},${of(BOOKS, 'F')},"<>1")`, s: ACC },
    A17: { v: 'Closing balance in the books', s: TOTAL }, B17: { f: '=SUM(B14:B16)', s: { ...TOTAL, ...ACC } },
    A18: 'Add interest and receipts to record', B18: { f: `=SUMIFS(${of(BANK, 'D')},${of(BANK, 'G')},"To record")`, s: ACC },
    A19: 'Less bank charges to record', B19: { f: `=-SUMIFS(${of(BANK, 'E')},${of(BANK, 'G')},"To record",${of(BANK, 'F')},"Bank charge")`, s: ACC },
    A20: 'Less other payments to record', B20: { f: `=-SUMIFS(${of(BANK, 'E')},${of(BANK, 'G')},"To record",${of(BANK, 'F')},"<>Bank charge")`, s: ACC },
    A21: { v: 'Adjusted book balance', s: RESULT }, B21: { f: '=B17+B18+B19+B20', s: { ...RESULT, ...ACC } },
    A23: { v: 'Check the typing', s: SECTION }, B23: { s: SECTION },
    A24: 'Opening balance plus the statement\'s lines', B24: { f: `=${BANK}D4+SUM(${of(BANK, 'D')})-SUM(${of(BANK, 'E')})`, s: ACC },
    A25: 'Agrees with its closing balance?', B25: { f: '=IF(AND(B8="",B24=0),"",IF(ROUND(B24-B8,2)=0,"✓ Yes","✗ No"))', s: { ...LABEL, ht: RIGHT } },
  }
  result(cells, 5, 'A', 'B', 'Difference left to explain', '=ROUND(B11-B21,2)+0', { n: { pattern: '#,##0.00;-#,##0.00;"✓ "0.00' } }, true)
  const lists: Array<[row: number, title: string, from: string, status: string, amount: string, total: string]> = [
    [4, 'Outstanding cheques and payments', BOOKS, 'Outstanding', 'E', '=-B10'],
    [14, 'Deposits in transit', BOOKS, 'In transit', 'D', '=B9'],
    [21, 'On the statement, to record in the books', BANK, 'To record', 'net', '=B18+B19+B20'],
  ]
  lists.forEach(([r, title, from, status, amount, total], index) => {
    const size = [6, 3, 6][index]
    for (const c of 'DEFG') cells[`${c}${r}`] = { s: SECTION }
    cells[`D${r}`] = { v: title, s: SECTION }
    cells[`G${r}`] = { f: total, s: { ...SECTION, ...ACC } }
    heads(cells, r + 1, ['Date', 'Reference', 'Description', '>Amount'], 'D')
    for (let i = 1; i <= size; i++) {
      const take = (range: string) => `=IFERROR(INDEX(FILTER(${range},${of(from, 'G')}="${status}"),ROW()-ROW($D$${r + 1})),"")`
      cells[`D${r + 1 + i}`] = { f: take(of(from, 'A')), s: { ...dateOut, ht: 1 } }
      cells[`E${r + 1 + i}`] = { f: take(of(from, 'B')) }
      cells[`F${r + 1 + i}`] = { f: take(of(from, 'C')) }
      cells[`G${r + 1 + i}`] = { f: take(amount === 'net' ? `${of(from, 'D')}-${of(from, 'E')}` : of(from, amount)), s: ACC }
    }
  })
  cells.D30 = { v: 'The lists show the first few lines of each kind; the totals count them all. Record the last list in your books and the two balances meet.', s: NOTE }
  const widths = { 0: 105, 1: 110, 2: 220, 3: 115, 4: 115, 5: 125, 6: 120, 7: 190 }
  const statuses = [textIs(`G${F}:G${L}`, '✓ Matched', GOOD), textIs(`G${F}:G${L}`, 'Outstanding', WARN), textIs(`G${F}:G${L}`, 'In transit', WARN), textIs(`G${F}:G${L}`, 'To record', BAD)]
  return book('Bank Reconciliation', [
    sheet('rec', 'Reconciliation', cells, { 0: 310, 1: 140, 2: 30, 3: 105, 4: 120, 5: 220, 6: 130 }, undefined, {
      formats: [formulaIs('B5', '=$B$5=0', GOOD), formulaIs('B5', '=$B$5<>0', BAD), ...verdict('B25')],
    }),
    sheet('books', 'Book transactions', books, widths, { rows: 7, columns: 0 }, { checks: [`F${F}:F${L}`], formats: statuses }),
    sheet('bank', 'Bank statement', bank, widths, { rows: 7, columns: 0 }, { lists: [[`F${F}:F${L}`, ['Bank charge', 'Interest', 'Direct debit', 'Receipt', 'Other']]], formats: statuses }),
  ])
}

// ---------------------------------------------------------------- Receivables aging

const BUCKETS = ['Current', '1 to 30', '31 to 60', '61 to 90', 'Over 90']

function receivablesAging(): Partial<IWorkbookData> {
  const [F, L] = [6, 45]
  const of = (c: string) => `Invoices!$${c}$${F}:$${c}$${L}`
  const [C1, C2] = [11, 22]
  const [B1, B2] = [30, 34]
  const cells: Cells = {
    ...top('Accounts Receivable Aging', 'Who owes you money and how late it is. Type the invoices on the next sheet; set the date to look at here.'),
    A4: { v: 'As of', s: LABEL }, B4: input(day(6, 30), dateIn),
    A5: { v: 'Type =TODAY() to keep it current.', s: NOTE },
  }
  result(cells, 4, 'D', 'G', 'Total outstanding', `=SUM(${of('H')})`, ACC, true)
  result(cells, 5, 'D', 'G', 'Overdue', `=SUMIFS(${of('H')},${of('I')},">0")`, ACC)
  result(cells, 6, 'D', 'G', 'Share overdue', '=IF(G4=0,"",G5/G4)', PCT1)
  result(cells, 7, 'D', 'G', 'Allowance for doubtful debts', '=E36', ACC)
  result(cells, 7, 'A', 'B', 'Every invoice counted?', `=IF(G4=0,"",IF(ROUND(G4-G24,2)=0,"✓ Yes","✗ No"))`)
  heads(cells, C1 - 1, ['Customer', ...BUCKETS.map((b) => `>${b}`), '>Total', '>Overdue'])
  const customers = ['City bakery', 'Cycle shop', 'Dental practice', 'Florist', 'Garden centre', 'Hotel group', 'Primary school', 'Print works', 'Village pub']
  for (let r = C1; r <= C2; r++) {
    cells[`A${r}`] = input(customers[r - C1])
    for (const c of 'BCDEF') cells[`${c}${r}`] = { f: `=IF($A${r}="","",SUMIFS(${of('H')},${of('B')},$A${r},${of('J')},${c}$${C1 - 1}))`, s: ACC }
    cells[`G${r}`] = { f: `=IF($A${r}="","",SUM(B${r}:F${r}))`, s: { ...LABEL, ...ACC } }
    cells[`H${r}`] = { f: `=IF(N(G${r})=0,"",1-B${r}/G${r})`, s: PCT }
  }
  const total = C2 + 2
  cells[`A${total}`] = { v: 'Total', s: TOTAL }
  cells[`A${total + 1}`] = { v: 'Share of the total', s: NOTE }
  for (const c of 'BCDEFG') {
    cells[`${c}${total}`] = { f: `=SUM(${c}${C1}:${c}${C2})`, s: { ...TOTAL, ...ACC } }
    cells[`${c}${total + 1}`] = { f: `=IF($G${total}=0,"",${c}${total}/$G${total})`, s: { ...NOTE, ...PCT1 } }
  }
  cells[`H${total}`] = { f: `=IF(G${total}=0,"",1-B${total}/G${total})`, s: { ...TOTAL, ...PCT } }
  cells[`A${B1 - 2}`] = { v: 'Allowance for doubtful debts', s: SECTION }
  for (const c of 'BCDE') cells[`${c}${B1 - 2}`] = { s: SECTION }
  heads(cells, B1 - 1, ['Days overdue', '>Outstanding', '>Share', '>Expected loss', '>Allowance'])
  const rates = [0.01, 0.03, 0.1, 0.25, 0.5]
  BUCKETS.forEach((bucket, i) => {
    const r = B1 + i
    cells[`A${r}`] = bucket
    cells[`B${r}`] = { f: `=SUMIFS(${of('H')},${of('J')},A${r})`, s: ACC }
    cells[`C${r}`] = { f: `=IF($G$4=0,"",B${r}/$G$4)`, s: PCT1 }
    cells[`D${r}`] = { v: rates[i], s: pctIn('0.0%') }
    cells[`E${r}`] = { f: `=ROUND(B${r}*D${r},2)`, s: ACC }
  })
  cells[`A${B2 + 2}`] = { v: 'Total', s: TOTAL }
  cells[`B${B2 + 2}`] = { f: `=SUM(B${B1}:B${B2})`, s: { ...TOTAL, ...ACC } }
  cells[`C${B2 + 2}`] = { s: TOTAL }
  cells[`D${B2 + 2}`] = { s: TOTAL }
  cells[`E${B2 + 2}`] = { f: `=SUM(E${B1}:E${B2})`, s: { ...TOTAL, ...ACC } }
  cells[`A${B2 + 4}`] = { v: 'The loss rates are samples: use what your own', s: NOTE }
  cells[`A${B2 + 5}`] = { v: 'customers have failed to pay in the past.', s: NOTE }

  const invoices: Cells = top('Invoices', 'One line per invoice. Type what has been paid so far; the due date, the balance and the age work themselves out.')
  invoices.A3 = { f: '=IF(Aging!B4="","Type the date to look at on the Aging sheet.","Days overdue on "&TEXT(Aging!B4,"d mmmm yyyy"))', s: NOTE }
  heads(invoices, F - 1, ['Invoice', 'Customer', 'Invoice date', '>Terms (days)', '>Due date', '>Amount', '>Paid', '>Balance', '>Days overdue', '^Age'])
  const rows: Array<[string, string, number, number, number, number?]> = [
    ['INV-1041', 'Dental practice', day(2, 20), 30, 1150, 400], ['INV-1048', 'Village pub', day(3, 16), 30, 980], ['INV-1049', 'City bakery', day(3, 18), 30, 1700, 1700], ['INV-1052', 'Print works', day(3, 30), 30, 1420, 700],
    ['INV-1053', 'Garden centre', day(4, 2), 30, 1900, 1900], ['INV-1055', 'Hotel group', day(4, 14), 30, 3600], ['INV-1058', 'Cycle shop', day(4, 20), 30, 1275], ['INV-1060', 'Garden centre', day(4, 28), 30, 2140, 1000],
    ['INV-1063', 'City bakery', day(5, 8), 30, 1860], ['INV-1064', 'Primary school', day(5, 5), 45, 4200], ['INV-1066', 'Village pub', day(5, 15), 30, 640], ['INV-1067', 'Dental practice', day(5, 18), 30, 1150],
    ['INV-1069', 'Hotel group', day(5, 22), 30, 3900], ['INV-1071', 'City bakery', day(6, 1), 30, 2050], ['INV-1072', 'Cycle shop', day(6, 4), 30, 1480], ['INV-1073', 'Primary school', day(6, 8), 45, 8100],
    ['INV-1074', 'Garden centre', day(6, 10), 30, 2620], ['INV-1075', 'Print works', day(6, 12), 30, 1730], ['INV-1076', 'Hotel group', day(6, 16), 30, 7450], ['INV-1077', 'City bakery', day(6, 19), 30, 1980],
    ['INV-1078', 'Florist', day(6, 23), 14, 560], ['INV-1079', 'Primary school', day(6, 26), 45, 6300],
  ]
  for (let r = F; r <= L; r++) {
    const [number, customer, date, terms, amount, paid] = rows[r - F] ?? []
    invoices[`A${r}`] = input(number)
    invoices[`B${r}`] = input(customer)
    invoices[`C${r}`] = input(date, DATE_IN)
    invoices[`D${r}`] = input(terms)
    invoices[`E${r}`] = { f: `=IF(C${r}="","",C${r}+D${r})`, s: { ...dateOut, ht: RIGHT } }
    invoices[`F${r}`] = input(amount, ACC_IN)
    invoices[`G${r}`] = input(paid, ACC_IN)
    invoices[`H${r}`] = { f: `=IF(F${r}="","",F${r}-G${r})`, s: { ...LABEL, ...ACC } }
    invoices[`I${r}`] = { f: `=IF(OR(E${r}="",Aging!$B$4="",N(H${r})<=0),"",MAX(0,Aging!$B$4-E${r}))`, s: NUM }
    invoices[`J${r}`] = { f: `=IF(H${r}="","",IF(H${r}<=0,"Paid",IF(OR(I${r}="",I${r}=0),"Current",IF(I${r}<=30,"1 to 30",IF(I${r}<=60,"31 to 60",IF(I${r}<=90,"61 to 90","Over 90"))))))`, s: MIDDLE }
  }
  return book('Accounts Receivable Aging', [
    sheet('aging', 'Aging', cells, { 0: 210, 1: 115, 2: 105, 3: 120, 4: 105, 5: 105, 6: 120, 7: 90 }, undefined, {
      formats: [...verdict('B7'), formulaIs(`H${C1}:H${C2}`, `=AND(ISNUMBER($H${C1}),$H${C1}>0.5)`, WARN), formulaIs(`F${C1}:F${C2}`, `=AND(ISNUMBER($F${C1}),$F${C1}>0)`, BAD)],
      drawings: [whole(chart('aging', 'aging-buckets', 'column', `A${B1 - 1}:B${B2}`, 'Money owed, by days overdue', { at: 'G28', width: 500, height: 290 },
        'Column chart of the amount outstanding that is not yet due and that is 1 to 30, 31 to 60, 61 to 90 and over 90 days overdue.', { headers: true, categories: true }))],
    }),
    sheet('invoices', 'Invoices', invoices, { 0: 100, 1: 170, 2: 110, 3: 110, 4: 110, 5: 115, 6: 115, 7: 115, 8: 110, 9: 100 }, { rows: 5, columns: 0 }, {
      lists: [[`B${F}:B${L}`, `=Aging!$A$${C1}:$A$${C2}`]],
      formats: [textIs(`J${F}:J${L}`, 'Over 90', BAD), textIs(`J${F}:J${L}`, '61 to 90', BAD), textIs(`J${F}:J${L}`, '31 to 60', WARN), textIs(`J${F}:J${L}`, 'Paid', GOOD)],
    }),
  ])
}

// ---------------------------------------------------------------- Payables schedule

function payablesSchedule(): Partial<IWorkbookData> {
  const [F, L] = [7, 46]
  const of = (c: string) => `Bills!$${c}$${F}:$${c}$${L}`
  const cells: Cells = {
    ...top('Accounts Payable Schedule', 'What you owe and when. Type the bills on the next sheet, tick the ones to pay now, and see what the payment run costs.'),
    A4: { v: 'As of', s: LABEL }, B4: input(day(6, 1), dateIn),
    A5: { v: 'Cost of money, a year', s: LABEL }, B5: input(0.08, pctIn('0.0%')),
    A6: { v: 'Cash available', s: LABEL }, B6: input(20000, ACC_IN),
    A7: { v: 'A discount is worth taking when it earns more than your money costs.', s: NOTE },
  }
  result(cells, 4, 'D', 'F', 'Payment run', `=SUM(${of('P')})`, ACC, true)
  result(cells, 5, 'D', 'F', 'Bills in the run', `=COUNTIF(${of('P')},">0")`)
  result(cells, 6, 'D', 'F', 'Cash left after the run', '=B6-F4', ACC)
  result(cells, 4, 'H', 'J', 'Total owed', `=SUM(${of('L')})`, ACC, true)
  result(cells, 5, 'H', 'J', 'Overdue', `=SUMIFS(${of('L')},${of('M')},"Overdue")`, ACC)
  result(cells, 6, 'H', 'J', 'Due this week', `=SUMIFS(${of('L')},${of('M')},"This week")`, ACC)
  result(cells, 7, 'H', 'J', 'Due in the next 30 days', `=J6+SUMIFS(${of('L')},${of('M')},"Next 30 days")`, ACC)
  result(cells, 8, 'H', 'J', 'Discounts still available', `=SUM(${of('N')})`, ACC)
  result(cells, 9, 'H', 'J', 'Discounts worth taking', `=SUMIFS(${of('N')},${of('O')},"Yes")`, ACC)

  const W1 = 13
  const WEEKS = 9
  const W2 = W1 + WEEKS + 1
  cells[`A${W1 - 2}`] = { v: 'What falls due, week by week', s: SECTION }
  cells[`B${W1 - 2}`] = { s: SECTION }
  heads(cells, W1 - 1, ['Week starting', '>Falls due'])
  cells[`A${W1}`] = 'Overdue'
  cells[`B${W1}`] = { f: '=J5', s: ACC }
  for (let w = 0; w < WEEKS; w++) {
    // The Monday of the week looked at, and of the weeks after it.
    const from = `$B$4-WEEKDAY($B$4,2)+${1 + 7 * w}`
    cells[`A${W1 + 1 + w}`] = { f: `=IF($B$4="","",TEXT(${from},"d mmm"))` }
    cells[`B${W1 + 1 + w}`] = { f: `=IF($B$4="",0,SUMIFS(${of('L')},${of('E')},">="&MAX($B$4,${from}),${of('E')},"<"&${from}+7))`, s: ACC }
  }
  cells[`A${W2}`] = 'Later'
  cells[`B${W2}`] = { f: `=J4-SUM(B${W1}:B${W2 - 1})`, s: ACC }

  const R1 = 27
  heads(cells, R1 - 1, ['Bill', '>Due date', '', 'Supplier', '', '>To pay'])
  cells[`A${R1 - 2}`] = { v: 'The payment run', s: SECTION }
  for (const c of 'BCDEF') cells[`${c}${R1 - 2}`] = { s: SECTION }
  for (let i = 1; i <= 12; i++) {
    const r = R1 - 1 + i
    const take = (c: string) => `=IFERROR(INDEX(FILTER(${of(c)},${of('Q')}=1),ROW()-ROW($A$${R1 - 1})),"")`
    cells[`A${r}`] = { f: take('A') }
    cells[`B${r}`] = { f: take('E'), s: { ...dateOut, ht: RIGHT } }
    cells[`D${r}`] = { f: take('B') }
    cells[`F${r}`] = { f: take('P'), s: ACC }
  }

  const bills: Cells = {
    ...top('Bills', 'One line per bill. "2% within 10 days" is a discount of 2% and 10 discount days. Tick Pay now to put an open bill in the payment run.'),
    A3: { v: 'A bill on hold stays in what you owe but is never paid by the run.', s: NOTE },
  }
  heads(bills, F - 1, ['Bill', 'Supplier', 'Bill date', '>Terms (days)', '>Due date', '>Amount', '>Discount', '>Discount days', '^Discount until', 'Status', '^Pay now', '>Owed', '^When due', '>Discount open', '^Worth taking?', '>To pay now', '^In the run'])
  const rows: Array<[bill: string, supplier: string, date: number, terms: number, amount: number, status: string, pay?: boolean, discount?: number, within?: number]> = [
    ['B-298', 'Courier', day(4, 20), 30, 385, 'Paid'], ['B-299', 'Paint wholesaler', day(4, 22), 30, 1640, 'Paid'], ['B-301', 'Timber merchant', day(4, 24), 30, 1240, 'Open', true],
    ['B-302', 'Packaging supplier', day(5, 2), 30, 860, 'Open', true], ['B-305', 'Office landlord', day(5, 5), 30, 2400, 'Open', true], ['B-306', 'Electricity', day(5, 7), 28, 318.4, 'Open', true],
    ['B-308', 'Timber merchant', day(5, 13), 30, 3150, 'Open'], ['B-309', 'Courier', day(5, 15), 30, 412.5, 'Open'], ['B-311', 'Cleaning service', day(5, 18), 30, 290, 'Open'],
    ['B-312', 'Steel supplier', day(5, 26), 30, 5600, 'Open', true, 0.02, 10], ['B-313', 'Paint wholesaler', day(5, 28), 30, 1980, 'Open', true, 0.01, 10], ['B-314', 'Packaging supplier', day(5, 28), 45, 1150, 'Open', false, 0.005, 10],
    ['B-316', 'Machine hire', day(5, 29), 30, 1475, 'On hold'], ['B-317', 'Insurance broker', day(5, 29), 60, 2700, 'Open'], ['B-318', 'Timber merchant', day(5, 30), 30, 2260, 'Open', true, 0.02, 7],
    ['B-319', 'Steel supplier', day(6, 1), 60, 4300, 'Open'],
  ]
  const asOf = 'Schedule!$B$4'
  for (let r = F; r <= L; r++) {
    const [number, supplier, date, terms, amount, status, pay, discount, within] = rows[r - F] ?? []
    bills[`A${r}`] = input(number)
    bills[`B${r}`] = input(supplier)
    bills[`C${r}`] = input(date, DATE_IN)
    bills[`D${r}`] = input(terms)
    bills[`E${r}`] = { f: `=IF(C${r}="","",C${r}+D${r})`, s: { ...dateOut, ht: RIGHT } }
    bills[`F${r}`] = input(amount, ACC_IN)
    bills[`G${r}`] = input(discount, pctIn('0.0%'))
    bills[`H${r}`] = input(within)
    bills[`I${r}`] = { f: `=IF(OR(C${r}="",N(G${r})=0),"",C${r}+H${r})`, s: { ...dateOut, ...MIDDLE } }
    bills[`J${r}`] = input(status)
    bills[`K${r}`] = input(pay ? 1 : undefined, { ...INPUT, ht: CENTRE })
    bills[`L${r}`] = { f: `=IF(F${r}="","",IF(J${r}="Paid",0,F${r}))`, s: ACC }
    bills[`M${r}`] = { f: `=IF(OR(F${r}="",E${r}=""),"",IF(J${r}="Paid","Paid",IF(E${r}<${asOf},"Overdue",IF(E${r}<=${asOf}-WEEKDAY(${asOf},2)+7,"This week",IF(E${r}<=${asOf}+30,"Next 30 days","Later")))))`, s: MIDDLE }
    bills[`N${r}`] = { f: `=IF(OR(F${r}="",I${r}=""),"",IF(AND(J${r}="Open",I${r}>=${asOf}),ROUND(F${r}*G${r},2),0))`, s: ACC }
    // Paying on the last discount day instead of the due date earns the discount over the days between.
    bills[`O${r}`] = { f: `=IF(N(N${r})=0,"",IF(E${r}<=I${r},"Yes",IF(G${r}/(1-G${r})*365/(E${r}-I${r})>Schedule!$B$5,"Yes","No")))`, s: MIDDLE }
    bills[`P${r}`] = { f: `=IF(F${r}="","",IF(AND(K${r}=1,J${r}="Open"),F${r}-N(N${r}),0))`, s: { ...LABEL, ...ACC } }
    bills[`Q${r}`] = { f: `=IF(N(P${r})>0,1,0)`, s: { ...HELPER, n: { pattern: '0;;' }, ht: CENTRE } }
  }
  return book('Accounts Payable Schedule', [
    sheet('schedule', 'Schedule', cells, { 0: 180, 1: 120, 2: 30, 3: 100, 4: 90, 5: 120, 6: 30, 7: 110, 8: 90, 9: 120 }, undefined, {
      formats: [formulaIs('F6', '=$F$6<0', BAD), formulaIs('J5', '=$J$5>0', BAD)],
      drawings: [whole(chart('schedule', 'payables-weeks', 'column', `A${W1 - 1}:B${W2}`, 'What falls due each week', { at: 'D11', width: 640, height: 320 },
        'Column chart of the bills that are overdue, that fall due in each of the next nine weeks, and that fall due later.', { headers: true, categories: true }), 45)],
    }),
    sheet('bills', 'Bills', bills, { 0: 80, 1: 170, 2: 105, 3: 105, 4: 105, 5: 110, 6: 85, 7: 115, 8: 115, 9: 90, 10: 80, 11: 110, 12: 110, 13: 120, 14: 115, 15: 115, 16: 90 }, { rows: 6, columns: 0 }, {
      lists: [[`J${F}:J${L}`, ['Open', 'On hold', 'Paid']]],
      checks: [`K${F}:K${L}`],
      formats: [textIs(`M${F}:M${L}`, 'Overdue', BAD), textIs(`M${F}:M${L}`, 'This week', WARN), textIs(`M${F}:M${L}`, 'Paid', GOOD), textIs(`O${F}:O${L}`, 'Yes', GOOD), textIs(`J${F}:J${L}`, 'On hold', WARN)],
    }),
  ])
}

// ---------------------------------------------------------------- Depreciation schedule

function depreciationSchedule(): Partial<IWorkbookData> {
  const ID = 'depreciation'
  const METHODS = ['Straight line', 'Declining balance', 'Double declining', 'Sum of years\' digits']
  const [H, ZERO] = [14, 15]
  const [F, L] = [ZERO + 1, ZERO + 15]
  const pick = (block: string) => `INDEX(${block},MATCH($C$11,$C$${H}:$F$${H},0))`
  const cells: Cells = {
    ...top('Depreciation Schedule', 'One asset, four ways to spread its cost over its life. Pick the method you use; its columns are highlighted.'),
    A4: { v: 'Asset', s: LABEL }, C4: input('Delivery van'),
    A5: { v: 'In use from', s: LABEL }, C5: input(JAN1, { ...dateIn, ht: RIGHT }),
    A6: { v: 'Cost', s: LABEL }, C6: input(50000, WHOLE_IN),
    A7: { v: 'Salvage value', s: LABEL }, C7: input(5000, WHOLE_IN),
    A8: { v: 'Life in years (up to 15)', s: LABEL }, C8: input(10),
    A9: { v: 'Declining balance rate', s: LABEL }, C9: input(0.25, pctIn('0.0%')),
    A10: { v: 'Year to look at', s: LABEL }, C10: input(3),
    A11: { v: 'Method', s: LABEL }, C11: input('Double declining'),
  }
  result(cells, 4, 'E', 'I', 'Charge in the year to look at', `=IFERROR(${pick(`INDEX($C$${F}:$F$${L},$C$10,0)`)},"")`, WHOLE, true)
  result(cells, 5, 'E', 'I', 'Book value at the end of that year', `=IFERROR(${pick(`INDEX($H$${F}:$K$${L},$C$10,0)`)},"")`, WHOLE)
  result(cells, 6, 'E', 'I', 'Charge in the first year', `=IFERROR(${pick(`$C$${F}:$F$${F}`)}+0,"")`, WHOLE)
  result(cells, 7, 'E', 'I', 'Written off over the life', `=IFERROR(${pick(`$C$${L + 2}:$F$${L + 2}`)},"")`, WHOLE)
  result(cells, 8, 'E', 'I', 'Cost less salvage value', '=C6-C7', WHOLE)
  result(cells, 9, 'E', 'I', 'Declining rate that ends at the salvage value', '=IF(OR(N(C6)<=0,N(C7)<=0,N(C8)<=0),"",1-(C7/C6)^(1/C8))', PCT1)
  for (const c of 'CDEF') cells[`${c}${H - 1}`] = { s: SECTION }
  for (const c of 'HIJK') cells[`${c}${H - 1}`] = { s: SECTION }
  cells[`C${H - 1}`] = { v: 'Depreciation for the year', s: SECTION }
  cells[`H${H - 1}`] = { v: 'Book value at the end of the year', s: SECTION }
  heads(cells, H, ['Year', 'Year ending', ...METHODS.map((m) => `>${m}`)])
  heads(cells, H, METHODS.map((m) => `>${m}`), 'H')
  cells[`A${ZERO}`] = { v: 0, s: { ht: 1 } }
  cells[`B${ZERO}`] = 'New'
  for (const c of 'HIJK') cells[`${c}${ZERO}`] = { f: '=$C$6', s: WHOLE }
  for (let r = F; r <= L; r++) {
    const guard = (f: string) => ({ f: `=IF($A${r}="","",${f})`, s: WHOLE })
    cells[`A${r}`] = { f: `=IF(ROW()-ROW($A$${ZERO})<=$C$8,ROW()-ROW($A$${ZERO}),"")`, s: { ht: 1 } }
    cells[`B${r}`] = { f: `=IF(OR($A${r}="",$C$5=""),"",TEXT(EDATE($C$5,12*$A${r})-1,"mmm yyyy"))` }
    cells[`C${r}`] = guard('SLN($C$6,$C$7,$C$8)')
    cells[`D${r}`] = guard(`MAX(0,MIN(I${r - 1}*$C$9,I${r - 1}-$C$7))`)
    // Twice the straight-line rate, until spreading what is left evenly gives more.
    cells[`E${r}`] = guard(`MAX(0,MIN(J${r - 1}-$C$7,MAX(J${r - 1}*2/$C$8,(J${r - 1}-$C$7)/($C$8-$A${r}+1))))`)
    cells[`F${r}`] = guard(`SYD($C$6,$C$7,$C$8,$A${r})`)
    ;['H', 'I', 'J', 'K'].forEach((c, i) => (cells[`${c}${r}`] = guard(`${c}${r - 1}-${'CDEF'[i]}${r}`)))
  }
  cells[`A${L + 2}`] = { v: 'Total', s: TOTAL }
  cells[`B${L + 2}`] = { s: TOTAL }
  for (const c of 'CDEF') cells[`${c}${L + 2}`] = { f: `=SUM(${c}${F}:${c}${L})`, s: { ...TOTAL, ...WHOLE } }
  cells[`A${L + 4}`] = { v: 'Double declining takes twice the straight-line rate of the book value, and moves to equal amounts when they are larger. No method goes below the salvage value.', s: NOTE }
  cells[`A${L + 5}`] = { v: 'Declining balance keeps its rate to the end, so a low rate stops above the salvage value: the rate that just reaches it is shown above.', s: NOTE }
  const chosen: IStyleData = { bg: { rgb: '#DDEBF7' }, cl: { rgb: '#1F3864' } }
  const widths: Record<number, number> = { 0: 60, 1: 125, 6: 24, 11: 24 }
  for (const c of [2, 3, 4, 5, 7, 8, 9, 10]) widths[c] = 128
  widths[2] = 165
  widths[5] = widths[10] = 150
  return book('Depreciation Schedule', [sheet(ID, 'Schedule', cells, widths, undefined, {
    lists: [['C11', METHODS]],
    numbers: [['C8', 1, 15], ['C10', 1, 15]],
    formats: [
      formulaIs(`C${F}:F${L + 2}`, `=AND(C$${H}=$C$11,C${F}<>"")`, chosen),
      formulaIs(`H${ZERO}:K${L}`, `=AND(H$${H}=$C$11,H${ZERO}<>"")`, chosen),
    ],
    drawings: [whole(chart(ID, 'depreciation-book', 'line', `A${H}:A${L}`, 'Book value at the end of each year, by method', { at: 'M3', width: 600, height: 380 },
      'Line chart of the asset\'s book value at the end of each year under straight line, declining balance, double declining and sum of the years\' digits depreciation.',
      { subtype: 'markers', headers: true, categories: true, also: [`H${H}:K${L}`] }))],
  })])
}

// ---------------------------------------------------------------- Payroll

function payroll(): Partial<IWorkbookData> {
  const [E1, E2] = [7, 20]
  const [F, L] = [10, 10 + E2 - E1]
  const staff = (c: string, r: number) => `Employees!$${c}${r - F + E1}`
  const rate = (row: number) => `Employees!$L$${row}`
  const assumptions: Array<[row: number, label: string, value: number, s: IStyleData]> = [
    [7, 'Tax-free pay, a month', 1000, ACC_IN], [8, 'Basic rate applies up to, a month', 4000, ACC_IN], [9, 'Basic tax rate', 0.2, pctIn('0.0%')], [10, 'Higher tax rate, above that', 0.4, pctIn('0.0%')],
    [11, 'Employee social contribution', 0.06, pctIn('0.0%')], [12, 'Employer social contribution', 0.1, pctIn('0.0%')], [13, 'Employer pension contribution', 0.04, pctIn('0.0%')],
    [14, 'Overtime is paid at (times the rate)', 1.5, { ...INPUT, n: { pattern: '0.00' } }], [15, 'Hours in a salaried month', 160, INPUT],
  ]
  type Person = [name: string, role: string, type: 'Salaried' | 'Hourly', rate: number, pension: number, hours?: number, overtime?: number]
  const people: Person[] = [
    ['Priya N.', 'Operations manager', 'Salaried', 4800, 0.06], ['Tomas R.', 'Bookkeeper', 'Salaried', 3900, 0.05, undefined, 4], ['Hana K.', 'Designer', 'Salaried', 3400, 0.05], ['Marcus L.', 'Sales lead', 'Salaried', 3600, 0.04],
    ['Ines F.', 'Workshop assistant', 'Hourly', 17.5, 0.03, 152, 8], ['Owen B.', 'Driver', 'Hourly', 16.25, 0.03, 160, 12], ['Leila S.', 'Packer', 'Hourly', 15.5, 0, 120], ['Jonas W.', 'Technician', 'Hourly', 21, 0.05, 160, 6],
  ]
  const employees: Cells = {
    ...top('Employees', 'Who is paid and how, what they had earned this year before this pay run, and the rates every sheet uses.'),
    A4: { v: 'Each new period, add the last run to the four "before this run" columns.', s: NOTE },
    K4: { v: 'SAMPLE RATES ONLY: they are not those of any country. Type your own.', s: { ...LABEL, cl: { rgb: '#9C0006' } } },
    K6: { v: 'Assumptions', s: HEAD }, L6: { v: 'Value', s: { ...HEAD, ht: RIGHT } },
  }
  for (const [r, label, value, s] of assumptions) {
    employees[`K${r}`] = label
    employees[`L${r}`] = { v: value, s }
  }
  for (const c of 'FGHI') employees[`${c}5`] = { s: SECTION }
  employees.F5 = { v: 'This year, before this run', s: SECTION }
  heads(employees, 6, ['Employee', 'Role', 'Pay type', '>Rate or salary', '>Pension, etc.', '>Gross pay', '>Pre-tax', '>Tax', '>Social'])
  const cents = (value: number) => Math.round(value * 100) / 100
  for (let r = E1; r <= E2; r++) {
    const person = people[r - E1]
    const [name, role, type, pay, pension, hours = 0] = person ?? []
    employees[`A${r}`] = input(name)
    employees[`B${r}`] = input(role)
    employees[`C${r}`] = input(type)
    employees[`D${r}`] = input(pay, ACC_IN)
    employees[`E${r}`] = input(pension, pctIn('0.0%'))
    // Five earlier months at the usual hours, on the sample rates.
    let before: number[] = []
    if (person) {
      const gross = type === 'Salaried' ? pay! : pay! * hours
      const pre = cents(gross * pension!)
      const taxable = gross - pre
      const tax = cents(Math.max(0, Math.min(taxable, 4000) - 1000) * 0.2 + Math.max(0, taxable - 4000) * 0.4)
      before = [gross, pre, tax, cents(gross * 0.06)].map((month) => cents(month * 5))
    }
    ;['F', 'G', 'H', 'I'].forEach((c, i) => (employees[`${c}${r}`] = input(before[i], ACC_IN)))
  }

  const register: Cells = {
    ...top('Payroll Register', 'One line per person. Type the hours worked and the overtime in the yellow cells; pay, deductions and the cost to the business follow.'),
    A4: { v: 'Pay period', s: LABEL }, B4: input(day(6, 1), { ...INPUT, n: { pattern: 'mmm yyyy' }, ht: RIGHT }),
    A5: { v: 'Pay date', s: LABEL }, B5: input(day(6, 30), dateIn),
    A6: { v: 'People paid', s: LABEL }, B6: { f: `=COUNTIF(H${F}:H${L},">0")` },
  }
  result(register, 4, 'D', 'G', 'Net pay to transfer', `=M${L + 2}`, ACC, true)
  result(register, 5, 'D', 'G', 'Gross pay', `=H${L + 2}`, ACC)
  result(register, 6, 'D', 'G', 'Total cost to the business', `=P${L + 2}`, ACC)
  result(register, 4, 'I', 'L', 'Tax to pay over', `=K${L + 2}`, ACC)
  result(register, 5, 'I', 'L', 'Social to pay over', `=L${L + 2}+N${L + 2}`, ACC)
  result(register, 6, 'I', 'L', 'Pension, etc. to pay over', `=I${L + 2}+O${L + 2}`, ACC)
  const groups: Array<[string, string, string]> = [['D', 'H', 'Pay'], ['I', 'M', 'Deductions'], ['N', 'P', 'Employer'], ['Q', 'U', 'Year to date, with this run']]
  for (const [from, to, label] of groups) {
    for (let c = from.charCodeAt(0); c <= to.charCodeAt(0); c++) register[`${String.fromCharCode(c)}${F - 2}`] = { s: SECTION }
    register[`${from}${F - 2}`] = { v: label, s: SECTION }
  }
  heads(register, F - 1, ['Employee', 'Pay type', '>Rate or salary', '>Hours', '>Overtime', '>Regular pay', '>Overtime pay', '>Gross pay', '>Pre-tax', '>Taxable pay', '>Tax', '>Social', '>Net pay', '>Social', '>Pension', '>Total cost', '>Gross pay', '>Pre-tax', '>Tax', '>Social', '>Net pay'])
  for (let r = F; r <= L; r++) {
    const person = people[r - F]
    const guard = (f: string, s: IStyleData = ACC): Cell => ({ f: `=IF($A${r}="","",${f})`, s })
    register[`A${r}`] = { f: `=IF(${staff('A', r)}="","",${staff('A', r)})` }
    register[`B${r}`] = guard(`${staff('C', r)}&""`, {})
    register[`C${r}`] = guard(`N(${staff('D', r)})`)
    register[`D${r}`] = input(person?.[5])
    register[`E${r}`] = input(person?.[6])
    register[`F${r}`] = guard(`ROUND(IF(B${r}="Salaried",C${r},C${r}*D${r}),2)`)
    register[`G${r}`] = guard(`IF(N(E${r})=0,0,ROUND(E${r}*${rate(14)}*IF(B${r}="Salaried",IF(N(${rate(15)})=0,0,C${r}/${rate(15)}),C${r}),2))`)
    register[`H${r}`] = guard(`F${r}+G${r}`, { ...LABEL, ...ACC })
    register[`I${r}`] = guard(`ROUND(H${r}*${staff('E', r)},2)`)
    register[`J${r}`] = guard(`H${r}-I${r}`)
    register[`K${r}`] = guard(`ROUND(MAX(0,MIN(J${r},${rate(8)})-${rate(7)})*${rate(9)}+MAX(0,J${r}-${rate(8)})*${rate(10)},2)`)
    register[`L${r}`] = guard(`ROUND(H${r}*${rate(11)},2)`)
    register[`M${r}`] = guard(`H${r}-I${r}-K${r}-L${r}`, { ...RESULT, ...ACC })
    register[`N${r}`] = guard(`ROUND(H${r}*${rate(12)},2)`)
    register[`O${r}`] = guard(`ROUND(H${r}*${rate(13)},2)`)
    register[`P${r}`] = guard(`H${r}+N${r}+O${r}`, { ...LABEL, ...ACC })
    register[`Q${r}`] = guard(`${staff('F', r)}+H${r}`)
    register[`R${r}`] = guard(`${staff('G', r)}+I${r}`)
    register[`S${r}`] = guard(`${staff('H', r)}+K${r}`)
    register[`T${r}`] = guard(`${staff('I', r)}+L${r}`)
    register[`U${r}`] = guard(`Q${r}-R${r}-S${r}-T${r}`, { ...LABEL, ...ACC })
  }
  const total = L + 2
  for (const c of 'ABC') register[`${c}${total}`] = { s: TOTAL }
  register[`A${total}`] = { v: 'Total', s: TOTAL }
  for (const c of 'DEFGHIJKLMNOPQRSTU') register[`${c}${total}`] = { f: `=SUM(${c}${F}:${c}${L})`, s: { ...TOTAL, ...(c < 'F' ? NUM : ACC) } }
  register[`A${total + 2}`] = { v: 'People and rates come from the Employees sheet. Overtime for someone on a salary is paid on the salary divided by the hours in a salaried month.', s: NOTE }

  const of = (c: string) => `Register!$${c}$${F}:$${c}$${L}`
  const find = (c: string) => `=IF($B$4="","",XLOOKUP($B$4,${of('A')},${of(c)},""))`
  const slip: Cells = {
    ...top('Payslip', 'Pick a person and print: everything here is looked up in the payroll register.'),
    A4: { v: 'Employee', s: LABEL }, B4: input('Owen B.'),
    A5: { v: 'Role', s: LABEL }, B5: { f: `=IF(B4="","",XLOOKUP(B4,Employees!$A$${E1}:$A$${E2},Employees!$B$${E1}:$B$${E2},"")&"")` },
    A6: { v: 'Pay period', s: LABEL }, B6: { f: '=IF(Register!B4="","",TEXT(Register!B4,"mmmm yyyy"))' },
    A7: { v: 'Pay date', s: LABEL }, B7: { f: '=IF(Register!B5="","",Register!B5)', s: { ...dateOut, ht: 1 } },
    D4: { v: 'Employer', s: LABEL }, E4: input('Your company'),
    D5: { v: 'Pay type', s: LABEL }, E5: { f: find('B') },
    A22: { v: 'Paid by the employer on top', s: SECTION },
    A27: { v: 'Worked out on sample rates: see the Employees sheet.', s: NOTE },
  }
  for (const c of 'BCDE') slip[`${c}22`] = { s: SECTION }
  heads(slip, 9, ['Pay', '>Hours', '>Rate', '>This period', '>Year to date'])
  heads(slip, 14, ['Deductions', '', '', '>This period', '>Year to date'])
  const linesOf: Array<[number, string, string, string?, IStyleData?]> = [
    [10, 'Regular pay', 'F'], [11, 'Overtime pay', 'G'], [12, 'Gross pay', 'H', 'Q', TOTAL], [15, 'Pension and other pre-tax', 'I', 'R'], [16, 'Tax', 'K', 'S'], [17, 'Social contribution', 'L', 'T'],
    [20, 'Net pay', 'M', 'U', KPI], [23, 'Social contribution', 'N'], [24, 'Pension contribution', 'O'], [25, 'Total cost to the employer', 'P', undefined, TOTAL],
  ]
  for (const [r, label, now, ytd, s = {}] of linesOf) {
    for (const c of 'BCE') if (Object.keys(s).length) slip[`${c}${r}`] = { s }
    slip[`A${r}`] = { v: label, s }
    slip[`D${r}`] = { f: find(now), s: { ...s, ...ACC } }
    if (ytd) slip[`E${r}`] = { f: find(ytd), s: { ...s, ...ACC } }
  }
  slip.B10 = { f: `=IF($E$5="Hourly",${find('D').slice(1)},"")`, s: { n: { pattern: '#,##0.0;-#,##0.0;' }, ht: RIGHT } }
  slip.C10 = { f: find('C'), s: ACC }
  slip.B11 = { f: find('E'), s: { n: { pattern: '#,##0.0;-#,##0.0;' }, ht: RIGHT } }
  slip.A18 = { v: 'Total deductions', s: TOTAL }
  for (const c of 'BC') slip[`${c}18`] = { s: TOTAL }
  for (const c of 'DE') slip[`${c}18`] = { f: `=SUM(${c}15:${c}17)`, s: { ...TOTAL, ...ACC } }
  const wide: Record<number, number> = { 0: 130 }
  for (let c = 1; c <= 20; c++) wide[c] = c === 3 || c === 4 ? 85 : 112
  return book('Payroll Register', [
    sheet('employees', 'Employees', employees, { 0: 130, 1: 170, 2: 100, 3: 125, 4: 125, 5: 115, 6: 105, 7: 105, 8: 105, 9: 24, 10: 270, 11: 110 }, { rows: 6, columns: 0 }, { lists: [[`C${E1}:C${E2}`, ['Hourly', 'Salaried']]] }),
    sheet('register', 'Register', register, wide, { rows: F - 1, columns: 0 }, {}),
    sheet('payslip', 'Payslip', slip, { 0: 230, 1: 190, 2: 110, 3: 130, 4: 140 }, undefined, { lists: [['B4', `=${of('A')}`]] }),
  ])
}

// ---------------------------------------------------------------- Sales tax

function salesTax(): Partial<IWorkbookData> {
  const [F, L] = [6, 45]
  const [C1, C2] = [18, 23]
  const [Q1, Q2] = [30, 33]
  const codes = `Return!$A$${C1}:$A$${C2}`
  type Row = [month: number, date: number, reference: string, name: string, code: string, typed: 'net' | 'gross', amount: number]
  const sales: Row[] = [
    [1, 12, 'S-201', 'Shop fitting', 'Standard', 'net', 4200], [1, 26, 'S-202', 'Counter sales', 'Standard', 'gross', 1080], [2, 9, 'S-203', 'Display cabinets', 'Standard', 'net', 3650], [2, 18, 'S-204', 'Goods sent abroad', 'Zero', 'net', 980],
    [3, 5, 'S-205', 'Shelving', 'Standard', 'net', 2900], [3, 20, 'S-206', 'Energy-saving panels', 'Reduced', 'gross', 630], [4, 8, 'S-207', 'Shop fitting', 'Standard', 'net', 5100], [4, 21, 'S-208', 'Counter sales', 'Standard', 'gross', 2340],
    [5, 6, 'S-209', 'Reception desk', 'Standard', 'net', 4750], [5, 19, 'S-210', 'Goods sent abroad', 'Zero', 'net', 1240], [5, 27, 'S-211', 'Energy-saving panels', 'Reduced', 'gross', 441], [6, 9, 'S-212', 'Shop fitting', 'Standard', 'net', 6300],
    [6, 24, 'S-213', 'Shelving', 'Standard', 'net', 3480], [7, 7, 'S-214', 'Display cabinets', 'Standard', 'net', 4900], [7, 22, 'S-215', 'Counter sales', 'Standard', 'gross', 1500], [8, 12, 'S-216', 'Shelving', 'Standard', 'net', 3300],
    [9, 3, 'S-217', 'Shop fitting', 'Standard', 'net', 5600], [9, 21, 'S-218', 'Training day', 'Exempt', 'net', 720],
  ]
  const purchases: Row[] = [
    [1, 8, 'P-101', 'Timber', 'Standard', 'net', 1450], [1, 20, 'P-102', 'Panel saw', 'Standard', 'net', 14500], [2, 3, 'P-103', 'Fixings', 'Standard', 'gross', 372], [2, 24, 'P-104', 'Heating', 'Reduced', 'net', 480],
    [3, 12, 'P-105', 'Paint and varnish', 'Standard', 'net', 1180], [3, 27, 'P-106', 'Insurance', 'Exempt', 'net', 900], [4, 10, 'P-107', 'Timber', 'Standard', 'net', 1620], [4, 28, 'P-108', 'Fuel', 'Standard', 'gross', 534],
    [5, 12, 'P-109', 'Glass', 'Standard', 'net', 2050], [5, 25, 'P-110', 'Heating', 'Reduced', 'net', 460], [6, 5, 'P-111', 'Trade books', 'Zero', 'net', 220], [6, 18, 'P-112', 'Timber', 'Standard', 'net', 1340],
    [7, 9, 'P-113', 'Paint and varnish', 'Standard', 'net', 1580], [7, 30, 'P-114', 'Fuel', 'Standard', 'gross', 288], [8, 18, 'P-115', 'Glass', 'Standard', 'net', 1900], [8, 26, 'P-116', 'Heating', 'Reduced', 'net', 410], [9, 15, 'P-117', 'Timber', 'Standard', 'net', 1260],
  ]
  const list = (title: string, subtitle: string, rows: Row[]): Cells => {
    const cells = top(title, subtitle)
    heads(cells, F - 1, ['Date', 'Reference', 'Description', 'Tax code', '>Net typed', '>or gross typed', '>Net', '>Tax', '>Gross', '^Quarter', '^Check'])
    for (let r = F; r <= L; r++) {
      const [month, date, reference, name, code, typed, amount] = rows[r - F] ?? []
      cells[`A${r}`] = input(month && date ? day(month, date) : undefined, DATE_IN)
      cells[`B${r}`] = input(reference)
      cells[`C${r}`] = input(name)
      cells[`D${r}`] = input(code)
      cells[`E${r}`] = input(typed === 'net' ? amount : undefined, ACC_IN)
      cells[`F${r}`] = input(typed === 'gross' ? amount : undefined, ACC_IN)
      const rate = `N(XLOOKUP(D${r},${codes},Return!$B$${C1}:$B$${C2},0))`
      cells[`G${r}`] = { f: `=IF(E${r}<>"",E${r},IF(F${r}<>"",ROUND(F${r}/(1+${rate}),2),""))`, s: ACC }
      cells[`H${r}`] = { f: `=IF(E${r}<>"",ROUND(E${r}*${rate},2),IF(F${r}<>"",F${r}-G${r},""))`, s: ACC }
      cells[`I${r}`] = { f: `=IF(G${r}="","",G${r}+H${r})`, s: { ...LABEL, ...ACC } }
      const months = `((YEAR(A${r})-YEAR(Return!$B$4))*12+MONTH(A${r})-MONTH(Return!$B$4))`
      cells[`J${r}`] = { f: `=IF(OR(A${r}="",Return!$B$4=""),"",IF(OR(A${r}<Return!$B$4,A${r}>=EDATE(Return!$B$4,12)),"Other year","Q"&INT(${months}/3)+1))`, s: MIDDLE }
      cells[`K${r}`] = { f: `=IF(AND(E${r}="",F${r}=""),"",IF(AND(E${r}<>"",F${r}<>""),"Type net or gross",IF(A${r}="","No date",IF(D${r}="","No tax code","✓"))))`, s: MIDDLE }
    }
    return cells
  }
  const of = (name: string, c: string) => `${name}!$${c}$${F}:$${c}$${L}`
  const cells: Cells = {
    ...top('Sales Tax and VAT Return', 'Pick a quarter: the tax you collected on sales, the tax you paid on purchases, and what is left to pay or to reclaim.'),
    A4: { v: 'The tax year starts on (first of a month)', s: LABEL }, B4: input(JAN1, dateIn),
    A5: { v: 'Quarter', s: LABEL }, B5: input('Q2', { ...INPUT, ht: RIGHT }),
    A6: { v: 'It covers', s: LABEL }, B6: { f: `=IF(B5="","",XLOOKUP(B5,A${Q1}:A${Q2},B${Q1}:B${Q2},""))`, s: { ht: RIGHT } },
    A7: { v: 'Lines to fix on the other sheets', s: LABEL },
    B7: { f: ['Sales', 'Purchases'].map((name) => `${name === 'Sales' ? '=' : ''}SUMPRODUCT((${of(name, 'K')}<>"")*(${of(name, 'K')}<>"✓"))`).join('+') },
  }
  heads(cells, 9, ['The return', '>Net', '>Tax'])
  const line = (name: string, c: string) => `=SUMIFS(${of(name, c)},${of(name, 'J')},$B$5)`
  Object.assign(cells, {
    A10: 'Sales, and the tax collected', B10: { f: line('Sales', 'G'), s: ACC }, C10: { f: line('Sales', 'H'), s: ACC },
    A11: 'Purchases, and the tax paid', B11: { f: line('Purchases', 'G'), s: ACC }, C11: { f: line('Purchases', 'H'), s: ACC },
    A13: { f: '=IF(C13<0,"Tax to reclaim","Tax to pay")', s: KPI }, B13: { s: KPI }, C13: { f: '=C10-C11', s: { ...KPI, ...ACC } },
    A15: { v: 'The quarter by tax code', s: SECTION },
    A28: { v: 'The year, quarter by quarter', s: SECTION },
  })
  for (const c of 'BCDEF') cells[`${c}15`] = { s: SECTION }
  for (const c of 'BCDE') cells[`${c}28`] = { s: SECTION }
  cells.C16 = { v: 'Sales', s: LABEL }
  cells.E16 = { v: 'Purchases', s: LABEL }
  cells.A16 = { v: 'Sample rates: type your own.', s: NOTE }
  heads(cells, C1 - 1, ['Tax code', '>Rate', '>Net', '>Tax collected', '>Net', '>Tax paid'])
  const table: Array<[string, number]> = [['Standard', 0.2], ['Reduced', 0.05], ['Zero', 0], ['Exempt', 0]]
  for (let r = C1; r <= C2; r++) {
    const [code, rate] = table[r - C1] ?? []
    cells[`A${r}`] = input(code)
    cells[`B${r}`] = input(rate, pctIn('0.0%'))
    ;([['C', 'Sales', 'G'], ['D', 'Sales', 'H'], ['E', 'Purchases', 'G'], ['F', 'Purchases', 'H']] as const).forEach(([c, name, source]) => {
      cells[`${c}${r}`] = { f: `=IF($A${r}="","",SUMIFS(${of(name, source)},${of(name, 'J')},$B$5,${of(name, 'D')},$A${r}))`, s: ACC }
    })
  }
  cells[`A${C2 + 2}`] = { v: 'Total', s: TOTAL }
  cells[`B${C2 + 2}`] = { s: TOTAL }
  for (const c of 'CDEF') cells[`${c}${C2 + 2}`] = { f: `=SUM(${c}${C1}:${c}${C2})`, s: { ...TOTAL, ...ACC } }
  heads(cells, Q1 - 1, ['Quarter', '>Covers', '>Tax collected', '>Tax paid', '>To pay (reclaim)'])
  for (let r = Q1; r <= Q2; r++) {
    const q = r - Q1
    cells[`A${r}`] = `Q${q + 1}`
    cells[`B${r}`] = { f: `=IF($B$4="","",TEXT(EDATE($B$4,${3 * q}),"mmm")&" to "&TEXT(EDATE($B$4,${3 * q + 2}),"mmm yyyy"))`, s: { ht: RIGHT } }
    cells[`C${r}`] = { f: `=SUMIFS(${of('Sales', 'H')},${of('Sales', 'J')},$A${r})`, s: ACC }
    cells[`D${r}`] = { f: `=SUMIFS(${of('Purchases', 'H')},${of('Purchases', 'J')},$A${r})`, s: ACC }
    cells[`E${r}`] = { f: `=C${r}-D${r}`, s: { ...LABEL, ...ACC } }
  }
  cells[`A${Q2 + 2}`] = { v: 'The year', s: TOTAL }
  cells[`B${Q2 + 2}`] = { s: TOTAL }
  for (const c of 'CDE') cells[`${c}${Q2 + 2}`] = { f: `=SUM(${c}${Q1}:${c}${Q2})`, s: { ...TOTAL, ...ACC } }
  const widths = { 0: 105, 1: 95, 2: 200, 3: 105, 4: 115, 5: 120, 6: 115, 7: 105, 8: 115, 9: 95, 10: 140 }
  const extras = {
    lists: [[`D${F}:D${L}`, `=${codes}`]] as Array<[string, string]>,
    formats: [formulaIs(`K${F}:K${L}`, `=AND($K${F}<>"",$K${F}<>"✓")`, BAD)],
  }
  return book('Sales Tax and VAT Return', [
    sheet('return', 'Return', cells, { 0: 290, 1: 150, 2: 125, 3: 125, 4: 130, 5: 115, 6: 24 }, undefined, {
      lists: [['B5', ['Q1', 'Q2', 'Q3', 'Q4']]],
      formats: [formulaIs('A13:C13', '=$C$13<0', GOOD), formulaIs('B7', '=$B$7>0', BAD), formulaIs(`A${Q1}:E${Q2}`, `=$A${Q1}=$B$5`, RESULT)],
      drawings: [whole(chart('return', 'tax-quarters', 'column', `A${Q1 - 1}:A${Q2}`, 'Tax collected and tax paid, by quarter', { at: 'H3', width: 520, height: 320 },
        'Clustered column chart of the tax collected on sales beside the tax paid on purchases in each quarter of the year.', { headers: true, categories: true, also: [`C${Q1 - 1}:D${Q2}`] }))],
    }),
    sheet('sales', 'Sales', list('Sales', 'Type each sale\'s net amount or its gross amount, whichever you have, and pick its tax code.', sales), widths, { rows: 5, columns: 0 }, extras),
    sheet('purchases', 'Purchases', list('Purchases', 'Type each purchase\'s net amount or its gross amount, whichever you have, and pick its tax code.', purchases), widths, { rows: 5, columns: 0 }, extras),
  ])
}

// ---------------------------------------------------------------- Petty cash

function pettyCash(): Partial<IWorkbookData> {
  const [F, L] = [9, 58]
  const cells: Cells = {
    ...top('Petty Cash Book', 'Every receipt into the tin and every payment out of it, each with a voucher. Count the cash on the next sheet.'),
    A4: { v: 'Float to hold', s: LABEL }, C4: input(300, ACC_IN),
  }
  result(cells, 4, 'E', 'G', 'Cash the tin should hold', `=SUM(E${F}:E${L})-SUM(F${F}:F${L})`, ACC, true)
  result(cells, 5, 'E', 'G', 'Top-up to reach the float', '=MAX(0,C4-G4)', ACC)
  result(cells, 6, 'E', 'G', 'Agrees with the cash count?', `=IF(COUNT('Cash count'!C7:C18)=0,"Not counted",IF('Cash count'!G6=0,"✓ Yes","✗ No"))`)
  result(cells, 5, 'A', 'C', 'Paid in', `=SUM(E${F}:E${L})`, ACC)
  result(cells, 6, 'A', 'C', 'Paid out', `=SUM(F${F}:F${L})`, ACC)
  heads(cells, F - 1, ['Date', 'Voucher', 'Description', 'Category', '>Received', '>Paid', '>Balance', '^Check'])
  const rows: Array<[number, string, string | undefined, number]> = [
    [1, 'Float drawn from the bank', undefined, 300], [2, 'Milk and coffee', 'Refreshments', -14.6], [3, 'Stamps', 'Postage', -22.4], [5, 'Taxi to a client', 'Travel', -18.5], [9, 'Printer paper', 'Office supplies', -26.95],
    [11, 'Cleaning cloths', 'Cleaning', -9.8], [12, 'Parking', 'Travel', -7.5], [15, 'Top-up from the bank', undefined, 99.75], [16, 'Birthday cake', 'Refreshments', -16.2], [18, 'Parcel by courier', 'Postage', -12.75],
    [22, 'Batteries and a cable', 'Office supplies', -19.49], [24, 'Train ticket', 'Travel', -31.6], [26, 'Light bulbs', 'Repairs', -11.25], [29, 'Tea', 'Refreshments', -8.35],
  ]
  for (let r = F; r <= L; r++) {
    const [date, text, category, amount = 0] = rows[r - F] ?? []
    cells[`A${r}`] = input(date ? day(6, date) : undefined, DATE_IN)
    cells[`B${r}`] = input(date ? `PC-${String(r - F + 1).padStart(3, '0')}` : undefined)
    cells[`C${r}`] = input(text)
    cells[`D${r}`] = input(category)
    cells[`E${r}`] = input(amount > 0 ? amount : undefined, ACC_IN)
    cells[`F${r}`] = input(amount < 0 ? -amount : undefined, ACC_IN)
    // Everything above plus this line, so an empty row in between does no harm.
    cells[`G${r}`] = { f: `=IF(AND(E${r}="",F${r}=""),"",ROUND(SUM(E$${F - 1}:E${r - 1})-SUM(F$${F - 1}:F${r - 1})+E${r}-F${r},2))`, s: { ...LABEL, ...ACC } }
    cells[`H${r}`] = { f: `=IF(AND(E${r}="",F${r}=""),"",IF(B${r}="","No voucher",IF(COUNTIF($B$${F}:$B$${L},B${r})>1,"Voucher used twice",IF(AND(F${r}<>"",D${r}=""),"No category",IF(G${r}<0,"Below zero","✓")))))`, s: MIDDLE }
  }
  heads(cells, F - 1, ['Category', '>Spent', '>Share'], 'J')
  const categories = ['Travel', 'Office supplies', 'Refreshments', 'Postage', 'Repairs', 'Cleaning']
  const C2 = F + 7
  for (let r = F; r <= C2; r++) {
    cells[`J${r}`] = input(categories[r - F])
    cells[`K${r}`] = { f: `=IF(J${r}="","",SUMIFS($F$${F}:$F$${L},$D$${F}:$D$${L},J${r}))`, s: ACC }
    cells[`L${r}`] = { f: `=IF(OR(J${r}="",$C$6=0),"",K${r}/$C$6)`, s: PCT }
  }
  cells[`J${C2 + 2}`] = { v: 'Total', s: TOTAL }
  cells[`K${C2 + 2}`] = { f: `=SUM(K${F}:K${C2})`, s: { ...TOTAL, ...ACC } }
  cells[`L${C2 + 2}`] = { f: `=IF(SUM(L${F}:L${C2})=0,"",SUM(L${F}:L${C2}))`, s: { ...TOTAL, ...PCT } }

  const [N1, N2] = [7, 18]
  const count: Cells = {
    ...top('Cash Count', 'Count what is in the tin, note by note and coin by coin, and compare it with the cash book.'),
    A4: { v: 'Counted on', s: LABEL }, B4: input(day(6, 30), dateIn),
  }
  heads(count, N1 - 1, ['Kind', '>Face value', '>How many', '>Amount'])
  const faces: Array<[number, number]> = [[50, 2], [20, 3], [10, 2], [5, 3], [2, 1], [1, 2], [0.5, 2], [0.2, 1], [0.1, 1], [0.05, 1], [0.02, 0], [0.01, 1]]
  faces.forEach(([face, many], i) => {
    const r = N1 + i
    count[`A${r}`] = i < 4 ? 'Note' : 'Coin'
    count[`B${r}`] = { v: face, s: ACC_IN }
    count[`C${r}`] = input(many || undefined)
    count[`D${r}`] = { f: `=B${r}*C${r}`, s: ACC }
  })
  count[`A${N2 + 2}`] = { v: 'Total counted', s: TOTAL }
  for (const c of 'BC') count[`${c}${N2 + 2}`] = { s: TOTAL }
  count[`D${N2 + 2}`] = { f: `=SUM(D${N1}:D${N2})`, s: { ...TOTAL, ...ACC } }
  count[`A${N2 + 4}`] = { v: 'Change the face values to the notes and coins you use. The top-up is what brings the cash you really have back to the float.', s: NOTE }
  result(count, 4, 'F', 'G', 'Cash counted', `=D${N2 + 2}`, ACC)
  result(count, 5, 'F', 'G', 'Cash in the book', "='Petty cash'!G4", ACC)
  result(count, 6, 'F', 'G', 'Over (short)', '=ROUND(G4-G5,2)', ACC, true)
  result(count, 7, 'F', 'G', 'Result', `=IF(COUNT(C${N1}:C${N2})=0,"Not counted yet",IF(G6=0,"✓ Agrees",IF(G6>0,"Too much cash","Cash is missing")))`)
  result(count, 9, 'F', 'G', 'Float to hold', "=N('Petty cash'!C4)", ACC)
  result(count, 10, 'F', 'G', 'Top-up to draw from the bank', '=MAX(0,G9-G4)', ACC, true)
  return book('Petty Cash Book', [
    sheet('petty', 'Petty cash', cells, { 0: 105, 1: 90, 2: 210, 3: 150, 4: 115, 5: 125, 6: 115, 7: 150, 8: 24, 9: 150, 10: 110, 11: 80 }, undefined, {
      lists: [[`D${F}:D${L}`, `=$J$${F}:$J$${C2}`]],
      formats: [formulaIs(`H${F}:H${L}`, `=AND($H${F}<>"",$H${F}<>"✓")`, BAD), ...verdict('G6')],
      drawings: [whole(chart('petty', 'petty-categories', 'bar', `J${F - 1}:K${F + 5}`, 'Spending by category', { at: 'J20', width: 440, height: 290 },
        'Bar chart of the petty cash spent on each category: travel, office supplies, refreshments, postage, repairs and cleaning.', { headers: true, categories: true }))],
    }),
    sheet('count', 'Cash count', count, { 0: 110, 1: 110, 2: 110, 3: 120, 4: 30, 5: 270, 6: 150 }, undefined, { formats: [...verdict('G7')] }),
  ])
}

// ---------------------------------------------------------------- Job costing

const COST_TYPES = ['Labour', 'Materials', 'Subcontract', 'Overhead']

function jobCosting(): Partial<IWorkbookData> {
  const [J1, J2] = [6, 17]
  const [K1, K2] = [6, 65]
  const [F, L] = [11, 22]
  const jobs: Cells = top('Jobs', 'The price you quoted, what you expected each job to cost, what you have billed and what you still expect to spend.')
  jobs.A3 = { v: 'Update "Still to come" as a job goes on: 0 or empty once it is finished. It decides how complete the job is and what it will cost in the end.', s: NOTE }
  heads(jobs, J1 - 1, ['Job no.', 'Job', '>Quoted price', ...COST_TYPES.map((t) => `>${t}`), '>Estimated cost', '>Billed so far', '>Still to come'])
  for (const c of 'DEFGH') jobs[`${c}${J1 - 2}`] = { s: SECTION }
  jobs[`D${J1 - 2}`] = { v: 'Estimate', s: SECTION }
  const work: Array<[string, string, number, number[], number, number?]> = [
    ['J-101', 'Shop refit', 48000, [14000, 12500, 6000, 3200], 48000], ['J-102', 'Office partitions', 22500, [7200, 6400, 0, 1600], 22500], ['J-103', 'Kitchen extension', 64000, [18000, 17500, 9500, 4500], 40000, 13200],
    ['J-104', 'Loft conversion', 39000, [12000, 9800, 4200, 2600], 35000, 4800], ['J-105', 'Garden studio', 27500, [8500, 8200, 1500, 1900], 8250, 10400], ['J-106', 'Bathroom refit', 14800, [4600, 4100, 1200, 1000], 10000, 2700],
    ['J-107', 'Storage racking', 52000, [15500, 14800, 4500, 3200], 0, 38000],
  ]
  for (let r = J1; r <= J2; r++) {
    const [number, name, price, estimate = [], billed, toCome] = work[r - J1] ?? []
    jobs[`A${r}`] = input(number)
    jobs[`B${r}`] = input(name)
    jobs[`C${r}`] = input(price, WHOLE_IN)
    ;['D', 'E', 'F', 'G'].forEach((c, i) => (jobs[`${c}${r}`] = input(estimate[i] || undefined, WHOLE_IN)))
    jobs[`H${r}`] = { f: `=IF(A${r}="","",D${r}+E${r}+F${r}+G${r})`, s: { ...LABEL, ...WHOLE } }
    jobs[`I${r}`] = input(billed || undefined, WHOLE_IN)
    jobs[`J${r}`] = input(toCome, WHOLE_IN)
  }

  const costs: Cells = top('Costs', 'Every cost as it comes in: pick the job and the type, then type a quantity and a rate (hours and pay, or 1 and the bill).')
  heads(costs, K1 - 1, ['Date', 'Job no.', 'Job', 'Type', 'Description', '>Quantity', '>Rate', '>Amount', '^Check'])
  const spent: Array<[number, string, string, string, number, number]> = [
    [day(3, 9), 'J-101', 'Materials', 'Counters and shelving', 1, 11980], [day(3, 13), 'J-101', 'Labour', 'Strip out and first fix', 240, 38], [day(3, 27), 'J-101', 'Subcontract', 'Electrician', 1, 6250], [day(3, 31), 'J-101', 'Labour', 'Finishing', 130, 38],
    [day(3, 31), 'J-101', 'Overhead', 'Van, tools and site cover', 1, 3200], [day(4, 7), 'J-102', 'Materials', 'Partition kits', 1, 6150], [day(4, 17), 'J-102', 'Labour', 'Installation', 205, 36], [day(4, 30), 'J-102', 'Overhead', 'Van and tools', 1, 1600],
    [day(4, 13), 'J-103', 'Materials', 'Blocks, steel and timber', 1, 12400], [day(5, 8), 'J-103', 'Labour', 'Groundwork and walls', 310, 38], [day(5, 15), 'J-103', 'Subcontract', 'Roofer', 1, 5500], [day(5, 29), 'J-103', 'Materials', 'Windows', 1, 2950],
    [day(5, 31), 'J-103', 'Overhead', 'Scaffold and skips', 1, 2900], [day(4, 20), 'J-104', 'Materials', 'Joists, boards and stairs', 1, 9150], [day(5, 22), 'J-104', 'Labour', 'Structure and stairs', 290, 38], [day(5, 27), 'J-104', 'Subcontract', 'Plumber and electrician', 1, 4650],
    [day(5, 31), 'J-104', 'Overhead', 'Scaffold and van', 1, 2200], [day(5, 11), 'J-105', 'Materials', 'Frame and cladding', 1, 5240], [day(5, 29), 'J-105', 'Labour', 'Base and frame', 96, 36], [day(5, 31), 'J-105', 'Overhead', 'Van and tools', 1, 800],
    [day(5, 12), 'J-106', 'Materials', 'Suite and tiles', 1, 3310], [day(5, 20), 'J-106', 'Subcontract', 'Plumber', 1, 1150], [day(5, 26), 'J-106', 'Labour', 'Strip out and tiling', 84, 36], [day(5, 31), 'J-106', 'Overhead', 'Van and skips', 1, 620],
  ]
  for (let r = K1; r <= K2; r++) {
    const [date, job, type, text, quantity, rate] = spent[r - K1] ?? []
    costs[`A${r}`] = input(date, DATE_IN)
    costs[`B${r}`] = input(job)
    costs[`C${r}`] = { f: `=IF(B${r}="","",XLOOKUP(B${r},Jobs!$A$${J1}:$A$${J2},Jobs!$B$${J1}:$B$${J2},"")&"")` }
    costs[`D${r}`] = input(type)
    costs[`E${r}`] = input(text)
    costs[`F${r}`] = input(quantity, { ...INPUT, ...NUM })
    costs[`G${r}`] = input(rate, ACC_IN)
    costs[`H${r}`] = { f: `=IF(OR(F${r}="",G${r}=""),"",ROUND(F${r}*G${r},2))`, s: { ...LABEL, ...ACC } }
    costs[`I${r}`] = { f: `=IF(H${r}="","",IF(B${r}="","No job",IF(D${r}="","No type","✓")))`, s: MIDDLE }
  }

  const cost = (c: string) => `Costs!$${c}$${K1}:$${c}$${K2}`
  const cells: Cells = {
    ...top('Job Costing', 'What each job has cost and will cost against its estimate, the margin left in it, and the work done but not yet billed.'),
    A4: { v: 'Allow over the estimate', s: LABEL }, C4: input(0.02, pctIn('0.0%')),
    A5: { v: 'A job is over budget when its forecast', s: NOTE }, A6: { v: 'cost passes the estimate by more than this.', s: NOTE },
  }
  const total = L + 2
  result(cells, 4, 'E', 'H', 'Forecast margin, all jobs', `=J${total}`, WHOLE, true)
  result(cells, 5, 'E', 'H', 'as a share of the price', `=K${total}`, PCT1)
  result(cells, 6, 'E', 'H', 'Margin in the estimates', `=IF(D${total}=0,"",1-E${total}/D${total})`, PCT1)
  result(cells, 4, 'J', 'M', 'Jobs over budget', `=COUNTIF(P${F}:P${L},"Over budget")`, {}, true)
  result(cells, 5, 'J', 'M', 'Work in progress to bill', `=SUMIF(O${F}:O${L},">0")`, WHOLE)
  result(cells, 6, 'J', 'M', 'Billed ahead of the work', `=-SUMIF(O${F}:O${L},"<0")`, WHOLE)
  result(cells, 7, 'E', 'H', 'Costs with no job or type', `=COUNTIF(${cost('I')},"No*")`)
  heads(cells, F - 1, ['Job no.', 'Job', 'Stage', '>Quoted price', '>Estimated cost', '>Cost to date', '>Still to come', '>Forecast cost', '>Over (under)', '>Forecast margin', '>Margin', '>Complete', '>Earned so far', '>Billed so far', '>Work in progress', '^Against budget'])
  for (let r = F; r <= L; r++) {
    const from = r - F + J1
    const guard = (f: string, s: IStyleData = WHOLE): Cell => ({ f: `=IF($A${r}="","",${f})`, s })
    for (const c of 'AB') cells[`${c}${r}`] = { f: `=IF(Jobs!${c}${from}="","",Jobs!${c}${from})` }
    cells[`C${r}`] = guard(`IF(F${r}=0,"Not started",IF(G${r}=0,"Finished","In progress"))`, {})
    cells[`D${r}`] = guard(`N(Jobs!C${from})`)
    cells[`E${r}`] = guard(`N(Jobs!H${from})`)
    cells[`F${r}`] = guard(`SUMIFS(${cost('H')},${cost('B')},$A${r})`)
    cells[`G${r}`] = guard(`MAX(0,Jobs!J${from})`)
    cells[`H${r}`] = guard(`F${r}+G${r}`, { ...LABEL, ...WHOLE })
    cells[`I${r}`] = guard(`H${r}-E${r}`)
    cells[`J${r}`] = guard(`D${r}-H${r}`, { ...LABEL, ...WHOLE })
    cells[`K${r}`] = guard(`IF(D${r}=0,"",J${r}/D${r})`, PCT1)
    // Cost to cost: the part of the final cost already spent.
    cells[`L${r}`] = guard(`IF(H${r}=0,0,F${r}/H${r})`, PCT)
    cells[`M${r}`] = guard(`ROUND(D${r}*L${r},0)`)
    cells[`N${r}`] = guard(`N(Jobs!I${from})`)
    cells[`O${r}`] = guard(`M${r}-N${r}`, { ...LABEL, ...WHOLE })
    cells[`P${r}`] = guard(`IF(H${r}>E${r}*(1+$C$4),"Over budget",IF(H${r}>E${r},"Close","✓ Within"))`, MIDDLE)
  }
  for (const c of 'ABCLP') cells[`${c}${total}`] = { s: TOTAL }
  cells[`A${total}`] = { v: 'Total', s: TOTAL }
  for (const c of 'DEFGHIJMNO') cells[`${c}${total}`] = { f: `=SUM(${c}${F}:${c}${L})`, s: { ...TOTAL, ...WHOLE } }
  cells[`K${total}`] = { f: `=IF(D${total}=0,"",J${total}/D${total})`, s: { ...TOTAL, ...PCT1 } }
  cells[`L${total}`] = { f: `=IF(H${total}=0,"",F${total}/H${total})`, s: { ...TOTAL, ...PCT } }

  const D1 = 31
  for (const c of 'ABCDEFG') cells[`${c}${D1 - 4}`] = { s: SECTION }
  cells[`A${D1 - 4}`] = { v: 'One job, by type of cost', s: SECTION }
  cells[`A${D1 - 3}`] = { v: 'Job no.', s: LABEL }
  cells[`B${D1 - 3}`] = input('J-104')
  cells[`C${D1 - 3}`] = { f: `=IF(B${D1 - 3}="","",XLOOKUP(B${D1 - 3},A${F}:A${L},B${F}:B${L},""))`, s: LABEL }
  heads(cells, D1 - 1, ['Type', '', '>Estimated', '>Cost to date', '>Left (over)', '>Used'])
  COST_TYPES.forEach((type, i) => {
    const r = D1 + i
    cells[`A${r}`] = type
    cells[`C${r}`] = { f: `=IF($B$${D1 - 3}="",0,SUMIFS(Jobs!$${'DEFG'[i]}$${J1}:$${'DEFG'[i]}$${J2},Jobs!$A$${J1}:$A$${J2},$B$${D1 - 3}))`, s: WHOLE }
    cells[`D${r}`] = { f: `=IF($B$${D1 - 3}="",0,SUMIFS(${cost('H')},${cost('B')},$B$${D1 - 3},${cost('D')},$A${r}))`, s: WHOLE }
    cells[`E${r}`] = { f: `=C${r}-D${r}`, s: { ...LABEL, ...WHOLE } }
    cells[`F${r}`] = { f: `=IF(C${r}=0,"",D${r}/C${r})`, s: PCT }
  })
  const sum = D1 + 5
  cells[`A${sum}`] = { v: 'Total', s: TOTAL }
  cells[`B${sum}`] = { s: TOTAL }
  for (const c of 'CDE') cells[`${c}${sum}`] = { f: `=SUM(${c}${D1}:${c}${D1 + 3})`, s: { ...TOTAL, ...WHOLE } }
  cells[`F${sum}`] = { f: `=IF(C${sum}=0,"",D${sum}/C${sum})`, s: { ...TOTAL, ...PCT } }
  cells[`A${sum + 2}`] = { v: 'Work in progress is what a job has earned (price × complete) less', s: NOTE }
  cells[`A${sum + 3}`] = { v: 'what you have billed; in brackets, you have billed ahead of the work.', s: NOTE }
  const widths: Record<number, number> = { 0: 90, 1: 160, 2: 110, 9: 125, 10: 85, 11: 90, 12: 115, 13: 110, 14: 130, 15: 130 }
  for (let c = 3; c <= 8; c++) widths[c] = 118
  return book('Job Costing', [
    sheet('summary', 'Summary', cells, widths, undefined, {
      lists: [[`B${D1 - 3}`, `=Jobs!$A$${J1}:$A$${J2}`]],
      formats: [
        textIs(`P${F}:P${L}`, 'Over budget', BAD), textIs(`P${F}:P${L}`, 'Close', WARN), textIs(`P${F}:P${L}`, '✓ Within', GOOD),
        formulaIs('M4', '=$M$4>0', BAD), formulaIs(`E${D1}:E${D1 + 3}`, `=$E${D1}<0`, BAD),
        formulaIs('H7', '=$H$7>0', BAD),
      ],
      drawings: [whole(chart('summary', 'jobs-cost', 'column', `B${F - 1}:B${F + 6}`, 'Estimated and forecast cost of each job', { at: 'I27', width: 700, height: 320 },
        'Clustered column chart of the estimated cost of each job beside the cost now forecast for it.', { headers: true, categories: true, also: [`E${F - 1}:E${F + 6}`, `H${F - 1}:H${F + 6}`] }), 30)],
    }),
    sheet('jobs', 'Jobs', jobs, { 0: 90, 1: 180, 2: 120, 3: 105, 4: 105, 5: 105, 6: 105, 7: 125, 8: 115, 9: 115 }, { rows: 5, columns: 0 }, {}),
    sheet('costs', 'Costs', costs, { 0: 105, 1: 90, 2: 160, 3: 135, 4: 220, 5: 95, 6: 115, 7: 115, 8: 90 }, { rows: 5, columns: 0 }, {
      lists: [[`B${K1}:B${K2}`, `=Jobs!$A$${J1}:$A$${J2}`], [`D${K1}:D${K2}`, COST_TYPES]],
      formats: [formulaIs(`I${K1}:I${K2}`, `=LEFT($I${K1},2)="No"`, BAD)],
    }),
  ])
}

export const ACCOUNTING_TEMPLATES: GeneralTemplate[] = [
  { id: 'general-ledger', title: 'General ledger and trial balance', description: 'A chart of accounts, a journal that checks each entry balances, any account\'s ledger, and the trial balance.', build: generalLedger },
  { id: 'financial-statements', title: 'Financial statements', description: 'Income statement, balance sheet and cash flow statement from one trial balance, this year against last.', build: financialStatements },
  { id: 'bank-reconciliation', title: 'Bank reconciliation', description: 'Matches your books to the bank statement and explains the difference: cheques, deposits and charges.', build: bankReconciliation },
  { id: 'receivables-aging', title: 'Accounts receivable aging', description: 'Unpaid invoices by customer and by days overdue, with an allowance for debts that may go bad.', build: receivablesAging },
  { id: 'payables-schedule', title: 'Accounts payable schedule', description: 'Bills by due date, early-payment discounts worth taking, and the total of the payment run you tick.', build: payablesSchedule },
  { id: 'depreciation-schedule', title: 'Depreciation schedule', description: 'One asset year by year under four depreciation methods side by side, with book values and a chart.', build: depreciationSchedule },
  { id: 'payroll', title: 'Payroll register', description: 'Hours, overtime, gross and net pay, deductions and employer cost on sample rates, with a payslip to print.', build: payroll },
  { id: 'sales-tax', title: 'Sales tax and VAT return', description: 'Sales and purchases with tax codes, from net or gross, and the tax to pay or reclaim each quarter.', build: salesTax },
  { id: 'petty-cash', title: 'Petty cash book', description: 'Receipts and payments with vouchers, a running balance, a cash count and the top-up you need.', build: pettyCash },
  { id: 'job-costing', title: 'Job costing', description: 'Labour, materials and other costs per job against the estimate, with margins, over-budget flags and work in progress.', build: jobCosting },
]
