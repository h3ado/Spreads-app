/**
 * Calculator templates (gallery group "Calculators"): small tools where you change a few
 * yellow cells and read the answer. Compound interest, loan comparison, tip and bill splitter,
 * unit converter, date calculator, percentage calculator. Pure.
 */
import type { IWorkbookData } from '@univerjs/presets'
import type { GeneralTemplate } from './general'
import {
  book, type Cell, DATE, dateIn, dateOut, formulaIs, GOOD, HEAD, header, INPUT, JAN1, KPI, LABEL, money, NOTE, NUM, PCT1, pctIn, SECTION, sheet, SUB, textIs, TITLE, TOTAL,
} from './sheet-builder'
import { chart } from './template-charts'

function compound(): Partial<IWorkbookData> {
  const ID = 'compound'
  const cells: Record<string, Cell> = {
    A1: { v: 'Compound Interest', s: TITLE },
    A2: { v: 'How savings grow when the interest earns interest too. Change the yellow cells.', s: SUB },
    A4: { v: 'Starting amount', s: LABEL }, B4: { v: 5000, s: money(INPUT) },
    A5: { v: 'Added every month', s: LABEL }, B5: { v: 300, s: money(INPUT) },
    A6: { v: 'Yearly return', s: LABEL }, B6: { v: 0.06, s: pctIn('0.0%') },
    A7: { v: 'Years (up to 40)', s: LABEL }, B7: { v: 20, s: INPUT },
    A8: { v: 'Inflation, for today\'s money', s: LABEL }, B8: { v: 0.025, s: pctIn('0.0%') },
    A10: { v: 'Balance at the end', s: KPI }, B10: { f: '=FV(B6/12,B7*12,-B5,-B4)', s: money(KPI) },
    A11: { v: 'You paid in', s: LABEL }, B11: { f: '=B4+B5*12*B7', s: money() },
    A12: { v: 'Interest earned', s: LABEL }, B12: { f: '=B10-B11', s: money() },
    A13: { v: 'Interest as a share of the balance', s: LABEL }, B13: { f: '=IF(B10=0,0,B12/B10)', s: PCT1 },
    A14: { v: 'Worth in today\'s money', s: LABEL }, B14: { f: '=B10/(1+B8)^B7', s: money() },
  }
  header(cells, 16, ['Year', 'Paid in', 'Interest', 'Balance'])
  for (let year = 1; year <= 40; year++) {
    const r = 16 + year
    cells[`A${r}`] = year
    cells[`B${r}`] = { f: `=$B$4+$B$5*12*A${r}`, s: money() }
    cells[`C${r}`] = { f: `=D${r}-B${r}`, s: money() }
    cells[`D${r}`] = { f: `=FV($B$6/12,A${r}*12,-$B$5,-$B$4)`, s: money() }
  }
  return book('Compound Interest', [sheet(ID, 'Compound interest', cells, { 0: 250, 1: 130, 2: 120, 3: 130, 4: 24 }, undefined, {
    numbers: [['B7', 1, 40]],
    // The row of the year you chose.
    formats: [formulaIs('A17:D56', '=$A17=$B$7', GOOD)],
    drawings: [chart(ID, 'compound-chart', 'column', 'A16:C56', 'What you paid in, and the interest on top', { at: 'F4', width: 560, height: 340 },
      'Stacked column chart of the money paid in and the interest earned, year by year for 40 years.', { subtype: 'stacked', headers: true, categories: true })],
  })])
}

function loanCompare(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { v: 'Loan Comparison', s: TITLE },
    A2: { v: 'Put up to three offers side by side: the payment, what each really costs, and which is cheapest.', s: SUB },
    A4: { v: 'Lender', s: HEAD },
    A5: { v: 'Amount borrowed', s: LABEL },
    A6: { v: 'Yearly interest rate', s: LABEL },
    A7: { v: 'Years', s: LABEL },
    A8: { v: 'Fee to set it up', s: LABEL },
    A9: { v: 'Fee every month', s: LABEL },
    A11: { v: 'Monthly payment', s: KPI },
    A12: { v: 'Number of payments', s: LABEL },
    A13: { v: 'Total you pay', s: LABEL },
    A14: { v: 'Cost of borrowing', s: LABEL },
    A15: { v: 'of which interest', s: NOTE },
    A16: { v: 'of which fees', s: NOTE },
    A17: { v: 'True yearly cost, fees included', s: LABEL },
    A19: { v: 'Cheapest overall', s: LABEL },
    A20: { v: 'Lowest monthly payment', s: LABEL },
    A22: { v: 'If rates rise by', s: LABEL }, B22: { v: 0.01, s: pctIn('0.0%') },
    A23: { v: 'the monthly payment becomes', s: NOTE },
  }
  const offers: Array<[string, number, number, number, number, number]> = [['Bank loan', 20000, 0.069, 5, 0, 0], ['Credit union', 20000, 0.064, 4, 150, 5], ['Dealer finance', 20000, 0.049, 5, 600, 0]]
  offers.forEach(([name, amount, rate, years, setup, monthly], i) => {
    const c = 'BCD'[i]
    cells[`${c}4`] = { v: name, s: { ...INPUT, bl: 1 } }
    cells[`${c}5`] = { v: amount, s: money(INPUT) }
    cells[`${c}6`] = { v: rate, s: pctIn('0.00%') }
    cells[`${c}7`] = { v: years, s: INPUT }
    cells[`${c}8`] = { v: setup, s: money(INPUT) }
    cells[`${c}9`] = { v: monthly, s: money(INPUT) }
    cells[`${c}11`] = { f: `=PMT(${c}6/12,${c}7*12,-${c}5)+${c}9`, s: money(KPI) }
    cells[`${c}12`] = { f: `=${c}7*12` }
    cells[`${c}13`] = { f: `=${c}11*${c}12+${c}8`, s: money() }
    cells[`${c}14`] = { f: `=${c}13-${c}5`, s: money(LABEL) }
    cells[`${c}15`] = { f: `=PMT(${c}6/12,${c}7*12,-${c}5)*${c}12-${c}5`, s: money() }
    cells[`${c}16`] = { f: `=${c}8+${c}9*${c}12`, s: money() }
    cells[`${c}17`] = { f: `=IFERROR(RATE(${c}12,-${c}11,${c}5-${c}8)*12,"")`, s: { n: { pattern: '0.00%' } } }
    cells[`${c}19`] = { f: `=IF(${c}14=MIN($B$14:$D$14),"✓ Cheapest","")`, s: LABEL }
    cells[`${c}20`] = { f: `=IF(${c}11=MIN($B$11:$D$11),"✓ Lowest","")`, s: LABEL }
    cells[`${c}23`] = { f: `=PMT((${c}6+$B$22)/12,${c}7*12,-${c}5)+${c}9`, s: money() }
  })
  return book('Loan Comparison', [sheet('loan-compare', 'Loans', cells, { 0: 260, 1: 140, 2: 140, 3: 140 }, undefined, {
    formats: [textIs('B19:D19', '✓ Cheapest', GOOD), textIs('B20:D20', '✓ Lowest', GOOD)],
  })])
}

function tip(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { v: 'Tip & Bill Splitter', s: TITLE },
    A2: { v: 'Work out the tip, split the bill evenly, or split it by what each person had.', s: SUB },
    A4: { v: 'Bill', s: LABEL }, B4: { v: 86.4, s: money(INPUT) },
    A5: { v: 'Tip', s: LABEL }, B5: { v: 0.18, s: pctIn('0.0%') },
    A6: { v: 'People', s: LABEL }, B6: { v: 4, s: INPUT },
    A7: { v: 'Round each share up to (0 = don\'t)', s: LABEL }, B7: { v: 0, s: money(INPUT) },
    A9: { v: 'Tip amount', s: LABEL }, B9: { f: '=B4*B5', s: money() },
    A10: { v: 'Total with tip', s: LABEL }, B10: { f: '=B4+B9', s: money() },
    A11: { v: 'Each person pays', s: KPI }, B11: { f: '=IF(B6<=0,"",IF(B7>0,CEILING(B10/B6,B7),ROUND(B10/B6,2)))', s: money(KPI) },
    A12: { v: 'Extra tip from rounding', s: LABEL }, B12: { f: '=IF(B11="","",B11*B6-B10)', s: money() },
  }
  header(cells, 14, ['Other tips', 'Tip amount', 'Total', 'Each'])
  ;[0.1, 0.125, 0.15, 0.18, 0.2, 0.25].forEach((rate, i) => {
    const r = 15 + i
    cells[`A${r}`] = { v: rate, s: { n: { pattern: '0.0%' }, ht: 1 } }
    cells[`B${r}`] = { f: `=$B$4*A${r}`, s: money() }
    cells[`C${r}`] = { f: `=$B$4+B${r}`, s: money() }
    cells[`D${r}`] = { f: `=IF($B$6<=0,"",C${r}/$B$6)`, s: money() }
  })
  header(cells, 23, ['Split by what each had', 'Their items', 'Their tip', 'They pay'])
  const people: Array<[string, number]> = [['Alex', 32.5], ['Sam', 18.9], ['Jo', 21], ['Kim', 14]]
  for (let i = 0; i < 6; i++) {
    const r = 24 + i
    const person = people[i]
    cells[`A${r}`] = person ? { v: person[0], s: INPUT } : { s: INPUT }
    cells[`B${r}`] = person ? { v: person[1], s: money(INPUT) } : { s: money(INPUT) }
    cells[`C${r}`] = { f: `=IF(B${r}="","",B${r}*$B$5)`, s: money() }
    cells[`D${r}`] = { f: `=IF(B${r}="","",B${r}+C${r})`, s: money() }
  }
  cells.A30 = { v: 'Total', s: TOTAL }
  for (const c of 'BCD') cells[`${c}30`] = { f: `=SUM(${c}24:${c}29)`, s: money(TOTAL) }
  cells.A31 = { f: '=IF(ABS(B30-B4)<0.005,"✓ The items add up to the bill","The items differ from the bill by "&TEXT(B30-B4,"0.00"))', s: NOTE }
  return book('Tip & Bill Splitter', [sheet('tip', 'Tip', cells, { 0: 260, 1: 120, 2: 120, 3: 120 })])
}

/** Units for the converter: the name people pick, Excel's CONVERT code, and what it measures. */
const UNITS: Array<[name: string, code: string, kind: string]> = [
  ['millimetres', 'mm', 'Length'], ['centimetres', 'cm', 'Length'], ['metres', 'm', 'Length'], ['kilometres', 'km', 'Length'],
  ['inches', 'in', 'Length'], ['feet', 'ft', 'Length'], ['yards', 'yd', 'Length'], ['miles', 'mi', 'Length'], ['nautical miles', 'Nmi', 'Length'],
  ['grams', 'g', 'Weight'], ['kilograms', 'kg', 'Weight'], ['ounces', 'ozm', 'Weight'], ['pounds', 'lbm', 'Weight'], ['stone', 'stone', 'Weight'],
  ['millilitres', 'ml', 'Volume'], ['litres', 'l', 'Volume'], ['teaspoons', 'tsp', 'Volume'], ['tablespoons', 'tbs', 'Volume'], ['fluid ounces (US)', 'oz', 'Volume'],
  ['cups (US)', 'cup', 'Volume'], ['pints (US)', 'pt', 'Volume'], ['pints (UK)', 'uk_pt', 'Volume'], ['gallons (US)', 'gal', 'Volume'], ['gallons (UK)', 'uk_gal', 'Volume'],
  ['Celsius', 'C', 'Temperature'], ['Fahrenheit', 'F', 'Temperature'], ['Kelvin', 'K', 'Temperature'],
  ['seconds', 'sec', 'Time'], ['minutes', 'mn', 'Time'], ['hours', 'hr', 'Time'], ['days', 'day', 'Time'], ['years', 'yr', 'Time'],
  ['km per hour', 'km/h', 'Speed'], ['miles per hour', 'mph', 'Speed'], ['metres per second', 'm/s', 'Speed'], ['knots', 'kn', 'Speed'],
  ['hectares', 'ha', 'Area'], ['acres', 'uk_acre', 'Area'],
  ['joules', 'J', 'Energy'], ['calories', 'cal', 'Energy'], ['kilowatt-hours', 'kWh', 'Energy'],
  ['watts', 'W', 'Power'], ['kilowatts', 'kW', 'Power'], ['horsepower', 'HP', 'Power'],
  ['bytes', 'byte', 'Data'], ['kilobytes', 'kbyte', 'Data'], ['megabytes', 'Mbyte', 'Data'], ['gigabytes', 'Gbyte', 'Data'],
]

function units(): Partial<IWorkbookData> {
  const last = 4 + UNITS.length + 6
  const names = `$F$5:$F$${last}`
  const codes = `$G$5:$G$${last}`
  // Six significant digits, so the General format shows 6.21371 and 68 (a digit pattern would show "68.").
  const convert = (r: number) => `=IF(OR(A${r}="",B${r}="",C${r}=""),"",IFERROR(LET(v,CONVERT(A${r},XLOOKUP(B${r},${names},${codes}),XLOOKUP(C${r},${names},${codes})),IF(v=0,0,ROUND(v,5-INT(LOG10(ABS(v)))))),"Pick two units of the same kind"))`
  const cells: Record<string, Cell> = {
    A1: { v: 'Unit Converter', s: TITLE },
    A2: { v: 'Type a value and pick two units of the same kind. Add units of your own to the table on the right.', s: SUB },
  }
  header(cells, 4, ['Value', 'From', 'To', 'Result'])
  header(cells, 4, ['Unit', 'Code', 'Measures'], 5)
  UNITS.forEach(([name, code, kind], i) => {
    cells[`F${5 + i}`] = { v: name, s: INPUT }
    cells[`G${5 + i}`] = { v: code, s: INPUT }
    cells[`H${5 + i}`] = kind
  })
  for (let r = 5 + UNITS.length; r <= last; r++) for (const c of 'FG') cells[`${c}${r}`] = { s: INPUT }
  cells[`F${last + 2}`] = { v: 'The codes are the ones Excel\'s CONVERT function uses.', s: NOTE }
  const row = (r: number, value: number, from: string, to: string, big = false) => {
    cells[`A${r}`] = { v: value, s: INPUT }
    cells[`B${r}`] = { v: from, s: INPUT }
    cells[`C${r}`] = { v: to, s: INPUT }
    cells[`D${r}`] = { f: convert(r), s: big ? KPI : LABEL }
  }
  row(5, 10, 'kilometres', 'miles', true)
  header(cells, 7, ['Handy ones', 'From', 'To', 'Result'])
  const handy: Array<[number, string, string]> = [
    [1, 'miles', 'kilometres'], [1, 'kilograms', 'pounds'], [1, 'pounds', 'kilograms'], [100, 'Fahrenheit', 'Celsius'], [20, 'Celsius', 'Fahrenheit'], [1, 'inches', 'centimetres'],
    [1, 'feet', 'metres'], [1, 'gallons (US)', 'litres'], [1, 'cups (US)', 'millilitres'], [1, 'ounces', 'grams'], [60, 'miles per hour', 'km per hour'], [1, 'hectares', 'acres'],
  ]
  handy.forEach(([value, from, to], i) => row(8 + i, value, from, to))
  for (let r = 8 + handy.length; r <= 23; r++) {
    for (const c of 'ABC') cells[`${c}${r}`] = { s: INPUT }
    cells[`D${r}`] = { f: convert(r), s: LABEL }
  }
  return book('Unit Converter', [sheet('units', 'Converter', cells, { 0: 110, 1: 180, 2: 180, 3: 240, 4: 24, 5: 180, 6: 80, 7: 110 }, undefined, {
    lists: [['B5:C5', `=${names}`], ['B8:C23', `=${names}`]],
  })])
}

function dates(): Partial<IWorkbookData> {
  const date = (s = {}) => ({ ...s, n: { pattern: DATE } })
  const cells: Record<string, Cell> = {
    A1: { v: 'Date Calculator', s: TITLE },
    A2: { v: 'Days between dates, adding to a date, ages and countdowns. Change the yellow cells.', s: SUB },

    A4: { v: 'Between two dates', s: SECTION },
    A5: { v: 'From', s: LABEL }, B5: { v: JAN1 + 14, s: dateIn },
    A6: { v: 'To', s: LABEL }, B6: { v: JAN1 + 272, s: dateIn },
    A7: { v: 'Days', s: LABEL }, B7: { f: '=B6-B5', s: NUM },
    A8: { v: 'Weeks and days', s: LABEL }, B8: { f: '=IF(B7<0,"To is before From",INT(B7/7)&" weeks, "&MOD(B7,7)&" days")' },
    A9: { v: 'Whole months', s: LABEL }, B9: { f: '=IFERROR(DATEDIF(B5,B6,"m"),"To is before From")' },
    A10: { v: 'Years, months, days', s: LABEL }, B10: { f: '=IFERROR(DATEDIF(B5,B6,"y")&" years, "&DATEDIF(B5,B6,"ym")&" months, "&DATEDIF(B5,B6,"md")&" days","To is before From")' },
    A11: { v: 'Working days (Monday to Friday)', s: LABEL }, B11: { f: '=NETWORKDAYS(B5,B6)', s: NUM },

    A13: { v: 'Add to a date', s: SECTION },
    A14: { v: 'Start', s: LABEL }, B14: { v: JAN1 + 59, s: dateIn },
    A15: { v: 'Days to add', s: LABEL }, B15: { v: 45, s: INPUT },
    A16: { v: 'gives', s: NOTE }, B16: { f: '=B14+B15', s: date(LABEL) },
    A17: { v: 'Months to add', s: LABEL }, B17: { v: 6, s: INPUT },
    A18: { v: 'gives', s: NOTE }, B18: { f: '=EDATE(B14,B17)', s: date(LABEL) },
    A19: { v: 'Working days to add', s: LABEL }, B19: { v: 10, s: INPUT },
    A20: { v: 'gives', s: NOTE }, B20: { f: '=WORKDAY(B14,B19)', s: date(LABEL) },

    A22: { v: 'About a date', s: SECTION },
    A23: { v: 'Date', s: LABEL }, B23: { v: JAN1 + 184, s: dateIn },
    A24: { v: 'Day of the week', s: LABEL }, B24: { f: '=TEXT(B23,"dddd")' },
    A25: { v: 'Week number (ISO)', s: LABEL }, B25: { f: '=ISOWEEKNUM(B23)' },
    A26: { v: 'Day of the year', s: LABEL }, B26: { f: '=B23-DATE(YEAR(B23),1,1)+1' },
    A27: { v: 'Days left in the year', s: LABEL }, B27: { f: '=DATE(YEAR(B23),12,31)-B23' },
    A28: { v: 'Quarter', s: LABEL }, B28: { f: '="Q"&ROUNDUP(MONTH(B23)/3,0)' },
    A29: { v: 'Leap year?', s: LABEL }, B29: { f: '=IF(MONTH(DATE(YEAR(B23),2,29))=2,"Yes","No")' },
    A30: { v: 'Last day of the month', s: LABEL }, B30: { f: '=EOMONTH(B23,0)', s: dateOut },

    A32: { v: 'Age and birthday', s: SECTION },
    A33: { v: 'Date of birth', s: LABEL }, B33: { v: 33010, s: dateIn },
    A34: { v: 'Age today', s: KPI }, B34: { f: '=DATEDIF(B33,TODAY(),"y")', s: KPI },
    A35: { v: 'Age in full', s: LABEL }, B35: { f: '=DATEDIF(B33,TODAY(),"y")&" years, "&DATEDIF(B33,TODAY(),"ym")&" months, "&DATEDIF(B33,TODAY(),"md")&" days"' },
    A36: { v: 'Born on a', s: LABEL }, B36: { f: '=TEXT(B33,"dddd")' },
    A37: { v: 'Next birthday', s: LABEL }, B37: { f: '=DATE(YEAR(TODAY())+IF(DATE(YEAR(TODAY()),MONTH(B33),DAY(B33))<TODAY(),1,0),MONTH(B33),DAY(B33))', s: dateOut },
    A38: { v: 'Days until then', s: LABEL }, B38: { f: '=B37-TODAY()' },
    A39: { v: 'Days alive', s: LABEL }, B39: { f: '=TODAY()-B33', s: NUM },

    A41: { v: 'Countdown', s: SECTION },
    A42: { v: 'Event', s: LABEL }, B42: { v: 'Summer holiday', s: INPUT },
    A43: { v: 'Date', s: LABEL }, B43: { f: '=TODAY()+75', s: dateIn },
    A44: { v: 'Days to go', s: KPI }, B44: { f: '=B43-TODAY()', s: KPI },
    A45: { v: 'Weeks and days', s: LABEL }, B45: { f: '=IF(B44<0,"It has passed",INT(B44/7)&" weeks, "&MOD(B44,7)&" days")' },
    A46: { v: 'Working days to go', s: LABEL }, B46: { f: '=IF(B44<=0,0,NETWORKDAYS(TODAY(),B43)-1)' },
  }
  // Everything in column B reads from the left, numbers and text alike.
  for (const [address, cell] of Object.entries(cells)) if (address.startsWith('B') && typeof cell === 'object') cell.s = { ...cell.s, ht: 1 }
  return book('Date Calculator', [sheet('dates', 'Dates', cells, { 0: 270, 1: 250 })])
}

function percent(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { v: 'Percentage Calculator', s: TITLE },
    A2: { v: 'The percentage sums people need most. Change the yellow numbers; each question rewrites itself.', s: SUB },
  }
  header(cells, 4, ['Question', 'First number', 'Second number', 'Answer', 'How it is worked out'])
  const pctOf = (cell: string) => `ROUND(${cell}*100,2)&"%"`
  type Kind = 'pct' | 'num'
  const rows: Array<[question: string, a: number, aKind: Kind, b: number, bKind: Kind, answer: string, answerKind: Kind | 'change', how: string]> = [
    [`="What is "&${pctOf('B5')}&" of "&C5&"?"`, 0.15, 'pct', 240, 'num', '=ROUND(B5*C5,2)', 'num', 'percent × number'],
    ['="What percent of "&C7&" is "&B7&"?"', 36, 'num', 240, 'num', '=IF(C7=0,"",B7/C7)', 'pct', 'part ÷ whole'],
    ['="Change from "&B9&" to "&C9', 80, 'num', 100, 'num', '=IF(B9=0,"",(C9-B9)/ABS(B9))', 'change', '(new − old) ÷ old'],
    [`=B11&" increased by "&${pctOf('C11')}`, 200, 'num', 0.15, 'pct', '=ROUND(B11*(1+C11),2)', 'num', 'number × (1 + percent)'],
    [`=B13&" decreased by "&${pctOf('C13')}`, 200, 'num', 0.15, 'pct', '=ROUND(B13*(1-C13),2)', 'num', 'number × (1 − percent)'],
    [`=B15&" is "&${pctOf('C15')}&" of what?"`, 36, 'num', 0.15, 'pct', '=IF(C15=0,"",ROUND(B15/C15,2))', 'num', 'part ÷ percent'],
    [`="Price before tax, when "&B17&" includes "&${pctOf('C17')}&" tax"`, 120, 'num', 0.2, 'pct', '=ROUND(B17/(1+C17),2)', 'num', 'price ÷ (1 + tax rate)'],
    ['="Discount when "&B19&" is reduced to "&C19', 80, 'num', 60, 'num', '=IF(B19=0,"",(B19-C19)/B19)', 'pct', '(was − now) ÷ was'],
    [`=${pctOf('B21')}&" a year for "&C21&" years adds up to"`, 0.05, 'pct', 10, 'num', '=(1+B21)^C21-1', 'pct', '(1 + percent) to the power of years, − 1'],
  ]
  rows.forEach(([question, a, aKind, b, bKind, answer, answerKind, how], i) => {
    const r = 5 + i * 2
    cells[`A${r}`] = { f: question }
    cells[`B${r}`] = { v: a, s: aKind === 'pct' ? pctIn('0.0%') : INPUT }
    cells[`C${r}`] = { v: b, s: bKind === 'pct' ? pctIn('0.0%') : INPUT }
    // Plain numbers are rounded in the formula and shown in General: a digit pattern would show "36.".
    cells[`D${r}`] = { f: answer, s: answerKind === 'num' ? KPI : { ...KPI, n: { pattern: answerKind === 'pct' ? '0.0%' : '+0.0%;-0.0%' } } }
    cells[`E${r}`] = { v: how, s: NOTE }
  })
  return book('Percentage Calculator', [sheet('percent', 'Percentages', cells, { 0: 360, 1: 120, 2: 130, 3: 130, 4: 300 })])
}

export const CALCULATOR_TEMPLATES: GeneralTemplate[] = [
  { id: 'compound', title: 'Compound interest', description: 'How savings grow with monthly deposits: final balance, interest earned and a year-by-year chart.', build: compound },
  { id: 'loan-compare', title: 'Loan comparison', description: 'Up to three loan offers side by side: payment, total cost with fees, and the cheapest.', build: loanCompare },
  { id: 'tip', title: 'Tip and bill splitter', description: 'Tip, total and each person\'s share, split evenly or by what each person had.', build: tip },
  { id: 'units', title: 'Unit converter', description: 'Length, weight, volume, temperature, speed and more, with a list you can add to.', build: units },
  { id: 'dates', title: 'Date calculator', description: 'Days and working days between dates, adding to a date, exact age, countdowns.', build: dates },
  { id: 'percent', title: 'Percentage calculator', description: 'Percent of a number, percent change, increases, discounts, tax and compound growth.', build: percent },
]
