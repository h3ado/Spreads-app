/**
 * The "Tutorial" template: hands-on lessons in functions and keyboard shortcuts. Each task has
 * a yellow cell to type into and a check cell that turns to "✓ Correct" when the answer is
 * right (a formula that gives the right result, with the asked-for function where one is named)
 * or shows a hint. The Start sheet counts the ticks. Shortcut drills check what the keys did
 * (filled cells, an AutoSum formula, today's date), and the Shortcut guide is built from the
 * app's own shortcut table, with the keys that work on a Mac here (macKeys). Pure.
 */
import type { IStyleData, IWorkbookData } from '@univerjs/presets'
import { macKeys, SHORTCUTS, type ShortcutEntry } from '../shortcuts'
import { book, DATE, HEAD, INPUT, sheet, SUB, TITLE, TOTAL, type Cell } from './sheet-builder'

const CORRECT = '✓ Correct'
const NOTE: IStyleData = { it: 1, cl: { rgb: '#595959' } }
const NUMBER: IStyleData = { bl: 1, cl: { rgb: '#1D6F42' }, ht: 2 }
const CHECK: IStyleData = { bl: 1, cl: { rgb: '#1D6F42' } }
const SECTION: IStyleData = { bl: 1, fs: 12, cl: { rgb: '#1D6F42' }, bd: { b: { s: 1, cl: { rgb: '#1D6F42' } } } }
const ANSWER: IStyleData = { ...INPUT, bd: { t: { s: 1, cl: { rgb: '#BF9000' } }, b: { s: 1, cl: { rgb: '#BF9000' } }, l: { s: 1, cl: { rgb: '#BF9000' } }, r: { s: 1, cl: { rgb: '#BF9000' } } } }

/** A string literal inside a formula ("" for each "). */
const str = (text: string) => `"${text.replace(/"/g, '""')}"`

/** One lesson task: the instruction, the right result (a formula expression), a hint, and optionally a function it must use. */
interface Task {
  task: string
  expected: string
  hint: string
  uses?: string
  /** Compare text exactly (case matters): for the case-changing lessons. */
  exact?: boolean
  format?: string
}

/**
 * The check for the answer in `cell`: empty until something is typed, then a nudge to start with
 * = (a typed result does not count), a nudge to use the named function, or the right/wrong result.
 */
function check(cell: string, t: Task): string {
  const right = t.exact ? `EXACT(${cell},${t.expected})` : `IF(ISNUMBER(${t.expected}),AND(ISNUMBER(${cell}),ABS(${cell}-(${t.expected}))<0.005),${cell}=${t.expected})`
  const uses = t.uses ? `IF(NOT(ISNUMBER(SEARCH(${str(t.uses + '(')},FORMULATEXT(${cell})))),${str(`✗ Use ${t.uses} in your formula`)},` : ''
  return `=IF(${cell}="","",IF(NOT(ISFORMULA(${cell})),${str('✗ Start with = so it is a formula')},${uses}IF(IFERROR(${right},FALSE),${str(CORRECT)},${str(`✗ Not yet. Hint: ${t.hint}`)}))${t.uses ? ')' : ''})`
}

const LESSON_WIDTHS = { 0: 36, 1: 540, 2: 170, 3: 340, 4: 24, 5: 110, 6: 140, 7: 90 }

/** A lesson sheet: tasks in A:D from row 5, the data they use in F:H from row 4. */
function lesson(id: string, name: string, title: string, sub: string, dataHeader: string[], data: Array<Array<string | number | { v: number; s: IStyleData }>>, tasks: Task[]) {
  const cells: Record<string, Cell> = {
    A1: { v: title, s: TITLE },
    A2: { v: sub, s: SUB },
    A4: { v: '#', s: HEAD }, B4: { v: 'Task', s: HEAD }, C4: { v: 'Your answer', s: HEAD }, D4: { v: 'Check', s: HEAD },
  }
  dataHeader.forEach((h, i) => (cells[`${'FGH'[i]}4`] = { v: h, s: HEAD }))
  data.forEach((row, r) => row.forEach((value, c) => {
    const at = `${'FGH'[c]}${5 + r}`
    cells[at] = typeof value === 'object' ? value : { v: value }
  }))
  tasks.forEach((t, i) => {
    const r = 5 + i
    cells[`A${r}`] = { v: i + 1, s: NUMBER }
    cells[`B${r}`] = t.task
    cells[`C${r}`] = { s: t.format ? { ...ANSWER, n: { pattern: t.format } } : ANSWER }
    cells[`D${r}`] = { f: check(`C${r}`, t), s: CHECK }
  })
  cells[`B${6 + tasks.length}`] = { v: 'Change the data on the right and your answers update; the checks follow the data too.', s: NOTE }
  return sheet(id, name, cells, LESSON_WIDTHS, { rows: 4, columns: 0 })
}

function formulas() {
  return lesson('tut-formulas', '1 Formulas', 'Lesson 1: Formulas', 'Every formula starts with =. Click a yellow cell, type the formula, press Return.', ['Item', 'Amount'], [
    ['Coffee', 3.5], ['Lunch', 12], ['Book', 18], ['Taxi', 22.5], ['Snacks', 6],
  ], [
    { task: 'Add the first two amounts: Coffee plus Lunch.', expected: 'G5+G6', hint: 'type =G5+G6' },
    { task: 'Multiply Lunch by 5 (a week of lunches).', expected: 'G6*5', hint: 'type =G6*5' },
    { task: 'Total all five amounts with SUM.', expected: 'SUM(G5:G9)', hint: 'type =SUM(G5:G9)', uses: 'SUM' },
    { task: 'Find the average amount with AVERAGE.', expected: 'AVERAGE(G5:G9)', hint: 'type =AVERAGE(G5:G9)', uses: 'AVERAGE' },
    { task: 'Find the largest amount with MAX.', expected: 'MAX(G5:G9)', hint: 'type =MAX(G5:G9)', uses: 'MAX' },
    { task: 'Count how many amounts there are with COUNT.', expected: 'COUNT(G5:G9)', hint: 'type =COUNT(G5:G9)', uses: 'COUNT' },
    { task: 'Round the average to a whole number: put AVERAGE inside ROUND(…, 0).', expected: 'ROUND(AVERAGE(G5:G9),0)', hint: 'type =ROUND(AVERAGE(G5:G9),0)', uses: 'ROUND' },
    { task: 'What share of the total is Taxi? Divide it by the SUM of all amounts.', expected: 'G8/SUM(G5:G9)', hint: 'type =G8/SUM(G5:G9)', format: '0.0%' },
    { task: 'Total only the amounts over 10, with SUMIF.', expected: 'SUMIF(G5:G9,">10")', hint: 'type =SUMIF(G5:G9,">10")', uses: 'SUMIF' },
  ])
}

function logic() {
  return lesson('tut-logic', '2 Logic & Lookup', 'Lesson 2: Logic & Lookup', 'Make decisions with IF, count with conditions, and look things up in a table.', ['Name', 'Team', 'Score'], [
    ['Maya', 'Sales', 92], ['Leo', 'Ops', 67], ['Ava', 'Sales', 78], ['Noah', 'Ops', 85], ['Liam', 'Sales', 59],
  ], [
    { task: 'Did Maya pass? Use IF: "Pass" when her score is 70 or more, otherwise "Fail".', expected: 'IF(H5>=70,"Pass","Fail")', hint: 'type =IF(H5>=70,"Pass","Fail")', uses: 'IF' },
    { task: 'How many people scored 80 or more? Use COUNTIF.', expected: 'COUNTIF(H5:H9,">=80")', hint: 'type =COUNTIF(H5:H9,">=80")', uses: 'COUNTIF' },
    { task: 'What is the lowest score? Use MIN.', expected: 'MIN(H5:H9)', hint: 'type =MIN(H5:H9)', uses: 'MIN' },
    { task: 'Average score of the Sales team, with AVERAGEIF.', expected: 'AVERAGEIF(G5:G9,"Sales",H5:H9)', hint: 'type =AVERAGEIF(G5:G9,"Sales",H5:H9)', uses: 'AVERAGEIF' },
    { task: 'Find Noah\'s score with XLOOKUP.', expected: 'XLOOKUP("Noah",F5:F9,H5:H9)', hint: 'type =XLOOKUP("Noah",F5:F9,H5:H9)', uses: 'XLOOKUP' },
    { task: 'Which team is Ava on? Use XLOOKUP (or VLOOKUP).', expected: 'XLOOKUP("Ava",F5:F9,G5:G9)', hint: 'type =XLOOKUP("Ava",F5:F9,G5:G9)', uses: 'LOOKUP' },
    { task: 'Look up Zoe, who is not in the table, and show "None" instead of an error: put it inside IFERROR.', expected: '"None"', hint: 'type =IFERROR(XLOOKUP("Zoe",F5:F9,H5:H9),"None")', uses: 'IFERROR' },
    { task: 'Who has the top score? Use INDEX and MATCH with MAX.', expected: 'INDEX(F5:F9,MATCH(MAX(H5:H9),H5:H9,0))', hint: 'type =INDEX(F5:F9,MATCH(MAX(H5:H9),H5:H9,0))', uses: 'MATCH' },
  ])
}

/** Day serial numbers: 2026-01-01 is 46023. */
const JULY_4 = 46023 + 184
const MARCH_1 = 46023 + 59

function textDates() {
  return lesson('tut-text', '3 Text & Dates', 'Lesson 3: Text & Dates', 'Clean up and combine text; a date is a number of days, so you can add to it and subtract.', ['Item', 'Value'], [
    ['Messy name', '  ada LOVELACE  '], ['Email', 'ada@example.com'], ['First name', 'Grace'], ['Last name', 'Hopper'],
    ['Date', { v: JULY_4, s: { n: { pattern: DATE } } }], ['Start date', { v: MARCH_1, s: { n: { pattern: DATE } } }],
  ], [
    { task: 'Tidy the messy name: TRIM the spaces, then PROPER for capitals.', expected: 'PROPER(TRIM(G5))', hint: 'type =PROPER(TRIM(G5))', uses: 'PROPER', exact: true },
    { task: 'Join the first and last name with a space between, using &.', expected: 'G7&" "&G8', hint: 'type =G7&" "&G8', exact: true },
    { task: 'How many characters are in the email? Use LEN.', expected: 'LEN(G6)', hint: 'type =LEN(G6)', uses: 'LEN' },
    { task: 'The part of the email before the @: LEFT with FIND.', expected: 'LEFT(G6,FIND("@",G6)-1)', hint: 'type =LEFT(G6,FIND("@",G6)-1)', uses: 'LEFT' },
    { task: 'The email in capitals, with UPPER.', expected: 'UPPER(G6)', hint: 'type =UPPER(G6)', uses: 'UPPER', exact: true },
    { task: 'Which day of the week is the date? Use TEXT(date, "dddd").', expected: 'TEXT(G9,"dddd")', hint: 'type =TEXT(G9,"dddd")', uses: 'TEXT' },
    { task: 'The date 3 months after the start date, with EDATE.', expected: 'EDATE(G10,3)', hint: 'type =EDATE(G10,3)', uses: 'EDATE', format: DATE },
    { task: 'How many days from the start date to the date? Subtract one from the other.', expected: 'G9-G10', hint: 'type =G9-G10' },
    { task: 'The year of the date, with YEAR.', expected: 'YEAR(G9)', hint: 'type =YEAR(G9)', uses: 'YEAR' },
  ])
}

/** An entry of the app's shortcut table by its action, as "Windows (Mac: …)". */
function keys(action: string): string {
  const entry = SHORTCUTS.find((e) => e.action === action)
  if (!entry) throw new Error(`No shortcut for "${action}"`)
  return `${entry.keys.replace(/ \((not )?editing\)/, '')} (Mac: ${macKeys(entry)})`
}

function drills() {
  const cells: Record<string, Cell> = {
    A1: { v: 'Lesson 4: Shortcut Drills', s: TITLE },
    A2: { v: 'Do what each task says with the keyboard; the check turns green when the cells hold the result.', s: SUB },
    A4: { v: '#', s: HEAD }, B4: { v: 'Task', s: HEAD }, C4: { v: 'Practice cells', s: HEAD }, D4: { v: '', s: HEAD }, E4: { v: '', s: HEAD }, F4: { v: '', s: HEAD }, G4: { v: 'Check', s: HEAD },
  }
  const ok = (cond: string, started: string, hint: string) => ({ f: `=IF(${started},IF(${cond},${str(CORRECT)},${str(`✗ Not yet: ${hint}`)}),"")`, s: CHECK })
  let n = 0
  const task = (row: number, text: string) => {
    n++
    cells[`A${row}`] = { v: n, s: NUMBER }
    cells[`B${row}`] = text
  }
  // 1 Fill down
  task(5, `Fill down: select C5:C9, then press ${keys('Fill down')}.`)
  cells.C5 = { v: 'Copy me', s: { bl: 1 } }
  for (let r = 6; r <= 9; r++) cells[`C${r}`] = { s: INPUT }
  cells.G5 = ok('COUNTIF(C6:C9,C5)=4', 'COUNTA(C6:C9)>0', 'C6:C9 should all say Copy me')
  // 2 Fill right
  task(11, `Fill right: select C11:F11, then press ${keys('Fill right')}.`)
  cells.C11 = { v: 42, s: { bl: 1 } }
  for (const c of 'DEF') cells[`${c}11`] = { s: INPUT }
  cells.G11 = ok('COUNTIF(D11:F11,C11)=3', 'COUNTA(D11:F11)>0', 'D11:F11 should all be 42')
  // 3 AutoSum
  task(13, `AutoSum: select C18 (under the numbers), press ${keys('AutoSum')}, then Return.`)
  ;[10, 20, 30, 40, 50].forEach((v, i) => (cells[`C${13 + i}`] = { v }))
  cells.C18 = { s: { ...INPUT, bl: 1 } }
  cells.G13 = ok('AND(ISFORMULA(C18),C18=SUM(C13:C17))', 'C18<>""', 'C18 should hold =SUM(C13:C17)')
  // 4 Today's date
  task(20, `Today's date: select C20, press ${keys("Insert today's date")}, then Return.`)
  cells.C20 = { s: { ...INPUT, n: { pattern: DATE } } }
  cells.G20 = ok('C20=TODAY()', 'C20<>""', "C20 should hold today's date")
  // 5 Copy the value from above
  task(22, `Copy the value from above: select C23, press ${keys('Copy the value from the cell above')}, then Return.`)
  cells.C22 = { v: 'Hello', s: { bl: 1 } }
  cells.C23 = { s: INPUT }
  cells.G22 = ok('AND(C23=C22,NOT(ISFORMULA(C23)))', 'C23<>""', 'C23 should say Hello')
  // 6 Copy the formula from above
  task(25, `Copy the formula from above: select C26, press ${keys('Copy the formula from the cell above')}, then Return.`)
  cells.C25 = { f: '=C13*2', s: { bl: 1 } }
  cells.C26 = { s: INPUT }
  cells.G25 = ok('AND(ISFORMULA(C26),FORMULATEXT(C26)=FORMULATEXT(C25))', 'C26<>""', 'C26 should hold =C13*2')
  // 7 Absolute reference
  task(28, `Lock a reference: in C28 type =C13, press ${keys('Cycle absolute/relative references')} while still typing, then Return.`)
  cells.C28 = { s: INPUT }
  cells.G28 = ok('AND(ISFORMULA(C28),ISNUMBER(SEARCH("$C$13",FORMULATEXT(C28))))', 'C28<>""', 'the formula should read =$C$13')
  // Not checkable from a cell: a list to try.
  cells.B31 = { v: 'Try these too (nothing to check, just watch what happens)', s: SECTION }
  const tryThese: Array<[string, string]> = [
    ['Bold', 'Make the selected cells bold'], ['Undo', 'Undo what you just did'], ['Redo', 'Redo it'],
    ['Show formulas', 'Show every formula instead of its result; press again to go back'], ['Go To', 'Jump to a cell by typing its address'],
    ['Find', 'Find text on the sheet'], ['Percent format', 'Show the selected numbers as percentages'],
    ['Select the entire column', 'Select the whole column'], ['Insert new sheet', 'Add a sheet'], ['Command palette', 'Search every command by name'],
  ]
  tryThese.forEach(([action, what], i) => {
    const entry = SHORTCUTS.find((e) => e.action === action)!
    cells[`B${32 + i}`] = what
    cells[`C${32 + i}`] = { v: entry.keys, s: { bl: 1 } }
    cells[`E${32 + i}`] = { v: `Mac: ${macKeys(entry)}`, s: { bl: 1 } }
  })
  cells[`B${33 + tryThese.length}`] = { v: 'On a Mac laptop, hold Fn to use F1–F12.', s: NOTE }
  return sheet('tut-drills', '4 Shortcut Drills', cells, { 0: 36, 1: 600, 2: 110, 3: 70, 4: 70, 5: 70, 6: 300 }, { rows: 4, columns: 0 })
}

/** Every shortcut that works here, by category, from the app's own table. */
function guide() {
  const cells: Record<string, Cell> = {
    A1: { v: 'Shortcut Guide', s: TITLE },
    A2: { v: 'The keyboard shortcuts that work in Spreads, Windows and Mac. Press F1 (or Ctrl+Shift+P, ⌘⇧P on a Mac) to search every command.', s: SUB },
    A4: { v: 'Action', s: HEAD }, B4: { v: 'Windows', s: HEAD }, C4: { v: 'Mac', s: HEAD },
  }
  const usable = (e: ShortcutEntry) => !e.browser && !e.taken
  let r = 4
  for (const category of [...new Set(SHORTCUTS.map((e) => e.category))]) {
    r += 2
    cells[`A${r}`] = { v: category, s: SECTION }
    for (const entry of SHORTCUTS.filter((e) => e.category === category && usable(e))) {
      r++
      cells[`A${r}`] = entry.action
      cells[`B${r}`] = { v: entry.keys, s: { bl: 1 } }
      cells[`C${r}`] = { v: macKeys(entry), s: { bl: 1 } }
    }
  }
  cells[`A${r + 2}`] = { v: 'On a Mac laptop, hold Fn to use F1–F12. Keys your browser keeps for itself (new window, close tab) are left out.', s: NOTE }
  return sheet('tut-guide', 'Shortcut Guide', cells, { 0: 340, 1: 170, 2: 150 }, { rows: 4, columns: 0 })
}

function start(lessons: Array<[sheet: string, range: string, tasks: number, what: string]>) {
  const cells: Record<string, Cell> = {
    A1: { v: 'Spreadsheet Tutorial', s: TITLE },
    A2: { v: 'Learn functions and shortcuts by doing them. About 30 minutes, at your own pace.', s: SUB },
    A4: { v: 'How it works', s: SECTION },
    A5: '1. Each lesson is a sheet (the tabs at the bottom). Read a task, then click its yellow cell.',
    A6: '2. Type your answer as a formula, starting with =, and press Return.',
    A7: `3. The Check column says ${CORRECT} when it is right, or gives a hint when it is not.`,
    A8: '4. Your progress below updates as you go. Start with Lesson 1.',
    A10: { v: 'Lesson', s: HEAD }, B10: { v: 'What you learn', s: HEAD }, C10: { v: 'Done', s: HEAD }, D10: { v: 'Of', s: HEAD }, E10: { v: 'Progress', s: HEAD },
  }
  lessons.forEach(([name, range, tasks, what], i) => {
    const r = 11 + i
    cells[`A${r}`] = { v: name, s: { bl: 1, cl: { rgb: '#1D6F42' } } }
    cells[`B${r}`] = what
    cells[`C${r}`] = { f: `=COUNTIF('${name}'!${range},${str(CORRECT)})`, s: { ht: 2 } }
    cells[`D${r}`] = { v: tasks, s: { ht: 2 } }
    cells[`E${r}`] = { f: `=REPT("█",ROUND(C${r}/D${r}*10,0))&REPT("░",10-ROUND(C${r}/D${r}*10,0))`, s: { cl: { rgb: '#1D6F42' } } }
  })
  const last = 10 + lessons.length
  const total = last + 2
  cells[`A${total}`] = { v: 'All lessons', s: TOTAL }
  cells[`B${total}`] = { s: TOTAL }
  cells[`C${total}`] = { f: `=SUM(C11:C${last})`, s: { ...TOTAL, ht: 2 } }
  cells[`D${total}`] = { f: `=SUM(D11:D${last})`, s: { ...TOTAL, ht: 2 } }
  cells[`E${total}`] = { f: `=IF(C${total}=D${total},"🎉 All done!",TEXT(C${total}/D${total},"0%")&" done")`, s: TOTAL }
  cells[`A${total + 2}`] = { v: 'Then keep the Shortcut Guide sheet handy: every shortcut that works in Spreads, for Windows and Mac.', s: SUB }
  return sheet('tut-start', 'Start Here', cells, { 0: 190, 1: 500, 2: 60, 3: 50, 4: 150 })
}

export function tutorial(): Partial<IWorkbookData> {
  const lessons: Array<[string, string, number, string]> = [
    ['1 Formulas', 'D5:D13', 9, 'Arithmetic, SUM, AVERAGE, MAX, COUNT, ROUND, SUMIF'],
    ['2 Logic & Lookup', 'D5:D12', 8, 'IF, COUNTIF, AVERAGEIF, XLOOKUP, IFERROR, INDEX and MATCH'],
    ['3 Text & Dates', 'D5:D13', 9, 'TRIM, PROPER, &, LEN, LEFT and FIND, TEXT, EDATE, YEAR'],
    ['4 Shortcut Drills', 'G5:G28', 7, 'Fill down and right, AutoSum, today\'s date, copy from above, F4'],
  ]
  return book('Tutorial', [start(lessons), formulas(), logic(), textDates(), drills(), guide()])
}
