/**
 * More templates for the gallery's School group, built in code with sheet-builder.ts. Pure.
 * (The grade book lives in everyday.ts.) Sample names, classes and marks are made up.
 */
import type { IWorkbookData } from '@univerjs/presets'
import type { GeneralTemplate } from './general'
import {
  BAD, book, type Cell, col, dataBar, dateIn, DONE, formulaIs, GOOD, HEAD, header, INPUT, JAN1, KPI, LABEL, NOTE, PCT, PCT1, pctIn, sheet, SUB, textIs, TIME, TITLE, WARN,
} from './sheet-builder'
import { chart } from './template-charts'

/** A sample date that stays near today: "=TODAY()+9" or "=TODAY()-3". Every sample uses a different offset, so no run of look-alike formulas forms. */
const fromToday = (days: number): string => (days === 0 ? '=TODAY()' : days < 0 ? `=TODAY()-${-days}` : `=TODAY()+${days}`)

// ---------------------------------------------------------------- Assignment tracker

function assignmentTracker(): Partial<IWorkbookData> {
  const ID = 'assignments'
  const FIRST = 10
  const LAST = 39
  const range = (c: string) => `${c}${FIRST}:${c}${LAST}`
  const fixed = (c: string) => `$${c}$${FIRST}:$${c}$${LAST}`
  const cells: Record<string, Cell> = {
    A1: { v: 'Assignment Tracker', s: TITLE },
    A2: { v: 'Everything you have to hand in, in one list. A due date turns amber when it is close and red once it has passed.', s: SUB },
    A4: { v: 'Still to do', s: KPI }, B4: { f: `=COUNTA(${range('A')})-COUNTIF(${range('E')},"Done")`, s: KPI },
    A5: { v: 'Due in the next 7 days', s: LABEL }, B5: { f: `=COUNTIFS(${range('D')},">="&TODAY(),${range('D')},"<="&TODAY()+7,${range('E')},"<>Done")` },
    A6: { v: 'Overdue', s: LABEL }, B6: { f: `=COUNTIFS(${range('D')},"<"&TODAY(),${range('E')},"<>Done",${range('A')},"<>")` },
    A7: { v: 'Hours of work left', s: LABEL }, B7: { f: `=SUMIFS(${range('G')},${range('E')},"<>Done")` },
  }
  header(cells, FIRST - 1, ['Assignment', 'Course', 'Type', 'Due', 'Status', 'Days left', 'Hours', 'Score', 'Notes'])
  // name, course, type, due in days from today, status, hours of work, score
  const rows: Array<[string, string, string, number, string, number, number?]> = [
    ['Problem set 4', 'Maths', 'Homework', -6, 'Done', 2, 0.9],
    ['Essay: causes of the war', 'History', 'Essay', -4, 'Done', 6, 0.82],
    ['Lab report: enzymes', 'Biology', 'Lab report', -1, 'In progress', 3],
    ['Read chapters 5 and 6', 'English', 'Reading', 1, 'In progress', 2],
    ['Problem set 5', 'Maths', 'Homework', 2, 'Not started', 2],
    ['Sorting program', 'Computing', 'Project', 5, 'In progress', 8],
    ['Vocabulary quiz', 'English', 'Quiz', 6, 'Not started', 1],
    ['Cell biology test', 'Biology', 'Test', 9, 'Not started', 5],
    ['Source analysis', 'History', 'Homework', 12, 'Not started', 3],
    ['Book review', 'English', 'Essay', 16, 'Not started', 5],
    ['Mid-term exam', 'Maths', 'Exam', 21, 'Not started', 10],
    ['Group presentation', 'Computing', 'Presentation', 27, 'Not started', 6],
  ]
  for (let i = 0; i <= LAST - FIRST; i++) {
    const r = FIRST + i
    const row = rows[i]
    cells[`A${r}`] = row ? { v: row[0], s: INPUT } : { s: INPUT }
    cells[`B${r}`] = row ? { v: row[1], s: INPUT } : { s: INPUT }
    cells[`C${r}`] = row ? { v: row[2], s: INPUT } : { s: INPUT }
    cells[`D${r}`] = row ? { f: fromToday(row[3]), s: dateIn } : { s: dateIn }
    cells[`E${r}`] = row ? { v: row[4], s: INPUT } : { s: INPUT }
    cells[`F${r}`] = { f: `=IF(OR(D${r}="",E${r}="Done"),"",D${r}-TODAY())` }
    cells[`G${r}`] = row ? { v: row[5], s: INPUT } : { s: INPUT }
    cells[`H${r}`] = row && row[6] !== undefined ? { v: row[6], s: pctIn() } : { s: pctIn() }
    cells[`I${r}`] = { s: INPUT }
  }
  // The courses: the list the Course dropdown offers, with what is open and done in each.
  header(cells, FIRST - 1, ['Course', 'To do', 'Done', 'Average score'], 10)
  const courses = ['Maths', 'English', 'Biology', 'History', 'Computing']
  for (let i = 0; i < 8; i++) {
    const r = FIRST + i
    cells[`K${r}`] = courses[i] ? { v: courses[i], s: INPUT } : { s: INPUT }
    cells[`L${r}`] = { f: `=IF(K${r}="","",COUNTIFS(${fixed('B')},K${r},${fixed('E')},"<>Done"))` }
    cells[`M${r}`] = { f: `=IF(K${r}="","",COUNTIFS(${fixed('B')},K${r},${fixed('E')},"Done"))` }
    cells[`N${r}`] = { f: `=IF(K${r}="","",IFERROR(AVERAGEIFS(${fixed('H')},${fixed('B')},K${r}),""))`, s: PCT }
  }
  cells[`K${FIRST + 9}`] = { v: 'Add a course to the list and it appears in the Course dropdown.', s: NOTE }
  return book('Assignment Tracker', [sheet(ID, 'Assignments', cells, { 0: 250, 1: 120, 2: 120, 3: 110, 4: 120, 5: 90, 6: 70, 7: 70, 8: 220, 9: 24, 10: 150, 11: 80, 12: 80, 13: 120 }, { rows: FIRST - 1, columns: 0 }, {
    lists: [
      [range('B'), `=$K$${FIRST}:$K$${FIRST + 7}`, false],
      [range('C'), ['Homework', 'Essay', 'Lab report', 'Reading', 'Project', 'Quiz', 'Test', 'Exam', 'Presentation'], false],
      [range('E'), ['Not started', 'In progress', 'Done']],
    ],
    formats: [
      formulaIs(`A${FIRST}:I${LAST}`, `=$E${FIRST}="Done"`, DONE),
      formulaIs(range('D'), `=AND($D${FIRST}<>"",$E${FIRST}<>"Done",$D${FIRST}<TODAY())`, BAD),
      formulaIs(range('D'), `=AND($D${FIRST}<>"",$E${FIRST}<>"Done",$D${FIRST}-TODAY()<=3)`, WARN),
    ],
    drawings: [chart(ID, 'assignments-by-course', 'column', `K${FIRST - 1}:M${FIRST + 7}`, 'Work by course: to do and done', { at: `K${FIRST + 11}`, width: 480, height: 280 },
      'Stacked column chart of the number of assignments still to do and done in each course.', { subtype: 'stacked', headers: true, categories: true })],
  })])
}

// ---------------------------------------------------------------- GPA calculator

function gpaCalculator(): Partial<IWorkbookData> {
  const ID = 'gpa'
  const two = { n: { pattern: '0.00' } }
  const one = { n: { pattern: '0.0' } }
  const cells: Record<string, Cell> = {
    A1: { v: 'GPA Calculator', s: TITLE },
    A2: { v: 'Pick a letter grade for each course. The sheet turns letters into grade points, then works out this term and your running GPA.', s: SUB },
    A4: { v: 'Credits earned before this term', s: LABEL }, B4: { v: 45, s: INPUT },
    A5: { v: 'GPA before this term', s: LABEL }, B5: { v: 3.2, s: { ...INPUT, ...two } },
    A6: { v: 'GPA you are aiming for', s: LABEL }, B6: { v: 3.4, s: { ...INPUT, ...two } },
    A7: { v: 'Credits you will take next term', s: LABEL }, B7: { v: 15, s: INPUT },

    G4: { v: 'GPA this term', s: KPI }, H4: { f: '=IF(H5=0,"",SUM(E11:E20)/H5)', s: { ...KPI, ...two } },
    G5: { v: 'Credits graded this term', s: LABEL }, H5: { f: '=SUMPRODUCT(B11:B20*ISNUMBER(D11:D20))' },
    G6: { v: 'Your GPA after this term', s: LABEL }, H6: { f: '=IF(B4+H5=0,"",(B4*B5+SUM(E11:E20))/(B4+H5))', s: two },
    G7: { v: 'Credits in total', s: LABEL }, H7: { f: '=B4+H5' },
    G8: { v: 'GPA needed next term to reach your aim', s: LABEL }, H8: { f: '=IF(OR(B7="",B7=0,H6=""),"",(B6*(H7+B7)-H6*H7)/B7)', s: two },
    G9: { v: 'Can you get there in one term?', s: LABEL }, H9: { f: '=IF(H8="","",IF(H8>MAX(K11:K21),"No: it is above the top grade",IF(H8<=0,"You are already there","Yes")))' },
  }
  header(cells, 10, ['Course', 'Credits', 'Grade', 'Points', 'Quality points'])
  const courses: Array<[string, number, string]> = [['Calculus II', 4, 'B+'], ['Physics I', 4, 'B'], ['World history', 3, 'A-'], ['English composition', 3, 'A'], ['Introduction to programming', 3, 'A'], ['Physics lab', 1, 'B+']]
  for (let i = 0; i < 10; i++) {
    const r = 11 + i
    const row = courses[i]
    cells[`A${r}`] = row ? { v: row[0], s: INPUT } : { s: INPUT }
    cells[`B${r}`] = row ? { v: row[1], s: INPUT } : { s: INPUT }
    cells[`C${r}`] = row ? { v: row[2], s: { ...INPUT, ht: 2 } } : { s: { ...INPUT, ht: 2 } }
    cells[`D${r}`] = { f: `=IF(C${r}="","",XLOOKUP(C${r},$J$11:$J$21,$K$11:$K$21,""))`, s: one }
    cells[`E${r}`] = { f: `=IF(OR(B${r}="",D${r}=""),"",B${r}*D${r})`, s: one }
  }
  // The scale is yours to change: other schools count an A+ or leave out the minus grades.
  header(cells, 10, ['Letter', 'Points'], 9)
  const scale: Array<[string, number]> = [['A', 4], ['A-', 3.7], ['B+', 3.3], ['B', 3], ['B-', 2.7], ['C+', 2.3], ['C', 2], ['C-', 1.7], ['D+', 1.3], ['D', 1], ['F', 0]]
  scale.forEach(([letter, points], i) => {
    cells[`J${11 + i}`] = { v: letter, s: { ...INPUT, ht: 2 } }
    cells[`K${11 + i}`] = { v: points, s: { ...INPUT, ...one } }
  })
  header(cells, 10, ['If this term were', 'Your GPA would be'], 12)
  for (let i = 0; i <= 8; i++) {
    const r = 11 + i
    cells[`M${r}`] = { v: 2 + i * 0.25, s: two }
    cells[`N${r}`] = { f: `=IF($H$5=0,"",($B$4*$B$5+M${r}*$H$5)/($B$4+$H$5))`, s: two }
  }
  cells.M21 = { v: 'Green rows reach the GPA you are aiming for.', s: NOTE }
  return book('GPA Calculator', [sheet(ID, 'GPA', cells, { 0: 240, 1: 80, 2: 80, 3: 80, 4: 120, 5: 24, 6: 300, 7: 110, 8: 24, 9: 70, 10: 70, 11: 24, 12: 140, 13: 150 }, undefined, {
    lists: [['C11:C20', '=$J$11:$J$21']],
    formats: [formulaIs('M11:N19', '=AND(ISNUMBER($N11),$N11>=$B$6)', GOOD)],
    drawings: [chart(ID, 'gpa-what-if', 'line', 'M10:N19', 'Your GPA after this term, by how the term goes', { at: 'G12', width: 400, height: 240 },
      'Line chart of the overall GPA after this term for term GPAs from 2.0 to 4.0.', { headers: true, categories: true })],
  })])
}

// ---------------------------------------------------------------- Final grade calculator

function finalGrade(): Partial<IWorkbookData> {
  const ID = 'final'
  const cells: Record<string, Cell> = {
    A1: { v: 'Final Grade Calculator', s: TITLE },
    A2: { v: 'Enter your marks so far and what each part is worth. See where you stand and what you need on the rest for each grade.', s: SUB },
    F5: { v: 'Where you stand', s: HEAD }, G5: { s: HEAD },
    F6: { v: 'Weight marked so far', s: LABEL }, G6: { f: '=SUMPRODUCT(B6:B13*ISNUMBER(C6:C13))', s: PCT },
    F7: { v: 'Your average on it', s: KPI }, G7: { f: '=IF(G6=0,"",G8/G6)', s: { ...KPI, n: { pattern: '0.0%' } } },
    F8: { v: 'Points banked, out of 100%', s: LABEL }, G8: { f: '=SUM(D6:D13)', s: PCT1 },
    F9: { v: 'Weight still to come', s: LABEL }, G9: { f: '=ROUND(1-G6,6)', s: PCT },
    A15: { v: 'Weights listed add up to', s: LABEL }, B15: { f: '=SUM(B6:B13)', s: { ...PCT, bl: 1 } },
    C15: { f: '=IF(ROUND(B15,6)>1,"More than 100%: check the weights",IF(ROUND(B15,6)=1,"Everything is listed","The other "&TEXT(1-B15,"0%")&" is the final exam"))', s: NOTE },
  }
  header(cells, 5, ['Part of the course', 'Weight', 'Your score', 'Points banked'])
  const parts: Array<[string, number, number]> = [['Homework', 0.15, 0.92], ['Quizzes', 0.15, 0.84], ['Lab reports', 0.1, 0.88], ['Mid-term exam', 0.25, 0.79], ['Project', 0.1, 0.9]]
  for (let i = 0; i < 8; i++) {
    const r = 6 + i
    const row = parts[i]
    cells[`A${r}`] = row ? { v: row[0], s: INPUT } : { s: INPUT }
    cells[`B${r}`] = row ? { v: row[1], s: pctIn() } : { s: pctIn() }
    cells[`C${r}`] = row ? { v: row[2], s: pctIn() } : { s: pctIn() }
    cells[`D${r}`] = { f: `=IF(OR(B${r}="",C${r}=""),"",B${r}*C${r})`, s: PCT1 }
  }
  header(cells, 12, ['To finish with', 'Cut-off', 'Needed on the rest', 'Verdict'], 5)
  const grades: Array<[string, number]> = [['A', 0.9], ['B', 0.8], ['C', 0.7], ['D', 0.6]]
  grades.forEach(([letter, cut], i) => {
    const r = 13 + i
    cells[`F${r}`] = { v: letter, s: { ...INPUT, bl: 1 } }
    cells[`G${r}`] = { v: cut, s: pctIn() }
    cells[`H${r}`] = { f: `=IF(OR(G${r}="",$G$9<=0),"",(G${r}-$G$8)/$G$9)`, s: PCT1 }
    cells[`I${r}`] = { f: `=IF(H${r}="","",IF(H${r}<=0,"Already secured",IF(H${r}>1,"Out of reach","Possible")))` }
  })
  cells.F18 = { v: 'Change the letters and cut-offs to match your course.', s: NOTE }
  header(cells, 18, ['If you average this on the rest', 'Final grade', 'Letter'])
  for (let i = 0; i <= 10; i++) {
    const r = 19 + i
    cells[`A${r}`] = { v: (50 + i * 5) / 100, s: PCT }
    cells[`B${r}`] = { f: `=$G$8+A${r}*$G$9`, s: PCT1 }
    cells[`C${r}`] = { f: `=XLOOKUP(B${r},$G$13:$G$16,$F$13:$F$16,"F",-1)`, s: { ht: 2, bl: 1 } }
  }
  return book('Final Grade Calculator', [sheet(ID, 'Final grade', cells, { 0: 250, 1: 100, 2: 110, 3: 130, 4: 24, 5: 250, 6: 100, 7: 170, 8: 160 }, undefined, {
    formats: [textIs('I13:I16', 'Out of reach', BAD), textIs('I13:I16', 'Already secured', GOOD), dataBar('B19:B29', '#9BC2E6', 0, 1)],
    drawings: [chart(ID, 'final-what-if', 'line', 'A18:B29', 'Your final grade, by what you average on the rest', { at: 'F20', width: 520, height: 260 },
      'Line chart of the final grade for averages from 50% to 100% on the work still to come.', { headers: true, categories: true })],
  })])
}

// ---------------------------------------------------------------- Class timetable

function classTimetable(): Partial<IWorkbookData> {
  const ID = 'timetable'
  const FIRST = 6
  const LAST = 15
  const DAYS = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday']
  /** One fill per class; black text on each passes 4.5:1. */
  const COLOURS = ['#DDEBF7', '#E2EFDA', '#FCE4D6', '#EAD1DC', '#D9D2E9', '#D0E0E3', '#F8CBAD', '#FFE699']
  const time: typeof INPUT = { ...INPUT, n: { pattern: TIME }, ht: 2 }
  const slot = { ht: 2 as const }
  const cells: Record<string, Cell> = {
    A1: { v: 'Class Timetable', s: TITLE },
    A2: { v: 'Pick a class for each slot and leave breaks empty. Each class has its own colour, and the list on the right adds up your hours.', s: SUB },
  }
  header(cells, FIRST - 1, ['Starts', 'Ends', ...DAYS])
  const at = (hour: number, minute: number) => (hour + minute / 60) / 24
  // start, end, then the class for each day (Monday to Friday); '' is a break.
  const periods: Array<[number, number, string[]]> = [
    [at(8, 30), at(9, 30), ['Maths', 'English', 'Maths', 'Science', 'English']],
    [at(9, 30), at(10, 30), ['English', 'Maths', 'Science', 'Maths', 'Maths']],
    [at(10, 45), at(11, 45), ['Science', 'Science', 'English', 'History', 'Art']],
    [at(11, 45), at(12, 45), ['History', 'PE', 'Geography', 'English', 'Science']],
    [at(12, 45), at(13, 30), ['', '', '', '', '']],
    [at(13, 30), at(14, 30), ['Geography', 'History', 'Art', 'Music', 'PE']],
    [at(14, 30), at(15, 30), ['Art', 'Music', 'PE', 'Geography', 'History']],
  ]
  for (let i = 0; i <= LAST - FIRST; i++) {
    const r = FIRST + i
    const period = periods[i]
    cells[`A${r}`] = period ? { v: period[0], s: time } : { s: time }
    cells[`B${r}`] = period ? { v: period[1], s: time } : { s: time }
    DAYS.forEach((_, d) => (cells[`${col(2 + d)}${r}`] = period?.[2][d] ? { v: period[2][d], s: slot } : { s: slot }))
  }
  const starts = `$A$${FIRST}:$A$${LAST}`
  const ends = `$B$${FIRST}:$B$${LAST}`
  cells[`A${LAST + 2}`] = { v: 'Hours', s: LABEL }
  DAYS.forEach((_, d) => {
    const c = col(2 + d)
    cells[`${c}${LAST + 2}`] = { f: `=ROUND(24*SUMPRODUCT((LEN(${c}${FIRST}:${c}${LAST})>0)*(${ends}-${starts})),2)`, s: { bl: 1, ht: 2 } }
  })

  header(cells, FIRST - 1, ['Class', 'Room', 'Teacher', 'Hours a week'], 8)
  const classes: Array<[string, string, string]> = [
    ['Maths', 'Room 12', 'Ms Okoro'], ['English', 'Room 7', 'Mr Lindgren'], ['Science', 'Lab 2', 'Dr Marchetti'], ['History', 'Room 15', 'Ms Novak'],
    ['Geography', 'Room 9', 'Mr Adeyemi'], ['Art', 'Studio', 'Ms Castellanos'], ['PE', 'Sports hall', 'Mr Brandt'], ['Music', 'Room 3', 'Ms Sato'],
  ]
  COLOURS.forEach((colour, i) => {
    const r = FIRST + i
    const row = classes[i]
    cells[`I${r}`] = { v: row[0], s: { bl: 1, bg: { rgb: colour } } }
    cells[`J${r}`] = { v: row[1], s: INPUT }
    cells[`K${r}`] = { v: row[2], s: INPUT }
    // One term per day: the slots of that day holding this class, times how long each slot runs.
    const perDay = DAYS.map((_, d) => `SUMPRODUCT(($${col(2 + d)}$${FIRST}:$${col(2 + d)}$${LAST}=I${r})*(${ends}-${starts}))`).join('+')
    cells[`L${r}`] = { f: `=IF(I${r}="","",ROUND(24*(${perDay}),2))`, s: { ht: 2 } }
  })
  const classEnd = FIRST + COLOURS.length - 1
  cells[`I${classEnd + 2}`] = { v: 'Class hours a week', s: KPI }
  cells[`J${classEnd + 2}`] = { s: KPI }
  cells[`K${classEnd + 2}`] = { s: KPI }
  cells[`L${classEnd + 2}`] = { f: `=SUM(L${FIRST}:L${classEnd})`, s: { ...KPI, ht: 2 } }
  cells[`I${classEnd + 3}`] = { v: 'Busiest day', s: LABEL }
  cells[`L${classEnd + 3}`] = { f: `=INDEX(C${FIRST - 1}:G${FIRST - 1},MATCH(MAX(C${LAST + 2}:G${LAST + 2}),C${LAST + 2}:G${LAST + 2},0))`, s: { ht: 2 } }
  cells[`I${classEnd + 4}`] = { v: 'Rename a class here and its slots keep their colour once you pick the new name.', s: NOTE }
  return book('Class Timetable', [sheet(ID, 'Timetable', cells, { 0: 70, 1: 70, 2: 130, 3: 130, 4: 130, 5: 130, 6: 130, 7: 24, 8: 150, 9: 110, 10: 140, 11: 110 }, { rows: FIRST - 1, columns: 0 }, {
    lists: [[`C${FIRST}:G${LAST}`, `=$I$${FIRST}:$I$${classEnd}`, false]],
    formats: COLOURS.map((colour, i) => formulaIs(`C${FIRST}:G${LAST}`, `=AND(C${FIRST}<>"",C${FIRST}=$I$${FIRST + i})`, { bg: { rgb: colour } })),
    drawings: [chart(ID, 'timetable-hours', 'bar', `I${FIRST - 1}:I${classEnd}`, 'Hours a week by class', { at: `I${classEnd + 6}`, width: 500, height: 280 },
      'Bar chart of the hours a week spent in each class.', { headers: true, categories: true, also: [`L${FIRST - 1}:L${classEnd}`] })],
  })])
}

// ---------------------------------------------------------------- Exam study planner

function studyPlanner(): Partial<IWorkbookData> {
  const ID = 'study'
  const FIRST = 8
  const LAST = 17
  const LOG_LAST = 47
  const range = (c: string) => `${c}${FIRST}:${c}${LAST}`
  const hours = { n: { pattern: '0.0' } }
  const nextExam = `MINIFS(${range('B')},${range('B')},">="&TODAY())`
  const cells: Record<string, Cell> = {
    A1: { v: 'Exam Study Planner', s: TITLE },
    A2: { v: 'List your exams and the hours each needs, then log every study session. The plan shows what is left and how much to do a day.', s: SUB },
    A4: { v: 'Hours you can study a day', s: LABEL }, B4: { v: 3, s: INPUT },
    D4: { v: 'Hours left in total', s: LABEL }, F4: { f: `=SUM(${range('F')})`, s: hours },
    D5: { v: 'Needed a day in all', s: KPI }, E5: { s: KPI }, F5: { f: `=SUM(${range('H')})`, s: { ...KPI, ...hours } },
    H4: { v: 'Next exam', s: LABEL }, I4: { f: `=IFERROR(INDEX(${range('A')},MATCH(${nextExam},${range('B')},0))&", in "&(${nextExam}-TODAY())&" days","")` },
    H5: { v: 'Are you on track?', s: LABEL }, I5: { f: '=IF(F5=0,"Nothing left to do",IF(F5<=B4,"Yes","No: find "&TEXT(F5-B4,"0.0")&" more hours a day"))' },
  }
  header(cells, FIRST - 1, ['Subject', 'Exam date', 'Days left', 'Hours needed', 'Hours done', 'Hours left', 'Progress', 'A day to stay on track', 'Status'])
  // subject, exam in days from today, hours of study it needs
  const exams: Array<[string, number, number]> = [['Maths', 12, 20], ['Chemistry', 15, 16], ['English literature', 19, 14], ['History', 22, 12], ['French', 26, 10], ['Physics', 33, 16]]
  for (let i = 0; i <= LAST - FIRST; i++) {
    const r = FIRST + i
    const row = exams[i]
    cells[`A${r}`] = row ? { v: row[0], s: INPUT } : { s: INPUT }
    cells[`B${r}`] = row ? { f: fromToday(row[1]), s: dateIn } : { s: dateIn }
    cells[`C${r}`] = { f: `=IF(B${r}="","",MAX(0,B${r}-TODAY()))` }
    cells[`D${r}`] = row ? { v: row[2], s: INPUT } : { s: INPUT }
    cells[`E${r}`] = { f: `=IF(A${r}="","",SUMIFS($M$${FIRST}:$M$${LOG_LAST},$L$${FIRST}:$L$${LOG_LAST},A${r}))`, s: hours }
    cells[`F${r}`] = { f: `=IF(OR(D${r}="",E${r}=""),"",MAX(0,D${r}-E${r}))`, s: hours }
    cells[`G${r}`] = { f: `=IF(OR(D${r}="",D${r}=0,E${r}=""),"",MIN(1,E${r}/D${r}))`, s: PCT }
    cells[`H${r}`] = { f: `=IF(OR(F${r}="",C${r}=""),"",IF(C${r}=0,F${r},ROUND(F${r}/C${r},1)))`, s: hours }
    cells[`I${r}`] = { f: `=IF(OR(A${r}="",F${r}="",H${r}=""),"",IF(F${r}=0,"Ready",IF(H${r}>$B$4,"Needs more than a day holds","On track")))` }
  }
  // Every session you study goes here; "Hours done" adds them up by subject.
  header(cells, FIRST - 1, ['Date', 'Subject', 'Hours'], 10)
  // days ago, subject, hours: 39 hours in all, most on the exams that come first
  const sessions: Array<[number, string, number]> = [
    [20, 'Maths', 2], [19, 'Chemistry', 2], [18, 'Maths', 2], [17, 'English literature', 2], [16, 'History', 2], [15, 'Maths', 2], [14, 'French', 2],
    [13, 'Chemistry', 2], [12, 'Physics', 2], [11, 'Maths', 2], [10, 'English literature', 2], [9, 'Chemistry', 2], [8, 'History', 2], [7, 'Maths', 2],
    [6, 'Physics', 1.5], [5, 'French', 2], [4, 'English literature', 2], [3, 'Chemistry', 2], [2, 'Maths', 2], [1, 'Physics', 1.5],
  ]
  for (let i = 0; i <= LOG_LAST - FIRST; i++) {
    const r = FIRST + i
    const row = sessions[i]
    cells[`K${r}`] = row ? { f: fromToday(-row[0]), s: dateIn } : { s: dateIn }
    cells[`L${r}`] = row ? { v: row[1], s: INPUT } : { s: INPUT }
    cells[`M${r}`] = row ? { v: row[2], s: { ...INPUT, ...hours } } : { s: { ...INPUT, ...hours } }
  }
  return book('Exam Study Planner', [sheet(ID, 'Study plan', cells, { 0: 210, 1: 110, 2: 90, 3: 110, 4: 100, 5: 100, 6: 130, 7: 170, 8: 240, 9: 24, 10: 110, 11: 170, 12: 80 }, { rows: FIRST - 1, columns: 0 }, {
    lists: [[`L${FIRST}:L${LOG_LAST}`, `=$A$${FIRST}:$A$${LAST}`]],
    formats: [
      dataBar(range('G'), '#63BE7B', 0, 1),
      textIs(range('I'), 'Ready', GOOD),
      textIs(range('I'), 'Needs more than a day holds', BAD),
      formulaIs(range('B'), `=AND($B${FIRST}<>"",$B${FIRST}>=TODAY(),$B${FIRST}-TODAY()<=7)`, WARN),
    ],
    drawings: [chart(ID, 'study-hours', 'column', `A${FIRST - 1}:A${LAST}`, 'Hours needed and hours done, by subject', { at: `A${LAST + 3}`, width: 640, height: 280 },
      'Column chart comparing the hours each subject needs with the hours studied so far.', { headers: true, categories: true, also: [`D${FIRST - 1}:E${LAST}`] })],
  })])
}

// ---------------------------------------------------------------- Attendance register

function attendanceRegister(): Partial<IWorkbookData> {
  const ID = 'attendance'
  const LESSONS = 20
  // Rows 7 and 8 are the per-lesson totals, right under the header, so the chart reads one block.
  const FIRST = 9
  const LAST = 28
  const firstMark = col(1)
  const lastMark = col(LESSONS)
  // A narrow gap, then the totals.
  const [present, late, absent, rate] = [col(LESSONS + 2), col(LESSONS + 3), col(LESSONS + 4), col(LESSONS + 5)]
  const mark = { ...INPUT, ht: 2 as const }
  const day = { ...HEAD, fs: 9, ht: 2 as const }
  const cells: Record<string, Cell> = {
    A1: { v: 'Attendance Register', s: TITLE },
    A2: { v: 'Mark each lesson P (present), L (late) or A (absent). Totals and rates calculate, and anyone under the line turns red.', s: SUB },
    A4: { v: 'First lesson (lessons run on weekdays)', s: LABEL },
    // 2026-01-05, a Monday
    A5: { v: JAN1 + 4, s: { ...dateIn, ht: 1 } },
    [`${present}3`]: { v: 'Class attendance', s: KPI }, [`${late}3`]: { s: KPI }, [`${absent}3`]: { s: KPI },
    [`${rate}3`]: {
      f: `=IF(SUM(${present}${FIRST}:${present}${LAST})+SUM(${late}${FIRST}:${late}${LAST})+SUM(${absent}${FIRST}:${absent}${LAST})=0,"",(SUM(${present}${FIRST}:${present}${LAST})+SUM(${late}${FIRST}:${late}${LAST}))/(SUM(${present}${FIRST}:${present}${LAST})+SUM(${late}${FIRST}:${late}${LAST})+SUM(${absent}${FIRST}:${absent}${LAST})))`,
      s: { ...KPI, n: { pattern: '0%' } },
    },
    [`${present}4`]: { v: 'Flag anyone below', s: LABEL }, [`${rate}4`]: { v: 0.9, s: pctIn() },
    A6: { v: 'Student', s: HEAD },
    [`${present}6`]: { v: 'Present', s: HEAD }, [`${late}6`]: { v: 'Late', s: HEAD }, [`${absent}6`]: { v: 'Absent', s: HEAD }, [`${rate}6`]: { v: 'Rate', s: HEAD },
  }
  // Lesson dates as text ("5 Jan"), so the totals do not read a header as a number.
  for (let n = 0; n < LESSONS; n++) cells[`${col(1 + n)}6`] = { f: n === 0 ? '=TEXT($A$5,"d mmm")' : `=TEXT(WORKDAY($A$5,${n}),"d mmm")`, s: day }
  // One letter per lesson held so far (ten of the twenty).
  const students: Array<[string, string]> = [
    ['Amara Osei', 'PPPPPPPPPP'], ['Ben Whitlock', 'PPPLPPPPPP'], ['Chloe Tanaka', 'PPPPPAPPPP'], ['Daniel Reyes', 'PPPPPPPPPP'], ['Elif Demir', 'PAPPPPPLPP'], ['Finn Larsen', 'PPPPPPPPPP'],
    ['Grace Mbeki', 'PAPAPPLAPA'], ['Hugo Fontaine', 'PPPPPPPPPP'], ['Isla Kowalski', 'PPLPPPPPPP'], ['Jamal Rahimi', 'PPPPPPPAPP'], ['Keira Nolan', 'PPPPPPPPPP'], ['Leo Vasquez', 'PPPPAPPPPP'],
  ]
  for (let i = 0; i <= LAST - FIRST; i++) {
    const r = FIRST + i
    const student = students[i]
    const marks = `${firstMark}${r}:${lastMark}${r}`
    cells[`A${r}`] = student ? { v: student[0], s: INPUT } : { s: INPUT }
    for (let n = 0; n < LESSONS; n++) cells[`${col(1 + n)}${r}`] = student?.[1][n] ? { v: student[1][n], s: mark } : { s: mark }
    cells[`${present}${r}`] = { f: `=IF($A${r}="","",COUNTIF(${marks},"P"))`, s: { ht: 2 } }
    cells[`${late}${r}`] = { f: `=IF($A${r}="","",COUNTIF(${marks},"L"))`, s: { ht: 2 } }
    cells[`${absent}${r}`] = { f: `=IF($A${r}="","",COUNTIF(${marks},"A"))`, s: { ht: 2 } }
    cells[`${rate}${r}`] = { f: `=IF($A${r}="","",IF(COUNTA(${marks})=0,"",(${present}${r}+${late}${r})/COUNTA(${marks})))`, s: { ...PCT, bl: 1 } }
  }
  cells.A7 = { v: 'In class (present or late)', s: LABEL }
  cells.A8 = { v: 'Absent', s: LABEL }
  for (let n = 0; n < LESSONS; n++) {
    const c = col(1 + n)
    const lesson = `${c}${FIRST}:${c}${LAST}`
    cells[`${c}7`] = { f: `=IF(COUNTA(${lesson})=0,"",COUNTIF(${lesson},"P")+COUNTIF(${lesson},"L"))`, s: { ht: 2, bl: 1 } }
    cells[`${c}8`] = { f: `=IF(COUNTA(${lesson})=0,"",COUNTIF(${lesson},"A"))`, s: { ht: 2 } }
  }
  cells[`${present}${LAST + 2}`] = { v: 'Below the line', s: LABEL }
  cells[`${rate}${LAST + 2}`] = { f: `=COUNTIF(${rate}${FIRST}:${rate}${LAST},"<"&${rate}4)`, s: { ht: 2, bl: 1 } }
  const widths: Record<number, number> = { 0: 250, [LESSONS + 1]: 16, [LESSONS + 2]: 70, [LESSONS + 3]: 60, [LESSONS + 4]: 70, [LESSONS + 5]: 70 }
  for (let n = 0; n < LESSONS; n++) widths[1 + n] = 52
  const low = `=AND(ISNUMBER($${rate}${FIRST}),$${rate}${FIRST}<$${rate}$4)`
  return book('Attendance Register', [sheet(ID, 'Register', cells, widths, { rows: 8, columns: 0 }, {
    lists: [[`${firstMark}${FIRST}:${lastMark}${LAST}`, ['P', 'L', 'A']]],
    formats: [
      textIs(`${firstMark}${FIRST}:${lastMark}${LAST}`, 'A', BAD),
      textIs(`${firstMark}${FIRST}:${lastMark}${LAST}`, 'L', WARN),
      formulaIs(`${rate}${FIRST}:${rate}${LAST}`, low, BAD),
      formulaIs(`A${FIRST}:A${LAST}`, low, BAD),
    ],
    drawings: [chart(ID, 'attendance-by-lesson', 'column', `A6:${lastMark}7`, 'In class, lesson by lesson', { at: `A${LAST + 5}`, width: 760, height: 260 },
      'Column chart of how many students were in class at each lesson held so far.', { orientation: 'rows', headers: true, categories: true })],
  })])
}

export const SCHOOL_TEMPLATES: GeneralTemplate[] = [
  { id: 'assignments', title: 'Assignment tracker', description: 'Every assignment with its course, due date and status; overdue work turns red and each course gets a count.', build: assignmentTracker },
  { id: 'gpa', title: 'GPA calculator', description: 'Letter grades to grade points, this term and overall, and the GPA you need next term to reach your aim.', build: gpaCalculator },
  { id: 'final-grade', title: 'Final grade calculator', description: 'Where you stand from the marks so far, and what you need on the rest to finish with each grade.', build: finalGrade },
  { id: 'timetable', title: 'Class timetable', description: 'A weekly timetable with a colour for each class, rooms and teachers, and your hours a week.', build: classTimetable },
  { id: 'study-plan', title: 'Exam study planner', description: 'Exams, the hours each needs and a study log: what is left, how much to do a day, and whether you are on track.', build: studyPlanner },
  { id: 'attendance', title: 'Attendance register', description: 'Present, late or absent for twenty lessons, with totals, rates and a flag for anyone under the line.', build: attendanceRegister },
]
