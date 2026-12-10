/**
 * General-purpose templates built in code as workbook snapshots: budget,
 * invoice, to-do tracker, calendar and a Gantt-style schedule. Pure.
 */
import type { ICellData, IStyleData, IWorkbookData, IWorksheetData } from '@univerjs/presets'
import { parseCell } from '../../io/a1'

export interface GeneralTemplate {
  id: string
  title: string
  description: string
  build(): Partial<IWorkbookData>
}

type Cell = string | number | { v?: string | number; f?: string; s?: IStyleData }

const HEAD: IStyleData = { bl: 1, cl: { rgb: '#FFFFFF' }, bg: { rgb: '#4472C4' } }
const TITLE: IStyleData = { bl: 1, fs: 18, cl: { rgb: '#44546A' } }
const SUB: IStyleData = { it: 1, cl: { rgb: '#7F7F7F' } }
const INPUT: IStyleData = { cl: { rgb: '#3F3F76' }, bg: { rgb: '#FFF2CC' } }
const TOTAL: IStyleData = { bl: 1, bd: { t: { s: 1, cl: { rgb: '#4472C4' } }, b: { s: 7, cl: { rgb: '#4472C4' } } } }
const MONEY = '#,##0.00_);(#,##0.00)'
const DATE = 'yyyy-mm-dd'

const money = (s: IStyleData = {}): IStyleData => ({ ...s, n: { pattern: MONEY } })

function sheet(id: string, name: string, cells: Record<string, Cell>, widths: Record<number, number> = {}, frozen?: { rows: number; columns: number }): Partial<IWorksheetData> {
  const cellData: Record<number, Record<number, ICellData>> = {}
  let maxRow = 0
  let maxColumn = 0
  for (const [address, spec] of Object.entries(cells)) {
    const { row, column } = parseCell(address)!
    maxRow = Math.max(maxRow, row)
    maxColumn = Math.max(maxColumn, column)
    const cell: ICellData = {}
    const value = typeof spec === 'object' ? spec : { v: spec }
    if (value.f) cell.f = value.f
    else if (typeof value.v === 'number') {
      cell.v = value.v
      cell.t = 2
    } else if (value.v !== undefined) {
      cell.v = value.v
      cell.t = 1
    }
    if (typeof spec === 'object' && spec.s) cell.s = spec.s
    ;(cellData[row] ??= {})[column] = cell
  }
  const columnData = Object.fromEntries(Object.entries(widths).map(([c, w]) => [c, { w }]))
  return {
    id,
    name,
    rowCount: Math.max(100, maxRow + 50),
    columnCount: Math.max(26, maxColumn + 5),
    cellData,
    columnData,
    ...(frozen ? { freeze: { xSplit: frozen.columns, ySplit: frozen.rows, startRow: frozen.rows, startColumn: frozen.columns } } : {}),
  }
}

function book(name: string, sheets: Array<Partial<IWorksheetData>>): Partial<IWorkbookData> {
  return { name, sheetOrder: sheets.map((s) => s.id!), sheets: Object.fromEntries(sheets.map((s) => [s.id!, s])) as IWorkbookData['sheets'] }
}

function budget(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { v: 'Monthly Budget', s: TITLE },
    A2: { v: 'Yellow cells are inputs; differences and totals calculate.', s: SUB },
    A4: { v: 'Category', s: HEAD }, B4: { v: 'Budget', s: HEAD }, C4: { v: 'Actual', s: HEAD }, D4: { v: 'Difference', s: HEAD }, E4: { v: '% used', s: HEAD },
  }
  const rows: Array<[string, number, number]> = [['Housing', 1500, 1500], ['Utilities', 220, 198.4], ['Groceries', 600, 642.15], ['Transport', 300, 260], ['Insurance', 180, 180], ['Health', 120, 75], ['Entertainment', 150, 210.5], ['Savings', 500, 500], ['Other', 100, 64.3]]
  rows.forEach(([label, plan, actual], i) => {
    const r = 5 + i
    cells[`A${r}`] = label
    cells[`B${r}`] = { v: plan, s: money(INPUT) }
    cells[`C${r}`] = { v: actual, s: money(INPUT) }
    cells[`D${r}`] = { f: `=B${r}-C${r}`, s: money() }
    cells[`E${r}`] = { f: `=IF(B${r}=0,"",C${r}/B${r})`, s: { n: { pattern: '0%' } } }
  })
  const last = 4 + rows.length
  const t = last + 1
  cells[`A${t}`] = { v: 'Total', s: TOTAL }
  cells[`B${t}`] = { f: `=SUM(B5:B${last})`, s: money(TOTAL) }
  cells[`C${t}`] = { f: `=SUM(C5:C${last})`, s: money(TOTAL) }
  cells[`D${t}`] = { f: `=B${t}-C${t}`, s: money(TOTAL) }
  cells[`E${t}`] = { f: `=IF(B${t}=0,"",C${t}/B${t})`, s: { ...TOTAL, n: { pattern: '0%' } } }
  cells[`A${t + 2}`] = 'Income'
  cells[`B${t + 2}`] = { v: 4200, s: money(INPUT) }
  cells[`A${t + 3}`] = { v: 'Left over', s: { bl: 1 } }
  cells[`B${t + 3}`] = { f: `=B${t + 2}-C${t}`, s: money({ bl: 1 }) }
  return book('Budget', [sheet('budget', 'Budget', cells, { 0: 160, 1: 110, 2: 110, 3: 110, 4: 80 }, { rows: 4, columns: 0 })])
}

function invoice(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { v: 'INVOICE', s: { ...TITLE, fs: 24 } },
    A3: { v: 'Your Company', s: { bl: 1 } }, A4: '123 Street, City', A5: 'email@example.com',
    D3: 'Invoice #', E3: { v: 'INV-0001', s: INPUT },
    D4: 'Date', E4: { f: '=TODAY()', s: { n: { pattern: DATE } } },
    D5: 'Due', E5: { f: '=E4+30', s: { n: { pattern: DATE } } },
    A7: { v: 'Bill to', s: { bl: 1 } }, A8: { v: 'Customer name', s: INPUT }, A9: { v: 'Customer address', s: INPUT },
    A11: { v: 'Description', s: HEAD }, B11: { v: 'Qty', s: HEAD }, C11: { v: 'Unit price', s: HEAD }, D11: { v: '', s: HEAD }, E11: { v: 'Amount', s: HEAD },
  }
  const items: Array<[string, number, number]> = [['Consulting (hours)', 10, 120], ['Design work', 1, 850], ['Hosting (months)', 12, 15]]
  for (let i = 0; i < 8; i++) {
    const r = 12 + i
    const item = items[i]
    cells[`A${r}`] = { v: item?.[0] ?? '', s: INPUT }
    cells[`B${r}`] = item ? { v: item[1], s: INPUT } : { s: INPUT }
    cells[`C${r}`] = item ? { v: item[2], s: money(INPUT) } : { s: money(INPUT) }
    cells[`E${r}`] = { f: `=IF(B${r}="","",B${r}*C${r})`, s: money() }
  }
  cells.D21 = 'Subtotal'
  cells.E21 = { f: '=SUM(E12:E19)', s: money() }
  cells.D22 = 'Tax rate'
  cells.E22 = { v: 0.08, s: { ...INPUT, n: { pattern: '0.0%' } } }
  cells.D23 = 'Tax'
  cells.E23 = { f: '=E21*E22', s: money() }
  cells.D24 = { v: 'Total', s: TOTAL }
  cells.E24 = { f: '=E21+E23', s: money(TOTAL) }
  cells.A26 = { v: 'Thank you for your business.', s: SUB }
  return book('Invoice', [sheet('invoice', 'Invoice', cells, { 0: 220, 1: 60, 2: 100, 3: 90, 4: 120 })])
}

function todo(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { v: 'To-Do Tracker', s: TITLE },
    A2: { f: '="Open: "&COUNTIF(E5:E104,"<>Done")-COUNTBLANK(A5:A104)&"   Done: "&COUNTIF(E5:E104,"Done")', s: SUB },
    A4: { v: 'Task', s: HEAD }, B4: { v: 'Owner', s: HEAD }, C4: { v: 'Priority', s: HEAD }, D4: { v: 'Due', s: HEAD }, E4: { v: 'Status', s: HEAD }, F4: { v: 'Days left', s: HEAD },
  }
  const tasks: Array<[string, string, string, number, string]> = [['Draft project plan', 'Alex', 'High', 2, 'Done'], ['Book venue', 'Sam', 'Medium', 7, 'In progress'], ['Send invitations', 'Alex', 'Medium', 10, 'Not started'], ['Order supplies', 'Kim', 'Low', 14, 'Not started']]
  for (let i = 0; i < 20; i++) {
    const r = 5 + i
    const t = tasks[i]
    cells[`A${r}`] = t ? t[0] : ''
    cells[`B${r}`] = t ? t[1] : ''
    cells[`C${r}`] = t ? t[2] : ''
    cells[`D${r}`] = t ? { f: `=TODAY()+${t[3]}`, s: { n: { pattern: DATE } } } : { s: { n: { pattern: DATE } } }
    cells[`E${r}`] = t ? t[4] : ''
    cells[`F${r}`] = { f: `=IF(OR(D${r}="",E${r}="Done"),"",D${r}-TODAY())` }
  }
  return book('To-Do Tracker', [sheet('todo', 'Tasks', cells, { 0: 240, 1: 100, 2: 80, 3: 100, 4: 110, 5: 80 }, { rows: 4, columns: 1 })])
}

function calendar(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { f: '=TEXT(DATE(B2,D2,1),"mmmm yyyy")', s: TITLE },
    A2: 'Year', B2: { f: '=YEAR(TODAY())', s: INPUT }, C2: 'Month', D2: { f: '=MONTH(TODAY())', s: INPUT },
  }
  const days = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat']
  days.forEach((day, c) => {
    cells[`${String.fromCharCode(65 + c)}4`] = { v: day, s: { ...HEAD, ht: 2 } }
  })
  // Each cell is the date at that position; days outside the month show blank.
  for (let week = 0; week < 6; week++) {
    for (let c = 0; c < 7; c++) {
      const r = 5 + week
      const offset = week * 7 + c
      const date = `DATE($B$2,$D$2,1)-WEEKDAY(DATE($B$2,$D$2,1))+1+${offset}`
      cells[`${String.fromCharCode(65 + c)}${r}`] = { f: `=IF(MONTH(${date})=$D$2,DAY(${date}),"")`, s: { ht: 1, vt: 1, fs: 12, bd: { t: { s: 1, cl: { rgb: '#BFBFBF' } }, b: { s: 1, cl: { rgb: '#BFBFBF' } }, l: { s: 1, cl: { rgb: '#BFBFBF' } }, r: { s: 1, cl: { rgb: '#BFBFBF' } } } } }
    }
  }
  const data = sheet('calendar', 'Calendar', cells, { 0: 90, 1: 90, 2: 90, 3: 90, 4: 90, 5: 90, 6: 90 })
  data.rowData = Object.fromEntries(Array.from({ length: 6 }, (_, i) => [4 + i, { h: 64 }]))
  return book('Calendar', [data])
}

function gantt(): Partial<IWorkbookData> {
  const cells: Record<string, Cell> = {
    A1: { v: 'Project Schedule', s: TITLE },
    A2: 'Project start', B2: { f: '=TODAY()-WEEKDAY(TODAY(),3)', s: { ...INPUT, n: { pattern: DATE } } },
    A4: { v: 'Task', s: HEAD }, B4: { v: 'Start', s: HEAD }, C4: { v: 'Days', s: HEAD }, D4: { v: 'End', s: HEAD }, E4: { v: '% done', s: HEAD },
  }
  const tasks: Array<[string, number, number, number]> = [['Kick-off', 0, 1, 1], ['Requirements', 1, 4, 1], ['Design', 4, 6, 0.6], ['Build', 9, 10, 0.2], ['Test', 17, 5, 0], ['Launch', 22, 1, 0]]
  const days = 28
  for (let d = 0; d < days; d++) {
    const column = 5 + d
    const letter = column < 26 ? String.fromCharCode(65 + column) : `A${String.fromCharCode(65 + column - 26)}`
    cells[`${letter}4`] = { f: `=$B$2+${d}`, s: { ...HEAD, n: { pattern: 'd' }, ht: 2 } }
    tasks.forEach((_, i) => {
      const r = 5 + i
      cells[`${letter}${r}`] = { f: `=IF(AND(${letter}$4>=$B${r},${letter}$4<=$D${r}),IF(${letter}$4<$B${r}+$C${r}*$E${r},"▓","░"),"")`, s: { ht: 2, cl: { rgb: '#4472C4' } } }
    })
  }
  tasks.forEach(([name, start, length, done], i) => {
    const r = 5 + i
    cells[`A${r}`] = name
    cells[`B${r}`] = { f: `=$B$2+${start}`, s: { ...INPUT, n: { pattern: DATE } } }
    cells[`C${r}`] = { v: length, s: INPUT }
    cells[`D${r}`] = { f: `=B${r}+C${r}-1`, s: { n: { pattern: DATE } } }
    cells[`E${r}`] = { v: done, s: { ...INPUT, n: { pattern: '0%' } } }
  })
  const widths: Record<number, number> = { 0: 140, 1: 90, 2: 50, 3: 90, 4: 60 }
  for (let d = 0; d < days; d++) widths[5 + d] = 24
  return book('Project Schedule', [sheet('gantt', 'Schedule', cells, widths, { rows: 4, columns: 1 })])
}

export const GENERAL_TEMPLATES: GeneralTemplate[] = [
  { id: 'budget', title: 'Monthly budget', description: 'Budget against actual by category, with differences and totals.', build: budget },
  { id: 'invoice', title: 'Invoice', description: 'Line items, tax and total, with invoice and due dates.', build: invoice },
  { id: 'todo', title: 'To-do tracker', description: 'Tasks with owner, priority, due date, status and days left.', build: todo },
  { id: 'calendar', title: 'Monthly calendar', description: 'A month grid that follows the year and month you type.', build: calendar },
  { id: 'gantt', title: 'Project schedule (Gantt)', description: 'Tasks with start, duration and progress drawn as day bars.', build: gantt },
]
