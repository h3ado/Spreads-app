/**
 * Plain-data helpers shared by every data tool. Nothing here knows about Univer:
 * a grid is a 2-D array of raw cell values as stored in the worksheet model
 * (full-precision numbers, strings, booleans, `null` for an empty cell).
 */

export type Raw = string | number | boolean | null
export type Grid = Raw[][]

export interface Rect {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

const ERROR_VALUE = /^#(DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|SPILL!|CALC!|GETTING_DATA|FIELD!|BLOCKED!|CONNECT!|BUSY!|UNKNOWN!|ERROR!)$/

export function isBlank(value: Raw | undefined): value is null | undefined | '' {
  return value === null || value === undefined || value === ''
}

export function isErrorValue(value: Raw | undefined): boolean {
  return typeof value === 'string' && value.charCodeAt(0) === 35 && ERROR_VALUE.test(value)
}

/** Case folding for comparisons. `toLowerCase` is one-to-one, unlike `toUpperCase` (which turns ß into SS). */
export function fold(text: string): string {
  return text.normalize('NFC').toLowerCase()
}

/** Text as the user would type it for a raw value. */
export function textOf(value: Raw | undefined): string {
  if (value === null || value === undefined) return ''
  if (typeof value === 'boolean') return value ? 'TRUE' : 'FALSE'
  return String(value)
}

const NUMBER = /^(?:\d{1,3}(?:,\d{3})+|\d+)?(?:\.\d*)?(?:[eE][+-]?\d+)?$/

/**
 * Reads text the way Excel's General format does: plain and grouped numbers,
 * percentages, a leading currency sign, accounting negatives in parentheses.
 * Returns `null` when the text is not a number.
 */
export function parseNumber(input: string): number | null {
  let text = input.trim()
  if (!text) return null
  let sign = 1
  if (text.startsWith('(') && text.endsWith(')')) {
    sign = -1
    text = text.slice(1, -1).trim()
  }
  if (text.startsWith('-') || text.startsWith('+')) {
    if (sign < 0) return null
    if (text[0] === '-') sign = -1
    text = text.slice(1).trim()
  }
  if (/^[$€£¥]/.test(text)) text = text.slice(1).trim()
  let scale = 1
  if (text.endsWith('%')) {
    scale = 0.01
    text = text.slice(0, -1).trim()
  }
  if (!text || !/\d/.test(text) || !NUMBER.test(text)) return null
  const value = Number(text.replace(/,/g, ''))
  if (!Number.isFinite(value)) return null
  // Dividing avoids 12% becoming 0.12000000000000001.
  return sign * (scale === 1 ? value : value / 100)
}

export type DateOrder = 'MDY' | 'DMY' | 'YMD'

export const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December']
export const WEEKDAYS = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday']

const MS_PER_DAY = 86400000
/** Days between the spreadsheet epoch (1899-12-30) and the Unix epoch. */
const EPOCH_OFFSET = 25569

/** Spreadsheet serial of a calendar date, or `null` when the date does not exist. */
export function dateSerial(year: number, month: number, day: number): number | null {
  if (!Number.isInteger(year) || !Number.isInteger(month) || !Number.isInteger(day)) return null
  if (year < 1900 || year > 9999 || month < 1 || month > 12 || day < 1) return null
  const ms = Date.UTC(year, month - 1, day)
  const date = new Date(ms)
  if (date.getUTCMonth() !== month - 1 || date.getUTCDate() !== day) return null
  return ms / MS_PER_DAY + EPOCH_OFFSET
}

export interface DateParts {
  year: number
  month: number
  day: number
  weekday: number
}

export function serialParts(serial: number): DateParts {
  const date = new Date(Math.round((Math.floor(serial) - EPOCH_OFFSET) * MS_PER_DAY))
  return { year: date.getUTCFullYear(), month: date.getUTCMonth() + 1, day: date.getUTCDate(), weekday: date.getUTCDay() }
}

function monthIndex(name: string): number {
  const key = name.toLowerCase().replace(/\.$/, '')
  if (key.length < 3) return -1
  return MONTHS.findIndex((month) => month.toLowerCase() === key || month.slice(0, 3).toLowerCase() === key || (key === 'sept' && month === 'September'))
}

/** Two-digit years follow Excel: 00-29 are 2000-2029, 30-99 are 1930-1999. */
function fullYear(text: string): number {
  const year = Number(text)
  if (text.length > 2) return year
  return year < 30 ? 2000 + year : 1900 + year
}

function timeFraction(text: string | undefined): number | null {
  if (!text) return 0
  const m = /^(\d{1,2}):(\d{2})(?::(\d{2})(?:\.\d+)?)?\s*([AaPp][Mm])?$/.exec(text.trim())
  if (!m) return null
  let hours = Number(m[1])
  const minutes = Number(m[2])
  const seconds = Number(m[3] ?? 0)
  if (m[4]) {
    if (hours < 1 || hours > 12) return null
    hours = (hours % 12) + (m[4].toLowerCase() === 'pm' ? 12 : 0)
  }
  if (hours > 23 || minutes > 59 || seconds > 59) return null
  return (hours * 3600 + minutes * 60 + seconds) / 86400
}

/**
 * Reads a date typed as text and returns its serial number, or `null`.
 * `order` settles ambiguous all-numeric dates such as 03/04/2024; a four-digit
 * first part is always a year, and a part that cannot be a month is taken as the day.
 */
export function parseDate(input: string, order: DateOrder = 'MDY'): number | null {
  const text = input.trim()
  if (text.length < 6 || text.length > 40) return null
  let m = /^(\d{1,4})([/.-])(\d{1,2})\2(\d{1,4})(?:[T ]\s*(.+))?$/.exec(text)
  if (m) {
    const time = timeFraction(m[5])
    if (time === null) return null
    const [a, b, c] = [m[1], m[3], m[4]]
    let year: number
    let month: number
    let day: number
    if (a.length === 4) [year, month, day] = [Number(a), Number(b), Number(c)]
    else if (c.length === 3 || a.length > 2) return null
    else if (order === 'YMD') [year, month, day] = [fullYear(a), Number(b), Number(c)]
    else if (order === 'DMY') [day, month, year] = [Number(a), Number(b), fullYear(c)]
    else [month, day, year] = [Number(a), Number(b), fullYear(c)]
    const serial = dateSerial(year, month, day)
    return serial === null ? null : serial + time
  }
  // 5 Jan 2024, 5-Jan-24, 5 January, 2024
  m = /^(\d{1,2})(?:st|nd|rd|th)?[\s-]+([A-Za-z]{3,9})\.?,?[\s-]+(\d{2}|\d{4})$/.exec(text)
  if (m) {
    const month = monthIndex(m[2])
    return month < 0 ? null : dateSerial(fullYear(m[3]), month + 1, Number(m[1]))
  }
  // Jan 5, 2024 and January 5th 2024, with an optional weekday in front
  m = /^(?:[A-Za-z]{3,9},?\s+)?([A-Za-z]{3,9})\.?\s+(\d{1,2})(?:st|nd|rd|th)?,?\s+(\d{4})$/.exec(text)
  if (m) {
    const month = monthIndex(m[1])
    return month < 0 ? null : dateSerial(Number(m[3]), month + 1, Number(m[2]))
  }
  return null
}

/**
 * Guesses whether the first row of a block is a header row, as Excel does when it
 * pre-sets "My data has headers": the first row is all text and either some column
 * holds another type below it, or it is formatted differently, or (for all-text
 * tables) its labels are distinct and never repeated in their own columns.
 */
export function detectHeaders(grid: Grid, hints: { firstRowBold?: boolean; secondRowBold?: boolean } = {}): boolean {
  if (grid.length < 2) return false
  const head = grid[0]
  let labels = 0
  for (const value of head) {
    if (isBlank(value)) continue
    if (typeof value !== 'string' || parseNumber(value) !== null || isErrorValue(value)) return false
    labels += 1
  }
  if (!labels) return false
  const sample = Math.min(grid.length, 201)
  for (let c = 0; c < head.length; c++) {
    if (isBlank(head[c])) continue
    for (let r = 1; r < sample; r++) {
      const value = grid[r][c]
      if (typeof value === 'number' || typeof value === 'boolean') return true
    }
  }
  if (hints.firstRowBold && !hints.secondRowBold) return true
  if (head.length < 2 || labels < 2) return false
  const seen = new Set<string>()
  for (let c = 0; c < head.length; c++) {
    const label = head[c]
    if (isBlank(label)) continue
    const key = fold(String(label))
    if (seen.has(key)) return false
    seen.add(key)
    for (let r = 1; r < sample; r++) {
      const value = grid[r][c]
      if (typeof value === 'string' && fold(value) === key) return false
    }
  }
  return true
}

/**
 * Grows a selection to the block of data around it, bounded by empty rows and
 * columns (Excel's "current region"). A multi-cell selection is left as it is,
 * because the user has already said which cells they mean.
 */
export function expandRegion(hasValue: (row: number, column: number) => boolean, selection: Rect, rows: number, columns: number): Rect {
  const region = { ...selection }
  if (selection.startRow !== selection.endRow || selection.startColumn !== selection.endColumn) return region
  const rowHasValue = (row: number) => {
    for (let c = Math.max(0, region.startColumn - 1); c <= Math.min(columns - 1, region.endColumn + 1); c++) if (hasValue(row, c)) return true
    return false
  }
  const columnHasValue = (column: number) => {
    for (let r = Math.max(0, region.startRow - 1); r <= Math.min(rows - 1, region.endRow + 1); r++) if (hasValue(r, column)) return true
    return false
  }
  for (let changed = true; changed;) {
    changed = false
    if (region.startRow > 0 && rowHasValue(region.startRow - 1)) (region.startRow -= 1, changed = true)
    if (region.endRow < rows - 1 && rowHasValue(region.endRow + 1)) (region.endRow += 1, changed = true)
    if (region.startColumn > 0 && columnHasValue(region.startColumn - 1)) (region.startColumn -= 1, changed = true)
    if (region.endColumn < columns - 1 && columnHasValue(region.endColumn + 1)) (region.endColumn += 1, changed = true)
  }
  return region
}

/** 0 -> "A", 26 -> "AA". */
export function columnName(index: number): string {
  let n = index + 1
  let name = ''
  while (n > 0) {
    const rem = (n - 1) % 26
    name = String.fromCharCode(65 + rem) + name
    n = Math.floor((n - 1) / 26)
  }
  return name
}

export function rectName(rect: Rect): string {
  const a = `${columnName(rect.startColumn)}${rect.startRow + 1}`
  const b = `${columnName(rect.endColumn)}${rect.endRow + 1}`
  return a === b ? a : `${a}:${b}`
}

function cellOf(address: string): { row: number; column: number } | null {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/.exec(address.trim())
  if (!m) return null
  let column = 0
  for (const ch of m[1].toUpperCase()) column = column * 26 + (ch.charCodeAt(0) - 64)
  const row = Number(m[2]) - 1
  return row < 0 ? null : { row, column: column - 1 }
}

export interface SheetRect extends Rect {
  /** Sheet name when the reference carried one (`Sheet2!A1:B4`, `'My sheet'!A1`). */
  sheet?: string
}

/** Parses `A1`, `A1:C9`, `$A$1:$C$9` and the same with a sheet prefix. */
export function parseRect(reference: string): SheetRect | null {
  let text = reference.trim()
  let sheet: string | undefined
  const bang = text.lastIndexOf('!')
  if (bang >= 0) {
    sheet = text.slice(0, bang).trim()
    if (sheet.startsWith("'") && sheet.endsWith("'")) sheet = sheet.slice(1, -1).replace(/''/g, "'")
    if (!sheet) return null
    text = text.slice(bang + 1)
  }
  const [a, b = a, extra] = text.split(':')
  if (extra !== undefined) return null
  const start = cellOf(a)
  const end = cellOf(b)
  if (!start || !end) return null
  const rect: SheetRect = {
    startRow: Math.min(start.row, end.row),
    endRow: Math.max(start.row, end.row),
    startColumn: Math.min(start.column, end.column),
    endColumn: Math.max(start.column, end.column),
  }
  if (sheet !== undefined) rect.sheet = sheet
  return rect
}

/** Sheet name as it must be written in a formula. */
export function quoteSheet(name: string): string {
  return /^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`
}

const CELL_REFERENCE = /(?<![A-Za-z0-9_.!'$])(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})(?![A-Za-z0-9_(])/g

/**
 * Rewrites the cell references of a formula after cells were moved. `remap`
 * says where a referenced cell went: a new position, `null` when the cell was
 * removed (the reference becomes #REF!), or `undefined` when it did not move.
 * References to other sheets and text inside string literals are left alone.
 */
export function remapReferences(formula: string, remap: (row: number, column: number) => { row: number; column: number } | null | undefined): string {
  // Odd-numbered pieces are double-quoted strings.
  return formula.split(/("(?:[^"]|"")*")/).map((piece, i) => {
    if (i % 2) return piece
    return piece.replace(CELL_REFERENCE, (match, columnLock: string, letters: string, rowLock: string, digits: string) => {
      let column = 0
      for (const ch of letters.toUpperCase()) column = column * 26 + (ch.charCodeAt(0) - 64)
      const moved = remap(Number(digits) - 1, column - 1)
      if (moved === undefined) return match
      if (moved === null) return '#REF!'
      return `${columnLock}${columnName(moved.column)}${rowLock}${moved.row + 1}`
    })
  }).join('')
}
