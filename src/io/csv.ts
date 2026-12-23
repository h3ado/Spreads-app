import type { ICellData, IStyleData, IWorkbookData, IWorksheetData, Nullable } from '@univerjs/presets'
import { dateToSerial, formatValue, isDatePattern } from '../charts/format'

/** Parses CSV text (RFC 4180: quoted fields, doubled quotes, newlines inside quotes). */
export function parseCsv(text: string, delimiter = ','): string[][] {
  const rows: string[][] = []
  let row: string[] = []
  let field = ''
  let quoted = false
  let i = text.charCodeAt(0) === 0xfeff ? 1 : 0 // skip byte-order mark

  for (; i < text.length; i++) {
    const ch = text[i]
    if (quoted) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"'
          i++
        } else {
          quoted = false
        }
      } else {
        field += ch
      }
    } else if (ch === '"' && field === '') {
      quoted = true
    } else if (ch === delimiter) {
      row.push(field)
      field = ''
    } else if (ch === '\n' || ch === '\r') {
      if (ch === '\r' && text[i + 1] === '\n') i++
      row.push(field)
      rows.push(row)
      row = []
      field = ''
    } else {
      field += ch
    }
  }
  if (field !== '' || row.length) {
    row.push(field)
    rows.push(row)
  }
  return rows
}

function escapeField(value: string, delimiter: string): string {
  return value.includes('"') || value.includes(delimiter) || /[\r\n]/.test(value) ? `"${value.replace(/"/g, '""')}"` : value
}

export function formatCsv(rows: string[][], delimiter = ','): string {
  return rows.map((row) => row.map((field) => escapeField(field, delimiter)).join(delimiter)).join('\r\n')
}

const NUMBER_PATTERN = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/
/** 1,234.50 · $1,234.50 · -$5 · (9.99) · 12.5%: a number as someone (or a bank) writes it. */
const WRITTEN_NUMBER = /^(\()?([+-])?([$£€])?((?:\d{1,3}(?:,\d{3})+|\d+)(\.\d+)?)(%)?(\))?$/
const ISO_DATE = /^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{2}):(\d{2})(?::(\d{2}))?)?$/

/** A number written with separators, a currency or a percent sign, as the number and the format that shows it so. */
function writtenNumber(text: string): ICellData | null {
  const m = WRITTEN_NUMBER.exec(text)
  if (!m || !!m[1] !== !!m[7] || (m[1] && m[2]) || /^0\d/.test(m[4]) || m[4].replace(/\D/g, '').length > 15) return null
  const digits = Number(m[4].replace(/,/g, ''))
  const value = m[1] || m[2] === '-' ? -digits : digits
  const decimals = m[5] ? `.${'0'.repeat(m[5].length - 1)}` : ''
  const plain = m[6] || (!m[3] && !m[4].includes(',')) ? `0${decimals}` : `#,##0${decimals}`
  const pattern = `${m[3] ?? ''}${plain}${m[6] ?? ''}`
  return { v: m[6] ? Number((value / 100).toPrecision(15)) : value, t: 2, s: { n: { pattern: m[1] ? `${pattern}_);(${pattern})` : m[3] ? `${pattern};-${pattern}` : pattern } } }
}

/** 2026-01-31 and 2026-01-31 14:05 as dates; 01/02/2026 stays text, since it is a different day in different countries. */
function isoDate(text: string): ICellData | null {
  const m = ISO_DATE.exec(text)
  if (!m) return null
  const [year, month, day, hour, minute, second] = m.slice(1).map((part) => Number(part ?? 0))
  const date = new Date(Date.UTC(year, month - 1, day, hour, minute, second))
  if (year < 1901 || date.toISOString().slice(0, 10) !== text.slice(0, 10) || hour > 23 || minute > 59 || second > 59) return null
  return { v: dateToSerial(date), t: 2, s: { n: { pattern: `yyyy-mm-dd${m[4] ? ` hh:mm${m[6] ? ':ss' : ''}` : ''}` } } }
}

function csvCell(text: string): ICellData | null {
  if (text === '') return null
  // Keep values like "007" as text so leading zeros survive.
  const leadingZero = /^[+-]?0\d/.test(text)
  if (!leadingZero && text.length <= 15 && NUMBER_PATTERN.test(text)) return { v: Number(text), t: 2 }
  if (text === 'TRUE' || text === 'FALSE') return { v: text === 'TRUE' ? 1 : 0, t: 3 }
  return (/\d/.test(text) && (writtenNumber(text.trim()) ?? isoDate(text.trim()))) || { v: text, t: 1 }
}

export function csvToWorkbook(bytes: Uint8Array, name: string): Partial<IWorkbookData> {
  const text = new TextDecoder('utf-8').decode(bytes)
  const firstLine = text.slice(0, text.search(/[\r\n]/) >>> 0)
  const delimiter = firstLine.split('\t').length > firstLine.split(',').length ? '\t' : firstLine.split(';').length > firstLine.split(',').length ? ';' : ','
  const rows = parseCsv(text, delimiter)

  const cellData: Record<number, Record<number, ICellData>> = {}
  let columns = 0
  rows.forEach((row, r) => {
    columns = Math.max(columns, row.length)
    row.forEach((text, c) => {
      const cell = csvCell(text)
      if (cell) (cellData[r] ??= {})[c] = cell
    })
  })

  const sheet: Partial<IWorksheetData> = {
    id: 'sheet-1',
    name: name.replace(/\.[^.]+$/, '').slice(0, 31) || 'Sheet1',
    cellData,
    rowCount: Math.max(1000, rows.length + 200),
    columnCount: Math.max(26, columns + 10),
  }
  return { name, sheets: { 'sheet-1': sheet }, sheetOrder: ['sheet-1'] }
}

/** What exporting needs besides the sheet: the workbook's styles, and the values dynamic arrays spill (the cells do not hold them). */
export interface CsvContext {
  styles?: IWorkbookData['styles']
  spilled?: Record<number, Record<number, Nullable<ICellData>> | undefined>
}

/** Exports one sheet's values (not formulas) as CSV text. Numbers are written in full, dates and times as the sheet shows them. */
export function sheetToCsv(sheet: Partial<IWorksheetData>, { styles, spilled }: CsvContext = {}): Uint8Array {
  const cellData = sheet.cellData ?? {}
  const filled = (cell: Nullable<ICellData>) => !!cell && ((cell.v !== null && cell.v !== undefined) || !!cell.p)
  const lastKey = (...sources: Array<object | undefined>) => sources.reduce((last: number, source) => Object.keys(source ?? {}).reduce((max, key) => Math.max(max, Number(key)), last), -1)
  const lastRow = lastKey(cellData, spilled)
  const rows: string[][] = []
  for (let r = 0; r <= lastRow; r++) {
    const row = cellData[r] ?? {}
    const lastColumn = lastKey(row, spilled?.[r])
    const out: string[] = []
    for (let c = 0; c <= lastColumn; c++) {
      const own = row[c]
      const cell = filled(own) && own.v !== '' ? own : spilled?.[r]?.[c] ?? own
      const text = cell?.p?.body?.dataStream
      if (!cell || !filled(cell)) out.push('')
      // Text with line breaks or mixed fonts is kept as a document: lines end in \r, the whole in \r\n.
      else if (text !== undefined) out.push(text.replace(/\r\n$/, '').replace(/\r\n?/g, '\n'))
      else if (cell.t === 3) out.push(cell.v === 1 || cell.v === true ? 'TRUE' : 'FALSE')
      else {
        const style = typeof own?.s === 'string' ? styles?.[own.s] : own?.s
        const pattern = (style as IStyleData | undefined)?.n?.pattern
        out.push(typeof cell.v === 'number' && isDatePattern(pattern) ? formatValue(cell.v, pattern) : String(cell.v))
      }
    }
    rows.push(out)
  }
  return new TextEncoder().encode(formatCsv(rows))
}
