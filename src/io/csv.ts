import type { ICellData, IWorkbookData, IWorksheetData } from '@univerjs/presets'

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

function csvCell(text: string): ICellData | null {
  if (text === '') return null
  // Keep values like "007" as text so leading zeros survive.
  const leadingZero = /^[+-]?0\d/.test(text)
  if (!leadingZero && text.length <= 15 && NUMBER_PATTERN.test(text)) return { v: Number(text), t: 2 }
  if (text === 'TRUE' || text === 'FALSE') return { v: text === 'TRUE' ? 1 : 0, t: 3 }
  return { v: text, t: 1 }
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

/** Exports one sheet's values (not formulas) as CSV text. */
export function sheetToCsv(sheet: Partial<IWorksheetData>): Uint8Array {
  const cellData = sheet.cellData ?? {}
  const rowKeys = Object.keys(cellData).map(Number)
  const lastRow = rowKeys.length ? Math.max(...rowKeys) : -1
  const rows: string[][] = []
  for (let r = 0; r <= lastRow; r++) {
    const row = cellData[r] ?? {}
    const columnKeys = Object.keys(row).map(Number)
    const lastColumn = columnKeys.length ? Math.max(...columnKeys) : -1
    const out: string[] = []
    for (let c = 0; c <= lastColumn; c++) {
      const cell = row[c]
      if (!cell || cell.v === null || cell.v === undefined) out.push('')
      else if (cell.t === 3) out.push(cell.v === 1 || cell.v === true ? 'TRUE' : 'FALSE')
      else out.push(String(cell.v))
    }
    rows.push(out)
  }
  return new TextEncoder().encode(formatCsv(rows))
}
