import type { PrintCell, PrintCellStyle, SheetSource } from '../../src/print/layout'
import type { CellRange } from '../../src/print/model'

export const plainStyle = (patch: Partial<PrintCellStyle> = {}): PrintCellStyle => ({
  font: { family: 'Arial', size: 11, bold: false, italic: false, underline: false, strike: false },
  color: '#000000',
  fill: null,
  hAlign: null,
  vAlign: 'bottom',
  wrap: false,
  indent: 0,
  borders: {},
  ...patch,
})

export interface FakeSheet {
  rows?: number
  columns?: number
  /** Points. */
  rowHeight?: number | ((row: number) => number)
  columnWidth?: number | ((column: number) => number)
  hiddenRows?: number[]
  hiddenColumns?: number[]
  cells?: Record<string, string | number | PrintCell>
  merges?: CellRange[]
  used?: CellRange | null
  name?: string
}

/** "B3" -> [2, 1] */
function at(address: string): [number, number] {
  const m = /^([A-Z]+)(\d+)$/.exec(address)!
  let column = 0
  for (const ch of m[1]) column = column * 26 + ch.charCodeAt(0) - 64
  return [Number(m[2]) - 1, column - 1]
}

/** A sheet for pagination and layout tests, with sizes in points. */
export function fakeSheet(spec: FakeSheet = {}): SheetSource {
  const rows = spec.rows ?? 1000
  const columns = spec.columns ?? 100
  const hiddenRows = new Set(spec.hiddenRows ?? [])
  const hiddenColumns = new Set(spec.hiddenColumns ?? [])
  const cells = new Map<string, PrintCell>()
  let used: CellRange | null = null
  for (const [address, value] of Object.entries(spec.cells ?? {})) {
    const [row, column] = at(address)
    const cell: PrintCell = typeof value === 'object'
      ? value
      : { text: String(value), kind: typeof value === 'number' ? 'number' : 'text', style: plainStyle() }
    cells.set(`${row}:${column}`, cell)
    used = used
      ? { startRow: Math.min(used.startRow, row), endRow: Math.max(used.endRow, row), startColumn: Math.min(used.startColumn, column), endColumn: Math.max(used.endColumn, column) }
      : { startRow: row, endRow: row, startColumn: column, endColumn: column }
  }
  const size = (value: number | ((i: number) => number) | undefined, fallback: number) => (i: number) => (typeof value === 'function' ? value(i) : value ?? fallback)
  const rowSize = size(spec.rowHeight, 15)
  const columnSize = size(spec.columnWidth, 48)
  return {
    name: spec.name ?? 'Sheet1',
    rowCount: rows,
    columnCount: columns,
    rowHeight: (row) => (hiddenRows.has(row) ? 0 : rowSize(row)),
    columnWidth: (column) => (hiddenColumns.has(column) ? 0 : columnSize(column)),
    usedRange: spec.used !== undefined ? spec.used : used,
    cell: (row, column) => cells.get(`${row}:${column}`) ?? null,
    merges: spec.merges ?? [],
    drawings: [],
  }
}

/** Fills A1 down to `lastRow` (1-based) and across to `lastColumn` (0-based index) with "r,c" text. */
export function filled(lastRow: number, lastColumn: number, extra: FakeSheet = {}): SheetSource {
  const cells: Record<string, string> = {}
  for (let r = 0; r < lastRow; r++) {
    for (let c = 0; c <= lastColumn; c++) {
      let name = ''
      let n = c + 1
      while (n > 0) {
        name = String.fromCharCode(65 + ((n - 1) % 26)) + name
        n = Math.floor((n - 1) / 26)
      }
      cells[`${name}${r + 1}`] = `${r},${c}`
    }
  }
  return fakeSheet({ ...extra, cells: { ...cells, ...(extra.cells ?? {}) } })
}
