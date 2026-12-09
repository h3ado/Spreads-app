/**
 * The output of a ToolPak tool before it reaches a sheet: a sparse grid of
 * values with a few style marks, plus the charts to draw from parts of it.
 * Pure data, so every tool can be checked in tests without a workbook.
 */
export type CellValue = number | string | boolean | null

/** Error values Excel writes into ToolPak output. */
export type ErrorValue = '#N/A' | '#DIV/0!' | '#NUM!'

export interface Style {
  italic?: boolean
  bold?: boolean
  /** Thin line above / below the cell. */
  top?: boolean
  bottom?: boolean
  center?: boolean
  /** Number format. */
  format?: string
}

export interface OutCell {
  value: CellValue
  error?: ErrorValue
  style?: Style
}

export interface ChartRequest {
  type: 'column' | 'line' | 'scatter' | 'combo'
  title: string
  /** Range inside the output, relative to its top-left cell. The first row holds series names. */
  range: { startRow: number; endRow: number; startColumn: number; endColumn: number }
  xTitle?: string
  yTitle?: string
  /** Series (0-based, after the category/X column) drawn as a line on the secondary axis of a combo chart. */
  secondaryLine?: number
  /** Scatter: draw this series (0-based) as a line without markers. */
  lineSeries?: number[]
}

export class Grid {
  readonly cells = new Map<number, Map<number, OutCell>>()
  readonly charts: ChartRequest[] = []
  rows = 0
  columns = 0

  set(row: number, column: number, value: CellValue | OutCell, style?: Style): void {
    const cell: OutCell = value !== null && typeof value === 'object' ? { ...value } : { value }
    if (style) cell.style = { ...cell.style, ...style }
    let line = this.cells.get(row)
    if (!line) this.cells.set(row, (line = new Map()))
    line.set(column, cell)
    this.rows = Math.max(this.rows, row + 1)
    this.columns = Math.max(this.columns, column + 1)
  }

  /** A number, or Excel's error when it is not defined. */
  number(row: number, column: number, value: number | null | undefined, error: ErrorValue = '#N/A', style?: Style): void {
    if (value === null || value === undefined || !Number.isFinite(value)) this.set(row, column, { value: null, error }, style)
    else this.set(row, column, value, style)
  }

  get(row: number, column: number): OutCell | undefined {
    return this.cells.get(row)?.get(column)
  }

  /** Adds style marks to a cell, creating an empty one if needed. */
  mark(row: number, column: number, style: Style): void {
    const cell = this.get(row, column)
    if (cell) cell.style = { ...cell.style, ...style }
    else this.set(row, column, null, style)
  }

  /** Excel's table look: italic header row with lines above and below it, a line under the last row. */
  table(headerRow: number, lastRow: number, startColumn: number, endColumn: number, centerHeader = false): void {
    for (let c = startColumn; c <= endColumn; c++) {
      this.mark(headerRow, c, { italic: true, top: true, bottom: true, ...(centerHeader ? { center: true } : {}) })
      this.mark(lastRow, c, { bottom: true })
    }
  }

  /** Plain values, row by row (errors as their text); for tests and previews. */
  values(): Array<Array<CellValue>> {
    return Array.from({ length: this.rows }, (_, r) => Array.from({ length: this.columns }, (_, c) => {
      const cell = this.get(r, c)
      return cell?.error ?? cell?.value ?? null
    }))
  }
}

/** A problem with the tool's input that the user can fix; shown as is. */
export class ToolError extends Error {}
