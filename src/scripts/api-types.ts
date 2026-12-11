/**
 * TypeScript declarations of the script API, as text, for the editor's
 * IntelliSense (Monaco's JavaScript language service reads them as an extra
 * library). Keep in step with src/scripts/client.ts.
 */
export const SCRIPT_API_DTS = `
/** A value in a cell: text, a number, a boolean, or "" for an empty cell. */
type CellValue = string | number | boolean | null

/** Formatting read from or applied to a range. Leave a field out to keep it as it is. */
interface CellFormat {
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strikethrough?: boolean
  /** Hex colour, e.g. "#c00000". */
  fontColor?: string
  /** Hex colour; null removes the fill. */
  fill?: string | null
  fontSize?: number
  fontName?: string
  /** Excel number format, e.g. "#,##0.00", "0%", "yyyy-mm-dd". */
  numberFormat?: string
  horizontalAlignment?: 'general' | 'left' | 'center' | 'right'
  verticalAlignment?: 'top' | 'middle' | 'bottom'
  wrapText?: boolean
}

interface SortKey {
  /** Column inside the range, from 0. */
  key: number
  ascending?: boolean
}

/**
 * A block of cells. Getting a range never fails; reading or writing one that does
 * not exist (a deleted sheet) rejects with an error.
 *
 * Every read and write is asynchronous: await the ones whose result you need.
 * Writes you do not await still happen in order, and the run waits for them.
 */
interface Range {
  /** "Sheet1!A1:B3". */
  getAddress(): Promise<string>
  getRowCount(): Promise<number>
  getColumnCount(): Promise<number>
  /** Row of the top-left cell, from 0. */
  getRowIndex(): Promise<number>
  /** Column of the top-left cell, from 0. */
  getColumnIndex(): Promise<number>
  /** Calculated values, row by row ("" for empty cells). */
  getValues(): Promise<CellValue[][]>
  /** The top-left cell's value. */
  getValue(): Promise<CellValue>
  /** Values as text. */
  getTexts(): Promise<string[][]>
  getText(): Promise<string>
  /** Formulas (e.g. "=SUM(A1:A3)"), or the value for cells without one. */
  getFormulas(): Promise<CellValue[][]>
  getFormula(): Promise<CellValue>
  getNumberFormats(): Promise<string[][]>
  /** Writes values; the array must have the range's shape. Text starting with "=" is a formula. */
  setValues(values: CellValue[][]): Promise<void>
  /** Writes one value into every cell of the range. */
  setValue(value: CellValue): Promise<void>
  setFormulas(formulas: CellValue[][]): Promise<void>
  /** One formula into every cell (references are not adjusted). */
  setFormula(formula: string): Promise<void>
  /** The top-left cell's format. */
  getFormat(): Promise<Required<CellFormat>>
  setFormat(format: CellFormat): Promise<void>
  setNumberFormat(numberFormat: string): Promise<void>
  clear(applyTo?: 'all' | 'contents' | 'formats'): Promise<void>
  /** Selects the range (and shows its sheet). */
  select(): Promise<void>
  merge(): Promise<void>
  unmerge(): Promise<void>
  /** Sorts the rows of the range; hasHeader keeps the first row in place. */
  sort(keys?: SortKey[], hasHeader?: boolean): Promise<void>
  /** Turns on AutoFilter for the range. */
  applyFilter(): Promise<void>
  /** A cell inside this range, counted from its top-left (0, 0). */
  getCell(row: number, column: number): Range
  /** The same size, moved by rows and columns. */
  getOffsetRange(rows: number, columns: number): Range
  /** Grown (or shrunk) by rows and columns at the bottom-right. */
  getResizedRange(deltaRows: number, deltaColumns: number): Range
  getEntireRow(): Range
  getEntireColumn(): Range
}

interface Worksheet {
  getName(): Promise<string>
  getId(): Promise<string>
  /** Position among the sheets, from 0. */
  getPosition(): Promise<number>
  setName(name: string): Promise<void>
  activate(): Promise<void>
  delete(): Promise<void>
  /** "A1", "B2:D10", "A:A", "3:5". */
  getRange(address?: string): Range
  /** One cell, from (0, 0) = A1. */
  getCell(row: number, column: number): Range
  /** From A1 to the last cell with anything in it. */
  getUsedRange(valuesOnly?: boolean): Range
  /** Inserts rows above beforeRow (1-based, as in the sheet). */
  insertRows(beforeRow: number, count?: number): Promise<void>
  deleteRows(startRow: number, count?: number): Promise<void>
  /** A column letter ("C") or number (3). */
  insertColumns(beforeColumn: string | number, count?: number): Promise<void>
  deleteColumns(startColumn: string | number, count?: number): Promise<void>
  /** Freezes the first rows and columns; (0, 0) unfreezes. */
  freezePanes(rows: number, columns?: number): Promise<void>
  /** Width in pixels. */
  setColumnWidth(column: string | number, width: number): Promise<void>
  /** Height in pixels; row is 1-based. */
  setRowHeight(row: number, height: number): Promise<void>
  setTabColor(color: string): Promise<void>
  removeFilter(): Promise<void>
}

interface Workbook {
  getName(): Promise<string>
  /** The sheet in view when this is called. */
  getActiveWorksheet(): Worksheet
  /** A sheet by name. Using it fails if there is no such sheet (see hasWorksheet). */
  getWorksheet(name: string): Worksheet
  hasWorksheet(name: string): Promise<boolean>
  getWorksheets(): Promise<Worksheet[]>
  /** Adds a sheet at the end (named Sheet<n> when no name is given). The active sheet does not change. */
  addWorksheet(name?: string): Worksheet
  /** The selection when this is called. */
  getSelectedRange(): Range
  /** The top-left cell of the selection. */
  getActiveCell(): Range
  /** Recalculates every formula and waits for the results. */
  calculate(): Promise<void>
  /** The latest results of the workbook's spreadsheet tests (Review > Spreadsheet Tests); null when there are none to read. */
  getTestResults(): Promise<{
    passed: number
    failed: number
    errors: number
    warnings: number
    invalid: number
    tests: Array<{ name: string; kind: string; severity: 'error' | 'warning'; status: 'pass' | 'fail' | 'invalid' | 'off'; detail: string; failedCells: number; cells: string[] }>
  } | null>
  /** The data model, read-only: data tables (with calculated columns), relationships ("Sales[ProductId]" -> "Products[ProductId]") and measures. */
  getDataModel(): Promise<{
    tables: Array<{ name: string; rows: number; columns: Array<{ name: string; type: string; calculated?: string }> }>
    relationships: Array<{ from: string; to: string; cardinality: string; active: boolean; crossFilter: string }>
    measures: Array<{ table: string; name: string; expression: string; format: string | null }>
  }>
}

/** The workbook the script runs on. */
declare const workbook: Workbook

/**
 * Only when the workbook allows its scripts to use the network (Scripts > Settings);
 * otherwise calling it throws.
 */
declare function fetch(input: string, init?: { method?: string; headers?: Record<string, string>; body?: string }): Promise<{ ok: boolean; status: number; text(): Promise<string>; json(): Promise<any> }>

/** Writes to the Output pane of the script editor. */
declare const console: {
  log(...values: unknown[]): void
  info(...values: unknown[]): void
  warn(...values: unknown[]): void
  error(...values: unknown[]): void
}
`

/** Where the editor shows the library (a file name Monaco uses in hovers). */
export const SCRIPT_API_DTS_PATH = 'file:///spreadsheet-scripts.d.ts'
