import type { ICellData, IWorkbookData, IWorksheetData } from '@univerjs/presets'
import ExcelJS from 'exceljs'
import { parseRange, rangeName } from '../a1'
import { addFormulaPrefixes, needsArrayEvaluation, stripFormulaPrefixes } from './formulas'
import { richTextIn, richTextOut } from './richtext'
import { colorIn, colorOut, styleIn, styleOut, type StyleTable, type XlsxColor } from './styles'

/**
 * Cell values, formulas and per-cell formatting, plus the sheet-level layout that
 * ExcelJS handles well: column widths, row heights, hidden rows/columns, merges,
 * frozen panes, tab colour.
 */

export const PX_PER_CHAR = 7
export const COLUMN_PADDING_PX = 5
export const PX_PER_POINT = 4 / 3
export const DEFAULT_ROW_HEIGHT_PX = 24
const EXCEL_EPOCH_OFFSET_DAYS = 25569 // days between 1899-12-30 and 1970-01-01
const MS_PER_DAY = 86_400_000

/** An array formula as ExcelJS reads and writes it; its own type definitions leave these two fields out. */
export type ArrayFormulaValue = ExcelJS.CellFormulaValue & { shareType: 'array'; ref: string }

export function dateToSerial(date: Date, date1904: boolean): number {
  const serial = date.getTime() / MS_PER_DAY + EXCEL_EPOCH_OFFSET_DAYS
  return date1904 ? serial - 1462 : serial
}

function plainText(value: unknown): string {
  if (value == null) return ''
  if (typeof value === 'object' && 'richText' in (value as object)) {
    return (value as ExcelJS.CellRichTextValue).richText.map((run) => run.text).join('')
  }
  return String(value)
}

function valueIn(value: ExcelJS.CellValue | undefined, date1904: boolean): Pick<ICellData, 'v' | 't'> {
  if (value === null || value === undefined) return {}
  if (typeof value === 'number') return { v: value, t: 2 }
  if (typeof value === 'string') return { v: value, t: 1 }
  if (typeof value === 'boolean') return { v: value ? 1 : 0, t: 3 }
  // ExcelJS has already turned the file's serial (1900 or 1904 system) into a date; the app counts from 1900.
  if (value instanceof Date) return { v: dateToSerial(value, false), t: 2 }
  if ('error' in value) return { v: String(value.error), t: 1 }
  if ('richText' in value) return { v: plainText(value), t: 1 }
  if ('hyperlink' in value) return { v: plainText(value.text), t: 1 }
  return {}
}

export interface CellImportOptions {
  date1904: boolean
  theme: readonly string[]
  /** Called once per cell whose text has runs in more than one format. */
  onRichText?: () => void
  /** Called for cells whose protection differs from Excel's default (locked, formula shown). */
  onProtection?: (row: number, column: number, locked: boolean, hidden: boolean) => void
}

function cellIn(cell: ExcelJS.Cell, options: CellImportOptions): ICellData | null {
  const out: ICellData = {}
  if (cell.type === ExcelJS.ValueType.Formula) {
    const formula = cell.formula
    if (formula) out.f = `=${stripFormulaPrefixes(formula)}`
    // Keep Excel's last-calculated value so the sheet shows numbers before the first recalculation.
    Object.assign(out, valueIn(cell.result as ExcelJS.CellValue, options.date1904))
  } else if (cell.type !== ExcelJS.ValueType.Merge) {
    const value = cell.value
    Object.assign(out, valueIn(value, options.date1904))
    if (value && typeof value === 'object' && 'richText' in value) {
      const p = richTextIn((value as ExcelJS.CellRichTextValue).richText, options.theme)
      if (p) {
        out.p = p
        options.onRichText?.()
      }
    }
  }
  return Object.keys(out).length ? out : null
}

export function scalarOut(cell: ICellData): string | number | boolean | undefined {
  if (cell.p?.body?.dataStream) return cell.p.body.dataStream.replace(/\r\n$/, '').replace(/\r/g, '\n')
  const v = cell.v
  if (v === null || v === undefined || v === '') return undefined
  if (cell.t === 3) return v === 1 || v === true || v === 'TRUE'
  if (cell.t === 2 && typeof v !== 'number') {
    const n = Number(v)
    return Number.isNaN(n) ? String(v) : n
  }
  return v
}

/** Reads one worksheet's cells and layout into Univer's sheet data. */
export function importSheetCells(ws: ExcelJS.Worksheet, styles: StyleTable, options: CellImportOptions): Partial<IWorksheetData> {
  const cellData: Record<number, Record<number, ICellData>> = {}
  const rowData: Record<number, { h?: number; hd?: 0 | 1 }> = {}
  const columnData: Record<number, { w?: number; hd?: 0 | 1 }> = {}
  let lastRow = 0
  let lastColumn = 0

  // Array formulas, dynamic (spilling) or legacy (Ctrl+Shift+Enter): the file stores the formula
  // in the top-left cell of its range and plain cached values in the rest. Importing those
  // values as constants would block the spill (#SPILL!), so they are left for the formula to fill.
  const arrayRanges: Array<{ range: NonNullable<ReturnType<typeof parseRange>>; anchor: string }> = []
  ws.eachRow((row) => {
    row.eachCell((cell) => {
      const value = cell.value as Partial<ArrayFormulaValue> | null
      if (cell.type !== ExcelJS.ValueType.Formula || value?.shareType !== 'array' || !value.ref) return
      const range = parseRange(value.ref)
      if (range && (range.endRow > range.startRow || range.endColumn > range.startColumn)) arrayRanges.push({ range, anchor: cell.address })
    })
  })
  const spilledInto = (r: number, c: number, address: string) => arrayRanges.some(({ range, anchor }) => (
    anchor !== address && r >= range.startRow && r <= range.endRow && c >= range.startColumn && c <= range.endColumn
  ))

  ws.eachRow({ includeEmpty: true }, (row, rowNumber) => {
    const r = rowNumber - 1
    if (row.height) rowData[r] = { ...rowData[r], h: Math.round(row.height * PX_PER_POINT) }
    if (row.hidden) rowData[r] = { ...rowData[r], hd: 1 }
    row.eachCell({ includeEmpty: true }, (cell, columnNumber) => {
      const c = columnNumber - 1
      const data = (arrayRanges.length && spilledInto(r, c, cell.address) ? null : cellIn(cell, options)) ?? {}
      // A formula that arrives with a value is not recalculated on load, and its spill cells were
      // just left out. Dropping the cached value makes the engine calculate it, and so fill them.
      if (arrayRanges.some(({ anchor }) => anchor === cell.address)) {
        delete data.v
        delete data.t
      }
      const protection = cell.protection
      if (protection && (protection.locked === false || protection.hidden === true)) options.onProtection?.(r, c, protection.locked !== false, protection.hidden === true)
      const style = styleIn(cell, options.theme)
      if (style) data.s = styles.intern(style)
      if (!Object.keys(data).length) return
      ;(cellData[r] ??= {})[c] = data
      lastRow = Math.max(lastRow, r)
      lastColumn = Math.max(lastColumn, c)
    })
  })

  // `ws.columns` also covers columns that have settings but no cells (e.g. a hidden empty column).
  ;(ws.columns ?? []).forEach((column, i) => {
    if (!column) return
    if (column.width) columnData[i] = { ...columnData[i], w: Math.round(column.width * PX_PER_CHAR + COLUMN_PADDING_PX) }
    if (column.hidden) columnData[i] = { ...columnData[i], hd: 1 }
  })

  const merges: string[] = (ws.model as unknown as { merges?: string[] }).merges ?? []
  const mergeData = merges.map(parseRange).filter((r) => r !== null)

  const view = ws.views?.[0]
  const frozenColumns = view?.state === 'frozen' ? view.xSplit ?? 0 : 0
  const frozenRows = view?.state === 'frozen' ? view.ySplit ?? 0 : 0

  const sheet: Partial<IWorksheetData> = {
    name: ws.name,
    cellData,
    rowData,
    columnData,
    mergeData,
    rowCount: Math.max(1000, lastRow + 200),
    columnCount: Math.max(26, lastColumn + 10),
    hidden: ws.state === 'visible' ? 0 : 1,
    showGridlines: view?.showGridLines === false ? 0 : 1,
    freeze: {
      xSplit: frozenColumns,
      ySplit: frozenRows,
      startRow: frozenRows > 0 ? frozenRows : -1,
      startColumn: frozenColumns > 0 ? frozenColumns : -1,
    },
  }
  const tabColor = colorIn(ws.properties?.tabColor as XlsxColor, options.theme)
  if (tabColor) sheet.tabColor = tabColor
  return sheet
}

export interface XlsxSheetSpills {
  /** Spill range of each dynamic-array formula, by the formula cell's row then column. */
  ranges: Record<number, Record<number, { startRow: number; endRow: number; startColumn: number; endColumn: number } | null | undefined>>
  /** Calculated value of every cell inside a spill range. */
  cells: Record<number, Record<number, ICellData | null | undefined>>
}

export interface CellExportOptions {
  styles: IWorkbookData['styles'] | undefined
  spills?: XlsxSheetSpills
  resolveFormula?: (row: number, column: number) => string | null | undefined
  /** Lets a caller replace a formula before it is written (e.g. =SQL() becomes its value). */
  filterFormula?: (formula: string, row: number, column: number) => string | null
}

/** Adds a worksheet's cells and layout. Returns the addresses to mark as dynamic-array formulas. */
export function exportSheetCells(ws: ExcelJS.Worksheet, sheet: Partial<IWorksheetData>, options: CellExportOptions): Set<string> {
  const styleCache = new Map<string, Partial<ExcelJS.Style>>()
  const lookupStyle = (s: ICellData['s']): Partial<ExcelJS.Style> | null => {
    if (!s) return null
    if (typeof s === 'string') {
      let cached = styleCache.get(s)
      if (!cached) {
        const def = options.styles?.[s]
        if (!def) return null
        cached = styleOut(def)
        styleCache.set(s, cached)
      }
      return cached
    }
    return styleOut(s)
  }
  const spills = options.spills
  const dynamic = new Set<string>()

  for (const [c, column] of Object.entries(sheet.columnData ?? {})) {
    if (!column) continue
    const target = ws.getColumn(Number(c) + 1)
    if (column.w) target.width = Math.max(0, (column.w - COLUMN_PADDING_PX) / PX_PER_CHAR)
    if (column.hd) target.hidden = true
  }
  for (const [r, row] of Object.entries(sheet.rowData ?? {})) {
    if (!row) continue
    const target = ws.getRow(Number(r) + 1)
    if (row.h) target.height = row.h / PX_PER_POINT
    if (row.hd) {
      target.hidden = true
      // The xlsx writer drops rows that have neither cells nor a height, which would lose the hidden flag.
      if (!row.h) target.height = (sheet.defaultRowHeight ?? DEFAULT_ROW_HEIGHT_PX) / PX_PER_POINT
    }
  }

  for (const [rKey, row] of Object.entries(sheet.cellData ?? {})) {
    if (!row) continue
    const r = Number(rKey)
    for (const [cKey, cell] of Object.entries(row as Record<string, ICellData | undefined>)) {
      if (!cell) continue
      const c = Number(cKey)
      const out = ws.getCell(r + 1, c + 1)
      let formula = cell.f ?? (cell.si ? options.resolveFormula?.(r, c) : null)
      if (formula && options.filterFormula) formula = options.filterFormula(formula, r, c)
      const scalar = scalarOut(cell)
      if (formula && formula.startsWith('=')) {
        const body = formula.slice(1)
        const spill = spills?.ranges[r]?.[c]
        if (spill || needsArrayEvaluation(body)) {
          // Written as an array formula over its spill range (or its own cell when it does array
          // maths but returns one value); the cm="1" that makes it dynamic is added afterwards.
          const ref = rangeName(spill ?? { startRow: r, endRow: r, startColumn: c, endColumn: c })
          out.value = { formula: addFormulaPrefixes(body), result: scalar, shareType: 'array', ref } as ArrayFormulaValue
          dynamic.add(out.address)
        } else {
          out.value = { formula: addFormulaPrefixes(body), result: scalar } as ExcelJS.CellFormulaValue
        }
      } else {
        const rich = cell.p ? richTextOut(cell.p) : null
        if (rich) out.value = { richText: rich }
        else if (scalar !== undefined) out.value = scalar
      }
      const style = lookupStyle(cell.s)
      if (style) Object.assign(out, style)
    }
  }

  // Cached results for the cells a formula spills into, so the file shows values before Excel recalculates.
  for (const [rKey, row] of Object.entries(spills?.cells ?? {})) {
    for (const [cKey, cell] of Object.entries(row ?? {})) {
      const r = Number(rKey)
      const c = Number(cKey)
      // The formula cell itself and anything the sheet stores were written above.
      if (!cell || sheet.cellData?.[r]?.[c]?.f || sheet.cellData?.[r]?.[c]?.si) continue
      const scalar = scalarOut(cell)
      if (scalar !== undefined) ws.getCell(r + 1, c + 1).value = scalar
    }
  }

  for (const merge of sheet.mergeData ?? []) ws.mergeCells(rangeName(merge))
  return dynamic
}

export function sheetViewOut(sheet: Partial<IWorksheetData>): Partial<ExcelJS.WorksheetView> {
  const frozenColumns = sheet.freeze?.xSplit ?? 0
  const frozenRows = sheet.freeze?.ySplit ?? 0
  return frozenColumns || frozenRows
    ? { state: 'frozen', xSplit: frozenColumns, ySplit: frozenRows, showGridLines: sheet.showGridlines !== 0 }
    : { state: 'normal', showGridLines: sheet.showGridlines !== 0 }
}

export function tabColorOut(sheet: Partial<IWorksheetData>): { tabColor: { argb: string } | undefined } | undefined {
  return sheet.tabColor ? { tabColor: colorOut(sheet.tabColor) } : undefined
}
