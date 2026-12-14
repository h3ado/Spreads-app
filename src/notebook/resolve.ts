/**
 * Turns what a notebook block names (a range, an Excel table, a structured
 * reference, a defined name, a pivot or a query) into cells on a sheet, and
 * reads those cells the way they display: the number format applied (Univer's
 * cell interceptors, through src/print/cells.ts) and the colours made safe
 * (`safeCssColor`). No DOM: runs headless in the tests.
 */
import type { IStyleData, Workbook, Worksheet } from '@univerjs/presets'
import type { CellRange } from '../io/a1'
import { parseSourceRef } from '../charts/ranges'
import { readCell } from '../print/cells'
import { safeCssColor } from '../security/css-color'
import { findTable, rewriteStructuredReferences, type TableInfo } from '../tables/structured-refs'
import { tablesOf } from '../tables/layout'

export interface CellView {
  text: string
  kind: 'number' | 'text' | 'boolean' | 'error' | 'empty'
  /** Plain colour syntax only (or absent). */
  color?: string
  fill?: string
  bold?: boolean
  italic?: boolean
  align?: 'left' | 'center' | 'right'
}

export interface TableView {
  /** Where the cells are, e.g. `Sales!A1:C20`. */
  source: string
  /** First row is a header row (tables, pivots, queries, or a text row over data). */
  header: boolean
  rows: CellView[][]
  /** Rows the source has (including the header); `rows` may be fewer. */
  totalRows: number
  columns: number
}

export interface Target {
  sheetId: string
  sheetName: string
  range: CellRange
  /** The reference names a table (its first row is the header). */
  table: boolean
}

/** At most this many columns are read for a table block. */
export const MAX_COLUMNS = 50

const quote = (name: string) => (/^[A-Za-z_][A-Za-z0-9_.]*$/.test(name) ? name : `'${name.replace(/'/g, "''")}'`)

export function sheetByName(workbook: Workbook, name: string): Worksheet | null {
  const lower = name.toLowerCase()
  return workbook.getSheets().find((sheet) => sheet.getName().toLowerCase() === lower) ?? null
}

/** The sheet that references without a sheet name mean: the first sheet of the workbook. */
export function contextSheet(workbook: Workbook): Worksheet | null {
  return workbook.getSheets()[0] ?? null
}

/** A defined name's reference text (`=Sheet1!$A$1:$B$4`), if the workbook has the name. */
function definedNameRef(workbook: Workbook, name: string): string | null {
  const lower = name.toLowerCase()
  const names = (workbook.getSnapshot() as { definedNames?: Array<{ name?: string; formulaOrRefString?: string }> }).definedNames ?? []
  return names.find((n) => String(n.name ?? '').toLowerCase() === lower)?.formulaOrRefString ?? null
}

export interface ResolveContext {
  workbook: Workbook
  /** Looks a defined name up (the facade's name service); falls back to the snapshot. */
  definedName?: (name: string) => string | null
  /** Excel tables of the workbook (src/tables/layout.ts by default). */
  tables?: TableInfo[]
}

/** Where a reference points, or a message saying why it does not. */
export function resolveRef(ref: string, ctx: ResolveContext): Target | { error: string } {
  const text = String(ref ?? '').trim().replace(/^=/, '')
  if (!text) return { error: 'Choose a range, a table or a name.' }
  const { workbook } = ctx
  const fromRef = (refText: string, table: boolean): Target | null => {
    const parsed = parseSourceRef(refText)
    if (!parsed) return null
    const sheet = parsed.sheet ? sheetByName(workbook, parsed.sheet) : contextSheet(workbook)
    if (!sheet) return null
    return { sheetId: sheet.getSheetId(), sheetName: sheet.getName(), range: parsed.range, table }
  }
  const direct = fromRef(text, false)
  if (direct) return direct
  if (/^[^!]+!/.test(text) && parseSourceRef(text.replace(/^[^!]+!/, ''))) return { error: `There is no sheet named in ${text}.` }

  const tables = ctx.tables ?? tablesOf(workbook.getUnitId())
  const ctxTables = { tables }
  const table = findTable(ctxTables, text)
  if (table) {
    const sheet = sheetByName(workbook, table.sheetName)
    if (!sheet) return { error: `The sheet of ${table.name} is missing.` }
    const range = { ...table.range, endRow: table.range.endRow + (table.totalsRowCount || 0) }
    return { sheetId: sheet.getSheetId(), sheetName: sheet.getName(), range, table: table.hasHeader }
  }
  if (text.includes('[')) {
    const rewritten = rewriteStructuredReferences(`=${text}`, ctxTables)
    if (rewritten !== `=${text}`) {
      const target = fromRef(rewritten.slice(1), false)
      if (target) return target
      return { error: `${text} does not name cells (${rewritten.slice(1)}).` }
    }
  }
  const named = ctx.definedName?.(text) ?? definedNameRef(workbook, text)
  if (named) {
    const target = fromRef(named.replace(/^=/, '').replace(/\$/g, ''), false)
    if (target) return target
    return { error: `The name ${text} is not a single range.` }
  }
  return { error: `${text} is not a range, a table or a name in this workbook.` }
}

export function targetText(target: Target): string {
  const { range } = target
  const col = (c: number) => {
    let n = c + 1
    let s = ''
    while (n > 0) {
      const rem = (n - 1) % 26
      s = String.fromCharCode(65 + rem) + s
      n = Math.floor((n - 1) / 26)
    }
    return s
  }
  const a = `${col(range.startColumn)}${range.startRow + 1}`
  const b = `${col(range.endColumn)}${range.endRow + 1}`
  return `${quote(target.sheetName)}!${a === b ? a : `${a}:${b}`}`
}

/** One cell as a notebook shows it: display text, and colours only when they are plain colour syntax. */
export function cellView(text: string, kind: CellView['kind'], style: IStyleData | null | undefined): CellView {
  const view: CellView = { text, kind: text === '' && kind === 'text' ? 'empty' : kind }
  const color = safeCssColor((style?.cl as { rgb?: unknown } | undefined)?.rgb, null)
  const fill = safeCssColor((style?.bg as { rgb?: unknown } | undefined)?.rgb, null)
  if (fill) {
    view.fill = fill
    // A filled cell keeps dark text unless it says otherwise, so it stays readable in dark themes.
    view.color = color ?? '#000000'
  } else if (color) view.color = color
  if (style?.bl === 1) view.bold = true
  if (style?.it === 1) view.italic = true
  const ht = style?.ht
  if (ht === 1) view.align = 'left'
  else if (ht === 2) view.align = 'center'
  else if (ht === 3) view.align = 'right'
  return view
}

/** The cell as displayed (number format applied). */
export function readCellView(worksheet: Worksheet, row: number, column: number): CellView {
  const printed = readCell(worksheet, row, column)
  const cell = worksheet.getCell(row, column)
  const style = worksheet.getComposedCellStyleByCellData(row, column, cell ?? null) as IStyleData | null
  if (!printed) return cellView('', 'empty', style)
  return cellView(printed.hideText ? '' : printed.text, printed.kind, style)
}

/** Reads a target's cells: at most `maxRows` rows (plus the header) and MAX_COLUMNS columns. */
export function readTable(workbook: Workbook, target: Target, maxRows: number): TableView | { error: string } {
  const sheet = workbook.getSheetBySheetId(target.sheetId)
  if (!sheet) return { error: 'The sheet was deleted.' }
  const { range } = target
  const totalRows = range.endRow - range.startRow + 1
  const columns = Math.min(MAX_COLUMNS, range.endColumn - range.startColumn + 1)
  const rows: CellView[][] = []
  const take = Math.min(totalRows, Math.max(1, maxRows) + 1)
  for (let r = 0; r < take; r++) {
    const row: CellView[] = []
    for (let c = 0; c < columns; c++) row.push(readCellView(sheet, range.startRow + r, range.startColumn + c))
    rows.push(row)
  }
  const first = rows[0] ?? []
  const header = target.table || (totalRows > 1 && first.some((cell) => cell.kind === 'text') && first.every((cell) => cell.kind === 'text' || cell.kind === 'empty')
    && (rows[1] ?? []).some((cell) => cell.kind === 'number'))
  // Without a header row, every row counts against the limit.
  if (!header && rows.length > maxRows) rows.length = Math.max(1, maxRows)
  return { source: targetText(target), header, rows, totalRows, columns }
}
