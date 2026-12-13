/**
 * What every rule reads from a plain workbook snapshot (IWorkbookData plus the
 * resources the rules need), parsed once per snapshot and shared by the rules.
 *
 * Nothing here touches Univer at run time: the runner hands over the live
 * workbook's data, the tests hand over literals. Rules must never change it.
 */
import type { ICellData, IStyleData, IWorkbookData, IWorksheetData } from '@univerjs/presets'
import type { CellRange } from '../../io/a1'

export type A11ySnapshot = Partial<Pick<IWorkbookData, 'sheetOrder' | 'sheets' | 'styles' | 'resources'>>

export const DRAWING_RESOURCE = 'SHEET_DRAWING_PLUGIN'
export const TABLE_RESOURCE = 'SHEET_TABLE_PLUGIN'

/** Cells one rule looks at on one sheet; bigger sheets are checked in part (the result says so). */
export const CELL_BUDGET = 400_000

export interface SheetView {
  id: string
  name: string
  index: number
  hidden: boolean
  data: Partial<IWorksheetData>
}

/** A floating object as stored in the drawing resource (only the fields the rules read). */
export interface StoredDrawing {
  drawingId: string
  drawingType?: number
  componentKey?: string
  title?: string
  name?: string
  description?: string
  /** Excel's "Mark as decorative": needs no alternative text. */
  decorative?: boolean
  data?: unknown
}

export interface StoredTable {
  id: string
  name: string
  range: CellRange
  options?: { showHeader?: boolean }
}

export class RuleContext {
  readonly sheets: SheetView[]
  private drawingsCache: Map<string, StoredDrawing[]> | null = null
  private tablesCache: Map<string, StoredTable[]> | null = null
  truncated = false

  constructor(readonly snapshot: A11ySnapshot) {
    const order = snapshot.sheetOrder ?? Object.keys(snapshot.sheets ?? {})
    this.sheets = order.flatMap((id, index) => {
      const data = snapshot.sheets?.[id]
      return data ? [{ id, name: data.name ?? id, index, hidden: !!data.hidden, data }] : []
    })
  }

  private resource(name: string): unknown {
    const raw = this.snapshot.resources?.find((r) => r.name === name)?.data
    if (!raw) return null
    try {
      return JSON.parse(raw)
    } catch {
      return null
    }
  }

  drawings(sheetId: string): StoredDrawing[] {
    if (!this.drawingsCache) {
      this.drawingsCache = new Map()
      const parsed = (this.resource(DRAWING_RESOURCE) ?? {}) as Record<string, { data?: Record<string, StoredDrawing>; order?: string[] }>
      for (const [id, entry] of Object.entries(parsed)) {
        const data = entry?.data ?? {}
        const order = entry?.order?.length ? entry.order : Object.keys(data)
        this.drawingsCache.set(id, order.map((key) => data[key]).filter((d): d is StoredDrawing => !!d))
      }
    }
    return this.drawingsCache.get(sheetId) ?? []
  }

  tables(sheetId: string): StoredTable[] {
    if (!this.tablesCache) {
      this.tablesCache = new Map()
      const parsed = (this.resource(TABLE_RESOURCE) ?? {}) as Record<string, { tables?: StoredTable[] }>
      for (const [id, entry] of Object.entries(parsed)) this.tablesCache.set(id, (entry?.tables ?? []).filter((t) => t?.range))
    }
    return this.tablesCache.get(sheetId) ?? []
  }

  cell(sheet: SheetView, row: number, column: number): ICellData | undefined {
    return sheet.data.cellData?.[row]?.[column] ?? undefined
  }

  /**
   * Calls `visit` for every stored cell of a sheet, in row order, while the cell
   * budget lasts. Returns false once the budget ran out (the result is partial).
   */
  eachCell(sheet: SheetView, visit: (row: number, column: number, cell: ICellData) => void): boolean {
    const rows = sheet.data.cellData ?? {}
    let seen = 0
    for (const rowKey of Object.keys(rows)) {
      const row = Number(rowKey)
      const cols = rows[row] ?? {}
      for (const colKey of Object.keys(cols)) {
        if (++seen > CELL_BUDGET) {
          this.truncated = true
          return false
        }
        const cell = cols[Number(colKey)]
        if (cell) visit(row, Number(colKey), cell)
      }
    }
    return true
  }

  /** The cell's own style merged over its row and column styles (cell wins). */
  style(sheet: SheetView, row: number, column: number, cell?: ICellData | null): IStyleData {
    const resolve = (s: unknown): IStyleData | null => {
      if (!s) return null
      if (typeof s === 'string') return (this.snapshot.styles?.[s] as IStyleData | null | undefined) ?? null
      return s as IStyleData
    }
    const columnStyle = resolve((sheet.data.columnData?.[column] as { s?: unknown } | undefined)?.s)
    const rowStyle = resolve((sheet.data.rowData?.[row] as { s?: unknown } | undefined)?.s)
    const own = resolve(cell?.s)
    if (!columnStyle && !rowStyle) return own ?? {}
    return { ...(columnStyle ?? {}), ...(rowStyle ?? {}), ...(own ?? {}) }
  }

  hasContent(sheet: SheetView): boolean {
    const rows = sheet.data.cellData ?? {}
    for (const r of Object.keys(rows)) {
      for (const c of Object.keys(rows[Number(r)] ?? {})) {
        if (cellText(rows[Number(r)][Number(c)]) !== '') return true
      }
    }
    return this.drawings(sheet.id).length > 0
  }
}

/** The text a cell shows (its value, or its rich text without the paragraph end). '' when blank. */
export function cellText(cell: ICellData | null | undefined): string {
  if (!cell) return ''
  const stream = cell.p?.body?.dataStream
  if (stream) return stream.replace(/\r?\n$/, '').replace(/\r$/, '')
  if (cell.v === undefined || cell.v === null) return cell.f || cell.si ? '\u0000formula' : ''
  return String(cell.v)
}

/** Whether a cell holds anything a reader would see (a formula counts even before it is calculated). */
export function isFilled(cell: ICellData | null | undefined): boolean {
  return cellText(cell) !== ''
}

const contexts = new WeakMap<A11ySnapshot, RuleContext>()

/** The parsed view of a snapshot, shared by every rule run over the same snapshot object. */
export function contextOf(snapshot: A11ySnapshot): RuleContext {
  let ctx = contexts.get(snapshot)
  if (!ctx) {
    ctx = new RuleContext(snapshot)
    contexts.set(snapshot, ctx)
  }
  return ctx
}

/**
 * Cells grouped into rectangles: runs of adjacent cells in a row, then identical
 * runs on consecutive rows stacked into one range.
 */
export function cellsToRanges(cells: Array<{ row: number; column: number }>): CellRange[] {
  const sorted = [...cells].sort((a, b) => a.row - b.row || a.column - b.column)
  const runs: CellRange[] = []
  for (const cell of sorted) {
    const last = runs[runs.length - 1]
    if (last && last.startRow === cell.row && last.endColumn === cell.column - 1) last.endColumn = cell.column
    else if (!(last && last.startRow === cell.row && last.endColumn >= cell.column)) runs.push({ startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column })
  }
  const out: CellRange[] = []
  for (const run of runs) {
    const above = out.find((r) => r.endRow === run.startRow - 1 && r.startColumn === run.startColumn && r.endColumn === run.endColumn)
    if (above) above.endRow = run.endRow
    else out.push({ ...run })
  }
  return out
}
