/**
 * Custom views (View > Custom Views): named snapshots of how sheets are shown.
 * Pure data and reading; capture/apply live in feature.ts.
 */

export interface Box {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

export interface SheetView {
  /** Selected ranges; the first holds the active cell. */
  selection?: Box[]
  activeCell?: { row: number; column: number }
  /** Top-left visible cell. */
  topLeft?: { row: number; column: number }
  /** 1 = 100%. */
  zoom?: number
  hiddenRows?: number[]
  hiddenColumns?: number[]
  /** Frozen rows/columns (counts from the top/left of the visible area). */
  frozen?: { rows: number; columns: number; startRow: number; startColumn: number } | null
  /** AutoFilter range and criteria per column (Univer's filter column JSON). */
  filter?: { range: Box; columns: Record<number, unknown> } | null
}

export interface CustomView {
  /** Excel's view GUID, `{XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}`. */
  guid: string
  name: string
  activeSheetId: string
  sheets: Record<string, SheetView>
}

export interface CustomViewsState {
  version: 1
  views: CustomView[]
}

export const emptyViews = (): CustomViewsState => ({ version: 1, views: [] })

const isBox = (value: unknown): value is Box => {
  const b = value as Partial<Box> | null
  return !!b && [b.startRow, b.endRow, b.startColumn, b.endColumn].every((n) => typeof n === 'number' && Number.isFinite(n))
}
const numbers = (value: unknown) => (Array.isArray(value) ? value.filter((n): n is number => typeof n === 'number' && Number.isInteger(n) && n >= 0) : undefined)
const cell = (value: unknown) => {
  const c = value as { row?: unknown; column?: unknown } | null
  return c && typeof c.row === 'number' && typeof c.column === 'number' ? { row: c.row, column: c.column } : undefined
}

function readSheetView(raw: unknown): SheetView {
  const source = (raw ?? {}) as Record<string, unknown>
  const view: SheetView = {}
  if (Array.isArray(source.selection)) view.selection = source.selection.filter(isBox)
  view.activeCell = cell(source.activeCell)
  view.topLeft = cell(source.topLeft)
  if (typeof source.zoom === 'number' && source.zoom >= 0.1 && source.zoom <= 4) view.zoom = source.zoom
  view.hiddenRows = numbers(source.hiddenRows)
  view.hiddenColumns = numbers(source.hiddenColumns)
  const frozen = source.frozen as SheetView['frozen']
  if (frozen === null) view.frozen = null
  else if (frozen && typeof frozen.rows === 'number' && typeof frozen.columns === 'number') view.frozen = { rows: frozen.rows, columns: frozen.columns, startRow: frozen.startRow ?? frozen.rows, startColumn: frozen.startColumn ?? frozen.columns }
  const filter = source.filter as SheetView['filter']
  if (filter === null) view.filter = null
  else if (filter && isBox(filter.range)) view.filter = { range: filter.range, columns: filter.columns && typeof filter.columns === 'object' ? filter.columns : {} }
  for (const key of Object.keys(view) as Array<keyof SheetView>) if (view[key] === undefined) delete view[key]
  return view
}

export function readViews(raw: unknown): CustomViewsState {
  const list = (raw as { views?: unknown } | null)?.views
  if (!Array.isArray(list)) return emptyViews()
  const views: CustomView[] = []
  for (const item of list) {
    const v = item as Partial<CustomView> | null
    if (!v || typeof v.name !== 'string' || !v.name.trim()) continue
    views.push({
      guid: typeof v.guid === 'string' && /^\{[0-9A-F-]{36}\}$/i.test(v.guid) ? v.guid.toUpperCase() : newGuid(),
      name: v.name.trim(),
      activeSheetId: typeof v.activeSheetId === 'string' ? v.activeSheetId : '',
      sheets: Object.fromEntries(Object.entries(v.sheets ?? {}).map(([id, sheet]) => [id, readSheetView(sheet)])),
    })
  }
  return { version: 1, views }
}

export function newGuid(): string {
  const bytes = new Uint8Array(16)
  globalThis.crypto.getRandomValues(bytes)
  const hex = [...bytes].map((b) => b.toString(16).padStart(2, '0')).join('').toUpperCase()
  return `{${hex.slice(0, 8)}-${hex.slice(8, 12)}-${hex.slice(12, 16)}-${hex.slice(16, 20)}-${hex.slice(20)}}`
}

/** Index runs [start, count] of sorted indexes. */
export function runsOf(indexes: number[]): Array<[number, number]> {
  const sorted = [...new Set(indexes)].sort((a, b) => a - b)
  const out: Array<[number, number]> = []
  for (const n of sorted) {
    const last = out[out.length - 1]
    if (last && last[0] + last[1] === n) last[1]++
    else out.push([n, 1])
  }
  return out
}
