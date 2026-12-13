/**
 * Where every table is, on whichever thread asks. The UI thread owns the list (read
 * from Univer's tables, see index.ts) and posts a copy to the formula worker whenever
 * it changes, like the data sheet registry (src/bigsheet/registry.ts). The formula
 * rewrite (structured-refs.ts, through src/functions/rewrite.ts) reads it.
 *
 * Also the conversion from the SHEET_TABLE_PLUGIN resource (and TableManager.toJSON)
 * to the rewrite's table list, shared with the xlsx module. Pure: no engine, no DOM.
 */
import type { StructuredRefContext, TableInfo } from './structured-refs'

export interface TableLayout extends TableInfo {
  unitId: string
  sheetId: string
  id: string
}

export interface LayoutSnapshot {
  tables: TableLayout[]
  /** Sheet names by unit and sheet id (to name the sheet a formula is on). */
  sheets: Record<string, Record<string, string>>
}

export const LAYOUT_MESSAGE = 'spreadsheet-app.tables.layout'

let snapshot: LayoutSnapshot = { tables: [], sheets: {} }
let signature = ''
let generation = 0
const listeners = new Set<() => void>()
const byUnit = new Map<string, TableInfo[]>()

export function setTableLayout(next: LayoutSnapshot): boolean {
  const sig = JSON.stringify(next)
  if (sig === signature) return false
  signature = sig
  snapshot = { tables: next.tables.map((table) => ({ ...table, range: { ...table.range }, columns: [...table.columns] })), sheets: next.sheets }
  byUnit.clear()
  generation++
  listeners.forEach((listener) => listener())
  return true
}

export function tableLayout(): LayoutSnapshot {
  return snapshot
}

/** Bumped on every change, so caches of rewritten formula text know to start again. */
export function tableLayoutGeneration(): number {
  return generation
}

export function onTableLayoutChange(listener: () => void): () => void {
  listeners.add(listener)
  return () => listeners.delete(listener)
}

export function hasTables(): boolean {
  return snapshot.tables.length > 0
}

/** Tables of one workbook (tables are workbook-wide in Excel). */
export function tablesOf(unitId: string | undefined): TableInfo[] {
  if (!unitId) return snapshot.tables
  let list = byUnit.get(unitId)
  if (!list) {
    list = snapshot.tables.filter((table) => table.unitId === unitId)
    // A formula evaluated for no particular workbook, or a unit id this thread names differently: every table.
    if (!list.length && !snapshot.sheets[unitId]) list = snapshot.tables
    byUnit.set(unitId, list)
  }
  return list
}

export function sheetName(unitId: string | undefined, sheetId: string | undefined): string | undefined {
  if (!unitId || !sheetId) return undefined
  return snapshot.sheets[unitId]?.[sheetId]
}

/** The rewrite's context for a formula in `unitId` (at a cell, when known). */
export function contextFor(unitId: string | undefined, at?: { sheetId?: string; row?: number; column?: number }): StructuredRefContext {
  const tables = tablesOf(unitId)
  const name = sheetName(unitId, at?.sheetId)
  const current = name !== undefined && typeof at?.row === 'number' && typeof at?.column === 'number' ? { sheetName: name, row: at.row, column: at.column } : undefined
  return { tables, current }
}

// ------------------------------------------------------------------ from the stored resource

interface StoredTable {
  id: string
  name: string
  range: { startRow: number; endRow: number; startColumn: number; endColumn: number }
  options?: { showHeader?: boolean }
  columns?: Array<{ displayName?: string; meta?: Record<string, unknown> }>
  meta?: { totalsRowCount?: number }
}

/** `{ [sheetId]: { tables } }`, the shape of SHEET_TABLE_PLUGIN and TableManager.toJSON(unitId). */
export type StoredTables = Record<string, { tables?: StoredTable[] } | undefined>

export function layoutFromStored(unitId: string, stored: StoredTables, sheetNames: Record<string, string>): TableLayout[] {
  const out: TableLayout[] = []
  for (const [sheetId, entry] of Object.entries(stored ?? {})) {
    const name = sheetNames[sheetId]
    if (name === undefined) continue
    for (const table of entry?.tables ?? []) {
      if (!table?.range || !table.name) continue
      out.push({
        unitId,
        sheetId,
        id: table.id,
        name: table.name,
        sheetName: name,
        range: { startRow: table.range.startRow, endRow: table.range.endRow, startColumn: table.range.startColumn, endColumn: table.range.endColumn },
        columns: (table.columns ?? []).map((column, i) => column?.displayName ?? `Column${i + 1}`),
        hasHeader: table.options?.showHeader !== false,
        totalsRowCount: Number(table.meta?.totalsRowCount) || 0,
      })
    }
  }
  return out
}
