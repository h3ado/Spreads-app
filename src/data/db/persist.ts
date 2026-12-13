/**
 * What the data feature writes into a workbook file, and how it is read back. Pure.
 *
 * A `.sheet` file is JSON. Table definitions are always stored. A table's rows are
 * stored inside the file (a Parquet export, base64) while the workbook's tables stay
 * within a size budget; beyond it the rows stay in the browser's private file system
 * and the file only refers to them.
 */
import type { DataTable, PersistedTable, StorageMode } from '../model'
import { kindOfType } from '../model'
import { migratePivot, type PivotDef } from '../pivot/model'
import { emptyModel, migrateModel, type ModelState } from '../model/types'
import { type DataSheetDef, migrateDataSheet } from '../../bigsheet/model'

/** Name of this feature's resource in a workbook snapshot. */
export const DATA_RESOURCE = 'SHEET_DATA_PLUGIN'

/** Budget for embedded table data, in base64 characters (32 MB). */
export const EMBED_LIMIT = 32 * 1024 * 1024

/**
 * Version 2 added the data model (relationships, measures, calculated columns,
 * diagram positions). Version 1 files are read as having an empty model.
 * Version 3 added data sheets (src/bigsheet): sheet tabs whose rows are a data
 * table, with their sort, filters and column widths. Older files have none.
 */
export const STATE_VERSION = 3

export interface PersistedState {
  version: typeof STATE_VERSION
  tables: PersistedTable[]
  pivots: PivotDef[]
  model: ModelState
  dataSheets: DataSheetDef[]
}

export function emptyState(): PersistedState {
  return { version: STATE_VERSION, tables: [], pivots: [], model: emptyModel(), dataSheets: [] }
}

/** Length of the base64 text for `bytes` bytes. */
export function encodedSize(bytes: number): number {
  return Math.ceil(bytes / 3) * 4
}

/**
 * Decides which tables travel inside the file. Smallest first, so a workbook with one
 * huge table and a few lookup tables still carries the lookup tables.
 */
export function planStorage(tables: ReadonlyArray<{ id: string; bytes: number }>, limit = EMBED_LIMIT): Map<string, StorageMode> {
  const plan = new Map<string, StorageMode>()
  let used = 0
  for (const table of [...tables].sort((a, b) => a.bytes - b.bytes || a.id.localeCompare(b.id))) {
    const size = encodedSize(table.bytes)
    if (used + size <= limit) {
      used += size
      plan.set(table.id, 'embedded')
    } else plan.set(table.id, 'opfs')
  }
  return plan
}

const CHUNK = 0x8000

export function toBase64(bytes: Uint8Array): string {
  let binary = ''
  for (let i = 0; i < bytes.length; i += CHUNK) {
    binary += String.fromCharCode.apply(null, bytes.subarray(i, i + CHUNK) as unknown as number[])
  }
  return btoa(binary)
}

export function fromBase64(text: string): Uint8Array {
  const binary = atob(text)
  const bytes = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i)
  return bytes
}

export function encodeState(state: PersistedState): string {
  return JSON.stringify(state)
}

function migrateTable(raw: unknown): PersistedTable | null {
  const table = raw as Partial<PersistedTable> | null
  if (!table || typeof table !== 'object' || typeof table.id !== 'string' || typeof table.name !== 'string') return null
  if (!Array.isArray(table.columns)) return null
  const columns = table.columns
    .filter((column) => !!column && typeof column.name === 'string' && typeof column.type === 'string')
    .map((column) => ({ name: column.name, type: column.type, kind: kindOfType(column.type) }))
  const source = (table.source ?? {}) as Partial<DataTable['source']>
  const embedded = table.storage === 'embedded' && typeof table.data === 'string' && table.data.length > 0
  const range = source.range
  const validRange = !!range && typeof range.sheetId === 'string'
    && [range.range?.startRow, range.range?.endRow, range.range?.startColumn, range.range?.endColumn].every((n) => Number.isInteger(n) && (n as number) >= 0)
  return {
    id: table.id,
    name: table.name,
    source: {
      fileName: typeof source.fileName === 'string' ? source.fileName : '',
      format: source.format ?? 'csv',
      size: typeof source.size === 'number' ? source.size : 0,
      hash: typeof source.hash === 'string' ? source.hash : '',
      ...(validRange ? { range: { sheetId: range!.sheetId, range: { ...range!.range } } } : {}),
    },
    columns,
    rowCount: typeof table.rowCount === 'number' ? table.rowCount : 0,
    // Embedded without data cannot be loaded; it is treated as a reference so the user can re-link the file.
    storage: embedded ? 'embedded' : 'opfs',
    data: embedded ? table.data : undefined,
    bytes: typeof table.bytes === 'number' ? table.bytes : undefined,
  }
}

/** Reads a saved state, tolerating anything: a damaged entry is skipped, never thrown on. */
export function decodeState(text: string): PersistedState {
  let raw: Partial<PersistedState>
  try {
    raw = JSON.parse(text || '{}') as Partial<PersistedState>
  } catch {
    return emptyState()
  }
  if (!raw || typeof raw !== 'object') return emptyState()
  const tables = (Array.isArray(raw.tables) ? raw.tables : []).map(migrateTable).filter((table): table is PersistedTable => table !== null)
  const pivots = (Array.isArray(raw.pivots) ? raw.pivots : []).map(migratePivot).filter((pivot): pivot is PivotDef => pivot !== null)
  // Version 1 had no model; `migrateModel` of nothing is an empty one.
  const model = migrateModel((raw as { model?: Partial<Record<keyof ModelState, unknown>> }).model)
  // Versions 1 and 2 had no data sheets.
  const tableIds = new Set(tables.map((table) => table.id))
  const dataSheets = (Array.isArray(raw.dataSheets) ? raw.dataSheets : []).map(migrateDataSheet)
    .filter((sheet): sheet is DataSheetDef => sheet !== null && tableIds.has(sheet.tableId))
  return { version: STATE_VERSION, tables, pivots, model, dataSheets }
}

/** The definition without what belongs to the file format only. */
export function tableOf(persisted: PersistedTable): DataTable {
  const { id, name, source, columns, rowCount } = persisted
  return { id, name, source, columns, rowCount }
}
