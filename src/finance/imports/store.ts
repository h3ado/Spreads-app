/**
 * What a workbook remembers about bank imports and reconciliations, in the
 * `SHEET_BANK_IMPORTS_PLUGIN` resource (src/util/keyed-resource.ts): one item per import
 * (`import:<queryId>`: the preset, account and file it came from) and one per reconciliation
 * (`recon:<id>`: the two sides, the options, the manual match / not-a-match decisions and
 * the sheet it writes). Changed only by `bank.mutation.set` with the workbook's unitId and
 * the item id, so collaboration treats each item as one keyed value ("bank." in
 * src/collab/ot/keyed.ts) and undo replays it. Nothing from a file is trusted: every item is
 * re-validated when read.
 */
import type { Injector } from '@univerjs/presets'
import { KeyedResourceStore } from '../../util/keyed-resource'
import { PRESETS, type PresetId } from './presets'
import type { ReconOptions } from './reconcile'

export const BANK_RESOURCE = 'SHEET_BANK_IMPORTS_PLUGIN' as const
export const BANK_MUTATION = 'bank.mutation.set'

export interface ImportRecord {
  kind: 'import'
  queryId: string
  preset: PresetId
  account: string
  fileName: string
  importedAt: string
}

/** One side of a reconciliation: a query's loaded result or a sheet table / range. */
export type ReconSide =
  | { kind: 'query'; queryId: string }
  | { kind: 'table'; tableId: string }
  | { kind: 'range'; sheetId: string; row: number; column: number; rows: number; columns: number }

export interface ReconRecord {
  kind: 'recon'
  name: string
  bank: ReconSide
  ledger: ReconSide
  /** Column indexes on the ledger side (date, amount, text, reference). */
  ledgerColumns: { date: number; amount: number; text: number | null; reference: number | null }
  options: ReconOptions
  matched: Array<[string, string]>
  separated: Array<[string, string]>
  /** The reconciliation sheet and the size last written there. */
  output?: { sheetId: string; rows: number; columns: number }
}

export type BankItem = ImportRecord | ReconRecord

const isObject = (v: unknown): v is Record<string, unknown> => typeof v === 'object' && v !== null && !Array.isArray(v)
const text = (v: unknown, max = 200) => (typeof v === 'string' ? v.slice(0, max) : '')
const count = (v: unknown, max = 1_048_576) => (typeof v === 'number' && Number.isInteger(v) && v >= 0 && v <= max ? v : null)
const MAX_DECISIONS = 20_000

function readSide(raw: unknown): ReconSide | null {
  if (!isObject(raw)) return null
  if (raw.kind === 'query' && text(raw.queryId)) return { kind: 'query', queryId: text(raw.queryId) }
  if (raw.kind === 'table' && text(raw.tableId)) return { kind: 'table', tableId: text(raw.tableId) }
  if (raw.kind === 'range' && text(raw.sheetId)) {
    const row = count(raw.row)
    const column = count(raw.column, 16_384)
    const rows = count(raw.rows)
    const columns = count(raw.columns, 16_384)
    if (row === null || column === null || !rows || !columns) return null
    return { kind: 'range', sheetId: text(raw.sheetId), row, column, rows, columns }
  }
  return null
}

const pairs = (v: unknown): Array<[string, string]> => (Array.isArray(v)
  ? v.filter((p): p is [string, string] => Array.isArray(p) && p.length === 2 && typeof p[0] === 'string' && typeof p[1] === 'string').slice(0, MAX_DECISIONS).map(([a, b]) => [a.slice(0, 300), b.slice(0, 300)])
  : [])

export function readBankItem(raw: unknown): BankItem | null {
  if (!isObject(raw)) return null
  if (raw.kind === 'import') {
    const queryId = text(raw.queryId)
    if (!queryId) return null
    const preset = PRESETS.some((p) => p.id === raw.preset) ? raw.preset as PresetId : 'generic'
    return { kind: 'import', queryId, preset, account: text(raw.account), fileName: text(raw.fileName, 260), importedAt: text(raw.importedAt, 40) }
  }
  if (raw.kind === 'recon') {
    const bank = readSide(raw.bank)
    const ledger = readSide(raw.ledger)
    const cols = isObject(raw.ledgerColumns) ? raw.ledgerColumns : {}
    const date = count(cols.date, 16_384)
    const amount = count(cols.amount, 16_384)
    if (!bank || !ledger || date === null || amount === null) return null
    const o = isObject(raw.options) ? raw.options : {}
    const windowDays = typeof o.windowDays === 'number' && Number.isFinite(o.windowDays) ? Math.max(0, Math.min(366, Math.floor(o.windowDays))) : 3
    const record: ReconRecord = {
      kind: 'recon',
      name: text(raw.name) || 'Reconciliation',
      bank,
      ledger,
      ledgerColumns: { date, amount, text: count(cols.text, 16_384), reference: count(cols.reference, 16_384) },
      options: { windowDays, useText: o.useText !== false, ledgerSign: o.ledgerSign === -1 ? -1 : 1 },
      matched: pairs(raw.matched),
      separated: pairs(raw.separated),
    }
    if (isObject(raw.output) && text(raw.output.sheetId)) {
      const rows = count(raw.output.rows)
      const columns = count(raw.output.columns, 16_384)
      if (rows !== null && columns !== null) record.output = { sheetId: text(raw.output.sheetId), rows, columns }
    }
    return record
  }
  return null
}

export function createBankStore(injector: Injector): KeyedResourceStore<BankItem> {
  return new KeyedResourceStore<BankItem>(injector, {
    resource: BANK_RESOURCE,
    mutation: BANK_MUTATION,
    read: (raw) => readBankItem(raw),
    definition: (item) => JSON.stringify(item),
    max: 1000,
  })
}

export const importKey = (queryId: string) => `import:${queryId}`.slice(0, 200)
export const reconKey = (id: string) => `recon:${id}`.slice(0, 200)
