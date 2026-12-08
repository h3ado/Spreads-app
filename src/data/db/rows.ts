/**
 * Turns Arrow results into plain rows. Only the parts of Arrow that are used are
 * described here (structurally), so this file runs the same against the browser
 * and the Node builds of DuckDB and has no dependency of its own.
 *
 * Dates and timestamps come out as milliseconds since the Unix epoch (UTC); the
 * column's `kind` tells a consumer to show them as dates.
 */
import type { CellScalar, Column, ColumnKind } from '../model'

export interface ArrowTypeLike {
  typeId: number
  scale?: number
  toString(): string
}

export interface ArrowVectorLike {
  length: number
  get(index: number): unknown
}

export interface ArrowBatchLike {
  numRows: number
  schema: { fields: Array<{ name: string; type: ArrowTypeLike }> }
  getChildAt(index: number): ArrowVectorLike | null
}

export interface QueryResult {
  columns: Column[]
  rows: CellScalar[][]
}

// Arrow's `Type` enum (stable since Arrow 1.0).
const T_INT = 2
const T_FLOAT = 3
const T_UTF8 = 5
const T_BOOL = 6
const T_DECIMAL = 7
const T_DATE = 8
const T_TIMESTAMP = 10
const T_LARGE_UTF8 = 20

function kindOf(type: ArrowTypeLike): ColumnKind {
  switch (type.typeId) {
    case T_INT:
    case T_FLOAT:
    case T_DECIMAL:
      return 'number'
    case T_UTF8:
    case T_LARGE_UTF8:
      return 'text'
    case T_BOOL:
      return 'boolean'
    case T_DATE:
      return 'date'
    case T_TIMESTAMP:
      return 'datetime'
    default:
      return 'other'
  }
}

/** A 128-bit decimal arrives as four little-endian 32-bit words. */
function decimalToNumber(words: ArrayLike<number>, scale: number): number {
  let value = 0n
  for (let i = words.length - 1; i >= 0; i--) value = (value << 32n) | BigInt(words[i] >>> 0)
  const bits = BigInt(words.length * 32)
  if (value >> (bits - 1n)) value -= 1n << bits
  return Number(value) / 10 ** scale
}

function convert(value: unknown, type: ArrowTypeLike, kind: ColumnKind): CellScalar {
  if (value === null || value === undefined) return null
  switch (kind) {
    case 'number':
      if (typeof value === 'number') return value
      if (typeof value === 'bigint') return Number(value)
      if (type.typeId === T_DECIMAL && typeof value === 'object') return decimalToNumber(value as ArrayLike<number>, type.scale ?? 0)
      return Number(value)
    case 'boolean':
      return Boolean(value)
    case 'date':
    case 'datetime':
      if (typeof value === 'number') return value
      if (typeof value === 'bigint') return Number(value)
      return value instanceof Date ? value.getTime() : Number(value)
    case 'text':
      return String(value)
    default:
      // Lists, structs, intervals, times: shown as text.
      if (typeof value === 'bigint') return value.toString()
      if (typeof value === 'object') {
        try {
          return JSON.stringify(value, (_key, inner) => (typeof inner === 'bigint' ? inner.toString() : inner))
        } catch {
          return String(value)
        }
      }
      return String(value)
  }
}

export function columnsOf(batch: Pick<ArrowBatchLike, 'schema'>): Column[] {
  return batch.schema.fields.map((field) => ({ name: field.name, type: field.type.toString(), kind: kindOf(field.type) }))
}

/** One Arrow batch (or a whole Arrow table) as rows. */
export function rowsOf(batch: ArrowBatchLike): CellScalar[][] {
  const fields = batch.schema.fields
  const kinds = fields.map((field) => kindOf(field.type))
  const vectors = fields.map((_, i) => batch.getChildAt(i))
  const rows: CellScalar[][] = new Array(batch.numRows)
  for (let r = 0; r < batch.numRows; r++) {
    const row: CellScalar[] = new Array(fields.length)
    for (let c = 0; c < fields.length; c++) row[c] = convert(vectors[c]?.get(r), fields[c].type, kinds[c])
    rows[r] = row
  }
  return rows
}

export function toResult(table: ArrowBatchLike): QueryResult {
  return { columns: columnsOf(table), rows: rowsOf(table) }
}
