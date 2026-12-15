/**
 * An integrity view from plain objects: `{ A1: 'Revenue', B1: 100, C1: '=B1*1.1' }` per sheet,
 * or `{ f: '=B1*1.1', v: 110, fmt: '#,##0,' }` for a formula with its value or a formatted
 * number. For tests and benchmarks; formulas are not calculated here.
 */
import { MAX_COLUMN, parseRef } from '../../audit/formula/parse'
import type { IntegrityCell, IntegrityCellRef, IntegrityName, IntegritySheet, IntegrityTimeline, IntegrityValue, IntegrityWorkbook } from './types'

export type PlainCell = IntegrityValue | { f?: string; v?: IntegrityValue; fmt?: string }

export interface PlainWorkbook {
  /** Sheets by name, in order; the sheet id is the name unless `ids` says otherwise. */
  sheets: Record<string, Record<string, PlainCell>>
  ids?: Record<string, string>
  names?: IntegrityName[]
  timelines?: IntegrityTimeline[]
  iterative?: boolean
  circular?: IntegrityCellRef[]
}

export function plainSheet(id: string, name: string, cells: Record<string, PlainCell> | Map<number, IntegrityCell>): IntegritySheet {
  const map = new Map<number, IntegrityCell>()
  if (cells instanceof Map) {
    for (const [k, v] of cells) map.set(k, v)
  } else {
    for (const [address, raw] of Object.entries(cells)) {
      const ref = parseRef(address)
      if (!ref) throw new Error(`Not a cell: ${address}`)
      const cell: IntegrityCell = raw !== null && typeof raw === 'object'
        ? { v: raw.v ?? null, f: raw.f ?? null, fmt: raw.fmt ?? null }
        : typeof raw === 'string' && raw.startsWith('=') ? { v: null, f: raw, fmt: null } : { v: raw, f: null, fmt: null }
      map.set(ref.startRow * (MAX_COLUMN + 1) + ref.startColumn, cell)
    }
  }
  const keys = [...map.keys()].sort((a, b) => a - b)
  const positions = keys.map((k) => [Math.floor(k / (MAX_COLUMN + 1)), k % (MAX_COLUMN + 1)] as const)
  let lastRow = -1
  let lastColumn = -1
  for (const [r, c] of positions) {
    lastRow = Math.max(lastRow, r)
    lastColumn = Math.max(lastColumn, c)
  }
  return {
    id,
    name,
    lastRow,
    lastColumn,
    cell: (row, column) => map.get(row * (MAX_COLUMN + 1) + column) ?? null,
    forEach: (visit) => {
      for (let i = 0; i < keys.length; i++) visit(positions[i][0], positions[i][1], map.get(keys[i])!)
    },
    formulas: positions.filter((_, i) => !!map.get(keys[i])!.f),
  }
}

export function plainWorkbook(spec: PlainWorkbook): IntegrityWorkbook {
  return {
    sheets: Object.entries(spec.sheets).map(([name, cells]) => plainSheet(spec.ids?.[name] ?? name, name, cells)),
    names: spec.names ?? [],
    timelines: spec.timelines ?? [],
    iterative: spec.iterative ?? false,
    circular: spec.circular ?? [],
  }
}
