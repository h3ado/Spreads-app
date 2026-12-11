/**
 * A hash of a workbook's shared content, equal on replicas that hold the same
 * document: sheet order and names, cell contents with styles resolved (formula
 * results left out, since each replica calculates its own), merges (as a set),
 * row heights/hidden rows, column widths/hidden columns and sheet sizes. Feature
 * resources are left out: some keep per-replica caches.
 */
import type { Workbook } from '@univerjs/presets'

/** Workbooks larger than this many cells are not hashed (the check would cost too much). */
export const HASH_CELL_LIMIT = 300_000

/** Object keys sorted, so equal values serialise equally. */
export function canonical(value: unknown): string {
  if (value === null || typeof value !== 'object') return JSON.stringify(value) ?? 'null'
  if (Array.isArray(value)) return `[${value.map(canonical).join(',')}]`
  const entries = Object.entries(value as Record<string, unknown>).filter(([, v]) => v !== undefined).sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0))
  return `{${entries.map(([k, v]) => `${JSON.stringify(k)}:${canonical(v)}`).join(',')}}`
}

/** cyrb53: a fast 53-bit string hash. Not cryptographic; it only has to tell replicas apart. */
export function hashString(text: string, seed = 0): string {
  let h1 = 0xdeadbeef ^ seed
  let h2 = 0x41c6ce57 ^ seed
  for (let i = 0; i < text.length; i++) {
    const ch = text.charCodeAt(i)
    h1 = Math.imul(h1 ^ ch, 2654435761)
    h2 = Math.imul(h2 ^ ch, 1597334677)
  }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909)
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909)
  return (4294967296 * (2097151 & h2) + (h1 >>> 0)).toString(36)
}

const pick = (object: Record<string, unknown> | undefined, keys: string[]) => {
  const out: Record<string, unknown> = {}
  for (const key of keys) if (object && object[key] !== undefined && object[key] !== null) out[key] = object[key]
  return out
}

/** The comparable content of a saved workbook (IWorkbookData), with style ids resolved through `styles`. */
export function comparableWorkbook(data: Record<string, any>): unknown { // eslint-disable-line @typescript-eslint/no-explicit-any
  const styles = (data.styles ?? {}) as Record<string, unknown>
  const sheets = (data.sheetOrder as string[]).map((id) => {
    const sheet = data.sheets[id] ?? {}
    const cells: Record<string, Record<string, unknown>> = {}
    for (const [row, columns] of Object.entries((sheet.cellData ?? {}) as Record<string, Record<string, Record<string, unknown> | null>>)) {
      for (const [column, cell] of Object.entries(columns ?? {})) {
        if (!cell) continue
        const out: Record<string, unknown> = { ...cell }
        if (typeof out.s === 'string') out.s = styles[out.s] ?? null
        if (out.s === null || (typeof out.s === 'object' && !Object.keys(out.s as object).length)) delete out.s
        if (out.f || out.si) {
          delete out.v
          delete out.t
        }
        if (!Object.keys(out).length) continue
        ;(cells[row] ??= {})[column] = out
      }
    }
    const lines = (data: Record<string, Record<string, unknown>> | undefined, keys: string[]) => {
      const out: Record<string, unknown> = {}
      for (const [index, line] of Object.entries(data ?? {})) {
        const kept = pick(line, keys)
        if (Object.keys(kept).length) out[index] = kept
      }
      return out
    }
    const merges = ((sheet.mergeData ?? []) as Array<Record<string, number>>).map((m) => `${m.startRow},${m.startColumn},${m.endRow},${m.endColumn}`).sort()
    return { id, name: sheet.name, rowCount: sheet.rowCount, columnCount: sheet.columnCount, cells, merges, rows: lines(sheet.rowData, ['h', 'hd']), columns: lines(sheet.columnData, ['w', 'hd']) }
  })
  return { sheets }
}

export function countCells(data: Record<string, any>): number { // eslint-disable-line @typescript-eslint/no-explicit-any
  let count = 0
  for (const sheet of Object.values((data.sheets ?? {}) as Record<string, { cellData?: Record<string, object> }>)) {
    for (const columns of Object.values(sheet.cellData ?? {})) count += Object.keys(columns ?? {}).length
  }
  return count
}

export function workbookHash(workbook: Workbook): string {
  const data = workbook.save() as unknown as Record<string, unknown>
  if (countCells(data) > HASH_CELL_LIMIT) return ''
  return hashString(canonical(comparableWorkbook(data)))
}
