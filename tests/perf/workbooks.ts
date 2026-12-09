import type { ICellData, IWorkbookData } from '@univerjs/presets'

/**
 * Generated workbooks for the recalculation benchmark (bench.test.ts) and the
 * equivalence tests. Deterministic (seeded), so two runs build identical workbooks.
 */

export const UNIT = 'perf'

/** mulberry32: small, fast, seeded. */
export function seeded(seed = 0x5eed): () => number {
  let s = seed
  return () => {
    s = (s + 0x6d2b79f5) | 0
    let t = Math.imul(s ^ (s >>> 15), 1 | s)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296
  }
}

export type Cells = Record<number, Record<number, ICellData>>

export interface SheetSpec {
  id: string
  name?: string
  rows: number
  columns: number
  cells: Cells
}

export function workbookOf(sheets: SheetSpec[]): Partial<IWorkbookData> {
  const out: Partial<IWorkbookData> = { id: UNIT, sheetOrder: sheets.map((s) => s.id), sheets: {} }
  for (const s of sheets) {
    out.sheets![s.id] = { id: s.id, name: s.name ?? s.id, rowCount: s.rows, columnCount: s.columns, cellData: s.cells }
  }
  return out
}

export function put(cells: Cells, row: number, column: number, cell: ICellData): void {
  ;(cells[row] ??= {})[column] = cell
}

/**
 * (a) Distinct formulas: each row has `=B{n}*C{n}+SUM(D{n}:F{n})` in column A, and every
 * tenth row a column-G formula that chains to the G ten rows up (cross-row references).
 * `rows` rows give 1.1 × rows formulas.
 */
export function distinctFormulas(rows: number): Partial<IWorkbookData> {
  const cells: Cells = {}
  const rnd = seeded(1)
  for (let r = 0; r < rows; r++) {
    const n = r + 1
    put(cells, r, 1, { v: Math.round(rnd() * 100) })
    put(cells, r, 2, { v: Math.round(rnd() * 10) })
    put(cells, r, 3, { v: 1 })
    put(cells, r, 4, { v: 2 })
    put(cells, r, 5, { v: 3 })
    put(cells, r, 0, { f: `=B${n}*C${n}+SUM(D${n}:F${n})` })
    if (r % 10 === 0) put(cells, r, 6, { f: r === 0 ? `=A${n}` : `=A${n}+G${n - 10}` })
  }
  return workbookOf([{ id: 's1', name: 'Sheet1', rows: rows + 10, columns: 10, cells }])
}

/** (b) The same relative formula filled down a column (one shared-formula id, as a fill or an .xlsx import makes). */
export function sharedFormulas(rows: number): Partial<IWorkbookData> {
  const cells: Cells = {}
  for (let r = 0; r < rows; r++) {
    put(cells, r, 1, { v: r % 97 })
    put(cells, r, 2, { v: (r % 13) + 1 })
    put(cells, r, 0, r === 0 ? { f: '=B1*C1+1', si: 'fill' } : { si: 'fill' })
  }
  return workbookOf([{ id: 's1', name: 'Sheet1', rows: rows + 10, columns: 10, cells }])
}

/** (c) A value sheet of `rows` × 4 cells and `formulas` SUMIFS/XLOOKUP formulas over it on another sheet. */
export function lookups(rows: number, formulas: number): Partial<IWorkbookData> {
  const data: Cells = {}
  const rnd = seeded(3)
  const regions = ['North', 'South', 'East', 'West', 'Central']
  for (let r = 0; r < rows; r++) {
    put(data, r, 0, { v: `K${r}` })
    put(data, r, 1, { v: regions[r % 5] })
    put(data, r, 2, { v: Math.round(rnd() * 1000) })
    put(data, r, 3, { v: r % 50 })
  }
  const calc: Cells = {}
  for (let i = 0; i < formulas; i++) {
    const n = i + 1
    put(calc, i, 0, { v: regions[i % 5] })
    put(calc, i, 1, { v: i % 50 })
    put(calc, i, 2, { v: `K${(i * 37) % rows}` })
    put(calc, i, 3, i % 2 === 0
      ? { f: `=SUMIFS(Data!C1:C${rows},Data!B1:B${rows},A${n},Data!D1:D${rows},B${n})` }
      : { f: `=XLOOKUP(C${n},Data!A1:A${rows},Data!C1:C${rows})` })
  }
  return workbookOf([
    { id: 'data', name: 'Data', rows: rows + 10, columns: 6, cells: data },
    { id: 's1', name: 'Sheet1', rows: formulas + 10, columns: 6, cells: calc },
  ])
}

/** (d) A dependency chain: A1 holds a value, A{n} = A{n-1}+1. */
export function chain(length: number): Partial<IWorkbookData> {
  const cells: Cells = {}
  put(cells, 0, 0, { v: 1 })
  for (let r = 1; r < length; r++) put(cells, r, 0, { f: `=A${r}+1` })
  return workbookOf([{ id: 's1', name: 'Sheet1', rows: length + 10, columns: 6, cells }])
}
