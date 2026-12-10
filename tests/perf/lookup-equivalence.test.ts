import type { ICellData, IWorkbookData } from '@univerjs/presets'
import { afterEach, describe, expect, it } from 'vitest'
import { fastStats } from '../../src/functions/fast'
import { differences, dump } from '../functions/fast/harness'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { type Cells, put, seeded, workbookOf } from './workbooks'

/**
 * The fast SUMIFS/XLOOKUP/… (src/functions/fast) must never serve stale data.
 *
 * A fast and a stock engine get the same workbook: a Data sheet of a few thousand rows (big
 * enough for the default index thresholds) with mixed types, duplicates, blanks, numbers
 * stored as text, mixed-case text and errors, and a sheet of random lookup and *IFS formulas
 * reading it. Then the same random sequence of edits goes to both: data values (changing
 * type too), criteria and lookup values, rows inserted and deleted in the data, a whole column
 * of data cleared, the Data sheet renamed. After every step all cells are compared; at the end
 * the fast engine is also compared with a forced full recalculation of itself.
 *
 * Unlike tests/functions/fast, stock Univer runs unmodified here (its inverted-index shortcut
 * on), so the data avoids the corners where that shortcut and the cell-by-cell rules disagree
 * (see cellByCellComparisons in tests/functions/fast/harness.ts): no cells holding "", no
 * numbers that are equal only after rounding, no numbers stored as text in looked-up columns.
 */

const ROWS = 3000
const FORMULAS = 240
const REGIONS = ['North', 'south', 'EAST', 'West', 'Central', 'north']

function dataCell(rnd: () => number, column: number, row: number): ICellData | undefined {
  const pick = <T>(list: T[]) => list[Math.floor(rnd() * list.length)]
  const x = rnd()
  switch (column) {
    case 0: // keys, with duplicates and a few blanks/errors
      if (x < 0.02) return undefined
      if (x < 0.03) return { v: '#N/A' }
      if (x < 0.15) return { v: Math.floor(rnd() * 400) }
      return { v: `K${Math.floor(rnd() * ROWS * 0.8)}`, t: 1 }
    case 1: // regions, mixed case
      if (x < 0.03) return undefined
      if (x < 0.06) return { v: pick(['5', '7', 'TRUE']), t: 1 }
      return { v: pick(REGIONS), t: 1 }
    case 2: // amounts, some errors and text
      if (x < 0.01) return { v: pick(['#DIV/0!', '#VALUE!']) }
      if (x < 0.03) return { v: 'n/a', t: 1 }
      if (x < 0.05) return undefined
      return { v: Math.round(rnd() * 2000) / 2 }
    case 3: // small integers, some as text, some logical
      if (x < 0.04) return { v: String(row % 50), t: 1 }
      if (x < 0.06) return { v: x < 0.05 ? 1 : 0, t: 3 }
      return { v: row % 50 }
    default:
      return { v: x < 0.5 ? 'a' : 'b', t: 1 }
  }
}

function formula(rnd: () => number, n: number): string {
  const pick = <T>(list: T[]) => list[Math.floor(rnd() * list.length)]
  const r = String(ROWS)
  const col = (c: string) => pick([`Data!${c}1:${c}${r}`, `Data!$${c}$1:$${c}$${r}`, `Data!${c}:${c}`])
  // Criteria and lookup values live in Sheet1 A:C of the same row, and get edited.
  const crit = () => pick([`A${n}`, `B${n}`, `"${pick(['>100', '<>North', 'no*', '<=10', '<>'])}"`, `B${n}`])
  switch (Math.floor(rnd() * 11)) {
    case 0: return `=SUMIFS(${col('C')},${col('B')},A${n},${col('D')},B${n})`
    case 1: return `=SUMIFS(${col('C')},${col('B')},${crit()})`
    case 2: return `=COUNTIFS(${col('B')},A${n},${col('D')},${crit()})`
    case 3: return `=AVERAGEIFS(${col('C')},${col('D')},B${n})`
    case 4: return `=${pick(['MAXIFS', 'MINIFS'])}(${col('C')},${col('B')},A${n})`
    case 5: return `=${pick(['SUMIF', 'COUNTIF'])}(${col('B')},${crit()})`
    case 6: return `=XLOOKUP(C${n},${col('A')},${col('C')},"none",0,${pick(['1', '-1'])})`
    case 7: return `=XMATCH(C${n},${col('A')})`
    case 8: return `=INDEX(${col('C')},MATCH(C${n},${col('A')},0))`
    case 9: return `=VLOOKUP(C${n},Data!$A$1:$E$${ROWS},${pick(['2', '3'])},FALSE)`
    default: return `=SUMIF(${col('D')},B${n},${col('C')})`
  }
}

function workbook(seed: number): Partial<IWorkbookData> {
  const rnd = seeded(seed)
  const data: Cells = {}
  for (let row = 0; row < ROWS; row++) {
    for (let c = 0; c < 5; c++) {
      const cell = dataCell(rnd, c, row)
      if (cell) put(data, row, c, cell)
    }
  }
  const calc: Cells = {}
  for (let i = 0; i < FORMULAS; i++) {
    const n = i + 1
    put(calc, i, 0, { v: REGIONS[i % REGIONS.length], t: 1 })
    put(calc, i, 1, { v: i % 50 })
    put(calc, i, 2, i % 7 === 0 ? { v: Math.floor(rnd() * 400) } : { v: `K${Math.floor(rnd() * ROWS)}`, t: 1 })
    put(calc, i, 3, { f: formula(rnd, n) })
  }
  return workbookOf([
    { id: 'data', name: 'Data', rows: ROWS + 50, columns: 8, cells: data },
    { id: 's1', name: 'Sheet1', rows: FORMULAS + 10, columns: 8, cells: calc },
  ])
}

type Op = [string, (e: HeadlessEngine) => void]

function randomOps(seed: number, count: number): Op[] {
  const rnd = seeded(seed)
  const int = (n: number) => Math.floor(rnd() * n)
  const sheet = (e: HeadlessEngine, id: string) => e.univerAPI.getActiveWorkbook()!.getSheetBySheetId(id)!
  const ops: Op[] = []
  for (let i = 0; i < count; i++) {
    const kind = int(12)
    if (kind <= 4) {
      // A burst of data edits, values of any column's kind (so types change too).
      const edits = Array.from({ length: 1 + int(6) }, () => {
        const column = int(5)
        const row = int(ROWS)
        const cell = dataCell(rnd, int(5), row)
        const value = cell === undefined ? '' : cell.t === 3 ? cell.v === 1 : cell.v
        return [`${'ABCDE'[column]}${row + 1}`, value] as const
      })
      ops.push([`data ${JSON.stringify(edits)}`, (e) => edits.forEach(([a, v]) => sheet(e, 'data').getRange(a).setValue(v as never))])
    } else if (kind <= 6) {
      const row = 1 + int(FORMULAS)
      const column = 'ABC'[int(3)]
      const value = column === 'A' ? REGIONS[int(REGIONS.length)] : column === 'B' ? int(50) : rnd() < 0.3 ? int(400) : `K${int(ROWS)}`
      ops.push([`Sheet1!${column}${row}=${value}`, (e) => void sheet(e, 's1').getRange(`${column}${row}`).setValue(value)])
    } else if (kind === 7) {
      const row = 1 + int(ROWS - 10)
      ops.push([`insert Data row ${row}`, (e) => void sheet(e, 'data').insertRowBefore(row)])
    } else if (kind === 8) {
      const row = 1 + int(ROWS - 10)
      ops.push([`delete Data row ${row}`, (e) => void sheet(e, 'data').deleteRow(row)])
    } else if (kind === 9) {
      const from = 1 + int(ROWS - 200)
      ops.push([`clear Data!C${from}:C${from + 150}`, (e) => void sheet(e, 'data').getRange(`C${from}:C${from + 150}`).clearContent()])
    } else if (kind === 10) {
      // The same key in many rows: an index over column A has long position lists.
      const key = `K${int(ROWS)}`
      const rows = Array.from({ length: 20 }, () => 1 + int(ROWS))
      ops.push([`key ${key} in ${rows.length} rows`, (e) => rows.forEach((r) => sheet(e, 'data').getRange(`A${r}`).setValue(key))])
    } else {
      const name = rnd() < 0.5 ? 'Data' : 'Facts'
      ops.push([`rename Data to ${name}`, (e) => void sheet(e, 'data').setName(name)])
    }
  }
  return ops
}

let engines: HeadlessEngine[] = []
afterEach(() => {
  for (const e of engines) e.dispose()
  engines = []
})

describe('fast lookups never serve stale data', () => {
  it.each([1, 2, 3])('random edit sequence %i: same values as the stock engine, and as a full recalculation', async (seed) => {
    const fast = createHeadlessEngine({ workbook: workbook(seed), fast: true })
    const stock = createHeadlessEngine({ workbook: workbook(seed), fast: false })
    engines.push(fast, stock)
    await fast.set({})
    await stock.set({})
    const before = fastStats.fast
    expect(differences(dump(fast), dump(stock))).toEqual([])
    for (const [label, op] of randomOps(seed * 17, 14)) {
      op(fast)
      await fast.set({})
      op(stock)
      await stock.set({})
      expect(differences(dump(fast), dump(stock)), `after ${label}`).toEqual([])
    }
    expect(fastStats.fast - before).toBeGreaterThan(FORMULAS)
    const incremental = dump(fast)
    fast.univerAPI.getFormula().executeCalculation()
    await fast.set({})
    expect(differences(incremental, dump(fast))).toEqual([])
  }, 300_000)
})
