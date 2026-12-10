import type { HeadlessEngine } from '../../parity/engine'
import { afterAll, afterEach, beforeAll, describe, expect, it } from 'vitest'
import { fastStats, fastTuning } from '../../../src/functions/fast'
import { put, seeded } from '../../perf/workbooks'
import { awkwardCell, awkwardWorkbook, cellByCellComparisons, CRITERIA, differences, dump, enginePair } from './harness'

/**
 * SUMIFS, COUNTIFS, AVERAGEIFS, MAXIFS, MINIFS, SUMIF, COUNTIF, AVERAGEIF: the fast versions
 * (src/functions/fast) give exactly the stock results on random workbooks full of awkward
 * values and criteria, before and after random edits. The index thresholds are lowered so
 * that every formula here takes the fast path where it can.
 */

const ROWS = 60
const saved = { ...fastTuning }
let restore = () => {}
beforeAll(() => {
  Object.assign(fastTuning, { minCells: 1, minSightings: 1 })
  restore = cellByCellComparisons()
})
afterAll(() => {
  Object.assign(fastTuning, saved)
  restore()
})

let engines: HeadlessEngine[] = []
afterEach(() => {
  for (const e of engines) e.dispose()
  engines = []
})

function randomFormulas(seed: number, count: number): string[] {
  const rnd = seeded(seed)
  const pick = <T>(list: T[]) => list[Math.floor(rnd() * list.length)]
  const criterion = () => (rnd() < 0.3 ? `G${1 + Math.floor(rnd() * 40)}` : pick(CRITERIA))
  const col = () => pick(['A', 'B', 'C', 'D', 'E'])
  // Mostly same-shape ranges; sometimes 2-D, whole columns, offset or mismatched ones.
  const shape = (): ((c: string) => string) => pick([
    (c: string) => `${c}1:${c}${ROWS}`,
    (c: string) => `${c}1:${c}${ROWS}`,
    (c: string) => `${c}1:${c}${ROWS}`,
    (c: string) => `$${c}$1:$${c}$${ROWS}`,
    (c: string) => `${c}:${c}`,
    (c: string) => `${c}5:${c}${ROWS - 5}`,
  ])
  const out: string[] = []
  for (let i = 0; i < count; i++) {
    const s = shape()
    const mismatch = rnd() < 0.05
    const range = (c: string) => (mismatch && rnd() < 0.5 ? `${c}1:${c}${ROWS - 3}` : s(c))
    const pairs = (n: number) => Array.from({ length: n }, () => `${range(col())},${criterion()}`).join(',')
    const n = 1 + Math.floor(rnd() * 3)
    switch (Math.floor(rnd() * 9)) {
      case 0: out.push(`=SUMIFS(${range(col())},${pairs(n)})`); break
      case 1: out.push(`=COUNTIFS(${pairs(n)})`); break
      case 2: out.push(`=AVERAGEIFS(${range(col())},${pairs(n)})`); break
      case 3: out.push(`=MAXIFS(${range(col())},${pairs(n)})`); break
      case 4: out.push(`=MINIFS(${range(col())},${pairs(n)})`); break
      case 5: out.push(rnd() < 0.5 ? `=SUMIF(${range(col())},${criterion()})` : `=SUMIF(${range(col())},${criterion()},${range(col())})`); break
      case 6: out.push(`=COUNTIF(${range(col())},${criterion()})`); break
      case 7: out.push(rnd() < 0.5 ? `=AVERAGEIF(${range(col())},${criterion()})` : `=AVERAGEIF(${range(col())},${criterion()},${range(col())})`); break
      default:
        // 2-D ranges.
        out.push(pick([`=SUMIFS(C1:D30,A1:B30,${criterion()})`, `=COUNTIFS(A1:B30,${criterion()},C1:D30,${criterion()})`, `=SUMIF(A1:B30,${criterion()},D1:E30)`]))
    }
  }
  return out
}

describe('fast *IFS functions', () => {
  it.each([1, 2, 3, 4, 5])('give the stock results, before and after edits (seed %i)', async (seed) => {
    const { workbook } = awkwardWorkbook(seed, ROWS)
    const formulas = randomFormulas(seed * 101, 160)
    const sheet = workbook.sheets!.s1
    formulas.forEach((f, i) => put(sheet.cellData as never, i % 80, 9 + Math.floor(i / 80), { f }))
    const formulaAt = (key: string) => {
      const [r, c] = key.split('!')[1].split(',').map(Number)
      return c >= 9 ? formulas[(c - 9) * 80 + r] : undefined
    }
    const before = fastStats.fast
    const [fast, stock] = await enginePair(workbook)
    engines.push(fast, stock)
    expect(differences(dump(fast), dump(stock), formulaAt)).toEqual([])
    expect(fastStats.fast - before).toBeGreaterThan(100)
    // Edits to the data: every formula reads columns A:E, so stale indexes would show.
    const rnd = seeded(seed * 7)
    for (let step = 0; step < 6; step++) {
      const edits: Array<[string, unknown]> = []
      for (let k = 0; k < 4; k++) {
        const cell = awkwardCell(rnd)
        edits.push([`${'ABCDEG'[Math.floor(rnd() * 6)]}${1 + Math.floor(rnd() * ROWS)}`, cell?.t === 3 ? cell.v === 1 : (cell?.v ?? '')])
      }
      for (const e of [fast, stock]) {
        const ws = e.univerAPI.getActiveWorkbook()!.getActiveSheet()
        for (const [address, value] of edits) ws.getRange(address).setValue(value as never)
        await e.set({})
      }
      expect(differences(dump(fast), dump(stock), formulaAt), `after ${JSON.stringify(edits)}`).toEqual([])
    }
  }, 120_000)
})
