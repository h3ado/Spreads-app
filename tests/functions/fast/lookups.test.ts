import type { HeadlessEngine } from '../../parity/engine'
import { afterAll, afterEach, beforeAll, describe, expect, it } from 'vitest'
import { fastStats, fastTuning } from '../../../src/functions/fast'
import { put, seeded } from '../../perf/workbooks'
import { awkwardCell, awkwardWorkbook, cellByCellComparisons, differences, dump, enginePair } from './harness'

/**
 * XLOOKUP, XMATCH, MATCH (and INDEX/MATCH), VLOOKUP, HLOOKUP: the fast versions give exactly
 * the stock results on random workbooks, before and after random edits, in every match and
 * search mode (only exact match is indexed; the rest must fall through unchanged).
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

const VALUES = ['5', '0', '1.25', '-1', '1000000', '"north"', '"NORTH"', '"Straße"', '"5"', '"0"', 'TRUE', 'FALSE', '""', '"a*b"', '"n?rth"', '"~"', '43831', '"#N/A"', '"abc"', '"zzz"', '3', '7', '100', '"south"', '" north"']

function randomFormulas(seed: number, count: number): string[] {
  const rnd = seeded(seed)
  const pick = <T>(list: T[]) => list[Math.floor(rnd() * list.length)]
  const value = () => (rnd() < 0.3 ? `G${1 + Math.floor(rnd() * 40)}` : rnd() < 0.15 ? `${pick('ABCDE'.split(''))}${1 + Math.floor(rnd() * ROWS)}` : pick(VALUES))
  const col = () => pick(['A', 'B', 'C', 'D', 'E'])
  const vertical = (c: string) => pick([`${c}1:${c}${ROWS}`, `$${c}$1:$${c}$${ROWS}`, `${c}:${c}`, `${c}3:${c}${ROWS - 2}`])
  const out: string[] = []
  for (let i = 0; i < count; i++) {
    const v = value()
    switch (Math.floor(rnd() * 8)) {
      case 0:
      case 1: {
        const mode = pick(['', ',,0', ',,0,1', ',,0,-1', ',"none",0,-1', ',,2', ',,-1', ',,1', ',,0,2', ',,0,-2', ',,2,-1'])
        out.push(`=XLOOKUP(${v},${vertical(col())},${vertical(col())}${mode})`)
        break
      }
      case 2:
        out.push(`=XMATCH(${v},${vertical(col())}${pick(['', ',0', ',0,1', ',0,-1', ',2', ',-1', ',1', ',0,2'])})`)
        break
      case 3:
        out.push(`=MATCH(${v},${vertical(col())},${pick(['0', '0', '1', '-1'])})`)
        break
      case 4:
        out.push(`=INDEX(${vertical('C')},MATCH(${v},${vertical('A')},0))`)
        break
      case 5:
        out.push(`=VLOOKUP(${v},A1:E${ROWS},${1 + Math.floor(rnd() * 5)},${pick(['FALSE', '0', 'FALSE', 'TRUE'])})`)
        break
      case 6:
        out.push(`=HLOOKUP(${v},$A$301:$AX$304,${1 + Math.floor(rnd() * 4)},${pick(['FALSE', '0', 'TRUE'])})`)
        break
      default:
        // A horizontal lookup array and lookup values given as arrays.
        out.push(pick([`=XLOOKUP(${v},A301:AX301,A303:AX303)`, `=XMATCH(${v},A302:AX302,0,-1)`, `=MATCH(${v},A301:AX301,0)`, `=XLOOKUP({5;"north";TRUE},A1:A${ROWS},B1:B${ROWS})`, `=VLOOKUP(${v},A1:E${ROWS},{2,3},FALSE)`]))
    }
  }
  return out
}

describe('fast exact-match lookups', () => {
  it.each([1, 2, 3, 4, 5, 6])('give the stock results, before and after edits (seed %i)', async (seed) => {
    const { workbook } = awkwardWorkbook(seed + 50, ROWS)
    const formulas = randomFormulas(seed * 31, 200)
    const sheet = workbook.sheets!.s1
    // Formulas in J1:J100 and Q1:Q100, apart so that the {2,3} and {5;…} spills have room.
    const at = (i: number) => [i % 100, i < 100 ? 9 : 16] as const
    formulas.forEach((f, i) => put(sheet.cellData as never, at(i)[0], at(i)[1], { f }))
    const formulaAt = (key: string) => {
      const [r, c] = key.split('!')[1].split(',').map(Number)
      return c === 9 ? formulas[r] : c === 16 ? formulas[100 + r] : undefined
    }
    const before = fastStats.fast
    const [fast, stock] = await enginePair(workbook)
    engines.push(fast, stock)
    expect(differences(dump(fast), dump(stock), formulaAt)).toEqual([])
    expect(fastStats.fast - before).toBeGreaterThan(50)
    const rnd = seeded(seed * 13)
    for (let step = 0; step < 6; step++) {
      const edits: Array<[string, unknown]> = []
      for (let k = 0; k < 5; k++) {
        const cell = awkwardCell(rnd)
        const address = rnd() < 0.8 ? `${'ABCDEG'[Math.floor(rnd() * 6)]}${1 + Math.floor(rnd() * ROWS)}` : `${'ABCDEFGHIJ'[Math.floor(rnd() * 10)]}${301 + Math.floor(rnd() * 4)}`
        edits.push([address, cell?.t === 3 ? cell.v === 1 : (cell?.v ?? '')])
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
