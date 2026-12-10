import type { IWorkbookData } from '@univerjs/presets'
import { setFlagsFromString } from 'node:v8'
import { runInNewContext } from 'node:vm'
import { afterEach, describe, expect, it } from 'vitest'
import { createHeadlessEngine, type HeadlessEngine } from '../parity/engine'
import { chain, distinctFormulas, lookups, sharedFormulas } from './workbooks'

/**
 * Recalculation benchmark on the real engine, headless (docs/recalc-performance.md).
 *
 *   RECALC_BENCH=1 npx vitest run tests/perf/bench.test.ts
 *
 * RECALC_BENCH_SIZE scales the formula count (default 50,000). RECALC_BENCH_ONLY=a,b,c,d
 * picks workbooks. RECALC_BENCH_STOCK=1 runs without the perf patches (src/functions/perf)
 * for a before/after comparison on the same build; RECALC_BENCH_FAST=off leaves out the fast
 * SUMIFS/XLOOKUP/… (src/functions/fast). RECALC_BENCH_FORMULAS sets (c)'s formula count and
 * RECALC_BENCH_RUNS how many times each edit is timed (default 3).
 *
 * Each workbook is timed for: first load and calculation; one input edit feeding one
 * formula; one feeding about 1,000; a forced full recalculation. Each edit is the median of
 * a few runs. Times include the engine's result application to the workbook, which is what
 * the grid reads, but not the worker→UI transfer (measured in the browser, see the doc).
 */

const SIZE = Number(process.env.RECALC_BENCH_SIZE ?? 50_000)
const ONLY = (process.env.RECALC_BENCH_ONLY ?? 'a,b,c,d').split(',')
const STOCK = !!process.env.RECALC_BENCH_STOCK
/** RECALC_BENCH_FAST=off registers Univer's own SUMIFS/XLOOKUP/… instead of src/functions/fast. */
const FAST = process.env.RECALC_BENCH_FAST !== 'off'
/** Times each edit is repeated (median); RECALC_BENCH_RUNS=1 for very slow stock runs. */
const RUNS = Number(process.env.RECALC_BENCH_RUNS ?? 3)
/** (c) only: number of formulas (default SIZE / 10). */
const LOOKUP_FORMULAS = process.env.RECALC_BENCH_FORMULAS ? Number(process.env.RECALC_BENCH_FORMULAS) : undefined

interface Row {
  workbook: string
  formulas: number
  load: number
  edit1: number
  edit1000: number
  full: number
  heap: number
}

const rows: Row[] = []

/** Heap in use after a full garbage collection, in MB. */
function heapMb(): number {
  setFlagsFromString('--expose-gc')
  ;(runInNewContext('gc') as () => void)()
  return Math.round(process.memoryUsage().heapUsed / 1e6)
}
let engine: HeadlessEngine | undefined

afterEach(() => {
  engine?.dispose()
  engine = undefined
})

const median = (values: number[]) => [...values].sort((a, b) => a - b)[Math.floor(values.length / 2)]

async function timeIt(run: () => Promise<void>, times = RUNS): Promise<number> {
  const out: number[] = []
  for (let i = 0; i < times; i++) {
    const started = performance.now()
    await run()
    out.push(performance.now() - started)
  }
  return median(out)
}

async function bench(name: string, workbook: Partial<IWorkbookData>, formulas: number, edits: {
  one: (i: number) => [string, string, number | string]
  thousand?: (i: number) => [string, string, number | string]
  check?: (e: HeadlessEngine) => void
}): Promise<void> {
  const started = performance.now()
  engine = createHeadlessEngine({ workbook, perf: !STOCK, fast: FAST })
  const formula = engine.univerAPI.getFormula()
  await formula.onCalculationResultApplied(600_000)
  const load = performance.now() - started
  const wb = engine.univerAPI.getActiveWorkbook()!
  const edit = async ([sheetId, address, value]: [string, string, number | string]) => {
    wb.getSheetBySheetId(sheetId)!.getRange(address).setValue(value)
    await formula.onCalculationResultApplied(600_000)
  }
  let n = 0
  const edit1 = await timeIt(() => edit(edits.one(n++)))
  const thousand = edits.thousand
  const edit1000 = thousand ? await timeIt(() => edit(thousand(n++))) : NaN
  const full = await timeIt(async () => {
    formula.executeCalculation()
    await formula.onCalculationResultApplied(600_000)
  }, Math.min(2, RUNS))
  edits.check?.(engine)
  const heap = heapMb()
  rows.push({ workbook: name, formulas, load, edit1, edit1000, full, heap })
  console.info(`[recalc] ${name}: load ${load.toFixed(0)} ms, 1-formula edit ${edit1.toFixed(0)} ms, ~1,000-formula edit ${edit1000.toFixed(0)} ms, full ${full.toFixed(0)} ms, heap ${heap} MB`)
}

describe.runIf(process.env.RECALC_BENCH)(`recalculation benchmark (${STOCK ? 'stock' : 'patched'}${FAST ? '' : ', stock lookups'})`, () => {
  it.runIf(ONLY.includes('a'))('(a) distinct formulas', async () => {
    const r = Math.round(SIZE / 1.1)
    // Row 40000's B feeds A40000 and, through G, every tenth row below it (~1,000 at 50k).
    const tail = Math.max(1, r - 10_000) - (Math.max(1, r - 10_000) % 10) + 1
    await bench('(a) distinct', distinctFormulas(r), Math.round(r * 1.1), {
      one: (i) => ['s1', `B${101 + i}`, 7 + i],
      thousand: (i) => ['s1', `B${tail}`, 11 + i],
      check: (e) => expect(e.get('A1')).toBe((e.get('B1') as number) * (e.get('C1') as number) + 6),
    })
  }, 900_000)

  it.runIf(ONLY.includes('b'))('(b) one relative formula filled down', async () => {
    await bench('(b) shared', sharedFormulas(SIZE), SIZE, {
      one: (i) => ['s1', `B${25 + i}`, 100 + i],
      // Each input feeds one row here; nothing feeds ~1,000.
    })
  }, 900_000)

  it.runIf(ONLY.includes('c'))('(c) SUMIFS/XLOOKUP over a value sheet', async () => {
    const formulas = LOOKUP_FORMULAS ?? Math.round(SIZE / 10)
    await bench('(c) lookups', lookups(SIZE, formulas), formulas, {
      one: (i) => ['s1', 'B3', 10 + i],
      // Every formula reads Data!C, so one data edit feeds all of them (5,000 at the default size).
      thousand: (i) => ['data', 'C100', 5 + i],
    })
  }, 3_600_000)

  it.runIf(ONLY.includes('d'))('(d) dependency chain', async () => {
    const length = Math.max(2000, Math.round(SIZE / 5))
    await bench('(d) chain', chain(length), length - 1, {
      one: (i) => ['s1', `A${length}`, i],
      thousand: (i) => ['s1', `A${length - 1000}`, i],
    })
  }, 900_000)

  it('prints the table', () => {
    console.info(['| workbook | formulas | load + calc | edit → 1 | edit → ~1,000 | full recalc | heap MB |', '|---|---|---|---|---|---|---|',
      ...rows.map((r) => `| ${r.workbook} | ${r.formulas} | ${r.load.toFixed(0)} | ${r.edit1.toFixed(0)} | ${r.edit1000.toFixed(0)} | ${r.full.toFixed(0)} | ${r.heap} |`)].join('\n'))
  })
})
