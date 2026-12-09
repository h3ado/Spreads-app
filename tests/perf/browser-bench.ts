import type { FUniver, IWorkbookData } from '@univerjs/presets'
import { chain, distinctFormulas, lookups, sharedFormulas } from './workbooks'

/**
 * The recalculation benchmark in the real app (formula worker + UI thread + grid).
 * Run from the browser console of a dev build (docs/recalc-performance.md):
 *
 *   const { runBrowserBench } = await import('/tests/perf/browser-bench.ts')
 *   await runBrowserBench('a')
 *
 * Replaces the open workbook. Each time is from the edit (`setValue` on the UI thread)
 * to the result being applied on the UI thread (`edit1`…), and to the UI thread's next
 * free task after that (`…Settled`: every listener of the result mutations has run).
 * Painting is one animation frame on top (about 10 ms for this grid, measured with the
 * Long Animation Frames API); it is not timed here because a browser window that is
 * not in front draws one frame a second. Start the dev server with VITE_RECALC_PERF=off
 * to time the stock engine.
 */

interface Times {
  workbook: string
  load: number
  /** Result applied on the UI thread; `…Settled` once the UI thread is free again. */
  edit1: number
  edit1Settled: number
  edit1000: number
  edit1000Settled: number
  full: number
  fullSettled: number
  checked: string
}

/** Resolves on the UI thread's next free task (a message-channel task runs after anything already queued). */
const settled = () => new Promise<void>((resolve) => {
  const channel = new MessageChannel()
  channel.port1.onmessage = () => resolve()
  channel.port2.postMessage(null)
})

export async function runBrowserBench(which: 'a' | 'b' | 'c' | 'd' = 'a', size = 50_000): Promise<Times> {
  const api = (window as unknown as { __sheet: FUniver }).__sheet
  const specs: Record<string, () => { data: Partial<IWorkbookData>; one: (i: number) => [string, string]; many?: (i: number) => [string, string]; probe: [string, string] }> = {
    a: () => {
      const rows = Math.round(size / 1.1)
      const tail = rows - 10_000 - ((rows - 10_000) % 10) + 1
      return { data: distinctFormulas(rows), one: (i) => ['s1', `B${101 + i}`], many: () => ['s1', `B${tail}`], probe: ['s1', 'A101'] }
    },
    b: () => ({ data: sharedFormulas(size), one: (i) => ['s1', `B${25 + i}`], probe: ['s1', 'A25'] }),
    c: () => ({ data: lookups(size, size / 10), one: (i) => ['s1', `B${3 + i}`], many: () => ['data', 'C100'], probe: ['s1', 'D3'] }),
    d: () => {
      const length = Math.max(2000, size / 5)
      return { data: chain(length), one: () => ['s1', `A${length}`], many: () => ['s1', `A${length - 1000}`], probe: ['s1', `A${length}`] }
    },
  }
  const spec = specs[which]()
  const formula = api.getFormula()
  const current = api.getActiveWorkbook()
  if (current) api.disposeUnit(current.getId())
  const started = performance.now()
  const wb = api.createWorkbook({ ...spec.data, id: `bench-${Date.now()}`, name: `bench ${which}` })
  await formula.onCalculationResultApplied()
  await settled()
  const load = performance.now() - started

  const timed = async (start: () => void): Promise<[number, number]> => {
    const t = performance.now()
    start()
    await formula.onCalculationResultApplied()
    const applied = performance.now() - t
    await settled()
    return [applied, performance.now() - t]
  }
  const edit = ([sheetId, address]: [string, string], value: number) => timed(() => wb.getSheetBySheetId(sheetId)!.getRange(address).setValue(value))
  const median = (xs: Array<[number, number]>, k: 0 | 1) => (xs.length ? Math.round(xs.map((x) => x[k]).sort((x, y) => x - y)[Math.floor(xs.length / 2)]) : NaN)
  const e1: Array<[number, number]> = []
  for (let i = 0; i < 3; i++) e1.push(await edit(spec.one(i), 40 + i))
  const em: Array<[number, number]> = []
  if (spec.many) for (let i = 0; i < 3; i++) em.push(await edit(spec.many(i), 50 + i))
  const fl: Array<[number, number]> = []
  for (let i = 0; i < 2; i++) fl.push(await timed(() => formula.executeCalculation()))
  const [probeSheet, probeCell] = spec.probe
  const times: Times = {
    workbook: which,
    load: Math.round(load),
    edit1: median(e1, 0),
    edit1Settled: median(e1, 1),
    edit1000: median(em, 0),
    edit1000Settled: median(em, 1),
    full: median(fl, 0),
    fullSettled: median(fl, 1),
    checked: `${probeCell}=${String(wb.getSheetBySheetId(probeSheet)!.getRange(probeCell).getValue())}`,
  }
  console.info('[recalc browser]', JSON.stringify(times))
  return times
}
