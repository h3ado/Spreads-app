import { readFileSync, writeFileSync, mkdirSync } from 'node:fs'
import { join } from 'node:path'
import { expect, test, type Page } from '@playwright/test'

/**
 * Cold start-up timing of the production build (playwright.perf.config.ts, docs/performance.md).
 *
 * Each run is a fresh browser context (empty HTTP cache, no service worker yet), so every run is a first
 * visit. Measured, from the start of navigation:
 *   - first contentful paint;
 *   - "ready": the Univer facade exists (window.__sheet, exposed in production only with ?perf) with a workbook,
 *     the grid canvas is in the page and Univer has focused its hidden cell editor;
 *   - "editable": a value typed on the keyboard into A1 has landed in the workbook;
 *   - JS heap after garbage collection, 3 s after the grid became editable (start-up heap);
 *   - JS heap after every JavaScript chunk of the build has been imported (all features' code loaded).
 * Five runs; the median is reported and written to test-results/perf/startup.json.
 */
const RUNS = Number(process.env.PERF_RUNS) || 5
const CPU = Number(process.env.PERF_CPU) || 1

interface Run { fcp: number; ready: number; editable: number; heapIdle: number; heapAll?: number }

const median = (xs: number[]) => {
  const s = [...xs].sort((a, b) => a - b)
  return s.length % 2 ? s[(s.length - 1) / 2] : (s[s.length / 2 - 1] + s[s.length / 2]) / 2
}

async function heapAfterGc(page: Page): Promise<number> {
  const cdp = await page.context().newCDPSession(page)
  await cdp.send('HeapProfiler.collectGarbage')
  await cdp.send('Performance.enable')
  const { metrics } = await cdp.send('Performance.getMetrics')
  await cdp.detach()
  return metrics.find((m) => m.name === 'JSHeapUsedSize')?.value ?? NaN
}

/** All JavaScript chunks of the build (not worker bundles), from the stats `npm run build` writes. */
function chunkFiles(): string[] {
  const stats = JSON.parse(readFileSync(join(process.cwd(), 'dist/.vite/chunk-stats.json'), 'utf8')) as { chunks: Array<{ file: string }> }
  return stats.chunks.map((c) => c.file).filter((f) => !/worker/.test(f))
}

test('cold start of the production build', async ({ browser }) => {
  const runs: Run[] = []
  for (let i = 0; i < RUNS; i++) {
    const context = await browser.newContext({ viewport: { width: 1600, height: 900 }, locale: 'en-US' })
    const page = await context.newPage()
    const errors: string[] = []
    page.on('pageerror', (e) => errors.push(e.message))
    // PERF_CPU=4 slows the page's CPU four times (a slower laptop); the default is this machine's speed.
    if (CPU > 1) await (await context.newCDPSession(page)).send('Emulation.setCPUThrottlingRate', { rate: CPU })
    await page.goto('/?perf', { waitUntil: 'commit' })
    await page.waitForFunction(() => {
      const api = (window as unknown as { __sheet?: { getActiveWorkbook(): unknown } }).__sheet
      // The grid has drawn and Univer has given its hidden cell editor the keyboard focus.
      return !!api?.getActiveWorkbook() && !!document.querySelector('canvas[id^=univer-sheet-main-canvas]') && document.activeElement?.id === '__editor___INTERNAL_EDITOR__DOCS_NORMAL'
    }, null, { polling: 5, timeout: 60_000 })
    const ready = await page.evaluate(() => performance.now())
    await page.keyboard.type('42')
    await page.keyboard.press('Enter')
    await page.waitForFunction(() => {
      const wb = (window as unknown as { __sheet: { getActiveWorkbook(): { getActiveSheet(): { getRange(a: string): { getValue(): unknown } } } } }).__sheet.getActiveWorkbook()
      return wb.getActiveSheet().getRange('A1').getValue() === 42
    }, null, { polling: 5, timeout: 30_000 })
    const editable = await page.evaluate(() => performance.now())
    const fcp = await page.evaluate(() => performance.getEntriesByName('first-contentful-paint')[0]?.startTime ?? NaN)
    await page.waitForTimeout(3000)
    const heapIdle = await heapAfterGc(page)
    const run: Run = { fcp, ready, editable, heapIdle }
    // Memory with every feature's code loaded: measured once (it does not depend on cache state).
    if (i === RUNS - 1) {
      await page.evaluate(async (files) => {
        for (const file of files) await import(/* @vite-ignore */ `/${file}`).catch(() => undefined)
      }, chunkFiles())
      await page.waitForTimeout(2000)
      run.heapAll = await heapAfterGc(page)
    }
    if (!process.env.PERF_ALLOW_ERRORS) expect(errors, 'uncaught exceptions during start-up').toEqual([])
    runs.push(run)
    console.log(`run ${i + 1}: fcp ${run.fcp.toFixed(0)} ms, ready ${run.ready.toFixed(0)} ms, editable ${run.editable.toFixed(0)} ms, heap ${(run.heapIdle / 1048576).toFixed(1)} MB${run.heapAll ? `, all code loaded ${(run.heapAll / 1048576).toFixed(1)} MB` : ''}`)
    await context.close()
  }
  const summary = {
    runs,
    median: {
      fcp: median(runs.map((r) => r.fcp)),
      ready: median(runs.map((r) => r.ready)),
      editable: median(runs.map((r) => r.editable)),
      heapIdleMB: median(runs.map((r) => r.heapIdle)) / 1048576,
      heapAllMB: (runs.at(-1)?.heapAll ?? NaN) / 1048576,
    },
  }
  console.log(`median of ${RUNS}: fcp ${summary.median.fcp.toFixed(0)} ms, ready ${summary.median.ready.toFixed(0)} ms, editable ${summary.median.editable.toFixed(0)} ms, heap ${summary.median.heapIdleMB.toFixed(1)} MB, all code loaded ${summary.median.heapAllMB.toFixed(1)} MB`)
  mkdirSync(join(process.cwd(), 'test-results/perf'), { recursive: true })
  writeFileSync(join(process.cwd(), `test-results/perf/startup${CPU > 1 ? `-cpu${CPU}x` : ''}.json`), JSON.stringify({ cpuSlowdown: CPU, ...summary }, null, 2))
  if (process.env.PERF_BUDGET_MS) expect(summary.median.editable).toBeLessThan(Number(process.env.PERF_BUDGET_MS))
})
