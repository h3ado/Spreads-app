import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { expect, test, type Page } from '@playwright/test'
import { describeFrames, startFrames, stopFrames, type FrameStats } from './frames'

/**
 * Smoothness of movement on a big, busy sheet (docs/performance.md › Smoother movement), against the
 * PRODUCTION build: `npm run build && npm run test:perf:motion`.
 *
 * The sheet: 20,000 rows × 30 columns of text, positive and negative numbers and formulas, a colour
 * scale and a highlight rule, row 1 and column A frozen, in the Terminal theme (its green/red number
 * interceptor runs for every numeric cell drawn). Measured with a requestAnimationFrame loop and a
 * long-task observer in the page (tests/e2e/perf/frames.ts):
 *   - wheel scrolling like a trackpad (small steps every frame) for 3 s;
 *   - dragging a selection's border to move cells, a column edge to resize, and a chart.
 * Results go to the console and test-results/perf/motion.json.
 */
const ROWS = Number(process.env.MOTION_ROWS) || 20_000
const COLS = 30
/** PERF_CPU=4 slows the page's CPU four times (a slower laptop) while measuring. */
const CPU = Number(process.env.PERF_CPU) || 1

const results: Record<string, FrameStats> = {}
let page: Page

async function buildSheet(page: Page): Promise<void> {
  await page.evaluate(
    async ({ ROWS, COLS }) => {
      const colName = (c: number) => (c < 26 ? String.fromCharCode(65 + c) : 'A' + String.fromCharCode(65 + c - 26))
      const wb = window.__sheet!.getActiveWorkbook()!
      const sheet = wb.getActiveSheet()
      const grow = sheet as unknown as { setRowCount(n: number): void; setColumnCount(n: number): void }
      grow.setRowCount(ROWS + 200)
      grow.setColumnCount(COLS + 10)
      const header = Array.from({ length: COLS }, (_, c) => ({ v: c === 0 ? 'Item' : `Field ${colName(c)}` }))
      sheet.getRange(0, 0, 1, COLS).setValues([header] as never)
      const CHUNK = 2000
      let seed = 7
      const rnd = () => ((seed = (seed * 16807) % 2147483647) / 2147483647)
      for (let start = 1; start <= ROWS; start += CHUNK) {
        const n = Math.min(CHUNK, ROWS + 1 - start)
        const rows: unknown[][] = []
        for (let i = 0; i < n; i++) {
          const r = start + i + 1 // 1-based row number in formulas
          const row: unknown[] = []
          for (let c = 0; c < COLS; c++) {
            if (c === 0) row.push({ v: `Item ${r - 1}` })
            else if (c <= 18) row.push({ v: Math.round((rnd() - 0.4) * 100000) / 100 })
            else if (c === 19) row.push({ f: `=B${r}+C${r}` })
            else if (c === 20) row.push({ f: `=SUM(B${r}:F${r})` })
            else if (c === 21) row.push({ f: `=IF(G${r}>0,"up","down")` })
            else if (c === 22) row.push({ f: `=ROUND(H${r}*1.1,2)` })
            else if (c === 23) row.push({ f: `=D${r}-E${r}` })
            else row.push({ v: ['North', 'South', 'East', 'West', 'Central'][(r + c) % 5] + ' region' })
          }
          rows.push(row)
        }
        sheet.getRange(start, 0, n, COLS).setValues(rows as never)
        await new Promise((r) => setTimeout(r, 0))
      }
      const cf = sheet as unknown as { newConditionalFormattingRule(): any; addConditionalFormattingRule(rule: unknown): unknown }
      cf.addConditionalFormattingRule(
        cf.newConditionalFormattingRule()
          .setColorScale([
            { index: 0, color: '#f8696b', value: { type: 'min' } },
            { index: 1, color: '#ffeb84', value: { type: 'percentile', value: 50 } },
            { index: 2, color: '#63be7b', value: { type: 'max' } },
          ])
          .setRanges([{ startRow: 1, endRow: ROWS, startColumn: 1, endColumn: 1 }])
          .build(),
      )
      cf.addConditionalFormattingRule(
        cf.newConditionalFormattingRule()
          .whenNumberGreaterThan(500)
          .setBackground('#ffc7ce')
          .setFontColor('#9c0006')
          .setRanges([{ startRow: 1, endRow: ROWS, startColumn: 2, endColumn: 4 }])
          .build(),
      )
      ;(sheet as unknown as { setFreeze(f: unknown): void }).setFreeze({ xSplit: 1, ySplit: 1, startRow: 1, startColumn: 1 })
      sheet.getRange('A1').activate()
    },
    { ROWS, COLS },
  )
}

/** The page rectangle of a cell (it must be on screen). */
async function cellBox(page: Page, ref: string) {
  const rect = await page.evaluate((ref) => {
    const sheet = window.__sheet!.getActiveWorkbook()!.getActiveSheet() as unknown as { getRange(ref: string): { getCellRect(): DOMRect } }
    const r = sheet.getRange(ref).getCellRect()
    return { x: r.x, y: r.y, width: r.width, height: r.height }
  }, ref)
  const canvas = await page.locator('canvas[id^=univer-sheet-main-canvas]').first().boundingBox()
  if (!canvas) throw new Error('grid canvas not found')
  return { x: canvas.x + rect.x, y: canvas.y + rect.y, width: rect.width, height: rect.height, canvas }
}

/** Moves the mouse from one point to another in small steps, one per frame, holding the button. */
async function drag(page: Page, from: { x: number; y: number }, to: { x: number; y: number }, steps = 90) {
  await page.mouse.move(from.x, from.y)
  await page.waitForTimeout(150)
  await page.mouse.down()
  for (let i = 1; i <= steps; i++) {
    await page.mouse.move(from.x + ((to.x - from.x) * i) / steps, from.y + ((to.y - from.y) * i) / steps)
    await page.waitForTimeout(16)
  }
  await page.mouse.up()
}

/** MOTION_PROFILE=1 records a CPU profile of each measurement into test-results/perf/<name>.cpuprofile. */
async function profiled<T>(name: string, run: () => Promise<T>): Promise<T> {
  if (!process.env.MOTION_PROFILE) return run()
  const cdp = await page.context().newCDPSession(page)
  await cdp.send('Profiler.enable')
  await cdp.send('Profiler.setSamplingInterval', { interval: 200 })
  await cdp.send('Profiler.start')
  const result = await run()
  const { profile } = await cdp.send('Profiler.stop')
  mkdirSync(join(process.cwd(), 'test-results/perf'), { recursive: true })
  writeFileSync(join(process.cwd(), `test-results/perf/${name}.cpuprofile`), JSON.stringify(profile))
  await cdp.detach()
  return result
}

async function settle(page: Page) {
  await page.waitForTimeout(800)
}

test.describe.configure({ mode: 'serial' })

test.beforeAll(async ({ browser }) => {
  const context = await browser.newContext({ viewport: { width: 1600, height: 900 }, locale: 'en-US' })
  await context.addInitScript((reduceMotion) => {
    localStorage.setItem('spreadsheet.ui', JSON.stringify({ theme: 'terminal', reduceMotion }))
  }, process.env.MOTION_ANIMATIONS === 'off')
  page = await context.newPage()
  await page.goto('/?perf')
  await page.waitForFunction(() => !!window.__sheet?.getActiveWorkbook() && !!document.querySelector('canvas[id^=univer-sheet-main-canvas]'), null, { timeout: 60_000 })
  await expect(page.locator('html')).toHaveAttribute('data-variant', 'terminal')
  const t0 = Date.now()
  // Note when the formula worker last delivered results, to start measuring only once it is quiet.
  await page.evaluate(() => {
    const w = window as unknown as { __lastCalc: number; __sheet: { getFormula(): { calculationResultApplied(cb: () => void): unknown; calculationEnd(cb: () => void): unknown } } }
    w.__lastCalc = performance.now()
    w.__sheet.getFormula().calculationResultApplied(() => (w.__lastCalc = performance.now()))
    w.__sheet.getFormula().calculationEnd(() => (w.__lastCalc = performance.now()))
  })
  await buildSheet(page)
  // Let the formulas calculate and Univer reach its steady stage.
  await page.waitForFunction(() => (window.__sheet as unknown as { getCurrentLifecycleStage(): number }).getCurrentLifecycleStage() >= 3, null, { timeout: 60_000 })
  await page.waitForFunction(() => performance.now() - (window as unknown as { __lastCalc: number }).__lastCalc > 2500, null, { timeout: 120_000, polling: 250 })
  await page.waitForTimeout(1000)
  console.log(`sheet built in ${Date.now() - t0} ms`)
  if (CPU > 1) await (await context.newCDPSession(page)).send('Emulation.setCPUThrottlingRate', { rate: CPU })
})

test.afterAll(async () => {
  mkdirSync(join(process.cwd(), 'test-results/perf'), { recursive: true })
  writeFileSync(join(process.cwd(), `test-results/perf/motion${CPU > 1 ? `-cpu${CPU}x` : ''}${process.env.MOTION_ANIMATIONS === 'off' ? '-still' : ''}.json`), JSON.stringify({ cpuSlowdown: CPU, results }, null, 2))
  await page?.context().close()
})

test('wheel scrolling, 3 s of trackpad-sized steps', async () => {
  const box = await cellBox(page, 'E8')
  await page.mouse.move(box.x, box.y)
  await settle(page)
  if (process.env.MOTION_DEBUG) {
    await page.evaluate(() => {
      const tally: Record<string, number> = {}
      ;(window as unknown as { __tally: Record<string, number> }).__tally = tally
      const describe = (n: Node) => (n instanceof Element ? `${n.tagName.toLowerCase()}${n.id ? '#' + n.id : ''}${n.className && typeof n.className === 'string' ? '.' + n.className.split(' ')[0] : ''}` : n.nodeName)
      new MutationObserver((records) => {
        for (const r of records) {
          const k = `${r.type} ${describe(r.target)} ${r.attributeName ?? ''} <${describe(r.target.parentNode ?? r.target)}`
          tally[k] = (tally[k] ?? 0) + 1
        }
      }).observe(document.body, { childList: true, subtree: true, attributes: true, characterData: true })
    })
  }
  await startFrames(page)
  // One wheel event per frame, as a trackpad sends them: mostly down, a little sideways now and then.
  // Dispatched in the page so each lands on its frame (page.mouse.wheel waits a round trip per event).
  const events = await profiled('scroll', () => page.evaluate(
    ({ x, y }) =>
      new Promise<number>((resolve) => {
        const target = document.elementFromPoint(x, y)!
        const end = performance.now() + 3000
        let n = 0
        const step = () => {
          if (performance.now() >= end) return resolve(n)
          target.dispatchEvent(new WheelEvent('wheel', { deltaY: 36, deltaX: n % 6 === 5 ? 24 : 0, deltaMode: 0, clientX: x, clientY: y, bubbles: true, cancelable: true }))
          n++
          requestAnimationFrame(step)
        }
        requestAnimationFrame(step)
      }),
    { x: box.x, y: box.y },
  ))
  results.scroll = await stopFrames(page)
  if (process.env.MOTION_DEBUG) console.log(await page.evaluate(() => [...document.querySelectorAll('svg')].filter((s) => s.childElementCount > 0 && s.closest('section')).map((s) => `${s.getAttribute('class')}: ${s.innerHTML.length} chars ${s.innerHTML.slice(0, 300)}`).join('\n')))
  if (process.env.MOTION_DEBUG) console.log(await page.evaluate(() => JSON.stringify(Object.entries((window as unknown as { __tally: Record<string, number> }).__tally).sort((a, b) => b[1] - a[1]).slice(0, 25), null, 1)))
  console.log(`scroll: ${describeFrames(results.scroll)} (${events} wheel events)`)
  const top = await page.evaluate(() => (window.__sheet!.getActiveWorkbook()!.getActiveSheet() as unknown as { getScrollState(): { sheetViewStartRow: number } }).getScrollState().sheetViewStartRow)
  console.log(`scrolled to row ${top}`)
  expect(top).toBeGreaterThan(50)
})

test('dragging a selection border to move cells', async () => {
  await page.evaluate(() => (window.__sheet!.getActiveWorkbook()!.getActiveSheet() as unknown as { scrollToCell(r: number, c: number): void }).scrollToCell(0, 0))
  await page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange('C4:E8').activate())
  await settle(page)
  const box = await cellBox(page, 'C4')
  // The selection's top edge, a little right of its left corner.
  const from = { x: box.x + box.width / 2, y: box.y + 1 }
  if (process.env.MOTION_DEBUG) {
    await page.mouse.move(from.x, from.y)
    await page.waitForTimeout(300)
    await page.screenshot({ path: 'test-results/perf/move-hover.png' })
    console.log('cursor', await page.evaluate(() => getComputedStyle(document.querySelector('canvas[id^=univer-sheet-main-canvas]')!).cursor), JSON.stringify(box))
  }
  await startFrames(page)
  await profiled('move-cells', () => drag(page, from, { x: from.x + box.width * 4, y: from.y + box.height * 12 }))
  results.moveCells = await stopFrames(page)
  // Univer asks before it overwrites the cells under the drop.
  await page.getByRole('button', { name: /^(OK|Confirm)$/ }).click()
  if (process.env.MOTION_DEBUG) await page.screenshot({ path: 'test-results/perf/move-after.png' })
  console.log(`move cells: ${describeFrames(results.moveCells)}`)
  await settle(page)
  const moved = await page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getActiveSheet().getActiveRange()?.getA1Notation())
  console.log(`selection after the move: ${moved}`)
  expect(moved).not.toBe('C4:E8')
  await page.keyboard.press('ControlOrMeta+z')
})

test('dragging a column edge to resize', async () => {
  const box = await cellBox(page, 'D2')
  const headerY = box.canvas.y + 10
  const from = { x: box.x + box.width, y: headerY }
  await page.mouse.move(from.x, from.y)
  await settle(page)
  const before = box.width
  await startFrames(page)
  await profiled('resize-column', () => drag(page, from, { x: from.x + 160, y: headerY }))
  results.resizeColumn = await stopFrames(page)
  console.log(`resize column: ${describeFrames(results.resizeColumn)}`)
  await settle(page)
  const after = (await cellBox(page, 'D2')).width
  expect(after).toBeGreaterThan(before + 50)
})

test('dragging a chart', async () => {
  await page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange('A1:C12').activate())
  await page.getByRole('tab', { name: 'Insert', exact: true }).click()
  await page.locator('[data-u-command="xl.chart.column"]').click()
  await page.getByRole('menuitem', { name: 'Clustered Column', exact: true }).click()
  const chart = page.locator('.sc-chart').first()
  await expect(chart).toBeVisible()
  await expect(chart.locator('.sc-chart__plot canvas, .sc-chart__plot svg').first()).toBeVisible()
  await page.keyboard.press('Escape')
  // Let the new chart finish its first draw (ECharts, a lazy chunk) before the drag is timed.
  await page.waitForTimeout(Number(process.env.MOTION_CHART_SETTLE) || 800)
  const b0 = (await chart.boundingBox())!
  const from = { x: b0.x + b0.width / 2, y: b0.y + 12 }
  await startFrames(page)
  await profiled('drag-chart', () => drag(page, from, { x: from.x + 300, y: from.y + 200 }))
  results.dragChart = await stopFrames(page)
  console.log(`drag chart: ${describeFrames(results.dragChart)}`)
  await settle(page)
  const b1 = (await chart.boundingBox())!
  console.log(`chart moved by ${Math.round(b1.x - b0.x)}, ${Math.round(b1.y - b0.y)}`)
  expect(Math.abs(b1.x - b0.x) + Math.abs(b1.y - b0.y)).toBeGreaterThan(100)
})
