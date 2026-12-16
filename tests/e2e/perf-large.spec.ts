import { mkdirSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { expect, test, type Page } from '@playwright/test'

/**
 * Large-model timings against the PRODUCTION build (`npm run build && npm run test:perf:large`;
 * playwright.perf.config.ts with PERF_MATCH=perf-large.spec.ts; docs/performance.md "Large models").
 * Opt-in: the default `npm run test:perf` runs only the start-up timing.
 *
 *   a) a three-statement model on a 120-period monthly timeline: build, full recalculation after
 *      a revenue-growth change (the checks stay 0), Check Model (integrity);
 *   b) a generated 100,000-row bank CSV through the bank import: categorised table, rules
 *      refresh, duplicate detection, memory;
 *   c) Monte Carlo, 10,000 trials on that model's net income: time, and the main thread's long
 *      tasks while it runs (PerformanceObserver), none over 200 ms;
 *   d) interest on the average balance over 120 periods (a circular model): iterations and
 *      recalculation time.
 *
 * The budgets are generous on purpose (several times what this Mac measures): they catch a
 * regression by a factor, not noise. Numbers are printed and written to
 * test-results/perf/large-models.json.
 */

const results: Record<string, Record<string, number | string>> = {}
const record = (scenario: string, values: Record<string, number | string>) => {
  results[scenario] = { ...results[scenario], ...values }
  console.log(`${scenario}: ${Object.entries(values).map(([k, v]) => `${k} ${typeof v === 'number' ? (Number.isInteger(v) ? v : v.toFixed(1)) : v}`).join(', ')}`)
}

test.afterAll(() => {
  mkdirSync(join(process.cwd(), 'test-results/perf'), { recursive: true })
  writeFileSync(join(process.cwd(), 'test-results/perf/large-models.json'), JSON.stringify(results, null, 2))
})

const PERIODS = 120

/** Opens the production build with its test handles (`?perf`) and waits until the grid takes typing. */
async function open(page: Page): Promise<void> {
  const errors: string[] = []
  page.on('pageerror', (e) => errors.push(e.message))
  ;(page as unknown as { errors: string[] }).errors = errors
  await page.goto('/?perf')
  await page.waitForFunction(() => {
    const w = window as unknown as Record<string, unknown> & { __sheet?: { getActiveWorkbook(): unknown } }
    return !!w.__sheet?.getActiveWorkbook() && !!document.querySelector('canvas[id^=univer-sheet-main-canvas]') && !!w.__finance && !!w.__risk
  }, null, { timeout: 60_000 })
  // Calculation bookkeeping for the timings: when the engine last started, ended and applied results.
  await page.evaluate(() => {
    const formula = (window as unknown as { __sheet: { getFormula(): { calculationStart(cb: () => void): unknown; calculationEnd(cb: () => void): unknown; calculationResultApplied(cb: () => void): unknown } } }).__sheet.getFormula()
    const calc = { start: 0, end: 0, applied: 0, starts: 0 }
    ;(window as unknown as { __calc: typeof calc }).__calc = calc
    formula.calculationStart(() => { calc.start = performance.now(); calc.starts++ })
    formula.calculationEnd(() => { calc.end = performance.now() })
    formula.calculationResultApplied(() => { calc.applied = performance.now() })
  })
}

const noErrors = (page: Page) => expect((page as unknown as { errors: string[] }).errors, 'uncaught exceptions').toEqual([])

/**
 * Waits until the formula engine has been idle for `quiet` ms after starting at least once since
 * `since` (performance.now() in the page); returns the time the last results were applied.
 */
async function calcSettled(page: Page, since: number, quiet = 400, timeout = 120_000): Promise<number> {
  const handle = await page.waitForFunction(({ since, quiet }) => {
    const c = (window as unknown as { __calc: { start: number; end: number; applied: number } }).__calc
    const now = performance.now()
    if (c.start < since || c.end < c.start) return false
    const last = Math.max(c.end, c.applied)
    return now - last > quiet ? last : false
  }, { since, quiet }, { timeout, polling: 50 })
  return (await handle.jsonValue()) as number
}

const now = (page: Page) => page.evaluate(() => performance.now())

async function heapAfterGc(page: Page): Promise<number> {
  const cdp = await page.context().newCDPSession(page)
  await cdp.send('HeapProfiler.collectGarbage')
  await cdp.send('Performance.enable')
  const { metrics } = await cdp.send('Performance.getMetrics')
  await cdp.detach()
  return (metrics.find((m) => m.name === 'JSHeapUsedSize')?.value ?? NaN) / 1048576
}

interface Built {
  sheets: Record<string, { id: string; name: string }>
  rows: Record<string, Record<string, number>>
  timeline: { columns: number[]; actualColumns: number[]; forecastColumns: number[] }
}

/** Builds the monthly three-statement model through the app's builder; returns where it went and how long it took. */
async function buildModel(page: Page): Promise<{ model: Built; ms: number }> {
  const t0 = await now(page)
  const model = await page.evaluate((periods) => (window as unknown as { __finance: { buildThreeStatement(o: unknown): Promise<unknown> } }).__finance.buildThreeStatement({
    timeline: { kind: 'new', firstPeriodStart: '2020-01-01', periodicity: 'month', fiscalYearEndMonth: 12, actualPeriods: 12, forecastPeriods: periods - 12 },
  }), PERIODS) as Built
  const settled = await calcSettled(page, t0)
  return { model, ms: settled - t0 }
}

const col = (n: number) => {
  let s = ''
  for (let c = n + 1; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s
  return s
}

/** Values of one model line across every period. */
const lineValues = (page: Page, model: Built, sheet: string, key: string) => page.evaluate(({ id, row, columns }) => {
  const s = (window as unknown as { __sheet: { getActiveWorkbook(): { getSheetBySheetId(id: string): { getRange(r: number, c: number, h: number, w: number): { getValues(): unknown[][] } } } } }).__sheet.getActiveWorkbook().getSheetBySheetId(id)
  const values = s.getRange(row, columns[0], 1, columns[columns.length - 1] - columns[0] + 1).getValues()[0]
  return columns.map((c) => values[c - columns[0]])
}, { id: model.sheets[sheet].id, row: model.rows[sheet][key], columns: model.timeline.columns })

const allZero = (values: unknown[]) => values.every((v) => v === 0 || v === null || v === '' || (typeof v === 'number' && Math.abs(v) < 1e-6))

test('a) three-statement model, 120 monthly periods: build, recalculation, checks, Check Model', async ({ page }) => {
  test.setTimeout(300_000)
  await open(page)
  const { model, ms: buildMs } = await buildModel(page)
  expect(model.timeline.columns).toHaveLength(PERIODS)
  const formulas = await page.evaluate(() => {
    const wb = (window as unknown as { __sheet: { getActiveWorkbook(): { getSheets(): Array<{ getRange(r: number, c: number, h: number, w: number): { getFormulas(): string[][] }; getMaxRows(): number; getMaxColumns(): number }> } } }).__sheet.getActiveWorkbook()
    return wb.getSheets().reduce((n, s) => n + s.getRange(0, 0, s.getMaxRows(), s.getMaxColumns()).getFormulas().flat().filter(Boolean).length, 0)
  })
  const balance = await lineValues(page, model, 'bs', 'balanceCheck')
  expect(allZero(balance), `balance check ${JSON.stringify(balance.slice(0, 5))}…`).toBe(true)

  // Revenue growth in the first forecast month: every later month's revenue, the statements and checks move.
  const growthRow = model.rows.assumptions.revenueGrowth
  const firstForecast = model.timeline.forecastColumns[0]
  const before = (await lineValues(page, model, 'is', 'netIncome')).at(-1) as number
  const t0 = await now(page)
  await page.evaluate(({ id, row, column }) => {
    const s = (window as unknown as { __sheet: { getActiveWorkbook(): { getSheetBySheetId(id: string): { getRange(r: number, c: number): { setValue(v: unknown): unknown } } } } }).__sheet.getActiveWorkbook().getSheetBySheetId(id)
    s.getRange(row, column).setValue(0.02)
  }, { id: model.sheets.assumptions.id, row: growthRow, column: firstForecast })
  const recalcMs = (await calcSettled(page, t0)) - t0
  const after = (await lineValues(page, model, 'is', 'netIncome')).at(-1) as number
  expect(after).not.toBe(before)
  expect(allZero(await lineValues(page, model, 'bs', 'balanceCheck'))).toBe(true)
  expect(allZero((await lineValues(page, model, 'bs', 'cashCheck')).slice(1))).toBe(true)

  // Check Model: the integrity rules over the whole model (in the formula worker).
  const t1 = await now(page)
  const integrity = await page.evaluate(() => (window as unknown as { __finance: { integrity(): Promise<{ ms: number; formulas: number; truncated: boolean; counts: Record<string, number>; findings: unknown[] }> } }).__finance.integrity())
  const integrityMs = (await now(page)) - t1
  expect(integrity.truncated).toBe(false)
  expect(integrity.findings, 'a built model checks clean').toEqual([])
  record('a) three-statement 120 months', {
    formulaCells: formulas, buildMs, recalcAfterGrowthMs: recalcMs, integrityMs, integrityWorkerMs: integrity.ms, integrityFormulas: integrity.formulas,
    netIncomeLastBefore: Math.round(before), netIncomeLastAfter: Math.round(after),
  })
  expect(buildMs, 'build').toBeLessThan(30_000)
  expect(recalcMs, 'recalculation after a growth change').toBeLessThan(10_000)
  expect(integrityMs, 'Check Model').toBeLessThan(10_000)
  noErrors(page)
})

/** A generated bank statement: Date, Description, Amount, Balance; a few repeated rows to find as duplicates. */
function bankCsv(rows: number): string {
  const merchants = ['TESCO STORES 3297 LONDON', 'COSTA COFFEE 1123', 'SHELL PETROL 88', 'NETFLIX.COM', 'AMAZON MKTPLACE', 'TFL TRAVEL CH', 'SAINSBURYS S/MKT', 'ACME LTD SALARY', 'COUNCIL TAX DD', 'PRET A MANGER 22']
  const lines = ['Date,Description,Amount,Balance']
  let balance = 10_000
  let seed = 7
  const rand = () => ((seed = (seed * 1103515245 + 12345) % 2147483648) / 2147483648)
  const start = Date.UTC(2015, 0, 1)
  for (let i = 0; i < rows; i++) {
    const day = new Date(start + Math.floor(i / 30) * 86_400_000)
    const merchant = merchants[Math.floor(rand() * merchants.length)]
    const amount = merchant === 'ACME LTD SALARY' ? 2500 : -Math.round(rand() * 20000) / 100
    balance += amount
    const date = `${String(day.getUTCDate()).padStart(2, '0')}/${String(day.getUTCMonth() + 1).padStart(2, '0')}/${day.getUTCFullYear()}`
    const line = `${date},${merchant} ${i % 997},${amount.toFixed(2)},${balance.toFixed(2)}`
    lines.push(line)
  }
  return lines.join('\n') + '\n'
}

test('b) bank import of 100,000 rows: categorised table, duplicates, memory', async ({ page }) => {
  test.setTimeout(300_000)
  const ROWS = 100_000
  await open(page)
  const heapBefore = await heapAfterGc(page)
  const csv = bankCsv(ROWS)

  await page.evaluate(() => (window as unknown as { __sheet: { executeCommand(id: string): Promise<unknown> } }).__sheet.executeCommand('bank.import'))
  const dialog = page.getByRole('dialog', { name: 'Import Bank or Accounting File' })
  await expect(dialog).toBeVisible()
  const chooser = page.waitForEvent('filechooser')
  await dialog.getByLabel('Bank or accounting file').click()
  const t0 = Date.now()
  await (await chooser).setFiles({ name: 'big-statement.csv', mimeType: 'text/csv', buffer: Buffer.from(csv) })
  await expect(dialog.getByLabel('Layout')).toHaveValue('generic', { timeout: 60_000 })
  const readMs = Date.now() - t0
  await expect(dialog.getByLabel('Date format')).toHaveValue('dmy')
  const t1 = Date.now()
  await dialog.getByRole('button', { name: 'Import', exact: true }).click()
  await expect(dialog).toBeHidden({ timeout: 180_000 })
  const query = await page.waitForFunction(() => {
    const q = (window as unknown as { __query: { list(): Array<{ name: string; rowCount?: number | null; destination?: { kind: string } }> } }).__query
    const found = q.list().find((x) => x.name.startsWith('Bank') && typeof x.rowCount === 'number')
    return found ? { rows: found.rowCount, destination: found.destination?.kind ?? '' } : false
  }, null, { timeout: 180_000, polling: 100 }).then((h) => h.jsonValue() as Promise<{ rows: number; destination: string }>)
  const importMs = Date.now() - t1
  expect(query.rows).toBe(ROWS)

  // Categorise with ten rules (Category Rules table): the query is refreshed over every row.
  const t2 = Date.now()
  const uncategorised = await page.evaluate(async () => {
    const service = await (window as unknown as { __bank: { ready(): Promise<{ addRules(r: unknown[]): Promise<void>; imports(): Array<{ query: unknown }>; uncategorised(q: unknown): Promise<number | null> }> } }).__bank.ready()
    const words = ['TESCO', 'COSTA', 'SHELL', 'NETFLIX', 'AMAZON', 'TFL', 'SAINSBURYS', 'ACME', 'COUNCIL', 'PRET']
    await service.addRules(words.map((w, i) => ({ match: 'contains', pattern: w, category: `Category ${i + 1}`, priority: 10 })))
    const [first] = service.imports()
    return service.uncategorised(first.query)
  })
  const categoriseMs = Date.now() - t2
  expect(uncategorised).toBe(0)

  const t3 = Date.now()
  const duplicates = await page.evaluate(async () => {
    const service = await (window as unknown as { __bank: { ready(): Promise<{ duplicates(): Promise<{ groups: Array<{ extra: number }> }> }> } }).__bank.ready()
    const { groups } = await service.duplicates()
    return { groups: groups.length, extra: groups.reduce((n, g) => n + g.extra, 0) }
  })
  const duplicatesMs = Date.now() - t3
  const heapAfter = await heapAfterGc(page)
  record('b) bank import 100k rows', {
    csvMB: csv.length / 1048576, destination: query.destination, readAndDetectMs: readMs, importToTableMs: importMs, addRulesAndRecategoriseMs: categoriseMs,
    duplicatesMs, duplicateGroups: duplicates.groups, heapBeforeMB: heapBefore, heapAfterMB: heapAfter,
  })
  expect(importMs, 'import to the categorised table').toBeLessThan(60_000)
  expect(categoriseMs, 'rules + re-categorise').toBeLessThan(60_000)
  expect(duplicatesMs, 'duplicate detection').toBeLessThan(30_000)
  expect(heapAfter - heapBefore, 'JS heap growth (MB)').toBeLessThan(600)
  noErrors(page)
})

test('c) Monte Carlo, 10,000 trials on the model’s net income: time, no long main-thread tasks', async ({ page }) => {
  test.setTimeout(600_000)
  const TRIALS = 10_000
  await open(page)
  const { model } = await buildModel(page)
  const growth = `'${model.sheets.assumptions.name}'!${col(model.timeline.forecastColumns[0])}${model.rows.assumptions.revenueGrowth + 1}`
  const margin = `'${model.sheets.assumptions.name}'!${col(model.timeline.forecastColumns[0])}${model.rows.assumptions.cogsPercent + 1}`
  const output = `'${model.sheets.is.name}'!${col(model.timeline.columns.at(-1)!)}${model.rows.is.netIncome + 1}`
  await page.evaluate(async ({ growth, margin, output }) => {
    const risk = (window as unknown as { __risk: Record<string, (...a: unknown[]) => Promise<unknown>> }).__risk
    await risk.setInput(growth, { kind: 'normal', mean: 0.004, sd: 0.002 })
    await risk.setInput(margin, { kind: 'triangular', min: 0.55, mode: 0.6, max: 0.65 })
    await risk.setOutput(output, { label: 'Net income, last month' })
  }, { growth, margin, output })

  // Long tasks on the main thread while the run goes, and the longest gap between animation frames.
  await page.evaluate(() => {
    const w = window as unknown as { __long: number[]; __gap: { max: number; last: number; on: boolean } }
    w.__long = []
    new PerformanceObserver((list) => { for (const e of list.getEntries()) w.__long.push(e.duration) }).observe({ type: 'longtask' })
    w.__gap = { max: 0, last: performance.now(), on: true }
    const tick = (t: number) => {
      if (!w.__gap.on) return
      w.__gap.max = Math.max(w.__gap.max, t - w.__gap.last)
      w.__gap.last = t
      requestAnimationFrame(tick)
    }
    requestAnimationFrame(tick)
  })
  const t0 = Date.now()
  const run = page.evaluate((trials) => (window as unknown as { __risk: { run(o: unknown): Promise<{ trials: number; seconds: number; trialsPerSecond: number; outputs: Array<{ mean: number; errors: number }> }> } }).__risk.run({ trials, seed: 7 }), TRIALS)
  // While it runs, the grid still answers: a value typed into a cell elsewhere lands.
  await page.waitForTimeout(1000)
  const typed = Date.now()
  await page.evaluate(() => {
    const wb = (window as unknown as { __sheet: { getActiveWorkbook(): { getSheetByName(n: string): { getRange(a: string): { setValue(v: unknown): unknown } } } } }).__sheet.getActiveWorkbook()
    wb.getSheetByName('Sheet1').getRange('A1').setValue('typed during the run')
  })
  const typedMs = Date.now() - typed
  const result = await run
  const totalMs = Date.now() - t0
  const { long, gap } = await page.evaluate(() => {
    const w = window as unknown as { __long: number[]; __gap: { max: number; on: boolean } }
    w.__gap.on = false
    return { long: w.__long, gap: w.__gap.max }
  })
  expect(result.trials).toBe(TRIALS)
  expect(result.outputs[0].errors).toBe(0)
  record('c) Monte Carlo 10k trials', {
    totalMs, engineSeconds: result.seconds, trialsPerSecond: result.trialsPerSecond, longTasks: long.length,
    longestTaskMs: long.length ? Math.max(...long) : 0, longestFrameGapMs: gap, setValueDuringRunMs: typedMs,
  })
  expect(totalMs, 'Monte Carlo run').toBeLessThan(300_000)
  expect(long.filter((d) => d > 200), 'main-thread tasks over 200 ms during the run').toEqual([])
  noErrors(page)
})

test('d) interest on the average balance over 120 periods: iterations to converge, recalculation', async ({ page }) => {
  test.setTimeout(300_000)
  await open(page)
  // Rate, opening = previous closing, flows, interest (written by the helper), closing.
  const sheetId = await page.evaluate((periods) => {
    const wb = (window as unknown as { __sheet: { getActiveWorkbook(): { getActiveSheet(): { setColumnCount(n: number): unknown; getSheetId(): string; getRange(r: number, c: number, h: number, w: number): { setValues(v: unknown[][]): unknown } } } } }).__sheet.getActiveWorkbook()
    const sheet = wb.getActiveSheet()
    sheet.setColumnCount(periods + 5)
    const letter = (n: number) => {
      let s = ''
      for (let c = n + 1; c > 0; c = Math.floor((c - 1) / 26)) s = String.fromCharCode(65 + ((c - 1) % 26)) + s
      return s
    }
    const rows: unknown[][] = [
      ['Period', ...Array.from({ length: periods }, (_, i) => ({ v: i + 1 }))].map((v) => (typeof v === 'string' ? { v } : v)),
      [{ v: 'Interest rate' }, { v: 0.08 / 12 }, ...Array(periods - 1).fill(null)],
      [{ v: 'Opening debt' }, { v: 10_000 }, ...Array.from({ length: periods - 1 }, (_, i) => ({ f: `=${letter(i + 1)}6` }))],
      [{ v: 'Flows' }, ...Array.from({ length: periods }, (_, i) => ({ v: 100 + (i % 12) * 10 }))],
      [{ v: 'Interest' }, ...Array(periods).fill(null)],
      [{ v: 'Closing debt' }, ...Array.from({ length: periods }, (_, i) => ({ f: `=${letter(i + 1)}3+${letter(i + 1)}4-${letter(i + 1)}5` }))],
    ]
    sheet.getRange(0, 0, rows.length, periods + 1).setValues(rows)
    return sheet.getSheetId()
  }, PERIODS)
  const t0 = await now(page)
  const applied = await page.evaluate(({ sheetId, periods }) => (window as unknown as { __circularity: { applyInterest(plan: unknown, o: unknown): Promise<{ cells: number }> } }).__circularity.applyInterest({
    sheetId, sheetName: 'Sheet1', columns: Array.from({ length: periods }, (_, i) => i + 1), closeRow: 5, open: 2, interestRow: 4, rate: '$B$2', dayCount: 'none', breaker: 'CircBreaker',
  }, { iteration: { maxIterations: 100, maxChange: 0.001 }, labelColumn: 0 }), { sheetId, periods: PERIODS })
  expect(applied.cells).toBeGreaterThanOrEqual(PERIODS) // plus the breaker's label and switch
  const firstMs = (await calcSettled(page, t0, 600)) - t0
  type State = { loops: Array<{ status: string; iterations: number; cellCount: number }>; chip: string }
  const circularity = () => page.evaluate(() => (window as unknown as { __circularity: { state(): Promise<unknown> } }).__circularity.state()) as Promise<State>
  await expect.poll(async () => (await circularity()).loops.map((l) => l.status)).toEqual(['converged'])
  const first = await circularity()

  // A change to the rate recalculates the whole loop again.
  const t1 = await now(page)
  await page.evaluate(() => {
    const sheet = (window as unknown as { __sheet: { getActiveWorkbook(): { getActiveSheet(): { getRange(a: string): { setValue(v: unknown): unknown } } } } }).__sheet.getActiveWorkbook().getActiveSheet()
    sheet.getRange('B2').setValue(0.12 / 12)
  })
  const recalcMs = (await calcSettled(page, t1, 600)) - t1
  await expect.poll(async () => (await circularity()).loops.map((l) => l.status)).toEqual(['converged'])
  const second = await circularity()
  // Check the last period against the closed form of interest on the average balance.
  const { interest, opening, flows } = await page.evaluate((periods) => {
    const sheet = (window as unknown as { __sheet: { getActiveWorkbook(): { getActiveSheet(): { getRange(r: number, c: number): { getValue(): number } } } } }).__sheet.getActiveWorkbook().getActiveSheet()
    return { interest: sheet.getRange(4, periods).getValue(), opening: sheet.getRange(2, periods).getValue(), flows: sheet.getRange(3, periods).getValue() }
  }, PERIODS)
  const rate = 0.12 / 12
  expect(Math.abs(interest - (rate * (2 * opening + flows)) / (2 + rate))).toBeLessThan(0.05)
  record('d) circular interest 120 periods', {
    loopCells: first.loops[0].cellCount, firstIterations: first.loops[0].iterations, firstCalcMs: firstMs,
    iterationsAfterRateChange: second.loops[0].iterations, recalcAfterRateChangeMs: recalcMs, chip: second.chip,
  })
  expect(firstMs, 'first calculation of the loop').toBeLessThan(20_000)
  expect(recalcMs, 'recalculation after a rate change').toBeLessThan(20_000)
  noErrors(page)
})
