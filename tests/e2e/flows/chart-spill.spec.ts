import { expect, test } from '../fixtures'

/**
 * A chart reads the results a formula spills (src/charts/controller.ts readArea). The Stock
 * analysis template charts two moving averages that are each one spilling formula: the chart
 * used to show the close alone, because cells inside a spill hold no value of their own.
 */
test('a chart over spilled formulas plots them, with gaps for the blank warm-up rows', async ({ app: page }) => {
  page.on('dialog', (dialog) => void dialog.accept())
  await page.getByRole('button', { name: 'New from Template…' }).click()
  await page.getByRole('dialog', { name: 'New from Template' }).locator('.wb-card').filter({ has: page.locator('strong', { hasText: /^Stock analysis$/ }) }).click()
  await expect(page).toHaveTitle(/^Stock analysis – Spreads/)

  type Series = { name: string; values: Array<number | null> }
  const series = () => page.evaluate(() => {
    const w = window as unknown as {
      __sheet: { getActiveWorkbook(): { getId(): string } }
      __charts?: { charts(unitId: string): Array<{ id: string; spec: unknown }>; getData(unitId: string, spec: unknown): { table: { series: Series[] } } }
    }
    const unitId = w.__sheet.getActiveWorkbook().getId()
    const chart = w.__charts?.charts(unitId).find((c) => c.id === 'stock-price')
    return chart ? w.__charts!.getData(unitId, chart.spec).table.series.map((s) => ({ name: s.name, numbers: s.values.filter((v) => typeof v === 'number').length, leadingGaps: s.values.findIndex((v) => typeof v === 'number') })) : null
  })
  // 120 closes; a 20-day average has its first value on day 20, a 50-day one on day 50.
  await expect.poll(series, { timeout: 30_000 }).toEqual([
    { name: 'Close', numbers: 120, leadingGaps: 0 },
    { name: 'Fast average', numbers: 101, leadingGaps: 19 },
    { name: 'Slow average', numbers: 71, leadingGaps: 49 },
  ])

  // The chart follows the spill when an input changes it: a 10-day fast average starts on day 10.
  await page.evaluate(() => (window as unknown as { __sheet: { getActiveWorkbook(): { getActiveSheet(): { getRange(a: string): { setValue(v: number): void } } } } }).__sheet.getActiveWorkbook().getActiveSheet().getRange('B4').setValue(10))
  await expect.poll(async () => (await series())?.[1], { timeout: 30_000 }).toEqual({ name: 'Fast average', numbers: 111, leadingGaps: 9 })
})
