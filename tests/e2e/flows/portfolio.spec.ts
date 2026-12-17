import AxeBuilder from '@axe-core/playwright'
import type { Page } from '@playwright/test'
import { cellValues, expect, ribbonMenu, sheetNames, test, typeInCell, undo } from '../fixtures'

/** WCAG A/AA violations inside the open dialog (the settled UI, as axe.spec.ts scans it). */
async function scanDialog(page: Page, selector: string): Promise<string[]> {
  await page.waitForFunction(() => ((window as unknown as { __sheet?: { getCurrentLifecycleStage(): number } }).__sheet?.getCurrentLifecycleStage() ?? 0) >= 3, null, { timeout: 30_000 })
  await page.waitForFunction(() => !document.getAnimations().some((a) => a.playState === 'running' && a.effect?.getComputedTiming().iterations !== Infinity))
  const results = await new AxeBuilder({ page }).include(selector).withTags(['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa']).analyze()
  return results.violations.map((v) => `${v.id}: ${v.help} — ${v.nodes.slice(0, 3).map((n) => n.target.join(' ')).join(' | ')}`)
}

/** The pie charts on the active workbook (the charts controller in dev builds). */
const pieCharts = (page: Page) => page.evaluate(() => {
  const charts = (window as unknown as { __charts?: { charts(unitId: string): Array<{ id: string; spec: { type: string; title: string | null } }> } }).__charts
  const unitId = window.__sheet!.getActiveWorkbook()!.getId()
  return (charts?.charts(unitId) ?? []).filter((c) => c.spec.type === 'pie').map((c) => c.spec.title)
})

/** Portfolio rows 6–8 (the three example tickers), columns B:J, and the totals row 26. */
const rows = (page: Page) => cellValues(page, 'B6:J8', 'Portfolio')
const totals = (page: Page) => cellValues(page, 'E26:I26', 'Portfolio')

test('Portfolio: live STOCKQUOTE prices (fake provider), totals, weights chart, axe on the dialog, one undo step', async ({ app: page }) => {
  test.setTimeout(120_000)
  await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Portfolio Tracker…')
  const dialog = page.getByRole('dialog', { name: 'Portfolio Tracker' })
  await expect(dialog).toBeVisible()
  await expect(dialog.getByLabel('Portfolio name')).toBeFocused()
  // The e2e server runs the fake provider: live prices are the default.
  await expect(dialog.getByText('A market-data provider is configured')).toBeVisible()
  await expect(dialog.getByLabel('Price source')).toHaveValue('live')
  await expect(dialog.locator('.msb-preview')).toContainText('live STOCKQUOTE prices')
  expect(await scanDialog(page, '[data-testid=portfolio-dialog]')).toEqual([])
  await dialog.getByRole('button', { name: 'Build' }).click()
  await expect(dialog).toBeHidden({ timeout: 30_000 })

  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1', 'Holdings', 'Portfolio', 'Performance'])
  // Prices arrive (not #GETTING_DATA for ever); market value and totals are numbers.
  await expect.poll(async () => (await rows(page)).map((r) => typeof r[2]), { timeout: 30_000 }).toEqual(['number', 'number', 'number'])
  await expect.poll(async () => typeof (await totals(page))[0][1], { timeout: 30_000 }).toBe('number')
  const [cost, value, , realised, weight] = (await totals(page))[0] as number[]
  expect(cost).toBeGreaterThan(0)
  expect(value).toBeGreaterThan(0)
  expect(realised).toBeGreaterThan(0)
  expect(weight).toBeCloseTo(1, 6)
  // Quantities held: AAPL 15, GOOGL 40, MSFT 20 (FIFO example).
  expect((await rows(page)).map((r) => r[0])).toEqual([15, 40, 20])
  expect(await pieCharts(page)).toEqual(['My portfolio: weights by market value'])
  // The checks cell is TRUE; the performance block shows a volatility.
  expect((await cellValues(page, 'B28', 'Portfolio'))[0][0]).toBeTruthy()
  await expect.poll(async () => typeof (await cellValues(page, 'B11', 'Performance'))[0][0], { timeout: 45_000 }).toBe('number')

  await undo(page)
  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1'])
  expect(await pieCharts(page)).toEqual([])
})

test('Portfolio: manual prices — typing a price updates the market value', async ({ app: page }) => {
  test.setTimeout(90_000)
  await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Portfolio Tracker…')
  const dialog = page.getByRole('dialog', { name: 'Portfolio Tracker' })
  await expect(dialog.getByText('A market-data provider is configured')).toBeVisible()
  await dialog.getByLabel('Price source').selectOption('manual')
  await expect(dialog.getByRole('checkbox', { name: /performance block/ })).toBeDisabled()
  await expect(dialog.getByText('Needs live market data')).toBeVisible()
  await dialog.getByRole('button', { name: 'Build' }).click()
  await expect(dialog).toBeHidden({ timeout: 30_000 })
  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1', 'Holdings', 'Portfolio'])
  // AAPL: 15 held at the example price 250.
  await expect.poll(async () => (await rows(page))[0][4], { timeout: 20_000 }).toBe(15 * 250)
  // The manual prices block: A32 AAPL, B32 its price.
  expect((await cellValues(page, 'A32:B32', 'Portfolio'))[0]).toEqual(['AAPL', 250])
  await typeInCell(page, 'B32', '300')
  await expect.poll(async () => (await rows(page))[0][4]).toBe(15 * 300)
  await expect.poll(async () => (await totals(page))[0][4] as number).toBeCloseTo(1, 6)
})
