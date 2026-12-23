import type { Page } from '@playwright/test'
import { activeSheetName, chooseAppearance, expect, expectCell, RIBBON_TOOLBAR, ribbon, select, setValues, test } from './fixtures'

/**
 * Screenshot comparisons of a few stable views. Baselines live in tests/e2e/__screenshots__/ (one
 * per platform); update them with `npm run test:e2e -- visual --update-snapshots` after an intended
 * visual change, and look at the new images before committing them. The comparison is tolerant
 * (playwright.config.ts: 2% of pixels, per-pixel threshold 0.25) so anti-aliasing noise passes.
 */

test.describe.configure({ mode: 'parallel' })

/** Waits until every chart canvas stops changing (ECharts animates series in on its own clock). */
async function chartsAtRest(page: Page) {
  let previous = ''
  await expect
    .poll(async () => {
      const now = await page.evaluate(() => [...document.querySelectorAll<HTMLCanvasElement>('.sc-chart canvas')].map((c) => c.toDataURL()).join('|'))
      const still = now !== '' && now === previous
      previous = now
      return still
    }, { intervals: [300], timeout: 15_000, message: 'charts finished animating' })
    .toBe(true)
}

/** The whole app, with the moving parts (text caret, the status bar's live counters) masked. */
async function shot(page: Page, name: string) {
  // Let late layout (fonts, the formula bar, lazy panels) settle.
  await page.evaluate(() => document.fonts.ready)
  await expect(page).toHaveScreenshot(name, {
    fullPage: false,
    mask: [page.locator('.app-bar__status'), page.locator('[data-sonner-toaster]')],
  })
}

test('empty grid, light', async ({ app: page }) => {
  await shot(page, 'empty-grid-light.png')
})

test('empty grid, dark', async ({ app: page }) => {
  await chooseAppearance(page, 'dark')
  await shot(page, 'empty-grid-dark.png')
})

test('a column chart', async ({ app: page }) => {
  await setValues(page, 'A1', [['Month', 'Revenue', 'Cost'], ['Jan', 120, 80], ['Feb', 150, 90], ['Mar', 170, 95], ['Apr', 160, 100]])
  await select(page, 'A1:C5')
  await ribbon(page, 'Insert', 'xl.chart.column')
  await page.getByRole('menuitem', { name: 'Clustered Column', exact: true }).click()
  const chart = page.locator('.sc-chart').first()
  await expect(chart.locator('.sc-chart__plot canvas, .sc-chart__plot svg').first()).toBeVisible()
  await select(page, 'H20') // move the selection (and its outline) away from the chart
  await chartsAtRest(page)
  await expect(chart).toHaveScreenshot('column-chart.png')
})

test('sales dashboard in dashboard mode', async ({ app: page }) => {
  await page.getByRole('button', { name: 'New from Template…' }).click()
  await page.getByRole('dialog', { name: 'New from Template' }).getByRole('button', { name: /Sales dashboard/ }).click()
  await expect.poll(() => activeSheetName(page)).toBe('Dashboard')
  await expectCell(page, 'A5', 99710)
  await ribbon(page, 'Automate', 'dashboard.toggle-mode')
  await expect(page.locator(RIBBON_TOOLBAR)).toBeHidden()
  await expect(page.locator('.sc-chart').first()).toBeVisible()
  await expect(page.locator('.dsl').first()).toBeVisible()
  await chartsAtRest(page)
  // The "Dashboard mode. Press Esc…" notice goes away by itself after a few seconds.
  await expect(page.locator('.dsh-notice')).toBeHidden({ timeout: 10_000 })
  await shot(page, 'sales-dashboard-mode.png')
})
