import { EXCEL_RIBBON, groupCells } from '../../../src/univer/ribbon-layout'
import { contextMenu, expect, ribbonTab, test } from '../fixtures'

/**
 * The icon kit (src/icons) draws every ribbon button of the Insert, Page Layout, Formulas and Data
 * tabs: each button shows a kit <svg class="sa-ico">, large buttons the 32 px drawing.
 */
const TABS: Record<string, string> = { Insert: 'ribbon.insert', 'Page Layout': 'ribbon.pageLayout', Formulas: 'ribbon.formulas', Data: 'ribbon.data' }
const TOOLBAR = '[data-u-comp=ribbon-grid-toolbar]'

test('Insert, Page Layout, Formulas and Data buttons are drawn by the icon kit', async ({ app: page }) => {
  await page.setViewportSize({ width: 2600, height: 900 })
  for (const [name, key] of Object.entries(TABS)) {
    await ribbonTab(page, name)
    const spec = EXCEL_RIBBON.find((t) => t.key === key)!
    const cells = spec.groups.flatMap((g) => groupCells(g))
    await expect.poll(() => page.locator(`${TOOLBAR} [data-u-command]`).count()).toBeGreaterThan(5)
    const result = await page.evaluate(({ cells, toolbar }) => cells.flatMap((cell) => {
      const button = document.querySelector(`${toolbar} [data-u-command="${cell.id}"]`)
      if (!button) return [] // hidden by design (e.g. AI switched off)
      const svg = button.querySelector('svg')
      const kit = !!svg?.classList.contains('sa-ico')
      const large = cell.size === 'L' ? svg?.getAttribute('viewBox') === '0 0 32 32' : true
      return kit && large ? [] : [`${cell.id}${kit ? ' (not 32 px)' : ''}`]
    }), { cells, toolbar: TOOLBAR })
    expect(result, `${name}: buttons without a kit icon`).toEqual([])
  }
})

test('every entry of the cell menu has its icon, so the names line up', async ({ app: page }) => {
  const bare = async () => (await contextMenu(page, 'C8')).evaluate((menu) => [...menu.querySelectorAll('button')].filter((b) => b.textContent?.trim() && !b.querySelector('svg.sa-ico')).map((b) => b.textContent!.trim()))
  await page.waitForTimeout(1500) // the other tabs' drawings load right after start-up
  expect(await bare()).toEqual([])
})
