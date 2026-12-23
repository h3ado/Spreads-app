import { EXCEL_RIBBON, groupCells } from '../../../src/univer/ribbon-layout'
import { contextMenu, expect, ribbonCommand, ribbonTab, test } from '../fixtures'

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

for (const theme of ['Light', 'Dark', 'Blackout', 'Paper', 'Terminal']) {
  test(`${theme}: the lines of the Borders and vertical align buttons show on their paper`, async ({ app: page }) => {
    await page.locator('header.app-bar').getByRole('button', { name: 'Settings' }).click()
    await page.getByRole('dialog', { name: 'Settings' }).getByRole('radio', { name: theme, exact: true }).click()
    for (const id of ['sheet.command.set-border-basic', 'xl.align.top']) {
      const contrast = await ribbonCommand(page, id).locator('svg.sa-ico').first().evaluate((svg) => {
        const channel = (v: number) => (v / 255 <= 0.03928 ? v / 255 / 12.92 : ((v / 255 + 0.055) / 1.055) ** 2.4)
        const luminance = (colour: string) => { const [r, g, b] = colour.match(/\d+/g)!.map(Number); return 0.2126 * channel(r) + 0.7152 * channel(g) + 0.0722 * channel(b) }
        const paper = luminance(getComputedStyle(svg.querySelector('rect')!).fill)
        const ink = luminance(getComputedStyle([...svg.querySelectorAll('path')].at(-1)!).stroke)
        return (Math.max(paper, ink) + 0.05) / (Math.min(paper, ink) + 0.05)
      })
      expect(contrast, id).toBeGreaterThan(3)
    }
  })
}
