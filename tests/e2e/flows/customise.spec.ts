import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { FIELDS, ICON_ONLY_ALLOWED } from '../../../src/univer/ribbon-layout'
import { activeRange, clickCell, expect, RIBBON_TOOLBAR, ribbonTab, test, waitForApp } from '../fixtures'

/**
 * Customise panel (src/app/customise/): themes, the auto-hide file bar, the ribbon style,
 * settings kept across a reload, and Reset; and the Excel ribbon's labels.
 */
test('Customise: Blackout and Paper themes, auto-hide file bar, reload, reset', async ({ app: page }) => {
  const html = page.locator('html')
  const bar = page.locator('header.app-bar')
  const panel = page.getByRole('dialog', { name: 'Settings', exact: true })

  // Defaults: the file bar is in the layout and visible.
  await expect(bar).toBeInViewport()
  await page.getByRole('button', { name: 'Settings', exact: true }).click()
  await expect(panel).toBeVisible()

  await panel.getByRole('radio', { name: 'Blackout' }).click()
  await expect(html).toHaveAttribute('data-theme', 'dark')
  await expect(html).toHaveAttribute('data-variant', 'blackout')
  await expect.poll(() => page.evaluate(() => getComputedStyle(document.body).backgroundColor)).toBe('rgb(0, 0, 0)')
  await expect.poll(() => page.evaluate(() => (window as unknown as { __sheet: { isDarkMode(): boolean } }).__sheet.isDarkMode())).toBe(true)

  await panel.getByRole('radio', { name: 'Paper' }).click()
  await expect(html).toHaveAttribute('data-theme', 'light')
  await expect(html).toHaveAttribute('data-variant', 'paper')
  await expect.poll(() => page.evaluate(() => getComputedStyle(document.body).backgroundColor)).toBe('rgb(244, 241, 234)')

  // Auto-hide: the bar slides out of view; the top edge brings it back; moving away hides it again.
  await panel.getByRole('switch', { name: 'Auto-hide file bar' }).check()
  await page.keyboard.press('Escape')
  await expect(panel).toBeHidden()
  await page.mouse.move(700, 500)
  await expect(bar).toHaveAttribute('data-hidden', 'true')
  await expect(bar).not.toBeInViewport()
  await page.mouse.move(700, 2)
  await expect(bar).not.toHaveAttribute('data-hidden', 'true')
  await expect(bar).toBeInViewport()
  await page.mouse.move(700, 20)
  await page.mouse.move(700, 500)
  await expect(bar).toHaveAttribute('data-hidden', 'true')

  // Kept across a reload.
  await page.reload()
  await waitForApp(page)
  await expect(html).toHaveAttribute('data-variant', 'paper')
  await page.mouse.move(700, 500)
  await expect(bar).toHaveAttribute('data-hidden', 'true')

  // Reset to defaults: system scheme (light in the test browser), no variant, bar back in the layout.
  await page.mouse.move(700, 1)
  await expect(bar).toBeInViewport()
  await page.getByRole('button', { name: 'Settings', exact: true }).click()
  await panel.getByRole('button', { name: 'Reset to defaults' }).click()
  await expect(html).not.toHaveAttribute('data-variant', /./)
  await expect(html).toHaveAttribute('data-theme', 'light')
  await expect(panel.getByRole('radio', { name: 'System' })).toHaveAttribute('aria-checked', 'true')
  await expect(panel.getByRole('switch', { name: 'Auto-hide file bar' })).not.toBeChecked()
  await page.mouse.move(700, 600)
  await page.waitForTimeout(800)
  await expect(bar).not.toHaveAttribute('data-hidden', 'true')
  await expect(bar).toBeInViewport()
  expect(await page.evaluate(() => JSON.parse(localStorage.getItem('spreadsheet.ui') ?? '{}').autoHideBar)).toBe(false)
})

test('Customise: ribbon style Excel, Classic and Compact switch live and survive a reload', async ({ app: page }) => {
  const html = page.locator('html')
  const panel = page.getByRole('dialog', { name: 'Settings', exact: true })
  const grid = page.locator('[data-u-comp=ribbon-grid-toolbar]')
  const classic = page.locator('[data-u-comp=ribbon-toolbar]')
  const tabs = page.locator('[data-u-comp=ribbon-header-menu] [role=tab]')

  // Excel by default: Univer's grid ribbon with group captions under the groups.
  await expect(html).toHaveAttribute('data-ribbon', 'excel')
  await expect(grid).toBeVisible()
  await expect(classic).toHaveCount(0)
  const caption = await page.locator('[data-u-comp=ribbon-grid-group][data-group-key="ribbon.start.history"]').evaluate((el) => getComputedStyle(el, '::after').content)
  expect(caption).toBe('"Clipboard"')

  await page.getByRole('button', { name: 'Settings', exact: true }).click()
  const styles = panel.getByRole('radiogroup', { name: 'Ribbon style' })
  await expect(styles.getByRole('radio', { name: 'Excel' })).toHaveAttribute('aria-checked', 'true')

  // Classic: tabs above one row of icons.
  await styles.getByRole('radio', { name: 'Classic' }).click()
  await expect(html).toHaveAttribute('data-ribbon', 'classic')
  await expect(classic).toBeVisible()
  await expect(grid).toHaveCount(0)
  await expect(tabs.filter({ hasText: 'Home' })).toBeVisible()

  // Compact: one row, the tabs in a menu beside the buttons.
  await styles.getByRole('radio', { name: 'Compact' }).click()
  await expect(html).toHaveAttribute('data-ribbon', 'compact')
  await expect(classic).toBeVisible()
  await expect(tabs).toHaveCount(0)

  // Back to Excel, live: the large Paste button shows its name under the icon.
  await styles.getByRole('radio', { name: 'Excel' }).click()
  await expect(grid).toBeVisible()
  await expect(grid.locator('[data-u-command="sheet.menu.paste"]')).toContainText('Paste')

  // Kept across a reload.
  await styles.getByRole('radio', { name: 'Compact' }).click()
  await page.keyboard.press('Escape')
  await page.reload()
  await waitForApp(page)
  await expect(html).toHaveAttribute('data-ribbon', 'compact')
  await expect(tabs).toHaveCount(0)
  expect(await page.evaluate(() => JSON.parse(localStorage.getItem('spreadsheet.ui') ?? '{}').ribbonStyle)).toBe('compact')

  // A command still runs from the compact ribbon (Bold on A1).
  await page.locator(RIBBON_TOOLBAR).locator('[data-u-command="sheet.command.set-range-bold"]').click()
  await expect.poll(() => page.evaluate(() => (window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange('A1') as unknown as { getCellStyleData(): { bl?: number } | null }).getCellStyleData()?.bl)).toBe(1)

  // Reset puts the Excel ribbon back.
  await page.getByRole('button', { name: 'Settings', exact: true }).click()
  await panel.getByRole('button', { name: 'Reset to defaults' }).click()
  await expect(html).toHaveAttribute('data-ribbon', 'excel')
  await expect(grid).toBeVisible()
})

test('Excel ribbon: every visible button shows its name, except standard formatting icons', async ({ app: page }) => {
  // With a plugin installed, so its run-time group (src/univer/ribbon-layout.ts ribbonTabs) is checked too.
  const example = readFileSync(fileURLToPath(new URL('../../../examples/plugins/text-tools.saplugin.json', import.meta.url)), 'utf8')
  expect(await page.evaluate((text) => (window as unknown as { __plugins: { install(text: string): Promise<string | null> } }).__plugins.install(text), example)).toBeNull()
  await expect(page.getByRole('tab', { name: 'Plugins', exact: true })).toBeVisible()
  const tabNames = await page.locator('[data-u-comp=ribbon-header-menu] [role=tab]').allTextContents()
  expect(tabNames.map((t) => t.trim())).toContain('Plugins')
  expect(tabNames.length).toBeGreaterThan(5)
  const allowed = [...ICON_ONLY_ALLOWED, ...FIELDS]
  for (const name of tabNames) {
    await ribbonTab(page, name.trim())
    const toolbar = page.locator('[data-u-comp=ribbon-grid-toolbar]')
    await expect(toolbar).toHaveAttribute('aria-label', name.trim())
    const report = await toolbar.evaluate((el, allowed) => {
      const unlabelled: string[] = []
      const long: string[] = []
      let count = 0
      for (const control of el.querySelectorAll<HTMLElement>('[data-u-comp=ribbon-grid-group]:not([aria-hidden=true]) [data-u-command]')) {
        const box = control.getBoundingClientRect()
        if (box.width === 0 || box.height === 0) continue
        count++
        const id = control.getAttribute('data-u-command') ?? ''
        const text = (control.innerText ?? '').replace(/\s+/g, ' ').trim()
        if (!text && !allowed.includes(id)) unlabelled.push(id)
        if (text.length > 24) long.push(`${id}: ${text}`)
      }
      return { unlabelled, long, count }
    }, allowed)
    expect(report.count, `${name}: buttons`).toBeGreaterThan(0)
    expect(report.unlabelled, `${name}: buttons without a visible name`).toEqual([])
    expect(report.long, `${name}: names that look like tooltips`).toEqual([])
  }

  // Large buttons: the icon above the name, the name inside the button (not cut off).
  await ribbonTab(page, 'Data')
  for (const id of ['connections.menu.get-data', 'sheet.menu.sheets-sort', 'connections.refresh-all']) {
    const geometry = await page.locator(`[data-u-comp=ribbon-grid-toolbar] [data-u-command="${id}"]`).evaluate((el) => {
      const icon = el.querySelector('svg')!.getBoundingClientRect()
      const range = document.createRange()
      range.selectNodeContents(el)
      const words = [...range.getClientRects()].filter((r) => r.top > icon.top + 4)
      const button = el.getBoundingClientRect()
      return { iconBottom: icon.bottom, textTop: Math.min(...words.map((r) => r.top)), textBottom: Math.max(...words.map((r) => r.bottom)), buttonBottom: button.bottom, iconSize: icon.height }
    })
    expect(geometry.iconSize, id).toBeGreaterThanOrEqual(22)
    expect(geometry.textTop, id).toBeGreaterThanOrEqual(geometry.iconBottom - 1)
    expect(geometry.textBottom, id).toBeLessThanOrEqual(geometry.buttonBottom + 1)
  }
})

test('Customise › Layout: Phone forces the phone layout on a desktop, live, and mouse clicks still select', async ({ app: page }) => {
  await page.getByRole('button', { name: 'Settings', exact: true }).click()
  const panel = page.getByRole('dialog', { name: /Settings/ })
  await panel.getByRole('radiogroup', { name: 'Layout', exact: true }).getByRole('radio', { name: 'Phone' }).click()
  await expect(page.locator('[data-phone-shell]')).toBeVisible()
  await expect(page.locator(RIBBON_TOOLBAR)).toBeHidden()
  await page.keyboard.press('Escape')
  await expect(page.locator('[data-phone-shell]')).toHaveAttribute('data-ready', 'true')
  await clickCell(page, 'C4')
  await expect.poll(() => activeRange(page)).toBe('C4')
  // Back to Auto: a wide window with a mouse is the desktop layout again.
  await page.locator('[data-phone-shell]').getByRole('button', { name: 'More', exact: true }).click()
  await page.getByRole('menuitem', { name: 'Settings', exact: true }).click()
  await page.getByRole('dialog', { name: /Settings/ }).getByRole('radiogroup', { name: 'Layout', exact: true }).getByRole('radio', { name: 'Auto' }).click()
  await expect(page.locator('[data-phone-shell]')).toHaveCount(0)
  await expect(page.locator(RIBBON_TOOLBAR)).toBeVisible()
  expect(await page.evaluate(() => (window.__sheet!.getActiveWorkbook()!.getActiveSheet() as unknown as { getZoom(): number }).getZoom())).toBe(1)
})
