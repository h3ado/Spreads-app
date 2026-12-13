import { expect, test, waitForApp } from '../fixtures'

/**
 * Customise panel (src/app/customise/): themes, the auto-hide file bar, settings kept
 * across a reload, and Reset.
 */
test('Customise: Blackout and Paper themes, auto-hide file bar, reload, reset', async ({ app: page }) => {
  const html = page.locator('html')
  const bar = page.locator('header.app-bar')
  const panel = page.getByRole('dialog', { name: 'Customise' })

  // Defaults: the file bar is in the layout and visible.
  await expect(bar).toBeInViewport()
  await page.getByRole('button', { name: 'Customise', exact: true }).click()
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
  await page.getByRole('button', { name: 'Customise', exact: true }).click()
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
