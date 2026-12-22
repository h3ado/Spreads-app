import { expect, test } from '../fixtures'
/** Settings: the title and Close stay at the top while the panel scrolls (customise.css, .cz-head). */
test('Settings: Close stays in place while the panel scrolls', async ({ app: page }) => {
  await page.setViewportSize({ width: 1200, height: 600 })
  await page.locator('header.app-bar').getByRole('button', { name: 'Settings' }).click()
  const panel = page.getByRole('dialog', { name: 'Settings' })
  const close = panel.getByRole('button', { name: 'Close' })
  const before = await close.boundingBox()
  await panel.evaluate((el) => { el.scrollTop = 900 })
  await page.waitForTimeout(200)
  const after = await close.boundingBox()
  expect(Math.abs(after!.y - before!.y)).toBeLessThan(2)
  expect(await panel.evaluate((el) => el.scrollTop)).toBeGreaterThan(200)
})
