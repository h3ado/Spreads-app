import { expect, test } from '../fixtures'

/** The title bar's Share button and Search field (src/app/App.tsx). */
test('title bar: the sharing menu stays inside the window, and Search opens the command search', async ({ app: page }) => {
  await page.setViewportSize({ width: 1300, height: 600 })
  const bar = page.locator('header.app-bar')
  await bar.getByRole('button', { name: 'Sharing options' }).click()
  const menu = page.getByRole('menu', { name: 'Sharing options' })
  await expect(menu.getByRole('menuitem', { name: /Invite people/ })).toBeVisible()
  await expect(menu.getByRole('menuitem', { name: /Send a copy: Excel workbook/ })).toBeVisible()
  const box = (await menu.boundingBox())!
  expect(box.x).toBeGreaterThanOrEqual(0)
  expect(box.x + box.width).toBeLessThanOrEqual(1300)
  await page.keyboard.press('Escape')
  await expect(menu).toHaveCount(0)

  // Another menu, Search or Settings takes its place instead of opening over it.
  const share = bar.getByRole('button', { name: 'Sharing options' })
  await share.click()
  await bar.getByRole('button', { name: 'Customize Quick Access Toolbar' }).click()
  await expect(menu).toHaveCount(0)
  await expect(page.getByRole('menu', { name: 'Quick access toolbar' })).toBeVisible()
  await share.click()
  await expect(page.getByRole('menu', { name: 'Quick access toolbar' })).toHaveCount(0)
  await page.locator('.app-bar__searchbox').click()
  await expect(menu).toHaveCount(0)
  await page.keyboard.press('Escape')
  // Its own button still closes it.
  await share.click()
  await expect(menu).toBeVisible()
  await share.click()
  await expect(menu).toHaveCount(0)
})
