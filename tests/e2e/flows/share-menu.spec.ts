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
  await bar.getByRole('button', { name: 'Search commands' }).click()
  await expect(page.getByRole('dialog').first()).toBeVisible()
})
