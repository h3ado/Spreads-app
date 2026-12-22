import { expect, test } from '../fixtures'

/** The title bar's Search field (src/app/BarSearch.tsx): a dropdown under the field, as in Excel. */
test('Search: suggestions when empty, results as you type, Enter runs, and the full list is one click away', async ({ app: page }) => {
  const field = page.locator('header.app-bar').getByRole('combobox', { name: 'Search commands' })
  // The keyboard opens it: Alt+Q here (the tests run as Windows), ⌘⌃U on a Mac. Escape closes it.
  await page.keyboard.press('Alt+KeyQ')
  await expect(field).toBeFocused()
  await page.keyboard.press('Escape')
  await expect(field).not.toBeFocused()
  // At rest it is a round button; clicking it opens the field.
  const pill = page.locator('.app-bar__searchbox')
  await expect.poll(async () => (await pill.boundingBox())!.width).toBeLessThan(34)
  await pill.click()
  await expect(field).toBeFocused()
  await expect.poll(async () => (await pill.boundingBox())!.width).toBeGreaterThan(140)
  const list = page.getByRole('listbox', { name: 'Search results' })
  await expect(list.getByRole('group', { name: 'Suggested actions' })).toBeVisible()
  await expect(list.getByRole('option').first()).toBeVisible()
  // The list hangs under the field, inside the window.
  const [f, l] = [await field.boundingBox(), await list.boundingBox()]
  expect(l!.y).toBeGreaterThanOrEqual(f!.y + f!.height - 2)
  expect(l!.x + l!.width).toBeLessThanOrEqual(page.viewportSize()!.width)

  await field.fill('toggle grid')
  await expect(list.getByRole('option').first()).toContainText('Toggle Gridlines')
  // Enter runs the first result: the gridlines switch, and the list closes with the field cleared.
  const hidden = () => page.evaluate(() => (window as unknown as { __sheet: { getActiveWorkbook(): { getActiveSheet(): { hasHiddenGridLines(): boolean } } } }).__sheet.getActiveWorkbook().getActiveSheet().hasHiddenGridLines())
  const before = await hidden()
  await page.keyboard.press('Enter')
  await expect(list).toHaveCount(0)
  await expect(field).toHaveValue('')
  await expect.poll(hidden).toBe(!before)

  await pill.click()
  await list.getByRole('button', { name: 'All commands and functions…' }).click()
  await expect(page.getByRole('dialog').first()).toBeVisible()
})
