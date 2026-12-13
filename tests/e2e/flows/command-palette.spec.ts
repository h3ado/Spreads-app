import { expect, focusGrid, select, setValues, test, waitForShortcuts } from '../fixtures'

test('the command palette (Ctrl/Cmd+Shift+P) finds and runs a command', async ({ app: page }) => {
  await setValues(page, 'A1', [['Heading']])
  await select(page, 'A1')
  await waitForShortcuts(page)
  await focusGrid(page)
  await page.keyboard.press('Control+Shift+P')
  const palette = page.getByLabel('Command Palette')
  await expect(palette).toBeVisible()
  // Only the app's palette opens (not Univer's "Search features" on the same key as well).
  await expect(page.locator('[role=dialog]').filter({ visible: true })).toHaveCount(1)
  const search = palette.getByLabel('Search commands')
  await search.fill('bold')
  await expect(palette.getByRole('option').first()).toContainText(/bold/i)
  await search.press('Enter')
  await expect(palette).toBeHidden()
  await expect
    .poll(() => page.evaluate(() => (window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange('A1') as unknown as { getCellStyleData(): { bl?: number } | null }).getCellStyleData()?.bl))
    .toBe(1)
})
