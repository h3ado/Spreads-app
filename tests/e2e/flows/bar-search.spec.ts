import { expect, select, setValues, test } from '../fixtures'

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

test('Search finds the entries of the ribbon menus, shows their icons, and runs them', async ({ app: page }) => {
  await setValues(page, 'A1', [['A long heading that does not fit']])
  await select(page, 'C4')
  const field = page.locator('header.app-bar').getByRole('combobox', { name: 'Search commands' })
  const list = page.getByRole('listbox', { name: 'Search results' })
  const first = list.getByRole('option').first()
  const search = async (text: string) => {
    await page.locator('.app-bar__searchbox').click()
    await field.fill(text)
  }
  const sheet = <T>(read: string) => page.evaluate((code) => new Function('sheet', `return ${code}`)(window.__sheet!.getActiveWorkbook()!.getActiveSheet()), read) as Promise<T>

  // Freeze Panes is a menu of its own on View: it is the first result, with the ribbon's drawing.
  await search('freeze')
  await expect(first.locator('.app-bar__search-name')).toHaveText('Freeze Panes')
  await expect(first).toContainText('View')
  await expect(first.locator('svg')).toBeVisible()
  // Every result has to do with the word (loose matches used to bring in "Refresh PivotTable").
  await expect(list).not.toContainText('Refresh')
  await page.keyboard.press('Enter')
  await expect.poll(() => sheet('[sheet.getFrozenRows(), sheet.getFrozenColumns()]')).toEqual([3, 2])
  await search('unfreeze')
  await expect(first.locator('.app-bar__search-name')).toHaveText('Unfreeze Panes')
  await page.keyboard.press('Enter')
  await expect.poll(() => sheet('[sheet.getFrozenRows(), sheet.getFrozenColumns()]')).toEqual([0, 0])

  // A list of choices: the choice itself is what runs.
  await select(page, 'A1')
  await search('wrap text')
  await expect(first.locator('.app-bar__search-name')).toHaveText('Wrap Text')
  await page.keyboard.press('Enter')
  await expect.poll(() => sheet('sheet.getRange("A1").getWrapStrategy()')).toBe(3)

  // A menu that is only a list has no entry of its own (running it did nothing, or failed).
  await search('financial')
  await expect(list.getByRole('option').filter({ hasText: /^Financial/ })).toHaveCount(0)
  // One that opens a panel has.
  await search('number format')
  await expect(first.locator('.app-bar__search-name')).toHaveText('Number format')

  // The app's own actions have the file bar's icons.
  await search('save as')
  await expect(first.locator('svg')).toBeVisible()
})
