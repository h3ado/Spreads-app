import { activeSheetName, cellValues, expect, ribbon, select, setValues, test } from '../fixtures'

test('Query Editor from a range: a Trim step, then Close & Load to a new sheet', async ({ app: page }) => {
  await setValues(page, 'A1', [['Name', 'Amount'], ['  Ada ', 10], ['Bob   ', 20], ['   Cy', 30]])
  await select(page, 'A1:B4')
  await ribbon(page, 'Automate', 'query.from-table')

  const editor = page.getByRole('dialog', { name: 'Query Editor' })
  await expect(editor).toBeVisible()
  const preview = editor.locator('table')
  await expect(preview).toContainText('Ada')

  await editor.getByRole('button', { name: 'Column Name menu' }).click()
  const menu = editor.getByRole('menu')
  await menu.getByRole('menuitem', { name: /^Transform/ }).click()
  await menu.getByRole('menuitem', { name: 'Trim', exact: true }).click()
  // The step is listed under Applied Steps.
  await expect(editor.getByLabel('Applied Steps')).toContainText('Transformed text')

  await editor.getByRole('button', { name: 'Close & Load', exact: true }).click()
  // A new query asks where to load: cells on a new sheet, as a table, is the default.
  const loadTo = page.getByRole('dialog', { name: 'Load To' })
  await expect(loadTo).toBeVisible()
  await loadTo.getByRole('button', { name: 'Load', exact: true }).click()
  await expect(editor).toBeHidden()

  // The result lands on a new sheet with the names trimmed.
  await expect.poll(() => activeSheetName(page)).not.toBe('Sheet1')
  await expect.poll(async () => (await cellValues(page, 'A1:B4')).map((r) => [r[0], r[1]])).toEqual([
    ['Name', 'Amount'],
    ['Ada', 10],
    ['Bob', 20],
    ['Cy', 30],
  ])
})
