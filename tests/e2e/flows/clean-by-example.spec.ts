import { activeSheetName, cellValues, expect, ribbon, select, setValues, test } from '../fixtures'

const NAMES = [['Name', 'Amount'], ['smith, john', 10], ['doe, jane', 20], ['van dyke, dick', 30], ['lee, ann', 40]]

test('Clean by example: two examples fill the rest, Accept adds steps, Load writes cleaned values', async ({ app: page }) => {
  await setValues(page, 'A1', NAMES)
  await select(page, 'A1:B5')
  await ribbon(page, 'Automate', 'query.from-table')

  const editor = page.getByRole('dialog', { name: 'Query Editor' })
  await expect(editor.locator('.qe-grid table')).toContainText('smith, john')
  await editor.getByRole('button', { name: 'Column Name menu' }).click()
  await editor.getByRole('menu').getByRole('menuitem', { name: 'Clean by Example…' }).click()

  const panel = editor.getByRole('complementary', { name: 'Clean by example: Name' })
  await expect(panel).toBeVisible()
  // Keyboard: the first Result box has focus; Enter moves to the next row.
  await expect(panel.getByLabel(/^Result for row 1/)).toBeFocused()
  await page.keyboard.type('John Smith')
  await page.keyboard.press('Enter')
  await expect(panel.getByLabel(/^Result for row 2/)).toBeFocused()
  await page.keyboard.type('Jane Doe')

  // The other rows fill in (as grey placeholders) with what the steps will give.
  await expect(panel.getByLabel(/^Result for row 3/)).toHaveAttribute('placeholder', 'Dick Van Dyke')
  await expect(panel.getByLabel(/^Result for row 4/)).toHaveAttribute('placeholder', 'Ann Lee')
  const steps = panel.getByRole('region', { name: 'Proposed steps' })
  await expect(steps).toContainText('Split [Name] at each ", " into 2 columns')
  await expect(steps).toContainText('Capitalize Each Word [Name]')

  await panel.getByRole('button', { name: 'Accept' }).click()
  await expect(panel).toBeHidden()
  const applied = editor.getByLabel('Applied Steps')
  await expect(applied).toContainText('Split column')
  await expect(applied).toContainText('Merged columns')
  await expect(applied).toContainText('Transformed text')
  await expect(editor.locator('.qe-grid table')).toContainText('Dick Van Dyke')

  await editor.getByRole('button', { name: 'Close & Load', exact: true }).click()
  const loadTo = page.getByRole('dialog', { name: 'Load To' })
  await loadTo.getByRole('button', { name: 'Load', exact: true }).click()
  await expect(editor).toBeHidden()
  await expect.poll(() => activeSheetName(page)).not.toBe('Sheet1')
  await expect.poll(async () => (await cellValues(page, 'A1:B5')).map((r) => [r[0], r[1]])).toEqual([
    ['Name', 'Amount'],
    ['John Smith', 10],
    ['Jane Doe', 20],
    ['Dick Van Dyke', 30],
    ['Ann Lee', 40],
  ])
})

test('Clean by example from the grid: Data › Clean by Example on a column, an ambiguous hint, Cancel', async ({ app: page }) => {
  await setValues(page, 'A1', [['Code', 'Qty'], ['10-20-30', 1], ['40-50-60-70', 2], ['1-2-3', 3]])
  await select(page, 'A2')
  await ribbon(page, 'Automate', 'query.clean-by-example')

  const editor = page.getByRole('dialog', { name: 'Query Editor' })
  const panel = editor.getByRole('complementary', { name: 'Clean by example: Code' })
  await expect(panel).toBeVisible()
  await panel.getByLabel(/^Result for row 1/).fill('30')
  // "Last part" and "third part" agree on row 1 but not on row 2: one more example is asked for there.
  await expect(panel.getByRole('status')).toContainText('Ambiguous — give one more example. Row 2')
  await expect(panel.locator('tr.qe-bx__row--ambiguous')).toHaveCount(1)
  await panel.getByRole('button', { name: 'Go to row 2' }).click()
  await expect(panel.getByLabel(/^Result for row 2/)).toBeFocused()
  await page.keyboard.type('70')
  await expect(panel.getByRole('status')).toContainText('Fills 3 rows')
  await expect(panel.getByLabel(/^Result for row 3/)).toHaveAttribute('placeholder', '3')

  // Cancel discards: no step is added.
  await panel.getByRole('button', { name: 'Cancel', exact: true }).click()
  await expect(panel).toBeHidden()
  await expect(editor.getByLabel('Applied Steps').locator('li')).toHaveCount(1)
})
