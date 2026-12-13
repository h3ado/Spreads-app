import { cellFormula, cellValues, expect, expectCell, contextMenu, setValues, test, select } from '../fixtures'

test('inserting and deleting rows from the cell menu moves data and formulas', async ({ app: page }) => {
  await setValues(page, 'A1', [['a'], ['b'], ['c'], ['d']])
  await setValues(page, 'B1', [[1], [2], [3], [4], ['=SUM(B1:B4)']])
  await expectCell(page, 'B5', 10)

  // Insert one row above row 3.
  await select(page, 'A3')
  await contextMenu(page, 'A3')
  await page.locator('button[aria-haspopup=menu]').filter({ hasText: /^Insert$/ }).hover()
  // The item is "Insert [1] rows above" with a number field in the middle; click its label.
  await page.getByText('rows above').locator('xpath=..').click({ position: { x: 12, y: 10 } })
  await expect.poll(() => cellValues(page, 'A1:A5')).toEqual([['a'], ['b'], [null], ['c'], ['d']])
  expect(await cellFormula(page, 'B6')).toBe('=SUM(B1:B5)')
  await expectCell(page, 'B6', 10)

  // Delete rows 1-2.
  await select(page, 'A1:A2')
  await contextMenu(page, 'A1')
  await page.locator('button[aria-haspopup=menu]').filter({ hasText: /^Delete$/ }).hover()
  await page.getByText('Delete Selected Row', { exact: true }).click()
  await expect.poll(() => cellValues(page, 'A1:A3')).toEqual([[null], ['c'], ['d']])
  expect(await cellFormula(page, 'B4')).toBe('=SUM(B1:B3)')
  await expectCell(page, 'B4', 7)
})
