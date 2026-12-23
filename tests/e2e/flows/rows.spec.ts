import { cellFormula, cellValues, expect, expectCell, contextMenu, ribbonMenu, setValues, test, select, undo } from '../fixtures'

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

test('a new row takes the height of the row above only when it was set by hand', async ({ app: page }) => {
  const heights = () => page.evaluate(() => {
    const sheet = window.__sheet!.getActiveWorkbook()!.getActiveSheet() as unknown as { getRowHeight(row: number): number }
    return [0, 1, 2, 3, 4].map((row) => sheet.getRowHeight(row))
  })
  await setValues(page, 'A2', [['a paragraph of text that wraps over several lines in its cell'], ['next']])
  await select(page, 'A2')
  await ribbonMenu(page, 'Home', 'sheet.command.set-text-wrap', /^Wrap$/)
  await expect.poll(async () => (await heights())[1]).toBeGreaterThan(50)
  const [normal, tall] = await heights()

  // Above and below the tall row: normal rows, not empty paragraphs.
  await select(page, 'A2')
  await ribbonMenu(page, 'Home', 'xl.cells.insert', 'Insert Sheet Rows')
  await expect.poll(heights).toEqual([normal, normal, tall, normal, normal])
  await select(page, 'A4')
  await ribbonMenu(page, 'Home', 'xl.cells.insert', 'Insert Sheet Rows')
  await expect.poll(() => cellValues(page, 'A3:A5')).toEqual([[expect.stringContaining('paragraph')], [null], ['next']])
  expect(await heights()).toEqual([normal, normal, tall, normal, normal])

  // A height set by hand carries over, and undoing a deletion brings the row's own back.
  await page.evaluate(() => { (window.__sheet!.getActiveWorkbook()!.getActiveSheet() as unknown as { setRowHeightsForced(row: number, count: number, height: number): void }).setRowHeightsForced(0, 1, 40) })
  await select(page, 'A2')
  await ribbonMenu(page, 'Home', 'xl.cells.insert', 'Insert Sheet Rows')
  await expect.poll(heights).toEqual([40, 40, normal, tall, normal])
  await select(page, 'A4')
  await ribbonMenu(page, 'Home', 'xl.cells.delete', 'Delete Sheet Rows')
  await expect.poll(heights).toEqual([40, 40, normal, normal, normal])
  await undo(page)
  await expect.poll(heights).toEqual([40, 40, normal, tall, normal])
})
