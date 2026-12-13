import { activeSheetName, cellValues, expect, ribbon, select, setValues, test } from '../fixtures'

test('pivot table from a range: rows by region, sum of sales', async ({ app: page }) => {
  await setValues(page, 'A1', [
    ['Region', 'Product', 'Sales'],
    ['East', 'Apples', 120],
    ['West', 'Pears', 80],
    ['East', 'Pears', 95],
    ['North', 'Apples', 60],
    ['West', 'Apples', 150],
  ])
  await select(page, 'A1:C6')
  await ribbon(page, 'Insert', 'sheet-data.pivot')

  const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  await expect(panel.getByText('Source: Sheet1!A1:C6')).toBeVisible()
  await expect.poll(() => activeSheetName(page)).toBe('Pivot')

  // Each field shows its "add to Rows/Columns/Values/Filters" buttons on hover.
  await panel.getByTitle(/^Region \(/).hover()
  await panel.getByRole('button', { name: 'Add Region to Rows' }).click()
  await panel.getByTitle(/^Sales \(/).hover()
  await panel.getByRole('button', { name: 'Add Sales to Values' }).click()

  // The pivot is written into ordinary cells on its sheet.
  await expect.poll(async () => JSON.stringify(await cellValues(page, 'A1:B6'))).toContain('"East",215')
  const grid = await cellValues(page, 'A1:B6')
  const rows = Object.fromEntries(grid.filter((r) => typeof r[1] === 'number').map((r) => [r[0], r[1]]))
  expect(rows).toMatchObject({ East: 215, North: 60, West: 230 })
  expect(Object.values(rows)).toContain(505) // grand total
})
