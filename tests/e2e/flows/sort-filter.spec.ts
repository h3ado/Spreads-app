import { cellValues, clickCell, expect, ribbon, ribbonMenu, select, setValues, test } from '../fixtures'

const DATA = [
  ['Region', 'Sales'],
  ['West', 80],
  ['East', 120],
  ['North', 60],
  ['East', 95],
]

test('sort a range and filter it from the header button', async ({ app: page }) => {
  await setValues(page, 'A1', DATA)

  // Data › Sort › Ascending sorts the selected rows by their first column.
  await select(page, 'A2:B5')
  await ribbonMenu(page, 'Automate', 'sheet.menu.sheets-sort', /^Ascending$/)
  await expect.poll(() => cellValues(page, 'A2:B5')).toEqual([
    ['East', 120],
    ['East', 95],
    ['North', 60],
    ['West', 80],
  ])

  // Descending by Sales from the filter panel's sort buttons.
  await select(page, 'A1:B5')
  await ribbon(page, 'Data', 'sheet.command.smart-toggle-filter')
  await clickCell(page, 'B1', { at: 'right' })
  await page.getByRole('button', { name: 'Descending' }).click()
  await expect.poll(() => cellValues(page, 'B2:B5')).toEqual([[120], [95], [80], [60]])

  // Filter Region to East only.
  await clickCell(page, 'A1', { at: 'right' })
  // Univer's filter panel: a value list with Select All, then Cancel/Confirm.
  const panel = page.locator('div').filter({ has: page.getByText(/^Select All/) }).filter({ has: page.getByRole('button', { name: 'Confirm' }) }).last()
  await expect(panel).toBeVisible()
  // Hovering a value shows "Filter Only", which keeps just that value.
  await panel.getByText('East', { exact: true }).hover()
  await panel.getByText('Filter Only').filter({ visible: true }).click()
  await panel.getByRole('button', { name: 'Confirm' }).click()
  await expect(panel).toBeHidden()

  const filteredOut = () =>
    page.evaluate(() => {
      const sheet = window.__sheet!.getActiveWorkbook()!.getActiveSheet() as unknown as { getFilter(): { getFilteredOutRows(): number[] } | null }
      return sheet.getFilter()?.getFilteredOutRows() ?? []
    })
  // Rows are 0-based: North (row 4) and West (row 5) after the descending sort (East 120, East 95, West 80, North 60).
  await expect.poll(filteredOut).toEqual([3, 4])
  expect(await cellValues(page, 'A2:A3')).toEqual([['East'], ['East']])

  // Clear Filter shows every row again.
  await clickCell(page, 'A1', { at: 'right' })
  await panel.getByText('Clear Filter').click()
  await expect.poll(filteredOut).toEqual([])
})
