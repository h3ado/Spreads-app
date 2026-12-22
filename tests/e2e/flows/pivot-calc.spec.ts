import type { Page } from '@playwright/test'
import { cellValues, expect, ribbon, ribbonMenu, select, setValues, test, undo } from '../fixtures'

/** The pivot's rows as label → [values…], read from the Pivot sheet starting at `top` (1-based). */
async function pivotRows(page: Page, top = 1): Promise<Record<string, unknown[]>> {
  const grid = await cellValues(page, `A${top}:C${top + 9}`, 'Pivot')
  const trim = (values: unknown[]) => {
    const out = [...values]
    while (out.length && (out[out.length - 1] === null || out[out.length - 1] === undefined)) out.pop()
    return out
  }
  return Object.fromEntries(grid.filter((row) => typeof row[0] === 'string' && row[0] !== '').map((row) => [row[0] as string, trim(row.slice(1))]))
}

/** Inserts rows through Univer's own insert command (the same one the row menu runs). */
async function insertRows(page: Page, sheetName: string, before: number, count: number): Promise<void> {
  await page.evaluate(({ sheetName, before, count }) => {
    const sheet = window.__sheet!.getActiveWorkbook()!.getSheetByName(sheetName) as unknown as { insertRowsBefore(at: number, count: number): void }
    sheet.insertRowsBefore(before, count)
  }, { sheetName, before, count })
}

test('pivot: calculated field and item, auto refresh, follows inserted rows', async ({ app: page }) => {
  await setValues(page, 'A1', [
    ['Region', 'Product', 'Units', 'Revenue', 'Cost'],
    ['North', 'A', 2, 100, 60],
    ['North', 'B', 1, 50, 20],
    ['South', 'A', 3, 120, 70],
    ['East', 'A', 1, 40, 45],
  ])
  await select(page, 'A1:E5')
  await ribbon(page, 'Insert', 'sheet-data.pivot')
  const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  await expect(panel.getByText('Source: Sheet1!A1:E5')).toBeVisible()
  await panel.getByTitle(/^Region \(/).hover()
  await panel.getByRole('button', { name: 'Add Region to Rows' }).click()
  await panel.getByTitle(/^Revenue \(/).hover()
  await panel.getByRole('button', { name: 'Add Revenue to Values' }).click()
  await expect.poll(() => pivotRows(page)).toMatchObject({ North: [150], 'Grand Total': [310] })

  // Calculated field: computed on the sums of each cell.
  // From the ribbon: Insert › PivotTable Analyze › Fields, Items & Sets › Calculated Field….
  await ribbonMenu(page, 'Automate', 'sheet-data.menu.pivot-calc', 'Calculated Field…')
  const fieldDialog = page.getByRole('dialog', { name: 'Insert Calculated Field' })
  await expect(fieldDialog).toBeVisible()
  await fieldDialog.getByLabel('Name').fill('Margin')
  await fieldDialog.getByLabel('Formula').fill('= Revenue - Profit')
  await fieldDialog.getByRole('button', { name: 'Add' }).click()
  await expect(fieldDialog.getByText('"Profit" is not a field of this PivotTable.')).toBeVisible()
  await fieldDialog.getByLabel('Formula').fill('= Revenue - Cost')
  await fieldDialog.getByLabel('Formula').press('Enter')
  await expect(fieldDialog).toBeHidden()
  await expect.poll(() => pivotRows(page)).toEqual({
    Region: ['Sum of Revenue', 'Sum of Margin'],
    East: [40, -5],
    North: [150, 70],
    South: [120, 50],
    'Grand Total': [310, 115],
  })
  await expect(panel.getByTestId('pivot-calculated-fields').getByText('fx')).toBeVisible()

  // Calculated item: a new Region item; the grand total includes it, as in Excel.
  await panel.getByRole('button', { name: 'Calculated Item…' }).click()
  const itemDialog = page.getByRole('dialog', { name: /Insert Calculated Item in "Region"/ })
  await expect(itemDialog.getByRole('option', { name: 'North' })).toBeAttached()
  await itemDialog.getByLabel('Name').fill('N+S')
  await itemDialog.getByLabel('Formula').fill('= North + South')
  await itemDialog.getByRole('button', { name: 'Add' }).click()
  await expect(itemDialog).toBeHidden()
  await expect.poll(() => pivotRows(page)).toMatchObject({ North: [150, 70], South: [120, 50], 'N+S': [270, 120], 'Grand Total': [580, 235] })

  // A row inserted inside the source and filled in: the pivot redraws by itself.
  await insertRows(page, 'Sheet1', 2, 1)
  await page.evaluate(() => {
    const sheet = window.__sheet!.getActiveWorkbook()!.getSheetByName('Sheet1')!
    sheet.getRange('A3:E3').setValues([[{ v: 'South' }, { v: 'B' }, { v: 2 }, { v: 30 }, { v: 10 }]] as never)
  })
  await expect.poll(() => pivotRows(page)).toMatchObject({ South: [150, 70], 'N+S': [300, 140], 'Grand Total': [640, 275] })
  await expect(panel.getByText('Source: Sheet1!A1:E6')).toBeVisible()

  // Rows inserted above the pivot: it moves down with its cells, and keeps following its source.
  await insertRows(page, 'Pivot', 0, 2)
  await expect.poll(() => cellValues(page, 'A1:C2', 'Pivot')).toEqual([[null, null, null], [null, null, null]])
  await page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getSheetByName('Sheet1')!.getRange('D2').setValues([[{ v: 200 }]] as never))
  await expect.poll(() => pivotRows(page, 3)).toMatchObject({ North: [250, 170], 'N+S': [400, 240], 'Grand Total': [840, 475] })
  expect((await cellValues(page, 'A1:A2', 'Pivot')).flat()).toEqual([null, null])

  // Undo the source edit: the pivot follows the restored value.
  await undo(page)
  await expect.poll(() => pivotRows(page, 3)).toMatchObject({ North: [150, 70], 'Grand Total': [640, 275] })
})

test('pivot over a sheet table follows the table and names it as the source', async ({ app: page }) => {
  await setValues(page, 'A1', [['Region', 'Revenue'], ['North', 10], ['South', 20], ['North', 5]])
  await page.evaluate(async () => {
    const api = window.__sheet as unknown as { executeCommand(id: string, params: unknown): Promise<boolean>; getActiveWorkbook(): { getId(): string; getActiveSheet(): { getSheetId(): string } } }
    const workbook = api.getActiveWorkbook()
    await api.executeCommand('sheet.command.add-table', { unitId: workbook.getId(), subUnitId: workbook.getActiveSheet().getSheetId(), range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 1 } })
  })
  await expect.poll(() => page.evaluate(() => (window as unknown as { __tables: { layout(): { tables: unknown[] } } }).__tables.layout().tables.length)).toBe(1)
  await select(page, 'A1:B4')
  await ribbon(page, 'Insert', 'sheet-data.pivot')
  const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  await expect(panel.getByText(/Source: Table1 \(Sheet1!A1:B4\)/)).toBeVisible()
  await panel.getByTitle(/^Region \(/).hover()
  await panel.getByRole('button', { name: 'Add Region to Rows' }).click()
  await panel.getByTitle(/^Revenue \(/).hover()
  await panel.getByRole('button', { name: 'Add Revenue to Values' }).click()
  await expect.poll(() => pivotRows(page)).toMatchObject({ North: [15], 'Grand Total': [35] })

  // A row inserted at the end of the table grows it; the pivot reads the new row once it is filled in.
  await insertRows(page, 'Sheet1', 3, 1)
  await page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getSheetByName('Sheet1')!.getRange('A4:B4').setValues([[{ v: 'South' }, { v: 7 }]] as never))
  await expect.poll(() => pivotRows(page)).toMatchObject({ South: [27], 'Grand Total': [42] })
  await expect(panel.getByText(/Source: Table1 \(Sheet1!A1:B5\)/)).toBeVisible()
})
