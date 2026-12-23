import type { Locator, Page } from '@playwright/test'
import { cellValues, expect, expectCell, ribbon, setValues, test } from '../fixtures'

/**
 * DAX measures end to end: two CSV data tables, a relationship, a date table created
 * from the sales dates, three measures (one CALCULATE, one TOTALYTD) written in the
 * measure editor, a pivot by Year showing them, =MEASURE() in a cell, then an edited
 * measure updating the pivot (and the measures that use it).
 *
 * Imported tables are named after their files in lower case (sales, regions); DAX table names
 * are not case-sensitive, so the formulas may say Sales[Amount].
 *
 * 2023: East 100 + 50, West 200 → 350 (West 200). 2024: East 150, West 300 + 80 → 530 (West 380).
 */
const SALES = [
  'OrderId,OrderDate,RegionId,Amount',
  '1,2023-01-15,1,100',
  '2,2023-03-10,2,200',
  '3,2023-07-04,1,50',
  '4,2024-01-20,1,150',
  '5,2024-02-10,2,300',
  '6,2024-08-01,2,80',
].join('\n')
const REGIONS = ['RegionId,Name', '1,East', '2,West'].join('\n')

async function importCsv(page: Page, panel: Locator, name: string, text: string): Promise<void> {
  const chooser = page.waitForEvent('filechooser')
  await panel.getByRole('button', { name: 'Import file…' }).click()
  await (await chooser).setFiles({ name, mimeType: 'text/csv', buffer: Buffer.from(text) })
}

/** The pivot's rows as label → values, from the Pivot sheet. */
async function pivotRows(page: Page): Promise<Record<string, unknown[]>> {
  const grid = await cellValues(page, 'A1:D8', 'Pivot')
  return Object.fromEntries(grid.filter((row) => row[0] !== null && row[0] !== '' && row[0] !== undefined).map((row) => [String(row[0]), row.slice(1).filter((v) => v !== null && v !== '' && v !== undefined)]))
}

async function writeMeasure(dialog: Locator, name: string, formula: string, preview: RegExp): Promise<void> {
  await dialog.getByRole('button', { name: 'New measure' }).click()
  const form = dialog.getByRole('group', { name: 'New measure' })
  await form.getByLabel('Measure table').selectOption({ label: 'sales' })
  await form.getByLabel('Measure name').fill(name)
  await form.getByLabel('Measure formula').fill(formula)
  await expect(form.getByTestId('measure-preview')).toContainText(preview)
  await form.getByRole('button', { name: 'Add measure' }).click()
  await expect(dialog.locator(`[data-measure="${name}"]`)).toBeVisible()
}

test('DAX measures: date table, CALCULATE and TOTALYTD in a pivot by year; editing a measure updates the pivot', async ({ app: page }) => {
  await ribbon(page, 'Automate', 'sheet-data.open-panel')
  const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  await importCsv(page, panel, 'sales.csv', SALES)
  await expect(panel.locator('[data-table="sales"]')).toContainText('6 rows')
  await importCsv(page, panel, 'regions.csv', REGIONS)
  await expect(panel.locator('[data-table="regions"]')).toContainText('2 rows')

  // Relationship Sales[RegionId] → Regions[RegionId].
  await ribbon(page, 'Automate', 'sheet-data.relationships')
  const dialog = page.getByRole('dialog', { name: 'Data model' })
  await dialog.getByRole('tab', { name: 'Relationships' }).click()
  // Table (many), Column, Related table (one), Related column.
  const selects = dialog.locator('.sd-model__form').first().locator('select')
  await selects.nth(0).selectOption({ label: 'sales' })
  await selects.nth(1).selectOption('RegionId')
  await selects.nth(2).selectOption({ label: 'regions' })
  await selects.nth(3).selectOption('RegionId')
  await dialog.getByRole('button', { name: 'Add', exact: true }).click()
  await expect(dialog.getByRole('cell', { name: 'sales[RegionId]' })).toBeVisible()

  // Date table from Sales[OrderDate]: marked and related by itself.
  await dialog.getByRole('tab', { name: 'Date tables' }).click()
  const create = dialog.getByTestId('create-date-table')
  await create.getByLabel('Table with dates').selectOption({ label: 'sales' })
  await create.getByLabel('Dates to cover').selectOption('OrderDate')
  await create.getByLabel('New date table name').fill('Calendar')
  await create.getByRole('button', { name: 'Create Date Table' }).click()
  await expect(dialog.getByRole('status')).toHaveText('Done.')
  await expect(dialog.locator('[data-date-table="Calendar"]')).toContainText('date column Date')

  // Measures, written in the editor: suggestions, a live check with its place, then the preview.
  await dialog.getByRole('tab', { name: 'Measures' }).click()
  await dialog.getByRole('button', { name: 'New measure' }).click()
  const draft = dialog.getByRole('group', { name: 'New measure' })
  const formula = draft.getByLabel('Measure formula')
  await formula.pressSequentially('SUM(Sales[Am')
  await expect(dialog.getByRole('option', { name: /Amount/ })).toBeVisible()
  await formula.press('Enter')
  await expect(formula).toHaveValue('SUM(Sales[Amount]')
  await expect(draft.getByTestId('measure-problem')).toContainText(/expected "," or "\)"/)
  await draft.getByRole('button', { name: 'Cancel' }).click()

  await writeMeasure(dialog, 'Total Sales', 'SUM(Sales[Amount])', /880/)
  await writeMeasure(dialog, 'Sales West', 'CALCULATE([Total Sales], Regions[Name] = "West")', /580/)
  await writeMeasure(dialog, 'Sales YTD', "TOTALYTD([Total Sales], 'Calendar'[Date])", /530/)
  await dialog.getByRole('button', { name: 'Close' }).click()
  await expect(dialog).toBeHidden()

  // Pivot over Sales by Calendar[Year] with the three measures.
  await panel.locator('[data-table="sales"]').getByRole('button', { name: 'Create pivot' }).click()
  await expect(panel.getByText('Calendar (related)')).toBeVisible()
  await panel.getByTitle(/^Calendar\[Year\] \(/).hover()
  await panel.getByRole('button', { name: 'Add Calendar[Year] to Rows' }).click()
  for (const name of ['Total Sales', 'Sales West', 'Sales YTD']) await panel.getByRole('button', { name: `Measure ${name}: add to Values` }).click()
  await expect.poll(() => pivotRows(page)).toMatchObject({ 2023: [350, 200, 350], 2024: [530, 380, 530], 'Grand Total': [880, 580, 530] })

  // A cell can read a measure too.
  await page.evaluate(() => {
    const workbook = window.__sheet!.getActiveWorkbook() as unknown as { setActiveSheet(sheet: unknown): void; getSheets(): unknown[] }
    workbook.setActiveSheet(workbook.getSheets()[0])
  })
  await setValues(page, 'F1', [['=MEASURE("Sales West", "Calendar[Year]", 2024)']])
  await expectCell(page, 'F1', 380)

  // Editing Total Sales redraws the pivot, Sales West and Sales YTD included.
  await ribbon(page, 'Automate', 'sheet-data.relationships')
  await dialog.getByRole('tab', { name: 'Measures' }).click()
  await dialog.getByRole('button', { name: 'Edit measure Total Sales' }).click()
  const edit = dialog.getByRole('group', { name: 'Edit measure Total Sales' })
  await edit.getByLabel('Measure formula').fill('SUM(Sales[Amount]) * 2')
  await expect(edit.getByTestId('measure-preview')).toContainText(/1760/)
  await edit.getByRole('button', { name: 'Save measure' }).click()
  await dialog.getByRole('button', { name: 'Close' }).click()
  await expect.poll(() => pivotRows(page)).toMatchObject({ 2023: [700, 400, 700], 2024: [1060, 760, 1060], 'Grand Total': [1760, 1160, 1060] })
  await expectCell(page, 'F1', 760)
})
