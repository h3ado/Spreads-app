import type { Page } from '@playwright/test'
import { cellValues, expect, expectCell, ribbon, select, test, typeInCell, undo } from '../fixtures'

/** Fill right (Ctrl/Cmd+R): the formula in the first column of the selection copied across. */
async function fillRight(page: Page, range: string): Promise<void> {
  await select(page, range)
  await page.evaluate(() => (window.__sheet as unknown as { executeCommand(id: string): Promise<boolean> }).executeCommand('sheet.command.copy-right'))
}

const row = async (page: Page, range: string) => (await cellValues(page, range))[0]
/** Booleans read back through the facade as 1/0 (a boolean cell type) or TRUE/FALSE. */
const flags = async (page: Page, range: string) => (await row(page, range)).map((v) => v === true || v === 1 || String(v).toUpperCase() === 'TRUE')

test('timeline: insert quarterly (FYE June, 2 actual quarters), PERIOD formulas filled right, edit to monthly, undo', async ({ app: page }) => {
  await select(page, 'A1')
  await ribbon(page, 'Finance', 'finance.timeline.insert')
  const dialog = page.getByRole('dialog', { name: 'Insert Timeline' })
  await expect(dialog).toBeVisible()
  await expect(dialog.getByLabel('Name')).toHaveValue('Main')
  await expect(dialog.getByLabel('Top-left cell')).toHaveValue('A1')
  await dialog.getByLabel('First period starts').fill('2024-07-01')
  await dialog.getByLabel('Period length').selectOption('quarter')
  await dialog.getByLabel('Number of periods').fill('8')
  await dialog.getByLabel('Fiscal year ends').selectOption('6')
  await dialog.getByLabel('Actuals through (optional)').fill('2024-12-31')
  await expect(dialog.locator('.tl-preview')).toContainText('8 quarters from 2024-07-01 to 2026-06-30 (FY2025–FY2026); 2 actual, 6 forecast. Header block A1:I7.')
  await dialog.getByRole('button', { name: 'Insert' }).click()
  await expect(dialog).toBeHidden()

  // The header block: plain values.
  await expectCell(page, 'A1', 'Period #')
  expect(await row(page, 'B1:I1')).toEqual([1, 2, 3, 4, 5, 6, 7, 8])
  expect(await row(page, 'B4:E4')).toEqual([92, 92, 90, 91])
  expect(await row(page, 'B5:F5')).toEqual([2025, 2025, 2025, 2025, 2026])
  expect(await row(page, 'B7:D7')).toEqual(['A', 'A', 'F'])

  // Formulas under the header read their own column's period.
  await typeInCell(page, 'B10', '=PERIOD.DAYS()')
  await fillRight(page, 'B10:I10')
  await expect.poll(() => row(page, 'B10:I10')).toEqual([92, 92, 90, 91, 92, 92, 90, 91])
  await typeInCell(page, 'B11', '=PERIOD.FLAG("forecast")')
  await fillRight(page, 'B11:I11')
  await expect.poll(() => flags(page, 'B11:E11')).toEqual([false, false, true, true])
  await typeInCell(page, 'J10', '=PERIOD.DAYS()')
  await expectCell(page, 'J10', '#N/A')

  // Edit to monthly: the count follows the span (24), the block is rewritten in place.
  await ribbon(page, 'Finance', 'finance.timeline.edit')
  const edit = page.getByRole('dialog', { name: 'Edit Timeline' })
  await expect(edit.getByLabel('Name')).toHaveValue('Main')
  await edit.getByLabel('Period length').selectOption('month')
  await expect(edit.getByLabel('Number of periods')).toHaveValue('24')
  await expect(edit.getByText(/Insert 16 whole columns/)).toBeVisible()
  await edit.getByRole('button', { name: 'Apply' }).click()
  await expect(edit).toBeHidden()
  await expectCell(page, 'Y1', 24)
  expect(await row(page, 'B4:E4')).toEqual([31, 31, 30, 31])
  await expect.poll(() => row(page, 'B10:E10')).toEqual([31, 31, 30, 31])
  await expect.poll(() => flags(page, 'B11:H11')).toEqual([false, false, false, false, false, false, true])

  // One undo brings the quarterly header and its values back.
  await undo(page)
  await expectCell(page, 'B4', 92)
  await expectCell(page, 'Y1', null)
  await expect.poll(() => row(page, 'B10:E10')).toEqual([92, 92, 90, 91])
  expect(await page.evaluate(() => (window as unknown as { __timeline: { list(): Array<{ periodicity: string; count: number }> } }).__timeline.list().map((t) => `${t.periodicity}×${t.count}`))).toEqual(['quarter×8'])
})
