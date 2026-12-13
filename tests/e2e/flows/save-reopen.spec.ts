import { readFileSync } from 'node:fs'
import { cellFormula, expect, expectCell, focusGrid, select, setValues, test } from '../fixtures'

test('Save As writes a .sheet file that opens again with the same contents', async ({ app: page }, testInfo) => {
  await setValues(page, 'A1', [['Item', 'Amount'], ['Rent', 1200], ['Food', 450], ['Total', '=SUM(B2:B3)']])
  await select(page, 'A1:B1')
  await focusGrid(page)
  await page.keyboard.press('Control+b')
  await expectCell(page, 'B4', 1650)
  await expect(page.locator('.app-bar__name')).toHaveText('Untitled')

  // Without the browser's file pickers the app downloads the file.
  const downloadPromise = page.waitForEvent('download')
  await page.getByRole('button', { name: 'Save As', exact: true }).click()
  const download = await downloadPromise
  expect(download.suggestedFilename()).toBe('Untitled.sheet')
  const path = testInfo.outputPath('Untitled.sheet')
  await download.saveAs(path)
  const saved = JSON.parse(readFileSync(path, 'utf8')) as { app: string; workbook: { sheets: Record<string, unknown> } }
  expect(saved.app).toBe('spreadsheet-app')
  expect(Object.keys(saved.workbook.sheets)).toHaveLength(1)
  // Saving clears the unsaved-changes mark.
  await expect(page.locator('.app-bar__doc')).not.toHaveAttribute('title', 'Unsaved changes')

  // Start over, then open the saved file.
  await page.getByRole('button', { name: 'New', exact: true }).click()
  await expectCell(page, 'A1', null)
  const chooserPromise = page.waitForEvent('filechooser')
  await page.getByRole('button', { name: 'Open', exact: true }).click()
  const chooser = await chooserPromise
  await chooser.setFiles(path)

  await expect(page.locator('.app-bar__name')).toHaveText('Untitled')
  await expectCell(page, 'A2', 'Rent')
  await expectCell(page, 'B4', 1650)
  expect(await cellFormula(page, 'B4')).toBe('=SUM(B2:B3)')
  expect(await page.evaluate(() => (window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange('A1') as unknown as { getCellStyleData(): { bl?: number } | null }).getCellStyleData()?.bl)).toBe(1)
})
