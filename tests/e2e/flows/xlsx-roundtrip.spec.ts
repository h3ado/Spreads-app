import { cellFormula, cellValue, expect, expectCell, setValues, test } from '../fixtures'

test('Export as .xlsx downloads a workbook that imports back with values and formulas', async ({ app: page }, testInfo) => {
  await setValues(page, 'A1', [['Quarter', 'Revenue'], ['Q1', 100], ['Q2', 140], ['Q3', 125], ['Total', '=SUM(B2:B4)'], ['Growth', '=B3/B2-1']])
  await expectCell(page, 'B5', 365)

  await page.getByRole('button', { name: /^Export/ }).click()
  const downloadPromise = page.waitForEvent('download')
  await page.getByRole('menuitem', { name: 'Excel workbook (.xlsx)' }).click()
  const download = await downloadPromise
  expect(download.suggestedFilename()).toMatch(/\.xlsx$/)
  const path = testInfo.outputPath('export.xlsx')
  await download.saveAs(path)

  // Open the exported file (an .xlsx opens as a new, unsaved workbook; the file is never written back).
  page.once('dialog', (d) => void d.accept())
  const chooserPromise = page.waitForEvent('filechooser')
  await page.getByRole('button', { name: 'Open', exact: true }).click()
  await (await chooserPromise).setFiles(path)

  await expect(page.locator('.app-bar__name')).toHaveText(/export/)
  await expectCell(page, 'A1', 'Quarter')
  await expectCell(page, 'B3', 140)
  await expectCell(page, 'B5', 365)
  expect(await cellFormula(page, 'B5')).toBe('=SUM(B2:B4)')
  expect(await cellFormula(page, 'B6')).toBe('=B3/B2-1')
  await expect.poll(() => cellValue(page, 'B6')).toBeCloseTo(0.4, 10)
  // The import report panel may open; it must not be an error.
  await expect(page.locator('.app-bar__status')).not.toHaveClass(/error/)
})
