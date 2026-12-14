import { cellFormula, expect, expectCell, setValues, test } from '../fixtures'

/** Test password only (the Excel check file 38 uses the same one). */
const PASSWORD = 'Check-Pass-2026'

test('Export with password downloads an encrypted .xlsx that opens again only with the password', async ({ app: page }, testInfo) => {
  test.setTimeout(150_000)
  await setValues(page, 'A1', [['Item', 'Cost'], ['Rent', 1200], ['Food', 450], ['Total', '=SUM(B2:B3)']])
  await expectCell(page, 'B4', 1650)

  await page.getByRole('button', { name: /^Export/ }).click()
  await page.getByRole('menuitem', { name: 'Excel workbook with password (.xlsx)…' }).click()
  const dialog = page.getByRole('dialog', { name: 'Encrypt with password' })
  await expect(dialog).toBeVisible()
  const exportButton = dialog.getByRole('button', { name: 'Export' })
  await expect(exportButton).toBeDisabled()
  await dialog.getByLabel('Password', { exact: true }).fill('short')
  await expect(dialog.getByText(/^Weak/)).toBeVisible()
  await dialog.getByLabel('Password', { exact: true }).fill(PASSWORD)
  await expect(dialog.getByText('Strong')).toBeVisible()
  await dialog.getByLabel('Confirm password').fill('Check-Pass-2025')
  await dialog.getByLabel('Confirm password').blur()
  await expect(dialog.getByRole('alert')).toHaveText('The passwords do not match.')
  await expect(exportButton).toBeDisabled()
  await dialog.getByLabel('Confirm password').fill(PASSWORD)
  await expect(exportButton).toBeEnabled()

  const downloadPromise = page.waitForEvent('download')
  await exportButton.click()
  const download = await downloadPromise
  expect(download.suggestedFilename()).toMatch(/\.xlsx$/)
  await expect(dialog).toBeHidden()
  const path = testInfo.outputPath('encrypted.xlsx')
  await download.saveAs(path)
  // An encrypted package is an OLE compound file, not a zip.
  const { readFileSync } = await import('node:fs')
  const bytes = readFileSync(path)
  expect([...bytes.subarray(0, 4)]).toEqual([0xd0, 0xcf, 0x11, 0xe0])
  expect(bytes.includes(Buffer.from(PASSWORD, 'utf16le'))).toBe(false)
  expect(bytes.includes(Buffer.from(PASSWORD))).toBe(false)
  // The export report says it was encrypted, without the password.
  const reportPanel = page.locator('.io-report')
  await reportPanel.getByRole('button', { name: 'Details' }).click()
  await expect(reportPanel.getByText(/encrypted with a password \(Agile encryption/)).toBeVisible()
  await reportPanel.getByRole('button', { name: 'Close' }).click()
  expect(await page.content()).not.toContain(PASSWORD)

  // Open it again: the password prompt, a wrong password, then the right one.
  page.once('dialog', (d) => void d.accept())
  const chooserPromise = page.waitForEvent('filechooser')
  await page.getByRole('button', { name: 'Open', exact: true }).click()
  await (await chooserPromise).setFiles(path)
  const prompt = page.getByRole('dialog', { name: 'Password required' })
  await expect(prompt).toBeVisible()
  await prompt.getByLabel('Password').fill('wrong password')
  await prompt.getByRole('button', { name: 'Open' }).click()
  await expect(prompt.getByRole('alert')).toHaveText('That password is not correct. Try again.', { timeout: 30_000 })
  await prompt.getByLabel('Password').fill(PASSWORD)
  await prompt.getByRole('button', { name: 'Open' }).click()
  await expect(prompt).toBeHidden({ timeout: 30_000 })

  await expect(page.locator('.app-bar__name')).toHaveText(/encrypted/)
  await expectCell(page, 'A2', 'Rent')
  await expectCell(page, 'B3', 450)
  await expectCell(page, 'B4', 1650)
  expect(await cellFormula(page, 'B4')).toBe('=SUM(B2:B3)')
  await expect(page.locator('.app-bar__status')).not.toHaveClass(/error/)
})

test('Cancel and Escape close the encrypt dialog without exporting', async ({ app: page }) => {
  await page.getByRole('button', { name: /^Export/ }).click()
  await page.getByRole('menuitem', { name: 'Excel workbook with password (.xlsx)…' }).click()
  const dialog = page.getByRole('dialog', { name: 'Encrypt with password' })
  await expect(dialog.getByLabel('Password', { exact: true })).toBeFocused()
  await page.keyboard.press('Escape')
  await expect(dialog).toBeHidden()
  await page.getByRole('button', { name: /^Export/ }).click()
  await page.getByRole('menuitem', { name: 'Excel workbook with password (.xlsx)…' }).click()
  await dialog.getByRole('button', { name: 'Cancel' }).click()
  await expect(dialog).toBeHidden()
})
