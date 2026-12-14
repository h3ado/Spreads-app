import { readFileSync } from 'node:fs'
import JSZip from 'jszip'
import { dialog, expect, ribbon, setValues, test } from '../fixtures'

/**
 * Local diagnostics (src/diagnostics): an error is logged, the file bar shows a quiet hint,
 * Help → Report a Problem lists it and saves a .zip report (no workbook unless ticked), and the
 * error log can be cleared. Also the app shell's error screen.
 */

const SYNTHETIC = /Synthetic diagnostics test error/

test('Report a Problem: logged error, status hint, saved report without the workbook, Clear log', async ({ app: page, problems }, testInfo) => {
  problems.allow(SYNTHETIC)
  await setValues(page, 'A1', [['Top secret salary', 123456]])
  const hint = page.locator('.app-bar__problems')
  await expect(hint).toHaveCount(0)

  await page.evaluate(() => (window as unknown as { __diagnostics: { test(): void } }).__diagnostics.test())
  await expect(hint).toHaveText('1 problem logged')

  await ribbon(page, 'Help', 'diagnostics.report-problem')
  const box = dialog(page, 'Report a Problem')
  await expect(box).toBeVisible()
  await expect(box).toHaveAttribute('aria-modal', 'true')
  // Opening the dialog counts as having seen the problem.
  await expect(hint).toHaveCount(0)
  await expect(box.getByRole('textbox', { name: /What happened/ })).toBeFocused()

  const errors = box.getByRole('checkbox', { name: 'Recent errors (1)' })
  await expect(errors).toBeChecked()
  await expect(box.getByRole('checkbox', { name: 'A copy of the current workbook' })).not.toBeChecked()
  await expect(box.getByText(/contains your data/)).toBeVisible()
  await box.getByRole('button', { name: 'View' }).click()
  await expect(box.getByRole('list', { name: 'Logged errors' })).toContainText('Synthetic diagnostics test error')

  await box.getByRole('textbox', { name: /What happened/ }).fill('The test error appeared')
  const downloadPromise = page.waitForEvent('download')
  await box.getByRole('button', { name: 'Save report…' }).click()
  const download = await downloadPromise
  expect(download.suggestedFilename()).toMatch(/^spreadsheet-report-\d{4}-\d{2}-\d{2}-\d{4}\.zip$/)
  const path = testInfo.outputPath('report.zip')
  await download.saveAs(path)
  await expect(box.getByRole('status')).toContainText('Nothing was sent anywhere')

  const zip = await JSZip.loadAsync(readFileSync(path))
  expect(Object.keys(zip.files).sort()).toEqual(['README.txt', 'report.json'])
  const text = await zip.file('report.json')!.async('string')
  const report = JSON.parse(text) as { description: { whatHappened: string }; errors: Array<{ message: string; kind: string }>; included: { workbook: boolean }; environment: { browser: string } }
  expect(report.description.whatHappened).toBe('The test error appeared')
  expect(report.errors.map((e) => e.message)).toEqual([expect.stringMatching(SYNTHETIC)])
  expect(report.errors[0].kind).toBe('console')
  expect(report.included.workbook).toBe(false)
  expect(report.environment.browser).toMatch(/^Chrome/)
  expect(text).not.toContain('Top secret')
  expect(text).not.toContain('123456')

  // The error log, then Clear log.
  await box.getByRole('tab', { name: /Error log/ }).click()
  await expect(box.getByRole('list', { name: 'Logged errors' })).toContainText('Synthetic diagnostics test error')
  await box.getByRole('button', { name: 'Clear log' }).click()
  await expect(box.getByText('No errors logged.')).toBeVisible()
  await expect(box.getByRole('tab', { name: 'Error log (0)' })).toBeVisible()
  expect(await page.evaluate(() => (window as unknown as { __diagnostics: { entries(): Promise<unknown[]> } }).__diagnostics.entries())).toEqual([])

  await page.keyboard.press('Escape')
  await expect(box).toHaveCount(0)
})

test('Report a Problem: the hint opens the error log; errors the app reported itself are not counted', async ({ app: page, problems }) => {
  problems.allow(SYNTHETIC)
  // A formula failure the engine turned into #VALUE! is logged but is no news to the user.
  await page.evaluate(() => {
    const d = (window as unknown as { __diagnostics: { logger: { record(kind: string, error: unknown): void } } }).__diagnostics
    d.logger.record('engine', new Error('SWITCH failed'))
  })
  await expect(page.locator('.app-bar__problems')).toHaveCount(0)
  await page.evaluate(() => (window as unknown as { __diagnostics: { test(): void } }).__diagnostics.test())
  await page.locator('.app-bar__problems').click()
  const box = dialog(page, 'Report a Problem')
  await expect(box.getByRole('tab', { name: 'Error log (2)' })).toHaveAttribute('aria-selected', 'true')
  await expect(box.getByRole('list', { name: 'Logged errors' })).toContainText('SWITCH failed')
  await box.getByRole('button', { name: 'Close' }).last().click()
  await expect(box).toHaveCount(0)

  // Help → Error Log opens the same dialog on the log.
  await ribbon(page, 'Help', 'diagnostics.error-log')
  await expect(dialog(page, 'Report a Problem').getByRole('tab', { name: 'Error log (2)' })).toHaveAttribute('aria-selected', 'true')
})

test('App shell error screen: a render error shows Reload and Report a problem instead of a blank page', async ({ app: page, problems }) => {
  problems.allow(/Synthetic render error|The app shell failed to render/)
  await page.evaluate(() => (window as unknown as { __diagnostics: { crashShell(): void } }).__diagnostics.crashShell())
  const screen = page.getByRole('alert').filter({ hasText: 'Something went wrong' })
  await expect(screen).toBeVisible()
  await expect(screen.getByRole('button', { name: 'Reload' })).toBeVisible()
  await screen.getByRole('button', { name: 'Report a problem…' }).click()
  const box = dialog(page, 'Report a Problem')
  await expect(box).toBeVisible()
  // No workbook to include from here.
  await expect(box.getByRole('checkbox', { name: 'A copy of the current workbook' })).toBeDisabled()
  await box.getByRole('tab', { name: /Error log/ }).click()
  await expect(box.getByRole('list', { name: 'Logged errors' })).toContainText('Synthetic render error')
  await expect(box.locator('.dg-kind').first()).toHaveText('render')
})
