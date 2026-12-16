import type { Page } from '@playwright/test'
import { activeSheetName, cellFormula, expect, expectCell, redo, ribbonMenu, test, undo } from '../fixtures'
import { rollingModel } from './planning-helpers'

/**
 * Rolling forecast (src/finance/rolling): a 12-month model with 3 actual months; roll April's
 * pasted actuals in (preview, then one undo step), check the archive, the moved split and the
 * kept horizon, build the Forecast vs Actual report, and accept a growth-driver proposal.
 */

const timeline = (page: Page) => page.evaluate(() => (window as unknown as { __timeline: { get(): { timeline: { count: number; actualsThrough?: string } } } }).__timeline.get().timeline)

test('rolling forecast: roll one month forward from pasted actuals, archive, report and a driver proposal', async ({ app: page }) => {
  await rollingModel(page)
  await expectCell(page, 'E10', 1071)

  await ribbonMenu(page, 'Finance', 'finance.rolling.menu', 'Roll Forward One Period…')
  const dialog = page.getByRole('dialog', { name: 'Roll Forward One Period' })
  await dialog.getByRole('radio', { name: 'Paste' }).check()
  await dialog.getByLabel('One line per actual: label, then the number').fill('Revenue\t1,100\nCOGS\t450\nOpex\t310\nHeadcount\t12')
  await dialog.getByRole('button', { name: 'Preview' }).click()
  await expect(dialog).toContainText('2027-04-30 (period 4 of Main) becomes Actual. 3 lines matched; not matched: Headcount.')
  await expect(dialog.getByRole('row', { name: 'Replace Revenue Revenue Sheet1 1,071 1,100 29' })).toBeVisible()
  await expect(dialog.getByRole('checkbox', { name: /Keep 9 forecast periods/ })).toBeChecked()
  await dialog.getByRole('button', { name: 'Roll forward' }).click()
  await expect(dialog).toBeHidden()

  await expectCell(page, 'E10', 1100)
  expect(await cellFormula(page, 'E10')).toBe('')
  expect(await cellFormula(page, 'E12')).toBe('=E10-E11')
  await expectCell(page, 'F10', 1122)
  expect(await cellFormula(page, 'N10')).toBe('=M10*(1+N9)')
  await expectCell(page, 'E7', 'A')
  await expectCell(page, 'N7', 'F')
  expect(await timeline(page)).toMatchObject({ count: 13, actualsThrough: '2027-04-30' })
  // The archive is a hidden sheet; the user stays where they were.
  expect(await activeSheetName(page)).toBe('Sheet1')
  expect(await page.evaluate(() => (window.__sheet!.getActiveWorkbook()!.getSheetByName('Forecast archive') as unknown as { isSheetHidden(): boolean }).isSheetHidden())).toBe(true)
  await expectCell(page, 'I4', 1071, 'Forecast archive')
  await expectCell(page, 'J4', '=D10*(1+E9)', 'Forecast archive')
  await expectCell(page, 'K4', 1100, 'Forecast archive')

  // One undo step takes it all back.
  await undo(page)
  await expectCell(page, 'E10', 1071)
  expect(await cellFormula(page, 'E10')).toBe('=D10*(1+E9)')
  expect(await timeline(page)).toMatchObject({ count: 12, actualsThrough: '2027-03-31' })
  await redo(page)
  await expectCell(page, 'E10', 1100)

  // Forecast vs Actual.
  await ribbonMenu(page, 'Finance', 'finance.rolling.menu', 'Forecast vs Actual Report')
  await expect.poll(() => activeSheetName(page)).toBe('Forecast vs Actual')
  await expectCell(page, 'A5', 'Revenue', 'Forecast vs Actual')
  await expect.poll(async () => Number(await page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getSheetByName('Forecast vs Actual')!.getRange('D5').getValue()))).toBeCloseTo(29 / 1100, 9)
  await expectCell(page, 'K11', '▲ Favourable', 'Forecast vs Actual')

  // Driver proposal: trailing 3-month growth for Revenue's growth rate in May.
  await page.evaluate(() => (window.__sheet!.getActiveWorkbook()!.getSheetByName('Sheet1') as unknown as { activate(): void }).activate())
  await ribbonMenu(page, 'Finance', 'finance.rolling.menu', 'Re-forecast Drivers…')
  const drivers = page.getByRole('dialog', { name: 'Re-forecast Drivers' })
  await drivers.getByRole('button', { name: 'Find proposals' }).click()
  const growth = Math.round(((1100 / 1000) ** (1 / 3) - 1) * 10_000) / 10_000
  await expect(drivers.getByRole('row', { name: new RegExp(`Revenue Sheet1!F9 2\\.00% ${(growth * 100).toFixed(2)}%`) })).toBeVisible()
  await expectCell(page, 'F9', 0.02)
  await drivers.getByRole('checkbox', { name: 'Apply the proposal for Revenue' }).check()
  await drivers.getByRole('button', { name: 'Apply 1 selected' }).click()
  await expect(drivers).toBeHidden()
  await expectCell(page, 'F9', growth)
})
