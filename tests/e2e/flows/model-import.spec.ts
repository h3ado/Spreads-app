import type { Page } from '@playwright/test'
import { cellValues, expect, ribbonCommand, ribbonMenu, ribbonTab, test, undo } from '../fixtures'
import { openFixture } from './model-helpers'

/**
 * Excel model import (src/finance/recognise): a hand-written three-statement model opened from
 * .xlsx (tests/fixtures/models, made by tests/fixtures/make-model-fixtures.mjs) is recognised
 * through Finance › Model › Model ▾ › Recognise Model Structure…, reviewed (one key line
 * unticked) and applied as one undo step; Check Model then reports the one real problem (a typed
 * capex in a forecast column) and no false balance or cash findings; Undo removes it all.
 */
const definedNames = (page: Page) => page.evaluate(() => {
  const wb = (window as unknown as { __sheet: { getActiveWorkbook(): { getDefinedNames(): Array<{ getName(): string; getFormulaOrRefString(): string }> } } }).__sheet.getActiveWorkbook()
  return Object.fromEntries(wb.getDefinedNames().filter((n) => n.getName().startsWith('MDL_')).map((n) => [n.getName(), n.getFormulaOrRefString()]))
})

test('recognise an imported three-statement model, apply it as one step, then Check Model finds the forecast hard-code', async ({ app: page }) => {
  await openFixture(page, 'three-statement.xlsx')
  await ribbonMenu(page, 'Finance', 'finance.menu.model', 'Recognise Model Structure…')
  const dialog = page.getByRole('dialog', { name: 'Recognise Model Structure' })
  await expect(dialog).toBeVisible()

  // Timelines over each sheet's own "2019A … 2028E" header.
  for (const sheet of ['Assumptions', 'IS', 'BS', 'CF']) await expect(dialog.getByLabel(`Header row of ${sheet}`)).toHaveValue('4')
  await expect(dialog.getByLabel('First period start of BS')).toHaveValue('2019-01-01')
  await expect(dialog.getByLabel('Actuals through of BS')).toHaveValue('2023-12-31')
  await expect(dialog).toContainText('10 periods, “2019A” … “2028E”')
  // Blocks, inputs and the colour convention with its two breaks.
  await expect(dialog.getByLabel('Range of MDL_BS')).toHaveValue('A4:K19')
  await expect(dialog).toContainText('Colour convention found')
  await expect(dialog).toContainText('Assumptions!B13: Input (a typed number formulas read) not in blue')
  await expect(dialog).toContainText('IS!F8: Formula in blue, the input colour')
  await expect(dialog).toContainText('Checks this enables: balance yes, cash tie yes, forecast hard-codes yes')
  // The user leaves one key line out.
  await dialog.getByRole('checkbox', { name: /MDL_EBIT: “EBIT”/ }).uncheck()
  await dialog.getByRole('button', { name: 'Apply' }).click()
  await expect(dialog).toBeHidden()

  // The Model Map sheet lists what was applied; the model's own header is untouched.
  await expect(page.locator('.app-bar__name')).toHaveText('three-statement')
  await expect.poll(() => cellValues(page, 'A1:A1', 'Model Map')).toEqual([['Model Map: recognised structure']])
  expect(await cellValues(page, 'A4:C4', 'IS')).toEqual([[null, '2019A', '2020A']])
  const names = await definedNames(page)
  expect(names).toMatchObject({ MDL_TotalAssets: 'BS!$B$9:$K$9', MDL_EndingCash: 'CF!$B$20:$K$20', MDL_Tax_rate: 'Assumptions!$B$13', MDL_IS: 'IS!$A$4:$K$20' })
  expect(names.MDL_EBIT).toBeUndefined()
  const timelines = await page.evaluate(() => (window as unknown as { __timeline: { list(): Array<{ name: string; adopted?: boolean }> } }).__timeline.list().map((t) => `${t.name}${t.adopted ? ' (adopted)' : ''}`))
  expect(timelines).toEqual(['Assumptions (adopted)', 'IS (adopted)', 'BS (adopted)', 'CF (adopted)'])

  // Check Model: the typed capex in 2028E, and no balance or cash-tie findings (the model balances).
  await ribbonTab(page, 'Finance')
  const chip = ribbonCommand(page, 'finance.integrity-status').getByTestId('integrity-chip')
  await expect(chip).toHaveAttribute('data-warnings', '1', { timeout: 20_000 })
  await expect(chip).toHaveAttribute('data-errors', '0')
  await ribbonCommand(page, 'finance.integrity-status').click()
  const integrity = page.locator('section[data-u-comp=sidebar][aria-expanded=true]').getByRole('region', { name: 'Model integrity' })
  const forecast = integrity.getByRole('region', { name: /Typed number in a forecast/ })
  await expect(forecast).toContainText('-15 is typed into forecast column K (2028E) of "Capital expenditure"', { timeout: 20_000 })
  await expect(integrity.getByRole('region', { name: /Totals and checks that don.t tie/ })).toHaveCount(0)

  // One Undo removes timelines, names and the Model Map sheet.
  await undo(page)
  await expect.poll(() => definedNames(page)).toEqual({})
  await expect.poll(() => page.evaluate(() => (window as unknown as { __timeline: { list(): unknown[] } }).__timeline.list().length)).toBe(0)
})
