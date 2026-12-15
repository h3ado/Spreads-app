import type { Page } from '@playwright/test'
import { activeRange, cellFormula, expect, expectCell, focusGrid, redo, ribbonCommand, ribbonTab, setValues, test, undo } from '../fixtures'

/**
 * Model integrity checks (src/finance/integrity): a small model with a total that leaves a
 * line out and a typed number among forecast formulas. The Check Model chip on the Finance
 * tab counts them after the edit; Model Check lists both in their sections with cell links;
 * Fix rewrites the total as one undo step and the list and chip follow; the AI audit
 * (fake provider) reports the integrity finding too.
 */
const MODEL: Array<Array<string | number | null>> = [
  [null, '2024A', '2025A', '2026E', '2027E', '2028E'],
  ['Revenue', 100, 110, '=C2*1.1', '=D2*1.1', 150],
  ['Costs', -40, -44, '=-D2*0.4', '=-E2*0.4', '=-F2*0.4'],
  ['Total', '=SUM(B2:B2)', '=SUM(C2:C3)', '=SUM(D2:D3)', '=SUM(E2:E3)', '=SUM(F2:F3)'],
]

const chip = (page: Page) => ribbonCommand(page, 'finance.integrity-status').getByTestId('integrity-chip')

test('integrity: chip counts, Model Check sections with cell links, fix updates the list, AI audit includes the findings', async ({ app: page }) => {
  await setValues(page, 'A1', MODEL)
  await expectCell(page, 'F4', 90)

  // The chip counts after the edit (background check, debounced).
  await ribbonTab(page, 'Finance')
  await expect(chip(page)).toHaveAttribute('data-errors', '1', { timeout: 20_000 })
  await expect(chip(page)).toHaveAttribute('data-warnings', '1')
  await expect(ribbonCommand(page, 'finance.integrity-status')).toHaveAttribute('aria-label', 'Check Model: 1 error, 1 warning. Open Model Check')

  // Clicking the chip opens Model Check with the integrity sections.
  await ribbonCommand(page, 'finance.integrity-status').click()
  const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  const integrity = panel.getByRole('region', { name: 'Model integrity' })
  const totals = integrity.getByRole('region', { name: /Totals and checks that don.t tie/ })
  const forecast = integrity.getByRole('region', { name: /Typed number in a forecast/ })
  await expect(totals.getByRole('listitem')).toHaveCount(1, { timeout: 20_000 })
  await expect(totals).toContainText('leaves out a line of its block (B3 "Costs")')
  await expect(forecast.getByRole('listitem')).toHaveCount(1)
  await expect(forecast).toContainText('150 is typed into forecast column F (2028E) of "Revenue"')

  // Cell links select the cell.
  await forecast.getByRole('button', { name: 'Go to F2' }).click()
  await expect.poll(() => activeRange(page)).toBe('F2')
  await totals.getByRole('button', { name: 'Go to B4' }).click()
  await expect.poll(() => activeRange(page)).toBe('B4')

  // Fix the total: one undo step; the list and the chip follow.
  await totals.getByRole('button', { name: 'Fix' }).click()
  await expect.poll(() => cellFormula(page, 'B4')).toBe('=SUM(B2:B3)')
  await expectCell(page, 'B4', 60)
  await expect(totals).toHaveCount(0, { timeout: 20_000 })
  await expect(forecast.getByRole('listitem')).toHaveCount(1)
  await expect(chip(page)).toHaveAttribute('data-errors', '0')
  await expect(chip(page)).toHaveAttribute('data-warnings', '1')

  // Ignoring the forecast cell takes it off the count (saved with the workbook).
  await forecast.getByRole('button', { name: 'Ignore F2' }).click()
  await expect(chip(page)).toHaveAttribute('data-warnings', '0', { timeout: 20_000 })
  await expect(forecast).toHaveCount(0)
  await panel.getByLabel(/Show ignored/).check()
  await forecast.getByRole('button', { name: 'Restore F2' }).click()
  await expect(chip(page)).toHaveAttribute('data-warnings', '1', { timeout: 20_000 })
  await panel.getByLabel(/Show ignored/).uncheck()

  // Severity settings per workbook: forecast hard-codes as errors.
  await integrity.getByText('Integrity rules for this workbook').click()
  await integrity.getByLabel('Severity of Typed number in a forecast').selectOption('error')
  await expect(chip(page)).toHaveAttribute('data-errors', '1', { timeout: 20_000 })
  await expect(forecast.locator('.fin-sev')).toHaveText('error')
  await integrity.getByLabel('Severity of Typed number in a forecast').selectOption('warning')
  await expect(chip(page)).toHaveAttribute('data-errors', '0', { timeout: 20_000 })
  await page.locator('button[aria-label="Close sidebar"]').filter({ visible: true }).first().click()

  // Undo brings the broken total back, and the chip counts it again.
  await undo(page)
  await expect.poll(() => cellFormula(page, 'B4')).toBe('=SUM(B2:B2)')
  await expect(chip(page)).toHaveAttribute('data-errors', '1', { timeout: 20_000 })
  await redo(page)
  await expect.poll(() => cellFormula(page, 'B4')).toBe('=SUM(B2:B3)')

  // The AI audit (fake provider) includes the integrity findings.
  await focusGrid(page)
  await page.keyboard.press('Control+Shift+P')
  const palette = page.getByLabel('Command Palette')
  await palette.getByLabel('Search commands').fill('Audit this model')
  await palette.getByLabel('Search commands').press('Enter')
  const ai = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  await expect(ai.getByLabel('Checks run').getByRole('listitem')).toHaveCount(5, { timeout: 30_000 })
  const report = ai.getByLabel('Audit report')
  await expect(report).toBeVisible({ timeout: 30_000 })
  await expect(report).toContainText('150 is typed into forecast column F (2028E)')
  await expect(report.getByRole('button', { name: 'Sheet1!F2', exact: true }).first()).toBeVisible()
})

test('integrity: the lint strip flags subtracting a negative cost as it is typed', async ({ app: page }) => {
  await setValues(page, 'A1', [['Revenue', 1000], ['COGS', -400], ['Gross profit', null]])
  await page.locator('[data-u-comp=defined-name] input').first().fill('B3')
  await page.locator('[data-u-comp=defined-name] input').first().press('Enter')
  await page.evaluate(() => document.getElementById('__editor___INTERNAL_EDITOR__DOCS_NORMAL')?.focus())
  await page.keyboard.type('=B1-B2')
  const strip = page.getByRole('region', { name: 'Formula check' })
  await expect(strip).toContainText('is already negative, so subtracting it adds the cost back')
  await strip.getByRole('button', { name: 'Use + instead' }).click()
  await page.keyboard.press('Enter')
  await expect.poll(() => cellFormula(page, 'B3')).toBe('=B1+B2')
  await expectCell(page, 'B3', 600)
})
