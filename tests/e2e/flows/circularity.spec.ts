import type { Page } from '@playwright/test'
import { cellFormula, cellValue, expect, expectCell, ribbon, setValues, test, undo } from '../fixtures'

/**
 * Circularity (src/finance/circularity): a small debt schedule whose closing balance depends on
 * the interest. Finance › Interest on Average Balance… writes breaker-wrapped interest formulas
 * and (ticked by default, so the user is asked) turns iterative calculation on; the file-bar chip
 * says the loop converged and the values match the closed form; the panel's breaker switch
 * breaks the loop (interest 0) as one undo step; a diverging loop is flagged with a suggestion
 * to break it, and the breaker is never flipped automatically.
 */
const SCHEDULE: Array<Array<string | number | null>> = [
  [null, 'P1', 'P2', 'P3'],
  ['Interest rate', 0.1, null, null],
  ['Opening debt', 1000, '=B6', '=C6'],
  ['Flows', 60, 50, 40],
  ['Interest', null, null, null],
  ['Closing debt', '=B3+B4-B5', '=C3+C4-C5', '=D3+D4-D5'],
]

/** Interest on the average balance when closing = opening + flows − interest. */
const closedForm = (rate: number, open: number, flows: number) => (rate * (2 * open + flows)) / (2 + rate)

const chip = (page: Page) => page.getByTestId('circularity-chip')

test('circularity: helper turns iteration on, chip converges, breaker breaks the loop, divergence is flagged', async ({ app: page }) => {
  await setValues(page, 'A1', SCHEDULE)
  await expectCell(page, 'B6', 1060)

  // The helper guesses the rows from their labels and asks before turning iteration on.
  await ribbon(page, 'Finance', 'finance.circularity.interest')
  const dialog = page.getByRole('dialog', { name: 'Interest on Average Balance' })
  await expect(dialog.getByTestId('circ-close-row')).toHaveValue('6')
  await expect(dialog.getByTestId('circ-interest-row')).toHaveValue('5')
  await expect(dialog.getByTestId('circ-open-row')).toHaveValue('3')
  await expect(dialog.getByTestId('circ-rate')).toHaveValue('B2')
  await expect(dialog.getByRole('group', { name: 'Iterative calculation is off' })).toBeVisible()
  await expect(dialog.getByTestId('circ-iterate')).toBeChecked()
  await dialog.getByLabel('Period fraction').selectOption('none')
  await expect(dialog.getByTestId('circ-preview')).toContainText('Writes 3 formulas in row 5, such as =IF(CircBreaker=1,$B$2*(B3+B6)/2,0)')
  await dialog.getByTestId('circ-interest-apply').click()
  await expect(dialog).toBeHidden()

  await expect.poll(() => cellFormula(page, 'C5')).toBe('=IF(CircBreaker=1,$B$2*(C3+C6)/2,0)')
  expect(await page.evaluate(() => (window.__sheet!.getActiveWorkbook() as unknown as { getWorkbook(): { getCalculationSettings(): unknown } }).getWorkbook().getCalculationSettings())).toEqual({ iterativeCalculation: true, maxIterations: 100, maxChange: 0.001 })
  await expect(chip(page)).toHaveText(/^Circular: converged in \d+ it\.$/, { timeout: 20_000 })
  const i1 = closedForm(0.1, 1000, 60)
  const c1 = 1000 + 60 - i1
  const i2 = closedForm(0.1, c1, 50)
  await expect.poll(async () => Math.abs((await cellValue(page, 'B5') as number) - i1)).toBeLessThan(0.01)
  await expect.poll(async () => Math.abs((await cellValue(page, 'C5') as number) - i2)).toBeLessThan(0.01)
  expect(await cellValue(page, 'A8')).toBe('Circularity breaker (1 = on, 0 = off)')

  // The chip opens the panel: one loop of three periods, converged, with its cells as links.
  await chip(page).click()
  const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  await expect(panel.getByTestId('circ-summary')).toHaveText(/^Circular: converged in \d+ it\.$/)
  await expect(panel.getByTestId('circ-loop')).toHaveCount(1)
  await expect(panel.getByTestId('circ-loop')).toContainText('6 cells, 3 periods')
  await expect(panel.getByTestId('circ-loop-status')).toContainText('Converged in')
  await panel.getByRole('button', { name: 'C6', exact: true }).click()
  await expect.poll(() => page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getActiveSheet().getActiveRange()!.getA1Notation())).toBe('C6')

  // Break the loop: one click, interest 0, the closing balance is opening + flows.
  const breaker = panel.getByTestId('circ-breaker-switch')
  await expect(breaker).toHaveAttribute('aria-checked', 'true')
  await breaker.click()
  await expect(breaker).toHaveAttribute('aria-checked', 'false')
  await expectCell(page, 'B8', 0)
  await expectCell(page, 'B5', 0)
  await expectCell(page, 'D6', 1150)
  await expect(chip(page)).toHaveText('Circular: broken (CircBreaker = 0)')
  await expect(panel.getByTestId('circ-summary')).toHaveText('Circular: broken (CircBreaker = 0)')

  // One undo step reconnects it.
  await undo(page)
  await expectCell(page, 'B8', 1)
  await expect.poll(async () => Math.abs((await cellValue(page, 'B5') as number) - i1)).toBeLessThan(0.01)
  await expect(chip(page)).toHaveText(/^Circular: converged in \d+ it\.$/, { timeout: 20_000 })

  // The loop blows up (a rate of 300 %: each iteration overshoots by 1.5×): flagged, a break is
  // suggested, nothing is flipped until the user clicks.
  await setValues(page, 'B2', [[3]])
  await expect(chip(page)).toHaveText(/^Circular: diverging \(Δ [0-9.E+]+\) — break\?$/, { timeout: 20_000 })
  const alert = panel.getByTestId('circ-diverging')
  await expect(alert).toContainText('Model is diverging — break the circularity?')
  await expect(page.getByText(/Model is diverging — break the circularity\?/).first()).toBeVisible()
  await expect(panel.getByTestId('circ-loop-status')).toContainText('Diverging')
  expect(await cellValue(page, 'B8')).toBe(1)
  await alert.getByRole('button', { name: 'Break the loop (CircBreaker = 0)' }).click()
  await expectCell(page, 'B8', 0)
  await expectCell(page, 'C5', 0)
  await expectCell(page, 'D6', 1150)
  await expect(chip(page)).toHaveText('Circular: broken (CircBreaker = 0)')
  await expect(alert).toBeHidden()

  // A loop that does not read the breaker: the panel offers to add one instead.
  await setValues(page, 'H1', [['=2*H1+1']])
  await expect(chip(page)).toHaveText(/^Circular: diverging/, { timeout: 20_000 })
  await expect(panel.getByTestId('circ-loop')).toHaveCount(2)
  await expect(alert).toContainText('The diverging loop does not read CircBreaker.')
  await expect(alert.getByRole('button', { name: 'Add circuit breaker' })).toBeVisible()
})
