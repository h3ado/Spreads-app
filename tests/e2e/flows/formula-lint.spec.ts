import type { Page } from '@playwright/test'
import { cellFormula, expect, expectCell, focusGrid, select, setValues, test } from '../fixtures'

const strip = (page: Page) => page.locator('.sa-lint')

/** Opens the cell editor on a cell and types, without committing. */
async function typeOpen(page: Page, ref: string, text: string): Promise<void> {
  await select(page, ref)
  await focusGrid(page)
  await page.keyboard.type(text)
}

test('formula lint: short range hint, Fix, approximate VLOOKUP, setting off', async ({ app: page }) => {
  // Row sums C2:C9 and column totals in row 10 for A and B.
  await setValues(page, 'A1', [
    ['Qty', 'Price', 'Total'],
    ...Array.from({ length: 8 }, (_, i) => [i + 1, (i + 1) * 10, `=SUM(A${i + 2}:B${i + 2})`]),
    ['=SUM(A2:A9)', '=SUM(B2:B9)', null],
  ])
  await expectCell(page, 'C9', 88)

  // A total one row short of its neighbours.
  await typeOpen(page, 'C10', '=SUM(C2:C8)')
  await expect(strip(page)).toBeVisible()
  await expect(strip(page)).toContainText('one row shorter')
  await expect(strip(page).getByRole('button', { name: 'Extend to C2:C9' })).toBeVisible()
  // The editor's text carries the wavy underline under the range.
  const underlined = await page.evaluate(() => (window as unknown as { __lint: { problems(): Array<{ start: number; end: number }> } }).__lint.problems().map((p) => [p.start, p.end]))
  expect(underlined).toContainEqual([5, 10])
  await page.screenshot({ path: 'test-results/formula-lint-hint.png' })

  await strip(page).getByRole('button', { name: 'Extend to C2:C9' }).click()
  await expect(strip(page)).toBeHidden()
  await page.keyboard.press('Enter')
  expect(await cellFormula(page, 'C10')).toBe('=SUM(C2:C9)')
  await expectCell(page, 'C10', 396)

  // Approximate VLOOKUP over an unsorted column.
  await setValues(page, 'E2', [['pear', 1], ['apple', 2], ['fig', 3]])
  await typeOpen(page, 'H2', '=VLOOKUP("fig",E2:F4,2)')
  await expect(strip(page)).toContainText('not sorted ascending')
  await strip(page).getByRole('button', { name: 'Exact match (FALSE)' }).click()
  await page.keyboard.press('Enter')
  expect(await cellFormula(page, 'H2')).toBe('=VLOOKUP("fig",E2:F4,2,FALSE)')
  await expectCell(page, 'H2', 3)

  // Ignore quiets the rule for this cell; Enter always commits.
  await typeOpen(page, 'H3', '=SUMM(1)')
  await expect(strip(page)).toContainText('no function called SUMM')
  await strip(page).getByRole('button', { name: 'Ignore' }).click()
  await expect(strip(page)).toBeHidden()
  await page.keyboard.press('Enter')
  expect(await cellFormula(page, 'H3')).toBe('=SUMM(1)')

  // Typing on after a hint shows keeps the caret where it was (the underline does not move it).
  await typeOpen(page, 'C10', '=SUM(C2:C8')
  await expect(strip(page)).toContainText('one row shorter')
  await page.keyboard.type(')*2')
  await expect(strip(page)).toContainText('one row shorter')
  await page.keyboard.press('Enter')
  expect(await cellFormula(page, 'C10')).toBe('=SUM(C2:C8)*2')

  // A rule switched off in Customise › Formulas stays quiet; the whole check can be turned off.
  const panel = page.getByRole('dialog', { name: 'Settings', exact: true })
  await page.getByRole('button', { name: 'Settings', exact: true }).click()
  await panel.getByRole('checkbox', { name: 'Approximate lookup on unsorted data' }).uncheck()
  await page.keyboard.press('Escape')
  await typeOpen(page, 'H4', '=VLOOKUP("fig",E2:F4,2)')
  await page.waitForTimeout(400)
  await expect(strip(page)).toBeHidden()
  await page.keyboard.press('Escape')

  await page.getByRole('button', { name: 'Settings', exact: true }).click()
  await panel.getByRole('switch', { name: 'Check formulas as I type' }).uncheck()
  await page.keyboard.press('Escape')
  await typeOpen(page, 'C10', '=SUM(C2:C7)')
  await page.waitForTimeout(400)
  await expect(strip(page)).toBeHidden()
  await page.keyboard.press('Escape')
})

test('formula lint: the formula bar shows the same hint', async ({ app: page }) => {
  await setValues(page, 'A1', [['=B1*$F$1'], ['=B2*$F$1'], ['=B3*$F$1']])
  await select(page, 'A4')
  const bar = page.locator('[data-u-comp="formula-bar"] canvas').first()
  await bar.click()
  await page.keyboard.type('=B4*F1')
  await expect(strip(page)).toContainText('anchored differently')
  const [barBox, stripBox] = await Promise.all([page.locator('[data-u-comp="formula-bar"]').boundingBox(), strip(page).boundingBox()])
  expect(stripBox!.y).toBeGreaterThanOrEqual(barBox!.y + barBox!.height - 1)
  await strip(page).getByRole('button', { name: 'Anchor as $F$1' }).click()
  await page.keyboard.press('Enter')
  expect(await cellFormula(page, 'A4')).toBe('=B4*$F$1')
})
