import { expect, focusGrid, select, test } from '../fixtures'

/**
 * The Tutorial template (src/workbook/templates/tutorial.ts): the checks give hints for wrong
 * answers and "✓ Correct" for right ones, a drill done with the real keyboard passes, and the
 * Start sheet counts the ticks.
 */
test('Tutorial: hints, correct answers, a keyboard drill and the progress count', async ({ app: page }) => {
  await page.getByRole('button', { name: 'New from Template…' }).click()
  await page.getByRole('dialog', { name: 'New from Template' }).locator('.wb-card').filter({ has: page.locator('strong', { hasText: /^Tutorial/ }) }).click()
  await expect(page).toHaveTitle(/^Tutorial: functions and shortcuts – Spreads/)

  type Book = { getSheetByName(n: string): { activate(): void; getRange(a: string): { setValue(v: unknown): void; activate(): void; getValues(): unknown[][]; getCellData(): { f?: string } | null } } }
  const checks = (sheet: string, range: string) => page.evaluate(([s, r]) => (window as unknown as { __sheet: { getActiveWorkbook(): Book } }).__sheet.getActiveWorkbook().getSheetByName(s).getRange(r).getValues().flat(), [sheet, range])

  // Wrong answers get a hint: a typed number, a wrong formula, the wrong function.
  await page.evaluate(() => {
    const s = (window as unknown as { __sheet: { getActiveWorkbook(): Book } }).__sheet.getActiveWorkbook().getSheetByName('1 Formulas')
    s.getRange('C5').setValue(15.5)
    s.getRange('C6').setValue({ f: '=G6*4' })
    s.getRange('C7').setValue({ f: '=G5+G6+G7+G8+G9' })
  })
  await expect.poll(() => checks('1 Formulas', 'D5:D7')).toEqual(['✗ Start with = so it is a formula', '✗ Not yet. Hint: type =G6*5', '✗ Use SUM in your formula'])

  // Each lesson's hinted formula is a right answer.
  for (const [sheet, last] of [['1 Formulas', 13], ['2 Logic & Lookup', 12], ['3 Text & Dates', 13]] as const) {
    await page.evaluate(([name, end]) => {
      const s = (window as unknown as { __sheet: { getActiveWorkbook(): Book } }).__sheet.getActiveWorkbook().getSheetByName(name)
      for (let r = 5; r <= end; r++) {
        const hint = s.getRange(`D${r}`).getCellData()?.f?.match(/Hint: type (=.*?)"\)\)/)?.[1]
        if (hint) s.getRange(`C${r}`).setValue({ f: hint.replace(/""/g, '"') })
      }
    }, [sheet, last] as const)
    await expect.poll(() => checks(sheet, `D5:D${last}`)).toEqual(Array(last - 4).fill('✓ Correct'))
  }

  // Drill 1 with the real keys: select C5:C9 and fill down.
  await page.getByRole('tab', { name: '4 Shortcut Drills' }).click()
  // The Name Box selects the range and hands the keyboard back to the grid, as a user would.
  await select(page, 'C5:C9')
  await focusGrid(page)
  // The flows project runs as Desktop Chrome on Windows: Ctrl, not ⌘.
  await page.keyboard.press('Control+d')
  await expect.poll(() => checks('4 Shortcut Drills', 'G5')).toEqual(['✓ Correct'])

  // Start Here counts them: 9 + 8 + 9 lesson tasks and the one drill.
  await expect.poll(() => checks('Start Here', 'C11:C14')).toEqual([9, 8, 9, 1])
})
