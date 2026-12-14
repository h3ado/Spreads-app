import { activeRange, cellFormula, expect, expectCell, focusGrid, ribbon, select, setValues, test, undo, waitForShortcuts } from '../fixtures'

/**
 * Model review with the fake provider (AI_FAKE=1, server/fake-review.mjs) on a small P&L:
 * "Explain this number" on the total shows a walk-through whose cell references are links
 * (clicking one selects the cell; a reference the app did not send stays text), then
 * "Audit this model" runs the five checks, lists the findings, proposes one fix that is
 * approved and applied as one undo step named in Undo History.
 */
test('AI review (fake provider): explain the total with cell links, then audit and apply the fix as one undo step', async ({ app: page }) => {
  await setValues(page, 'A1', [
    ['Revenue', 100, 120, 130],
    ['Cost', 60, 70, 80],
    ['Profit', '=B1-B2', 45, '=D1-D2'],
    ['Total profit', '=SUM(B3:D3)'],
    ['Tax rate', 0.2],
    ['Margin', '=B4*0.25'],
  ])
  await expectCell(page, 'B4', 135)
  await select(page, 'B4')
  await waitForShortcuts(page)

  // Explain this number (Formulas › AI Review).
  await ribbon(page, 'Formulas', 'ai-assistant.explain-number')
  const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  await expect(panel.locator('header')).toContainText('Assistant')
  await expect(panel.getByText('Explain this number: Sheet1!B4')).toBeVisible()
  const answer = panel.locator('.ai-msg--assistant').last()
  await expect(answer).toContainText('It ultimately depends on the inputs', { timeout: 30_000 })
  await expect(answer.getByRole('button', { name: 'Sheet1!B4', exact: true }).first()).toBeVisible()
  // A reference the payload did not hold is plain text, not a link.
  await expect(answer).toContainText('Sheet1!Z999')
  await expect(answer.getByRole('button', { name: 'Sheet1!Z999' })).toHaveCount(0)
  await answer.getByRole('button', { name: 'Sheet1!C3', exact: true }).first().click()
  await expect.poll(() => activeRange(page)).toBe('C3')

  // Audit this model, from the command palette (also on Formulas › AI Review).
  await focusGrid(page)
  await page.keyboard.press('Control+Shift+P')
  const palette = page.getByLabel('Command Palette')
  await palette.getByLabel('Search commands').fill('Audit this model')
  await expect(palette.getByRole('option').first()).toContainText(/Audit (this )?model/i)
  await palette.getByLabel('Search commands').press('Enter')
  await expect(panel.locator('.ai-msg--user', { hasText: 'Audit this model' })).toBeVisible()
  await expect(panel.getByLabel('Checks run').getByRole('listitem')).toHaveCount(5, { timeout: 30_000 })
  const apply = panel.getByRole('button', { name: 'Apply all' })
  await expect(apply).toHaveCount(1, { timeout: 30_000 })
  // Nothing changes before approval.
  expect(await cellFormula(page, 'C3')).toBe('')
  await apply.click()

  const report = panel.getByLabel('Audit report')
  await expect(report).toBeVisible({ timeout: 30_000 })
  await expect(report.getByLabel('Findings').getByRole('listitem')).toHaveCount(3)
  await expect(report).toContainText('Typed number in a row of formulas')
  await expect(report).toContainText('1 fix applied')
  await expect.poll(() => cellFormula(page, 'C3')).toBe('=C1-C2')
  await expectCell(page, 'B4', 140)

  // The finding's cell is a link.
  await select(page, 'A1')
  await report.getByRole('button', { name: 'Sheet1!C3', exact: true }).first().click()
  await expect.poll(() => activeRange(page)).toBe('C3')

  // The fix is one undo step, named in Undo History.
  const rows = await page.evaluate(() => (window as unknown as { __undoHistory: { rows(): Promise<Array<{ kind: string; label: string }>> } }).__undoHistory.rows())
  expect(rows.filter((r) => r.kind === 'undo')[0].label).toMatch(/^AI audit fix 1: Fix Sheet1!C3/)
  await undo(page)
  await expectCell(page, 'C3', 45)
  expect(await cellFormula(page, 'C3')).toBe('')
  await expectCell(page, 'B4', 135)
})
