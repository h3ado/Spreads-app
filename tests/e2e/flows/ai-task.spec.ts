import { cellFormula, expect, focusGrid, select, sheetNames, test, waitForShortcuts } from '../fixtures'

/**
 * Task mode with the fake provider (AI_FAKE=1, server/fake-tasks.mjs, "revenue per unit" task):
 * the command palette opens "Run a task…", Claude plans, the plan is approved, each step's change
 * is approved, the self-check after step 2 finds #DIV/0! and a fix step is added and applied, the
 * report links the new sheet, and Undo task puts the workbook back as it was.
 */
test('AI task (fake provider): plan, approve, run the steps with a fix, then Undo task', async ({ app: page }) => {
  const before = await sheetNames(page)
  await select(page, 'A1')
  await waitForShortcuts(page)
  await focusGrid(page)
  await page.keyboard.press('Control+Shift+P')
  const palette = page.getByLabel('Command Palette')
  await palette.getByLabel('Search commands').fill('Run a task')
  await expect(palette.getByRole('option').first()).toContainText('Run a task')
  await palette.getByLabel('Search commands').press('Enter')

  const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  await expect(panel.locator('header')).toContainText('Assistant')
  const form = panel.locator('.ai-task-form')
  await expect(form).toBeVisible()
  await form.getByRole('button', { name: 'Revenue per unit' }).click()
  await expect(form.getByLabel('Task description')).toHaveValue(/revenue per unit/)
  await form.getByRole('button', { name: 'Plan the task' }).click()

  // The plan is shown for review; nothing has changed yet.
  const plan = panel.getByLabel('Proposed plan')
  await expect(plan).toBeVisible({ timeout: 30_000 })
  await expect(plan.getByLabel('Step title')).toHaveCount(3)
  await expect(plan.getByLabel('Step title').nth(1)).toHaveValue('Add revenue per unit')
  expect(await sheetNames(page)).toEqual(before)
  await plan.getByRole('button', { name: 'Run plan' }).click()

  // Approve each step's change as it comes: sample data, revenue per unit, the fix, the chart.
  const steps = panel.getByLabel('Task steps')
  const apply = panel.getByRole('button', { name: 'Apply all' })
  for (let i = 0; i < 4; i++) {
    await expect(apply).toHaveCount(1, { timeout: 30_000 })
    await apply.click()
    await expect(apply).toHaveCount(0, { timeout: 30_000 })
  }

  const report = panel.getByLabel('Task report')
  await expect(report).toBeVisible({ timeout: 30_000 })
  await expect(report).toContainText('Done: 4 of 4 steps applied')
  await expect(steps.getByText('Self-check found 1 new error cell (Units!D4 #DIV/0!)')).toBeVisible()
  await expect(steps.getByText('3. Fix: Guard revenue per unit against zero units')).toBeVisible()
  await expect.poll(() => sheetNames(page)).toEqual([...before, 'Units'])
  await expect.poll(() => page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getSheetByName('Units')!.getRange('D4').getFormula())).toBe('=IF(C4=0,0,B4/C4)')

  // The report's link shows the new sheet.
  await report.getByRole('button', { name: 'Sheet: Units' }).click()
  await expect.poll(() => page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getActiveSheet().getSheetName())).toBe('Units')
  expect(await cellFormula(page, 'D2')).toBe('=IF(C2=0,0,B2/C2)')

  // Undo task reverts every step, newest first.
  await panel.getByRole('button', { name: 'Undo task' }).click()
  await expect(panel.getByText(/Undid 4 steps, newest first/)).toBeVisible({ timeout: 15_000 })
  await expect.poll(() => sheetNames(page)).toEqual(before)
  await panel.getByRole('button', { name: 'End task' }).click()
  await expect(panel.getByLabel('Task steps')).toHaveCount(0)
})
