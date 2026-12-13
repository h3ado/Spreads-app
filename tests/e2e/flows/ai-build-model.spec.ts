import { clickCell, expect, ribbonMenu, sheetNames, test, undo } from '../fixtures'

test('AI panel (fake provider): build a model, Apply all, then one undo removes it', async ({ app: page }) => {
  const before = await sheetNames(page)
  await ribbonMenu(page, 'Start', 'ai-assistant.actions', /^Build a model/)
  const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  await expect(panel.locator('header')).toContainText('Assistant')
  // The dev server runs with AI_FAKE=1: the panel says so and answers from a script.
  const form = panel.locator('.ai-build')
  await expect(form).toBeVisible()
  await form.locator('textarea').fill('A five-year unit sales forecast with price, cost and growth inputs')
  await form.getByRole('button', { name: 'Plan and build' }).click()

  const apply = panel.getByRole('button', { name: 'Apply all' })
  await expect(apply).toBeVisible({ timeout: 30_000 })
  await apply.click()

  await expect.poll(() => sheetNames(page), { timeout: 30_000 }).toEqual(expect.arrayContaining(['Assumptions', 'Forecast']))
  const after = await sheetNames(page)
  expect(after.length).toBeGreaterThan(before.length)
  // Wait for the assistant to finish its turn (its action buttons are disabled while it works).
  await expect(panel.getByRole('button', { name: 'Apply all' })).toHaveCount(0)
  await expect(panel.getByRole('button', { name: 'Explain workbook' })).toBeEnabled({ timeout: 30_000 })

  // Back in the grid, one Ctrl/Cmd+Z takes the whole build away.
  await clickCell(page, 'H20')
  await undo(page)
  await expect.poll(() => sheetNames(page)).toEqual(before)
})
