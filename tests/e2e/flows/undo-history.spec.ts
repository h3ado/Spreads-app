import { cellValues, expect, focusGrid, ribbon, test, typeInCell } from '../fixtures'

test('Undo History lists edits by address and jumps back and forward to a step', async ({ app: page }) => {
  for (const [i, ref] of ['A1', 'A2', 'A3', 'A4'].entries()) await typeInCell(page, ref, String(i + 1))
  await expect.poll(() => cellValues(page, 'A1:A4')).toEqual([[1], [2], [3], [4]])

  await ribbon(page, 'Collaborate', 'undo-history.open')
  const panel = page.getByRole('complementary', { name: 'Undo History' })
  await expect(panel).toBeVisible()
  const undoGroup = panel.getByRole('group', { name: 'Undo' })
  const redoGroup = panel.getByRole('group', { name: 'Redo' })
  const edits = undoGroup.getByRole('option', { name: /^Edit A\d/ })
  await expect(edits).toHaveCount(4)
  // Most recent first, each with its address and sheet.
  await expect(edits.first()).toContainText('Edit A4')
  await expect(edits.first()).toContainText('Sheet1')
  await expect(edits.last()).toContainText('Edit A1')
  await expect(panel.getByRole('option', { name: /Current state/ })).toHaveAttribute('aria-selected', 'true')

  // The second-oldest edit: only the first two remain.
  await undoGroup.getByRole('option', { name: /^Edit A2/ }).click()
  await expect.poll(() => cellValues(page, 'A1:A4')).toEqual([[1], [2], [null], [null]])
  await expect(redoGroup.getByRole('option')).toHaveCount(2)
  await expect(undoGroup.getByRole('option', { name: /^Edit A\d/ })).toHaveCount(2)

  // Redo up to the furthest entry.
  await redoGroup.getByRole('option', { name: /^Edit A4/ }).click()
  await expect.poll(() => cellValues(page, 'A1:A4')).toEqual([[1], [2], [3], [4]])
  await expect(redoGroup).toHaveCount(0)

  // Keyboard: arrow down twice from the current point and Enter → back to after Edit A3.
  const list = panel.getByRole('listbox', { name: 'Undo and redo steps' })
  await list.focus()
  await page.keyboard.press('ArrowDown')
  await page.keyboard.press('ArrowDown')
  await page.keyboard.press('Enter')
  await expect.poll(() => cellValues(page, 'A1:A4')).toEqual([[1], [2], [3], [null]])
  await expect(redoGroup.getByRole('option')).toHaveCount(1)

  // A new edit clears the stale redo entries.
  await typeInCell(page, 'B1', '9')
  await expect(redoGroup).toHaveCount(0)
  await expect(undoGroup.getByRole('option').first()).toContainText('Edit B1')

  // Ctrl+Alt+Z from the grid closes it again.
  await focusGrid(page)
  await page.keyboard.press('Control+Alt+z')
  await expect(panel).toBeHidden()
})
