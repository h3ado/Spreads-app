import { cellValues, expect, focusGrid, setValues, test, typeInCell, waitForShortcuts } from '../fixtures'

test('Flash Fill shows a preview after one example and Ctrl/Cmd+E fills the column', async ({ app: page }) => {
  await setValues(page, 'A1', [['Full name'], ['Ada Lovelace'], ['Alan Turing'], ['Grace Hopper'], ['Edsger Dijkstra']])
  await setValues(page, 'B1', [['First']])
  await waitForShortcuts(page)

  // Typing the first example brings up the ghost preview and its bar.
  await typeInCell(page, 'B2', 'Ada')
  const bar = page.getByRole('group', { name: 'Flash Fill suggestion' })
  await expect(bar).toBeVisible()
  await expect(bar).toContainText('Flash Fill: 3 cells')
  // Nothing is written until the preview is applied.
  expect(await cellValues(page, 'B3:B5')).toEqual([[null], [null], [null]])

  await focusGrid(page)
  await page.keyboard.press('Control+e')
  await expect(bar).toBeHidden()
  await expect.poll(() => cellValues(page, 'B2:B5')).toEqual([['Ada'], ['Alan'], ['Grace'], ['Edsger']])
})
