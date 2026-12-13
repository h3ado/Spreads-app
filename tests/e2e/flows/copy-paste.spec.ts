import { cellFormula, cellValues, expect, expectCell, focusGrid, select, setValues, test } from '../fixtures'

test('copy and paste within the grid moves values and adjusts formulas', async ({ app: page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write'])
  await setValues(page, 'A1', [
    [1, 2, '=A1+B1'],
    [3, 4, '=A2+B2'],
  ])
  await expectCell(page, 'C2', 7)

  await select(page, 'A1:C2')
  await focusGrid(page)
  await page.keyboard.press('Control+c')
  await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toContain('1\t2')

  await select(page, 'E5')
  await focusGrid(page)
  // Paste is the browser's own paste event (Cmd+V on macOS, Ctrl+V elsewhere).
  await page.keyboard.press('ControlOrMeta+v')

  await expect.poll(() => cellValues(page, 'E5:G6')).toEqual([
    [1, 2, 3],
    [3, 4, 7],
  ])
  // Relative references follow the paste.
  expect(await cellFormula(page, 'G6')).toBe('=E6+F6')

  // Cut and paste moves the block.
  await select(page, 'E5:F5')
  await focusGrid(page)
  await page.keyboard.press('Control+x')
  await select(page, 'E10')
  await focusGrid(page)
  await page.keyboard.press('ControlOrMeta+v')
  await expect.poll(() => cellValues(page, 'E10:F10')).toEqual([[1, 2]])
  await expectCell(page, 'E5', null)
})
