import { cellFormula, expect, expectCell, focusGrid, redo, select, setValues, test, typeInCell, undo } from '../fixtures'

test('structured references: table formulas, calculated column fill, suggestions', async ({ app: page }) => {
  await setValues(page, 'A1', [
    ['Item', 'Qty', 'Price', 'Total'],
    ['Pens', 3, 1.5, null],
    ['Paper', 2, 4.25, null],
    ['Ink', 1, 12, null],
  ])
  // Insert a table over the range, as Insert › Table does.
  await page.evaluate(async () => {
    const api = window.__sheet as unknown as { executeCommand(id: string, params: unknown): Promise<boolean>; getActiveWorkbook(): { getId(): string; getActiveSheet(): { getSheetId(): string } } }
    const workbook = api.getActiveWorkbook()
    await api.executeCommand('sheet.command.add-table', { unitId: workbook.getId(), subUnitId: workbook.getActiveSheet().getSheetId(), range: { startRow: 0, endRow: 3, startColumn: 0, endColumn: 3 } })
  })
  await expect.poll(() => page.evaluate(() => (window as unknown as { __tables: { layout(): { tables: Array<{ name: string }> } } }).__tables.layout().tables.map((t) => t.name))).toEqual(['Table1'])

  // A formula typed into the empty column fills down the whole column.
  await typeInCell(page, 'D2', '=[@Qty]*[@Price]')
  await expectCell(page, 'D2', 4.5)
  await expectCell(page, 'D3', 8.5)
  await expectCell(page, 'D4', 12)
  expect(await cellFormula(page, 'D4')).toBe('=[@Qty]*[@Price]')
  // Ctrl/Cmd+Z once takes back the fill and keeps the typed cell, as in Excel; redo fills again.
  await undo(page)
  await expectCell(page, 'D3', null)
  await expectCell(page, 'D2', 4.5)
  await redo(page)
  await expectCell(page, 'D3', 8.5)

  // A formula outside the table over a column of it.
  await typeInCell(page, 'F1', '=SUM(Table1[Total])')
  await expectCell(page, 'F1', 25)
  await typeInCell(page, 'F2', '=Table1[[#Headers],[Price]]&ROWS(Table1[#All])')
  await expectCell(page, 'F2', 'Price4')
  await typeInCell(page, 'B4', '5')
  await expectCell(page, 'D4', 60)
  await expectCell(page, 'F1', 73)

  // Typing `Table1[` offers the columns and specials.
  await select(page, 'H1')
  await focusGrid(page)
  await page.keyboard.type('=SUM(Table1[')
  const list = page.locator('.sa-tableref')
  await expect(list).toBeVisible()
  await expect(list.getByRole('option')).toContainText(['Item', 'Qty', 'Price', 'Total', '#All'])
  await page.keyboard.type('To')
  await expect(list.getByRole('option').first()).toHaveText('Total')
  await page.keyboard.press('Enter')
  await expect(list).toBeHidden()
  await page.keyboard.type(')')
  await page.keyboard.press('Enter')
  expect(await cellFormula(page, 'H1')).toBe('=SUM(Table1[Total])')
  await expectCell(page, 'H1', 73)
})
