import { expectCell, redo, ribbon, test, typeInCell, undo } from '../fixtures'

test('undo and redo step through edits, from the keyboard and the ribbon', async ({ app: page }) => {
  await typeInCell(page, 'A1', '10')
  await typeInCell(page, 'A2', '20')
  await typeInCell(page, 'A3', '=A1+A2')
  await expectCell(page, 'A3', 30)

  await typeInCell(page, 'A1', '15')
  await expectCell(page, 'A3', 35)

  await undo(page)
  await expectCell(page, 'A1', 10)
  await expectCell(page, 'A3', 30)

  await undo(page)
  await expectCell(page, 'A3', null)

  await redo(page)
  await expectCell(page, 'A3', 30)

  // The ribbon's Undo/Redo buttons do the same.
  await ribbon(page, 'Spreads', 'univer.command.undo')
  await expectCell(page, 'A3', null)
  await ribbon(page, 'Spreads', 'univer.command.redo')
  await expectCell(page, 'A3', 30)
  await ribbon(page, 'Spreads', 'univer.command.redo')
  await expectCell(page, 'A1', 15)
  await expectCell(page, 'A3', 35)
})
