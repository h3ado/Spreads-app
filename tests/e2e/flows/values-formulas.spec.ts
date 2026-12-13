import { cellFormula, expect, expectCell, test, typeInCell, typeRows } from '../fixtures'

test('typing values and formulas calculates results', async ({ app: page }) => {
  await typeRows(page, 'A1', [
    ['Item', 'Qty', 'Price'],
    ['Pens', 3, 1.5],
    ['Paper', 2, 4.25],
    ['Ink', 1, 12],
  ])
  await typeInCell(page, 'D2', '=B2*C2')
  await typeInCell(page, 'D3', '=B3*C3')
  await typeInCell(page, 'D4', '=B4*C4')
  await typeInCell(page, 'D5', '=SUM(D2:D4)')
  await typeInCell(page, 'E1', '=UPPER(A2)&"-"&LEN(A3)')
  await typeInCell(page, 'E2', '=IF(D5>20,"big","small")')
  await typeInCell(page, 'E3', '=XLOOKUP("Ink",A2:A4,C2:C4)')

  await expectCell(page, 'A2', 'Pens')
  await expectCell(page, 'B3', 2)
  await expectCell(page, 'D2', 4.5)
  await expectCell(page, 'D5', 25)
  await expectCell(page, 'E1', 'PENS-5')
  await expectCell(page, 'E2', 'big')
  await expectCell(page, 'E3', 12)
  expect(await cellFormula(page, 'D5')).toBe('=SUM(D2:D4)')

  // Changing an input recalculates its dependents.
  await typeInCell(page, 'B4', '2')
  await expectCell(page, 'D4', 24)
  await expectCell(page, 'D5', 37)

  // An error value shows as the error, not as an exception.
  await typeInCell(page, 'F1', '=1/0')
  await expectCell(page, 'F1', '#DIV/0!')
})
