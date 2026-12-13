import { cellFormula, cellPoint, expect, expectCell, ribbon, select, test, typeInCell, undo } from '../fixtures'

/** Clicks the linked-data icon at the left of a cell. */
async function clickIcon(page: import('@playwright/test').Page, ref: string): Promise<void> {
  const centre = await cellPoint(page, ref)
  const right = await cellPoint(page, ref, 'right')
  // `right` is 9px inside the right edge; the cell's left edge is as far left of the centre as the right edge is right of it.
  const left = centre.x - (right.x + 9 - centre.x)
  await page.mouse.click(left + 9, centre.y)
}

test('Geography: convert, read fields with dot syntax, open the card and insert a field', async ({ app: page }) => {
  await typeInCell(page, 'A1', 'France')
  await typeInCell(page, 'A2', 'Japan')
  await typeInCell(page, 'A3', 'USA')
  await select(page, 'A1:A3')
  await ribbon(page, 'Data', 'linked.convert-geography')
  // "USA" becomes the country's name; the cells stay plain text for everything else.
  await expectCell(page, 'A3', 'United States')

  await typeInCell(page, 'C1', '=A1.Capital')
  await typeInCell(page, 'C2', '=A2.[Capital/Major City]')
  await typeInCell(page, 'C3', '=FIELDVALUE(A3,"Currency code")')
  await expectCell(page, 'C1', 'Paris')
  await expectCell(page, 'C2', 'Tokyo')
  await expectCell(page, 'C3', 'USD')
  expect(await cellFormula(page, 'C1')).toBe('=A1.Capital')

  // The card opens from the icon and lists the fields; Insert writes =A1.Field to the right.
  await select(page, 'E5')
  await clickIcon(page, 'A1')
  const card = page.locator('[data-linked-card]')
  await expect(card).toBeVisible()
  await expect(card).toContainText('France')
  await expect(card).toContainText('Paris')
  await card.getByRole('button', { name: 'Insert Population' }).click()
  await expect(card).toContainText('Inserted Population → B1')
  expect(await cellFormula(page, 'B1')).toBe('=A1.Population')
  await expectCell(page, 'B1', 68200000)
  await page.keyboard.press('Escape')
  await expect(card).toBeHidden()

  // Inserting a row above keeps formulas and links on their cells.
  await page.evaluate(() => (window.__sheet!.getActiveWorkbook()!.getActiveSheet() as unknown as { insertRowBefore(row: number): void }).insertRowBefore(0))
  expect(await cellFormula(page, 'C2')).toBe('=A2.Capital')
  await expectCell(page, 'C2', 'Paris')
  await undo(page)
  await expectCell(page, 'C1', 'Paris')
})

test('Stocks with the fake market-data provider, and text that needs the Data Selector', async ({ app: page }) => {
  await typeInCell(page, 'A1', 'Microsoft')
  await typeInCell(page, 'A2', 'Alphabet')
  await select(page, 'A1:A2')
  await ribbon(page, 'Data', 'linked.convert-stocks')
  await expectCell(page, 'A1', 'Microsoft Corp (XNAS:MSFT)')
  await typeInCell(page, 'B1', '=IF(A1.Price>0,"priced","none")')
  await expectCell(page, 'B1', 'priced')

  // "Alphabet" matches two share classes: the Data Selector asks.
  const selector = page.locator('[data-linked-selector]')
  await expect(selector).toBeVisible()
  await expect(selector).toContainText('Alphabet Inc Class A')
  await selector.locator('li', { hasText: 'Alphabet Inc Class C' }).getByRole('button', { name: 'Select' }).click()
  await expectCell(page, 'A2', 'Alphabet Inc Class C (XNAS:GOOG)')
  await typeInCell(page, 'B2', '=A2.[Ticker symbol]')
  await expectCell(page, 'B2', 'GOOG')
})
