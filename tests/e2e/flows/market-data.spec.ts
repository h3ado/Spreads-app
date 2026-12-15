import { createProvider } from '../../../server/market/providers/fake.mjs'
import { expect, expectCell, ribbon, test, typeInCell } from '../fixtures'

/**
 * Finance › Market Data… and =FUNDAMENTAL with the e2e server's fake provider (MARKET_FAKE=1 in
 * playwright.config.ts): nothing leaves the machine.
 */
test('Market Data dialog: the fake provider\'s status, Test connection, and no key field', async ({ app: page }) => {
  await ribbon(page, 'Finance', 'finance.market-data')
  const dialog = page.getByRole('dialog', { name: 'Market Data' })
  await expect(dialog).toBeVisible()
  const table = dialog.getByRole('table', { name: 'Providers and status' })
  await expect(table.getByRole('row', { name: /Stocks and fundamentals/ })).toContainText('Fake (generated data, development only)')
  await expect(table.getByRole('row', { name: /Stocks and fundamentals/ })).toContainText('Configured')
  await expect(table.getByRole('row', { name: /Fundamentals/ })).toContainText('Available')
  await expect(table.getByRole('row', { name: /Last error/ })).toContainText('None')
  // The page never asks for a key: no text field at all.
  await expect(dialog.locator('input, textarea, [contenteditable=true]')).toHaveCount(0)
  await expect(dialog.getByText('.env.local').first()).toBeVisible()

  const before = Number((await table.getByRole('row', { name: /Calls today/ }).locator('td').innerText()).replace(/[^\d].*$/, ''))
  await dialog.getByRole('button', { name: 'Test connection' }).click()
  await expect(dialog.getByRole('status').filter({ hasText: 'Connection works' })).toContainText('stocks')
  await expect.poll(async () => Number((await table.getByRole('row', { name: /Calls today/ }).locator('td').innerText()).replace(/[^\d].*$/, ''))).toBeGreaterThan(before)

  await page.keyboard.press('Escape')
  await expect(dialog).toBeHidden()
})

test('=FUNDAMENTAL returns the fake provider\'s figures', async ({ app: page }) => {
  const fake = createProvider()
  const revenue = (await fake.fundamentals('MSFT', 'revenue', 'annual', null)).value
  const quarterEps = (await fake.fundamentals('MSFT', 'eps', 'quarter', null)).value
  await typeInCell(page, 'A1', '=FUNDAMENTAL("MSFT","revenue")')
  await typeInCell(page, 'A2', '=FUNDAMENTAL("MSFT","eps","quarter")')
  await typeInCell(page, 'A3', '=FUNDAMENTAL("MSFT","salary")')
  await expectCell(page, 'A1', revenue)
  await expectCell(page, 'A2', quarterEps)
  await expectCell(page, 'A3', '#VALUE!')
})
