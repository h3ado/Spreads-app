import { activeSheetName, cellValues, expect, expectCell, ribbonMenu, select, sheetNames, test } from '../fixtures'

test('Monte Carlo on the DCF template with 500 trials writes a results sheet', async ({ app: page }) => {
  test.setTimeout(120_000)
  await ribbonMenu(page, 'Finance', 'finance.menu.templates', 'DCF valuation')
  await expect(page.locator('.app-bar__name')).toHaveText(/DCF/)
  await expect.poll(() => activeSheetName(page)).toBe('DCF')
  await expectCell(page, 'B56', 'Value per share')
  const base = (await cellValues(page, 'C56:C56'))[0][0] as number
  expect(typeof base).toBe('number')

  // Revenue growth and EBITDA margin are the uncertain inputs; value per share is the output.
  await select(page, 'C6:C7')
  await ribbonMenu(page, 'Data', 'sheet-whatif.menu', /^Monte Carlo/)
  const dialog = page.getByRole('dialog').filter({ hasText: 'Trials:' })
  await expect(dialog).toBeVisible()
  await dialog.getByRole('button', { name: 'Add', exact: true }).first().click()
  // Each input starts as Normal(value now, 10%); the template's names label them.
  await expect(dialog.getByLabel('$C$6: distribution')).toHaveValue('normal')
  await expect(dialog.getByLabel('$C$7: distribution')).toBeVisible()
  await expect(dialog.getByText('RevenueGrowth', { exact: true })).toBeVisible()
  await dialog.getByLabel('Add output cells:').fill('C56')
  await dialog.getByRole('button', { name: 'Add', exact: true }).last().click()
  await dialog.getByLabel('Trials:').fill('500')
  await dialog.getByLabel('Seed:').fill('42')
  const before = await sheetNames(page)
  await dialog.getByRole('button', { name: 'Run', exact: true }).click()

  await expect.poll(async () => (await sheetNames(page)).length, { timeout: 60_000 }).toBeGreaterThan(before.length)
  const results = (await sheetNames(page)).find((n) => !before.includes(n))!
  expect(results).toMatch(/Monte Carlo|Risk|Simulation/i)
  // The results sheet reports the trial count and summary statistics of the output.
  const grid = await cellValues(page, 'A1:H30', results)
  const text = JSON.stringify(grid)
  expect(text).toContain('500')
  expect(text).toMatch(/Mean/i)
})
