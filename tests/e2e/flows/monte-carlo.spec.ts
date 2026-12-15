import { activeSheetName, cellValues, expect, expectCell, ribbonMenu, select, sheetNames, test } from '../fixtures'

test('Monte Carlo on a DCF built by the DCF builder, 500 trials, writes a results sheet', async ({ app: page }) => {
  test.setTimeout(120_000)
  await ribbonMenu(page, 'Finance', 'finance.menu.build', 'DCF…')
  const builder = page.getByRole('dialog', { name: 'DCF Valuation' })
  await builder.getByLabel(/^Sensitivity grids/).uncheck()
  await builder.getByRole('button', { name: 'Build' }).click()
  await expect(builder).toBeHidden({ timeout: 30_000 })
  await expect.poll(() => activeSheetName(page)).toBe('DCF')
  // The default layout: drivers from row 31 (first forecast year in column C), value per share in B81.
  await expectCell(page, 'A31', 'Revenue growth (per period)')
  await expectCell(page, 'A81', 'Value per share')
  // The builder's formulas calculate after it writes them.
  await expect.poll(async () => typeof (await cellValues(page, 'B81:B81'))[0][0]).toBe('number')

  // First-year revenue growth and EBITDA margin are the uncertain inputs; value per share is the output.
  await select(page, 'C31:C32')
  await ribbonMenu(page, 'Data', 'sheet-whatif.menu', /^Monte Carlo/)
  const dialog = page.getByRole('dialog').filter({ hasText: 'Trials:' })
  await expect(dialog).toBeVisible()
  await dialog.getByRole('button', { name: 'Add', exact: true }).first().click()
  // Each input starts as Normal(value now, 10%).
  await expect(dialog.getByLabel('$C$31: distribution')).toHaveValue('normal')
  await expect(dialog.getByLabel('$C$32: distribution')).toBeVisible()
  await dialog.getByLabel('Add output cells:').fill('B81')
  await dialog.getByRole('button', { name: 'Add', exact: true }).last().click()
  await dialog.getByLabel('Trials:').fill('500')
  await dialog.getByLabel('Seed:').fill('42')
  const before = await sheetNames(page)
  await dialog.getByRole('button', { name: 'Run', exact: true }).click()

  await expect.poll(async () => (await sheetNames(page)).length, { timeout: 60_000 }).toBeGreaterThan(before.length)
  const results = (await sheetNames(page)).find((n) => !before.includes(n))!
  expect(results).toBe('Monte Carlo')
  // The results sheet: a summary of the run, then statistics of the output (value per share, named DCF_ValuePerShare).
  const grid = await cellValues(page, 'A1:D40', results)
  const row = (label: string) => grid.find((r) => r[0] === label)?.[1]
  expect(grid[1][0]).toMatch(/^500 trials, seed 42/)
  expect(row('Trials with a number')).toBe(500)
  expect(row('Trials with an error')).toBe(0)
  const base = row('Base value (now)') as number
  const mean = row('Mean') as number
  expect(base).toBeCloseTo((await cellValues(page, 'B81:B81', 'DCF'))[0][0] as number, 6)
  expect(Math.abs(mean - base) / base).toBeLessThan(0.1)
  expect(row('P5') as number).toBeLessThan(mean)
  expect(row('P95') as number).toBeGreaterThan(mean)
})
