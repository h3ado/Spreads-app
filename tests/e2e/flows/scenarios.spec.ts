import type { Page } from '@playwright/test'
import { cellValue, cellValues, dialog, expect, ribbon, ribbonCommand, ribbonTab, select, setValues, sheetNames, test, undo } from '../fixtures'

/**
 * Live scenarios (Finance › Scenarios): a small NPV model, a Base/Bull/Bear set over two inputs
 * made in the manager, inputs linked to the block, switching from the Finance tab's drop-down
 * (and undoing it), Compare, a tornado and a 5×5 sensitivity grid.
 */

const npv = (growth: number, discount: number) => {
  let total = 0
  for (let t = 1; t <= 5; t++) total += (100 * (1 + growth) ** (t - 1)) / (1 + discount) ** t
  return total
}

async function model(page: Page): Promise<void> {
  await setValues(page, 'A1', [['Growth rate', 0.05], ['Discount rate', 0.1], ['Cash flow', 100]])
  await setValues(page, 'A5', [1, 2, 3, 4, 5].map((t) => [`Year ${t}`, `=$B$3*(1+$B$1)^${t - 1}`]))
  await setValues(page, 'A10', [['NPV', '=NPV(B2,B5:B9)']])
  await expect.poll(() => cellValue(page, 'B10')).toBeCloseTo(npv(0.05, 0.1), 6)
}

const npvNow = (page: Page) => cellValue(page, 'B10', 'Sheet1') as Promise<number>

test('live scenarios: manager, linked inputs, switching from the Finance tab with undo, compare, tornado and a 5×5 grid', async ({ app: page }) => {
  test.setTimeout(180_000)
  await model(page)

  // ---- the manager: a set over the selected inputs
  await select(page, 'B1:B2')
  await ribbon(page, 'Finance', 'finance.scenarios.manager')
  const manager = dialog(page, 'Scenarios')
  await expect(manager.getByLabel('Input cells or names')).toHaveValue('B1:B2')
  await manager.getByRole('button', { name: 'Create scenario set' }).click()
  // Labels to the left name the inputs.
  await expect(manager.getByRole('rowheader', { name: 'Growth_rate' })).toBeVisible()
  await manager.getByLabel('Growth_rate, Bull').fill('0.08')
  await manager.getByLabel('Growth_rate, Bear').fill('0.02')
  await manager.getByLabel('Discount_rate, Bull').fill('9%')
  await manager.getByLabel('Discount_rate, Bear').fill('0.12')
  await manager.getByRole('button', { name: 'Save values' }).click()
  await expect(manager.getByLabel('Discount_rate, Bull')).toHaveValue('0.09')
  await manager.getByRole('button', { name: 'Insert inputs block' }).click()
  await expect(manager.getByText(/Inputs block on Scenario Inputs/)).toBeVisible()
  await manager.getByRole('button', { name: 'Link inputs', exact: true }).click()
  await expect(manager.getByText('2 of 2 inputs linked', { exact: false })).toBeVisible()
  await manager.getByRole('button', { name: 'Close' }).last().click()
  await expect(manager).toBeHidden()
  await expect.poll(() => cellValues(page, 'A3:E3', 'Scenario Inputs')).toEqual([['Input', 'Base', 'Bull', 'Bear', 'Live']])
  await expect.poll(() => page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getSheetByName('Sheet1')!.getRange('B1').getFormula())).toBe("='Scenario Inputs'!$E$4")

  // ---- switching from the Finance tab's drop-down is live, and one undo step
  await page.evaluate(() => {
    const wb = window.__sheet!.getActiveWorkbook()! as unknown as { setActiveSheet(sheet: unknown): void; getSheetByName(name: string): unknown }
    wb.setActiveSheet(wb.getSheetByName('Sheet1'))
  })
  await ribbonTab(page, 'Finance')
  const dropdown = ribbonCommand(page, 'finance.scenarios.select')
  await expect(dropdown).toContainText('Base')
  await dropdown.click()
  await page.getByText('Bull', { exact: true }).last().click()
  await expect.poll(() => npvNow(page)).toBeCloseTo(npv(0.08, 0.09), 6)
  await expect(dropdown).toContainText('Bull')
  await undo(page)
  await expect.poll(() => npvNow(page)).toBeCloseTo(npv(0.05, 0.1), 6)
  await expect(dropdown).toContainText('Base')

  // ---- Compare: one column per scenario, nothing switched
  await ribbon(page, 'Finance', 'finance.scenarios.compare')
  const compare = dialog(page, 'Compare Scenarios')
  await compare.getByLabel('Output cells or names').fill('Sheet1!B10')
  const before = await sheetNames(page)
  await compare.getByRole('button', { name: 'Create report' }).click()
  await expect(compare).toBeHidden()
  await expect.poll(async () => (await sheetNames(page)).length).toBe(before.length + 1)
  const report = await cellValues(page, 'A4:D5', 'Scenario Compare')
  expect(report[0]).toEqual(['Output', 'Base', 'Bull', 'Bear'])
  expect(report[1][2] as number).toBeCloseTo(npv(0.08, 0.09), 6)
  expect(report[1][3] as number).toBeCloseTo(npv(0.02, 0.12), 6)
  expect(await npvNow(page)).toBeCloseTo(npv(0.05, 0.1), 6)

  // ---- Tornado: a chart with bars sorted by swing
  await ribbon(page, 'Finance', 'finance.scenarios.tornado')
  const tornado = dialog(page, 'Tornado Chart')
  await tornado.getByLabel('Output cell or name').fill('Sheet1!B10')
  await tornado.getByLabel('Input cells or names').fill('Growth_rate, Discount_rate, Sheet1!B3')
  await tornado.getByRole('button', { name: 'Create' }).click()
  await expect(tornado).toBeHidden()
  await expect.poll(async () => (await cellValues(page, 'A5:A7', 'Tornado')).map((r) => r[0])).toEqual(['Cash flow (Sheet1!B3)', 'Discount_rate', 'Growth_rate'])
  const swings = (await cellValues(page, 'H5:H7', 'Tornado')).map((r) => r[0] as number)
  expect(swings[0]).toBeGreaterThan(swings[1])
  expect(swings[1]).toBeGreaterThan(swings[2])
  const charts = () => page.evaluate(() => {
    const charts = (window as unknown as { __charts?: { charts(unitId: string): Array<{ spec: { type: string; options: { overlap: number }; axes: { y: { crossesAt: number | null } } } }> } }).__charts
    return charts?.charts(window.__sheet!.getActiveWorkbook()!.getId()).map((c) => [c.spec.type, c.spec.options.overlap, c.spec.axes.y.crossesAt]) ?? null
  })
  await expect.poll(charts).toEqual([['bar', 100, 0]])
  await expect(page.locator('.sc-chart .sc-chart__plot canvas, .sc-chart .sc-chart__plot svg').first()).toBeVisible()

  // ---- a 5×5 grid in the background, with progress, written as values
  await ribbon(page, 'Finance', 'finance.scenarios.grid')
  const grid = dialog(page, 'Sensitivity Grid')
  await grid.getByLabel('Output cell or name').fill('Sheet1!B10')
  await expect(grid.getByLabel('Rows: input cell or name')).toHaveValue('Growth_rate')
  await expect(grid.getByLabel('Columns: input cell or name')).toHaveValue('Discount_rate')
  await grid.getByRole('button', { name: 'Calculate' }).click()
  await expect(grid.getByText(/Done: 5 × 5 values written/)).toBeVisible({ timeout: 60_000 })
  await expect(grid.getByRole('progressbar', { name: 'Grid calculation' })).toHaveAttribute('aria-valuenow', '100')
  const values = await cellValues(page, 'A4:F9', 'Sensitivity Grid')
  expect(values[0].slice(1)).toEqual([0.08, 0.09, 0.1, 0.11, 0.12])
  expect(values[3][3] as number).toBeCloseTo(npv(0.05, 0.1), 6)
  expect(values[1][1] as number).toBeCloseTo(npv(0.04, 0.08), 6)
  expect(String(await cellValue(page, 'A2', 'Sensitivity Grid'))).toMatch(/^Up to date/)
  await grid.getByRole('button', { name: 'Close' }).last().click()
  await expect(grid).toBeHidden()
})
