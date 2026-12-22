import type { Page } from '@playwright/test'
import { expect, test } from '../fixtures'
import { expectTemplateClean } from './template-helpers'

/**
 * The corporate finance templates (src/workbook/templates/corporate.ts, gallery group Finance)
 * open clean (see expectTemplateClean) and calculate what an independent sum says they should.
 * The expected numbers are worked out in tests/workbook/corporate-templates.test.ts.
 */

/** The calculated value of a cell of the open workbook. */
const value = (page: Page, sheet: string, cell: string): Promise<unknown> =>
  page.evaluate(([name, address]) => {
    type Api = { getActiveWorkbook(): { getSheetByName(name: string): { getRange(a1: string): { getValue(): unknown } } } }
    return (window as unknown as { __sheet: Api }).__sheet.getActiveWorkbook().getSheetByName(name).getRange(address).getValue()
  }, [sheet, cell])

const number = async (page: Page, sheet: string, cell: string): Promise<number> => Number(await value(page, sheet, cell))

test.beforeEach(({ app: page }) => {
  test.setTimeout(180_000)
  page.on('dialog', (dialog) => void dialog.accept())
})

test('corporate finance templates open clean: appraisal, cost of capital, budget, cash', async ({ app: page }) => {
  await expectTemplateClean(page, 'Project appraisal (NPV and IRR)')
  expect(await number(page, 'Appraisal', 'F4')).toBeCloseTo(152227.31, 1)
  expect(await number(page, 'Appraisal', 'F5')).toBeCloseTo(0.147993, 5)
  expect(await number(page, 'Appraisal', 'F7')).toBeCloseTo(5.2121, 3)
  expect(await number(page, 'Appraisal', 'F8')).toBeCloseTo(7.3039, 3)
  expect(String(await value(page, 'Appraisal', 'B14'))).toMatch(/^Worth doing/)

  await expectTemplateClean(page, 'Cost of capital (WACC)')
  expect(await number(page, 'WACC', 'F4')).toBeCloseTo(0.1105, 9)
  expect(await number(page, 'WACC', 'F8')).toBeCloseTo(0.094125, 9)
  expect(await value(page, 'WACC', 'G9')).toBe('✓ they agree')
  expect(await number(page, 'WACC', 'E23')).toBeCloseTo(1.12245, 4)

  await expectTemplateClean(page, 'Budget against actual')
  expect(await value(page, 'Variance', 'B4')).toBe('Aug 2026')
  expect(await number(page, 'Variance', 'G5')).toBe(271800)
  expect(await number(page, 'Variance', 'G6')).toBe(16100)
  expect(await value(page, 'Variance', 'H6')).toBe('Favourable')
  expect(await value(page, 'Variance', 'G7')).toBe('Materials')

  await expectTemplateClean(page, '13-week cash forecast')
  expect(await number(page, 'Cash forecast', 'G4')).toBe(42000)
  expect(await value(page, 'Cash forecast', 'G5')).toBe('23 Feb')
  expect(await number(page, 'Cash forecast', 'G6')).toBe(0)
  expect(await number(page, 'Cash forecast', 'L6')).toBe(56000)
})

test('corporate finance templates open clean: ratios, subscriptions, cap table, debt', async ({ app: page }) => {
  await expectTemplateClean(page, 'Financial ratio analysis')
  expect(await number(page, 'Ratios', 'D6')).toBeCloseTo(2040 / 840, 9)
  expect(await number(page, 'Ratios', 'D18')).toBeCloseTo(511 / 2390, 9)
  expect(await number(page, 'Ratios', 'D25')).toBeCloseTo(740 / 5400 * 365 + 610 / 3130 * 365 - 520 / 3130 * 365, 6)
  expect(await value(page, 'Ratios', 'M9')).toBe('✓')
  expect(await value(page, 'Statements', 'D30')).toBe('✓')

  await expectTemplateClean(page, 'Subscription business metrics')
  expect(await number(page, 'Metrics', 'I4')).toBe(2345640)
  expect(await number(page, 'Metrics', 'O11')).toBeCloseTo(150 * 0.8 / (11 / 400), 6)
  expect(await number(page, 'Metrics', 'I7')).toBeCloseTo(3.8649, 3)
  expect(await number(page, 'Metrics', 'O4')).toBeCloseTo(753500 / 42000, 6)

  await expectTemplateClean(page, 'Cap table and funding rounds')
  expect(await number(page, 'Cap table', 'D10')).toBe(17016806)
  expect(await number(page, 'Cap table', 'D11')).toBeCloseTo(20000000 / 17016806, 9)
  expect(await number(page, 'Cap table', 'M19')).toBeCloseTo(4000000 / 17016806, 9)
  expect(await value(page, 'Cap table', 'M31')).toBe('✓')

  await expectTemplateClean(page, 'Debt schedule and covenants')
  expect(await number(page, 'Debt', 'N4')).toBe(1150000)
  expect(await value(page, 'Debt', 'N5')).toBe('Year 7')
  expect(await number(page, 'Debt', 'D29')).toBeCloseTo(449000 / 326800, 9)
  expect(await number(page, 'Debt', 'N6')).toBeCloseTo(585000 / 428000 / 1.2 - 1, 9)
  expect(await value(page, 'Debt', 'N7')).toBe('DSCR, Year 7')
})

test('corporate finance templates open clean: merger, lease or buy, working capital, forecast', async ({ app: page }) => {
  await expectTemplateClean(page, 'Merger model (accretion and dilution)')
  expect(await number(page, 'Merger', 'F4')).toBeCloseTo(707.625 / 220.8, 9)
  expect(await number(page, 'Merger', 'F5')).toBeCloseTo(707.625 / 220.8 / 3 - 1, 9)
  expect(await number(page, 'Merger', 'K8')).toBeCloseTo(707.625 / 220.8 / 3 - 1, 9)
  expect(await number(page, 'Merger', 'F17')).toBeCloseTo(19.7, 6)

  await expectTemplateClean(page, 'Lease or buy')
  expect(await number(page, 'Lease or buy', 'G4')).toBeCloseTo(96063.77, 1)
  expect(await number(page, 'Lease or buy', 'G5')).toBeCloseTo(103004.9, 1)
  expect(String(await value(page, 'Lease or buy', 'D7'))).toBe('Buying is cheaper than leasing by 6,941 in today\'s money')

  await expectTemplateClean(page, 'Working capital and cash cycle')
  const [revenue, cost, receivables, inventory, payables] = await Promise.all(['B5', 'B6', 'B7', 'B8', 'B9'].map((cell) => number(page, 'Working capital', cell)))
  expect(await number(page, 'Working capital', 'B15')).toBeCloseTo(receivables / revenue * 365 + inventory / cost * 365 - payables / cost * 365, 6)
  expect(await number(page, 'Working capital', 'C15')).toBeCloseTo(680 / 4750 * 365 + 580 / 2800 * 365 - 470 / 2800 * 365, 6)

  await expectTemplateClean(page, 'Revenue forecast')
  const [level, slope, index, extra] = await Promise.all(['H8', 'H9', 'N11', 'C5'].map((cell) => number(page, 'Forecast', cell)))
  expect(await number(page, 'Forecast', 'C36')).toBeCloseTo((level + slope * 25) * index * (1 + extra), 4)
  expect(await number(page, 'Forecast', 'H7')).toBeGreaterThan(0.9)
  expect(await number(page, 'Forecast', 'H4')).toBeCloseTo(7243499.96, 0)
})
