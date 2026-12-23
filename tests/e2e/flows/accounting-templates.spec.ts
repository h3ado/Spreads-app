import type { Page } from '@playwright/test'
import { expect, test } from '../fixtures'
import { expectTemplateClean } from './template-helpers'

/**
 * The accounting templates (src/workbook/templates/accounting.ts, gallery group Accounting)
 * open clean (see expectTemplateClean) and calculate what an independent sum says they should.
 * The expected numbers are worked out in tests/workbook/accounting-templates.test.ts.
 */

/** The calculated value of a cell of the open workbook. */
const value = (page: Page, sheet: string, cell: string): Promise<unknown> =>
  page.evaluate(([name, address]) => {
    type Api = { getActiveWorkbook(): { getSheetByName(name: string): { getRange(a1: string): { getValue(): unknown } } } }
    return (window as unknown as { __sheet: Api }).__sheet.getActiveWorkbook().getSheetByName(name).getRange(address).getValue()
  }, [sheet, cell])

const number = async (page: Page, sheet: string, cell: string): Promise<number> => Number(await value(page, sheet, cell))

// Room for a whole sheet in the pictures TEMPLATE_SHOTS asks for.
if (process.env.TEMPLATE_SHOTS) test.use({ viewport: { width: 2500, height: 2250 } })

test.beforeEach(({ app: page }) => {
  test.setTimeout(180_000)
  page.on('dialog', (dialog) => void dialog.accept())
})

test('accounting templates open clean: ledger, statements, bank reconciliation', async ({ app: page }) => {
  await expectTemplateClean(page, 'General ledger and trial balance')
  expect(await value(page, 'Journal', 'G4')).toBe('✓ Balanced')
  expect(await number(page, 'Ledger', 'F4')).toBe(39485)
  expect(await value(page, 'Trial balance', 'D4')).toBe('✓ They agree')
  expect(await number(page, 'Trial balance', 'H14')).toBe(5275)

  await expectTemplateClean(page, 'Financial statements')
  expect(await number(page, 'Income statement', 'B23')).toBe(197250)
  expect(await number(page, 'Balance sheet', 'B18')).toBe(914250)
  expect(await value(page, 'Balance sheet', 'B35')).toBe('✓ Yes')
  expect(await number(page, 'Cash flow statement', 'B26')).toBe(69250)
  expect(await value(page, 'Cash flow statement', 'B31')).toBe('✓ Yes')

  await expectTemplateClean(page, 'Bank reconciliation')
  expect(await number(page, 'Reconciliation', 'B11')).toBeCloseTo(21357.6, 6)
  expect(await number(page, 'Reconciliation', 'B21')).toBeCloseTo(21357.6, 6)
  expect(await number(page, 'Reconciliation', 'B5')).toBe(0)
})

test('accounting templates open clean: receivables, payables, depreciation, payroll', async ({ app: page }) => {
  await expectTemplateClean(page, 'Accounts receivable aging')
  expect(await number(page, 'Aging', 'G4')).toBe(52485)
  expect(await number(page, 'Aging', 'G5')).toBe(20215)
  expect(await number(page, 'Aging', 'G7')).toBeCloseTo(2076.7, 6)

  await expectTemplateClean(page, 'Accounts payable schedule')
  expect(await number(page, 'Schedule', 'F4')).toBeCloseTo(14481.4, 6)
  expect(await number(page, 'Schedule', 'J7')).toBeCloseTo(18745.9, 6)
  expect(await number(page, 'Schedule', 'J9')).toBeCloseTo(177, 6)

  await expectTemplateClean(page, 'Depreciation schedule')
  expect(await number(page, 'Schedule', 'I4')).toBeCloseTo(6400, 6)
  expect(await number(page, 'Schedule', 'I5')).toBeCloseTo(25600, 6)
  expect(await number(page, 'Schedule', 'J25')).toBeCloseTo(5000, 6)

  await expectTemplateClean(page, 'Payroll register')
  expect(await number(page, 'Register', 'M10')).toBeCloseTo(3419.2, 6)
  expect(await number(page, 'Payslip', 'D20')).toBeCloseTo(await number(page, 'Register', 'M15'), 9)
})

test('accounting templates open clean: sales tax, petty cash, job costing', async ({ app: page }) => {
  await expectTemplateClean(page, 'Sales tax and VAT return')
  expect(await number(page, 'Return', 'C13')).toBeCloseTo(3223, 6)
  expect(await number(page, 'Return', 'E30')).toBeCloseTo(-1152, 6)

  await expectTemplateClean(page, 'Petty cash book')
  expect(await number(page, 'Petty cash', 'G4')).toBeCloseTo(200.36, 6)
  expect(await value(page, 'Cash count', 'G7')).toBe('✓ Agrees')
  expect(await number(page, 'Cash count', 'G10')).toBeCloseTo(99.64, 6)

  await expectTemplateClean(page, 'Job costing')
  expect(await number(page, 'Summary', 'H4')).toBe(67930)
  expect(await value(page, 'Summary', 'P14')).toBe('Over budget')
  expect(await number(page, 'Summary', 'O13')).toBe(6664)
})
