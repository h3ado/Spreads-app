import type { Page } from '@playwright/test'
import { expect, ribbonMenu, sheetNames, test } from '../fixtures'

/** The values of the line labelled `label` (column A) on a sheet, columns B:H. */
async function line(page: Page, sheet: string, label: RegExp | string): Promise<unknown[]> {
  const source = typeof label === 'string' ? `^${label.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$` : label.source
  return page.evaluate(({ sheet, source }) => {
    const s = window.__sheet!.getActiveWorkbook()!.getSheetByName(sheet)!
    const labels = s.getRange('A1:A200').getValues().map((r) => String(r[0] ?? ''))
    const index = labels.findIndex((text) => new RegExp(source).test(text))
    if (index < 0) throw new Error(`no line ${source} on ${sheet}`)
    return s.getRange(`B${index + 1}:H${index + 1}`).getValues()[0]
  }, { sheet, source })
}

const modelChecks = async (page: Page) => [
  ...(await line(page, 'BS', /^Balance check/)),
  ...(await line(page, 'BS', /^Cash check/)).slice(1),
]

test('debt schedule linked into a three-statement model keeps it balanced; a waterfall gives the expected GP carry', async ({ app: page }) => {
  // The model.
  await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Three-Statement Model…')
  const model = page.getByRole('dialog', { name: 'Three-Statement Model' })
  await model.getByRole('button', { name: 'Build' }).click()
  await expect(model).toBeHidden()
  await expect.poll(() => modelChecks(page)).toEqual(Array(13).fill(0))

  // The debt schedule: a term loan and a revolver, linked into the model.
  await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Debt Schedule…')
  const debt = page.getByRole('dialog', { name: 'Debt Schedule' })
  await expect(debt).toBeVisible()
  await expect(debt.getByLabel('Link into')).toBeFocused()
  await debt.getByLabel('Link into').selectOption({ index: 1 })
  await expect(debt.locator('.msb-preview')).toContainText('linked into Three-statement model')
  await expect(debt.getByLabel('Opening balance').first()).toHaveValue('400')
  // A high minimum cash makes the revolver draw.
  await debt.getByLabel('Minimum cash', { exact: true }).fill('600')
  await debt.getByRole('button', { name: 'Build' }).click()
  await expect(debt).toBeHidden()
  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1', 'Assumptions', 'IS', 'BS', 'CF', 'Schedules', 'Debt'])
  await expect.poll(() => modelChecks(page)).toEqual(Array(13).fill(0))
  await expect.poll(async () => (await line(page, 'Debt', /^Debt check/)).slice(2)).toEqual(Array(5).fill(0))
  await expect.poll(async () => (await line(page, 'Debt', /^Cash check/)).slice(2)).toEqual(Array(5).fill(0))
  const drawn = (await line(page, 'Debt', 'Revolver drawn (to keep the minimum cash)')).slice(2) as number[]
  expect(Math.max(...drawn)).toBeGreaterThan(0)

  // The waterfall on a new sheet with the dialog's example: GP carry = 20% of the 700 profit.
  await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Distribution Waterfall…')
  const waterfall = page.getByRole('dialog', { name: 'Distribution Waterfall' })
  await expect(waterfall.locator('.msb-preview')).toContainText('New sheet Waterfall')
  await waterfall.getByRole('button', { name: 'Build' }).click()
  await expect(waterfall).toBeHidden()
  await expect.poll(() => sheetNames(page)).toContain('Waterfall')
  await expect.poll(async () => (await line(page, 'Waterfall', 'GP carried interest, all periods'))[0]).toBeCloseTo(140, 6)
  await expect.poll(async () => (await line(page, 'Waterfall', /^Check: LP \+ GP/)).slice(0, 6)).toEqual(Array(6).fill(0))
})
