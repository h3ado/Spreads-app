import type { Page } from '@playwright/test'
import { expect, ribbonMenu, sheetNames, test, typeInCell, undo } from '../fixtures'

/** The values of the line whose column-A label matches, columns B:H, on a sheet. */
async function line(page: Page, sheet: string, label: RegExp): Promise<{ row: number; values: unknown[] }> {
  return page.evaluate(({ sheet, source }) => {
    const s = window.__sheet!.getActiveWorkbook()!.getSheetByName(sheet)!
    const labels = s.getRange('A1:A200').getValues().map((r) => String(r[0] ?? ''))
    const index = labels.findIndex((text) => new RegExp(source).test(text))
    if (index < 0) throw new Error(`no line ${source} on ${sheet}`)
    return { row: index + 1, values: s.getRange(`B${index + 1}:T${index + 1}`).getValues()[0] }
  }, { sheet, source: label.source })
}

/** The macros of the buttons on a sheet (the "Audit this model" button). */
async function buttonMacros(page: Page, sheet: string): Promise<string[]> {
  return page.evaluate(async (sheet) => {
    const controller = await (window as unknown as { __objectsReady: () => Promise<{ objects(unitId?: string): Array<{ sheetId: string; spec: { type: string; macro?: string } }> } | null> }).__objectsReady()
    const workbook = window.__sheet!.getActiveWorkbook()!
    const sheetId = (workbook.getSheetByName(sheet) as unknown as { getSheetId(): string }).getSheetId()
    return (controller?.objects(workbook.getId()) ?? []).filter((o) => o.sheetId === sheetId && o.spec.type === 'control').map((o) => o.spec.macro ?? '')
  }, sheet)
}

test('DCF: build with defaults, value per share, sensitivity grid, change WACC, audit button, one undo step', async ({ app: page }) => {
  test.setTimeout(90_000)
  await ribbonMenu(page, 'Finance', 'finance.menu.build', 'DCF…')
  const dialog = page.getByRole('dialog', { name: 'DCF Valuation' })
  await expect(dialog).toBeVisible()
  await expect(dialog.getByLabel('Company name')).toBeFocused()
  await expect(dialog.locator('.msb-preview')).toContainText('WACC 8.56%')
  // Live validation: terminal growth above the WACC is refused.
  await dialog.getByLabel('Terminal growth (Gordon) (%)').fill('12')
  await expect(dialog.locator('.msb-preview')).toContainText('must be above terminal growth')
  await expect(dialog.getByRole('button', { name: 'Build' })).toBeDisabled()
  await dialog.getByLabel('Terminal growth (Gordon) (%)').fill('2.5')
  await dialog.getByRole('button', { name: 'Build' }).click()
  await expect(dialog).toBeHidden({ timeout: 30_000 })

  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1', 'DCF'])
  await expect.poll(async () => typeof (await line(page, 'DCF', /^Value per share$/)).values[0]).toBe('number')
  const before = (await line(page, 'DCF', /^Value per share$/)).values[0] as number
  expect(before).toBeGreaterThan(5)
  // The sensitivity grid is there, as numbers, its middle the base case.
  const grid = await line(page, 'DCF', /^Sensitivity: value per share, perpetuity growth/)
  const middle = await page.evaluate((row) => window.__sheet!.getActiveWorkbook()!.getSheetByName('DCF')!.getRange(`D${row + 5}`).getValue(), grid.row)
  expect(middle as number).toBeCloseTo(before, 6)
  // The Audit this model button runs Formulas › AI Review › Audit Model.
  await expect.poll(() => buttonMacros(page, 'DCF')).toEqual(['ai-assistant.audit-model'])

  // Raise the risk-free rate: WACC rises, value per share falls.
  const riskFree = await line(page, 'DCF', /^Risk-free rate$/)
  await typeInCell(page, `B${riskFree.row}`, '6%')
  await expect.poll(async () => (await line(page, 'DCF', /^Value per share$/)).values[0] as number).toBeLessThan(before)

  await undo(page)
  await expect.poll(async () => (await line(page, 'DCF', /^Value per share$/)).values[0]).toBe(before)
  await undo(page)
  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1'])
})

test('trading comps: build with defaults, median EV/EBITDA computed, n.m. left out', async ({ app: page }) => {
  await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Trading Comps…')
  const dialog = page.getByRole('dialog', { name: 'Trading Comps' })
  await expect(dialog).toBeVisible()
  await expect(dialog.getByLabel('Peer 1 company')).toHaveValue('Northwind Industrial')
  await dialog.getByRole('button', { name: 'Build' }).click()
  await expect(dialog).toBeHidden({ timeout: 30_000 })
  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1', 'Comps'])
  // Columns: P = EV / EBITDA LTM, Q = EV / EBITDA NTM (B:T read from column B, so index 14 and 15).
  await expect.poll(async () => typeof (await line(page, 'Comps', /^Median$/)).values[15]).toBe('number')
  const median = (await line(page, 'Comps', /^Median$/)).values[15] as number
  expect(median).toBeGreaterThan(5)
  expect(median).toBeLessThan(30)
  // Cedar Ridge's loss: P/E LTM is n.m.; five peers are counted for it.
  expect((await line(page, 'Comps', /^Cedar Ridge Group$/)).values[16]).toBe('n.m.')
  expect((await line(page, 'Comps', /^Peers counted$/)).values[16]).toBe(5)
  expect(typeof (await line(page, 'Comps', /^Median of the chosen methods$/)).values[8]).toBe('number')
})

test('LBO: build with defaults, IRR and MOIC shown, sources less uses 0', async ({ app: page }) => {
  test.setTimeout(90_000)
  await ribbonMenu(page, 'Finance', 'finance.menu.build', 'LBO…')
  const dialog = page.getByRole('dialog', { name: 'LBO Model' })
  await expect(dialog).toBeVisible()
  await expect(dialog.locator('.msb-preview')).toContainText('sponsor equity 326.0')
  await dialog.getByRole('button', { name: 'Build' }).click()
  await expect(dialog).toBeHidden({ timeout: 30_000 })
  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1', 'LBO'])
  await expect.poll(async () => typeof (await line(page, 'LBO', /^IRR \(XIRR/)).values[0]).toBe('number')
  const irr = (await line(page, 'LBO', /^IRR \(XIRR/)).values[0] as number
  const moic = (await line(page, 'LBO', /^MOIC/)).values[0] as number
  expect(irr).toBeGreaterThan(0.1)
  expect(irr).toBeLessThan(0.35)
  expect(moic).toBeGreaterThan(1.5)
  expect((await line(page, 'LBO', /^Check: sources less uses/)).values[0]).toBe(0)
  expect((await line(page, 'LBO', /^Debt never negative$/)).values[0]).toBeTruthy()
})
