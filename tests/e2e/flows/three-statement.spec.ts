import type { Page } from '@playwright/test'
import { expect, ribbonMenu, sheetNames, test, typeInCell, undo } from '../fixtures'

/** The values of the line labelled `label` (column A) on a sheet, periods B:H. */
async function line(page: Page, sheet: string, label: RegExp | string): Promise<{ row: number; values: unknown[] }> {
  const source = typeof label === 'string' ? `^${label.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$` : label.source
  return page.evaluate(({ sheet, source }) => {
    const s = window.__sheet!.getActiveWorkbook()!.getSheetByName(sheet)!
    const labels = s.getRange('A1:A120').getValues().map((r) => String(r[0] ?? ''))
    const index = labels.findIndex((text) => new RegExp(source).test(text))
    if (index < 0) throw new Error(`no line ${source} on ${sheet}`)
    return { row: index + 1, values: s.getRange(`B${index + 1}:H${index + 1}`).getValues()[0] }
  }, { sheet, source })
}

const checks = async (page: Page) => [
  ...(await line(page, 'BS', /^Balance check/)).values,
  ...(await line(page, 'BS', /^Cash check/)).values.slice(1),
]

test('three-statement model: build from the ribbon with defaults, checks 0, change revenue growth, undo', async ({ app: page }) => {
  await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Three-Statement Model…')
  const dialog = page.getByRole('dialog', { name: 'Three-Statement Model' })
  await expect(dialog).toBeVisible()
  await expect(dialog.getByLabel('Company name')).toBeFocused()
  await expect(dialog.locator('.msb-preview')).toContainText('2 actual')
  await dialog.getByRole('button', { name: 'Build' }).click()
  await expect(dialog).toBeHidden()

  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1', 'Assumptions', 'IS', 'BS', 'CF', 'Schedules'])
  await expect.poll(() => checks(page)).toEqual(Array(13).fill(0))
  const before = (await line(page, 'IS', 'Net income')).values[6] as number
  expect(typeof before).toBe('number')

  // Revenue growth in the first forecast period (column D on Assumptions, the active sheet).
  const growth = await line(page, 'Assumptions', /^Revenue growth/)
  expect(growth.values[2]).toBeCloseTo(0.05, 9)
  await typeInCell(page, `D${growth.row}`, '0.3')
  await expect.poll(async () => (await line(page, 'IS', 'Net income')).values[6]).not.toBe(before)
  await expect.poll(() => checks(page)).toEqual(Array(13).fill(0))

  // Undo the edit, then the whole build in one step.
  await undo(page)
  await expect.poll(async () => (await line(page, 'IS', 'Net income')).values[6]).toBe(before)
  await undo(page)
  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1'])
})

test('choosing a ribbon dropdown item that opens a dialog closes the dropdown first', async ({ app: page }) => {
  // A held-back exit animation (a busy or non-painting page) left the menu on screen behind the
  // dialog: stretch the fade so the menu would still be there if nothing closed it.
  await page.addStyleTag({ content: "[role='menu'][data-state='closed'] { animation-duration: 30s !important; }" })
  await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Three-Statement Model…')
  const dialog = page.getByRole('dialog', { name: 'Three-Statement Model' })
  await expect(dialog).toBeVisible()
  await expect(page.locator('[role=menu]').filter({ visible: true })).toHaveCount(0, { timeout: 2_000 })
  await expect(page.getByRole('menuitem', { name: 'Three-Statement Model…' })).toBeHidden({ timeout: 2_000 })
  await expect(dialog.getByLabel('Company name')).toBeFocused()
  await dialog.getByRole('button', { name: 'Cancel' }).click()
  await expect(dialog).toBeHidden()
  // The dropdown still opens and closes normally afterwards.
  await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Debt Schedule…')
  await expect(page.locator('[role=menu]').filter({ visible: true })).toHaveCount(0, { timeout: 2_000 })
})
