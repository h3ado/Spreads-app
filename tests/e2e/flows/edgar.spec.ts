import type { Page } from '@playwright/test'
import { expect, ribbonMenu, sheetNames, test, undo } from '../fixtures'

/**
 * Data › Get Data › Company Financials (SEC)… with the e2e server's EDGAR stand-in (EDGAR_FAKE=1 in
 * playwright.config.ts: the made-up company FAKE, served by server/edgar/fake.mjs through the real
 * client and checks). Nothing leaves the machine; no SEC_USER_AGENT is needed.
 *
 * FAKE's fiscal years end on 31 December of the five years before this one; revenue grows 8 % a
 * year from 1,000 (USD millions), so the last year's revenue is 1,360.
 */
const LAST_REVENUE = Math.round(1000 * 1.08 ** 4)
const LAST_YEAR = new Date().getUTCFullYear() - 1

async function openDialog(page: Page) {
  await ribbonMenu(page, 'Data', 'connections.menu.get-data', 'Company Financials (SEC)…')
  const dialog = page.getByRole('dialog', { name: 'Company Financials (SEC)' })
  await expect(dialog).toBeVisible()
  await expect(dialog.getByLabel('Company or ticker')).toBeFocused()
  await expect(dialog.getByText('Development stand-in')).toBeVisible()
  return dialog
}

async function searchFake(page: Page, dialog: ReturnType<Page['getByRole']>) {
  await dialog.getByLabel('Company or ticker').fill('FAKE')
  await dialog.getByRole('button', { name: 'Search' }).click()
  await expect(dialog.getByRole('radio', { name: /FAKE Fake Industries Inc\./ })).toBeChecked()
  await expect(dialog.getByRole('status').filter({ hasText: 'Fake Industries Inc.:' })).toContainText('5 years')
}

/** A row of a sheet by its label in column A: its row number and the values of B onwards. */
async function line(page: Page, sheet: string, label: string, after?: string): Promise<{ row: number; values: unknown[] }> {
  return page.evaluate(({ sheet, label, after }) => {
    const s = window.__sheet!.getActiveWorkbook()!.getSheetByName(sheet)!
    const labels = s.getRange(`A1:A${Math.min(150, (s as unknown as { getMaxRows(): number }).getMaxRows())}`).getValues().map((r) => String(r[0] ?? ''))
    const from = after ? labels.findIndex((t) => t.startsWith(after)) : 0
    const index = labels.findIndex((t, i) => i > from && t === label)
    if (index < 0) throw new Error(`no line ${label} on ${sheet}`)
    return { row: index + 1, values: s.getRange(`B${index + 1}:H${index + 1}`).getValues()[0] }
  }, { sheet, label, after })
}

const noteAt = (page: Page, sheet: string, a1: string) => page.evaluate(({ sheet, a1 }) => {
  const range = window.__sheet!.getActiveWorkbook()!.getSheetByName(sheet)!.getRange(a1) as unknown as { getNote(): { note?: string } | null }
  return range.getNote()?.note ?? null
}, { sheet, a1 })

test('Company Financials (SEC): search FAKE, load 3 annual periods to a new sheet with source notes; one undo step', async ({ app: page }) => {
  const dialog = await openDialog(page)
  await searchFake(page, dialog)
  await dialog.getByLabel('Number of periods').fill('3')
  const preview = dialog.getByRole('region', { name: 'Preview' })
  await expect(preview.getByRole('columnheader')).toHaveText(['Line', `FY${LAST_YEAR - 2}`, `FY${LAST_YEAR - 1}`, `FY${LAST_YEAR}`])
  await expect(preview.getByRole('row', { name: /^Revenue/ })).toContainText(LAST_REVENUE.toLocaleString('en-US'))
  await expect(preview.getByRole('row', { name: /Other equity \(derived\)/ })).toBeVisible()
  await dialog.getByRole('button', { name: 'Load' }).click()
  await expect(dialog).toBeHidden()

  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1', 'FAKE financials'])
  const revenue = await line(page, 'FAKE financials', 'Revenue')
  expect(revenue.values.slice(0, 3)).toEqual([Math.round(1000 * 1.08 ** 2), Math.round(1000 * 1.08 ** 3), LAST_REVENUE])
  // Totals are formulas that tie: the balance sheet balances in every period.
  await expect.poll(async () => (await line(page, 'FAKE financials', 'Total assets')).values.slice(0, 3))
    .toEqual((await line(page, 'FAKE financials', 'Total liabilities and equity')).values.slice(0, 3))
  // Source notes: the concept and the filing's accession number.
  const note = await noteAt(page, 'FAKE financials', `A${revenue.row}`)
  expect(note).toContain('us-gaap:Revenues')
  expect(note).toMatch(/0000999999-\d{2}-000010 \(10-K filed/)
  const derived = await line(page, 'FAKE financials', 'Other equity (derived)')
  expect(await noteAt(page, 'FAKE financials', `A${derived.row}`)).toMatch(/not reported by the filer/)

  await undo(page)
  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1'])
})

test('Company Financials (SEC): load into a three-statement model\'s actual columns after showing the mapping', async ({ app: page }) => {
  await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Three-Statement Model…')
  const builder = page.getByRole('dialog', { name: 'Three-Statement Model' })
  await builder.getByRole('button', { name: 'Build' }).click()
  await expect(builder).toBeHidden()
  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1', 'Assumptions', 'IS', 'BS', 'CF', 'Schedules'])
  const before = await line(page, 'Assumptions', 'Revenue', 'Historical figures')

  const dialog = await openDialog(page)
  await searchFake(page, dialog)
  await dialog.getByLabel('Load into').selectOption('model')
  const mapping = dialog.getByRole('region', { name: 'Mapping' })
  await expect(mapping).toContainText(`FY${LAST_YEAR} ← FY${LAST_YEAR}`)
  await expect(mapping.getByRole('table')).toContainText('Mapping into Assumptions: 30 cells')
  await expect(mapping.getByRole('row', { name: /^Revenue/ }).last()).toContainText((LAST_REVENUE * 1000).toLocaleString('en-US'))
  await expect(mapping).toContainText('Balance check will show')
  await dialog.getByRole('button', { name: 'Load' }).click()
  await expect(dialog).toBeHidden()

  // The model is in USD thousands; its two actual years are the last two of FAKE's.
  const after = await line(page, 'Assumptions', 'Revenue', 'Historical figures')
  expect(after.values.slice(0, 2)).toEqual([Math.round(1000 * 1.08 ** 3) * 1000, LAST_REVENUE * 1000])
  expect(await noteAt(page, 'Assumptions', `C${after.row}`)).toContain('us-gaap:Revenues')
  // The income statement's actual columns follow.
  await expect.poll(async () => (await line(page, 'IS', 'Revenue')).values[1]).toBe(LAST_REVENUE * 1000)

  await undo(page)
  await expect.poll(async () => (await line(page, 'Assumptions', 'Revenue', 'Historical figures')).values.slice(0, 2)).toEqual(before.values.slice(0, 2))
})

test('Company Financials (SEC): load as a DuckDB data table in long format', async ({ app: page }) => {
  const dialog = await openDialog(page)
  await searchFake(page, dialog)
  await dialog.getByLabel('Number of periods').fill('2')
  await dialog.getByLabel('Load into').selectOption('table')
  await dialog.getByRole('button', { name: 'Load' }).click()
  await expect(dialog).toBeHidden()
  const rows = await page.evaluate(async () => {
    const controller = await (window as unknown as { __dataReady(): Promise<{ select(q: string): Promise<{ rows: unknown[][] }> }> }).__dataReady()
    return (await controller.select('SELECT line, period, value, unit, form FROM FAKE_financials WHERE line = \'revenue\' ORDER BY period_end')).rows
  })
  expect(rows).toEqual([['revenue', `FY${LAST_YEAR - 1}`, Math.round(1000 * 1.08 ** 3) * 1e6, 'USD', '10-K'], ['revenue', `FY${LAST_YEAR}`, LAST_REVENUE * 1e6, 'USD', '10-K']])
})
