import AxeBuilder from '@axe-core/playwright'
import type { Page } from '@playwright/test'
import { fileURLToPath } from 'node:url'
import { activeSheetName, cellValues, expect, ribbon, ribbonMenu, setValues, sheetNames, test } from '../fixtures'

const BANK_CSV = fileURLToPath(new URL('../../fixtures/bank/generic-bank.csv', import.meta.url))

/** WCAG A/AA violations inside the open dialog (the settled UI, as axe.spec.ts scans it). */
async function scanDialog(page: Page, selector: string): Promise<string[]> {
  await page.waitForFunction(() => ((window as unknown as { __sheet?: { getCurrentLifecycleStage(): number } }).__sheet?.getCurrentLifecycleStage() ?? 0) >= 3, null, { timeout: 30_000 })
  await page.waitForFunction(() => !document.getAnimations().some((a) => a.playState === 'running' && a.effect?.getComputedTiming().iterations !== Infinity))
  const results = await new AxeBuilder({ page }).include(selector).withTags(['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa']).analyze()
  return results.violations.map((v) => `${v.id}: ${v.help} — ${v.nodes.slice(0, 3).map((n) => n.target.join(' ')).join(' | ')}`)
}

interface QueryInfo { name: string; steps: string[]; rowCount: number | null }
const bankQueries = (page: Page) => page.evaluate(() => {
  const q = (window as unknown as { __query: { list(): Array<{ name: string; steps: Array<{ type: string; name?: string }>; rowCount?: number | null }> } }).__query
  return q.list().filter((x) => x.name.startsWith('Bank')).map((x) => ({ name: x.name, steps: x.steps.map((s) => s.type), rowCount: x.rowCount ?? null })) as QueryInfo[]
})

test('Bank import: file → query with steps → table with signed amounts; learn two rules; reconcile with a ledger', async ({ app: page }) => {
  test.setTimeout(150_000)
  // ---- import through the dialog's file chooser
  await ribbonMenu(page, 'Data', 'connections.menu.get-data', 'Bank / Accounting File…')
  const dialog = page.getByRole('dialog', { name: 'Import Bank or Accounting File' })
  await expect(dialog).toBeVisible()
  const chooser = page.waitForEvent('filechooser')
  await dialog.getByLabel('Bank or accounting file').click()
  await (await chooser).setFiles(BANK_CSV)
  await expect(dialog.getByLabel('Layout')).toHaveValue('generic')
  await expect(dialog.getByLabel('Date format')).toHaveValue('dmy')
  await expect(dialog.getByRole('region', { name: 'Preview of the first rows' })).toContainText('-23.45')
  await expect(dialog.getByRole('region', { name: 'Preview of the first rows' })).toContainText('-9.99')
  expect(await scanDialog(page, '[data-testid=bank-import]')).toEqual([])
  await dialog.getByRole('button', { name: 'Import', exact: true }).click()
  await expect(dialog).toBeHidden({ timeout: 30_000 })

  await expect.poll(async () => (await bankQueries(page)).length).toBe(1)
  const [query] = await bankQueries(page)
  expect(query.steps).toEqual(expect.arrayContaining(['keepColumns', 'transform', 'changeType', 'filter', 'amount', 'addColumn', 'removeDuplicates', 'categorise']))
  expect(query.rowCount).toBe(8)
  expect(await sheetNames(page)).toEqual(expect.arrayContaining(['Category Rules']))
  const sheet = await activeSheetName(page)
  await expect.poll(async () => (await cellValues(page, 'A1:G3', sheet)).map((r) => [r[1], r[2], r[6]])).toEqual([
    ['Description', 'Amount', 'Category'],
    ['TESCO STORES 3297 LONDON', -23.45, null],
    ['ACME LTD SALARY', 2500, null],
  ])
  expect((await cellValues(page, 'C2:C9', sheet)).map((r) => r[0])).toEqual([-23.45, 2500, -3.2, -41.1, -9.99, -55, -3.2, -150])

  // ---- learn categories from two examples: two rules proposed, added, applied
  await ribbon(page, 'Finance', 'bank.learn')
  const learn = page.getByRole('dialog', { name: 'Learn Categories from Examples' })
  await expect(learn.getByText('Uncategorised: 8 of 8')).toBeVisible()
  await learn.getByLabel('Category for TESCO STORES 3297 LONDON').first().fill('Groceries')
  await learn.getByLabel('Category for COSTA COFFEE 1123').first().fill('Coffee')
  expect(await scanDialog(page, '[data-testid=bank-learn]')).toEqual([])
  await learn.getByRole('button', { name: 'Propose rules' }).click()
  const proposed = learn.getByRole('region', { name: 'Proposed rules' })
  await expect(proposed).toContainText('Description contains "TESCO"')
  await expect(proposed).toContainText('Description contains "COSTA"')
  await learn.getByRole('button', { name: 'Add 2 rules' }).click()
  await expect(learn.getByText('Uncategorised: 4 of 8')).toBeVisible({ timeout: 30_000 })
  await learn.getByRole('button', { name: 'Close' }).last().click()
  await expect(learn).toBeHidden()
  await expect.poll(async () => (await cellValues(page, 'G2:G9', sheet)).map((r) => r[0])).toEqual(['Groceries', null, 'Coffee', 'Groceries', null, null, 'Coffee', null])
  expect((await cellValues(page, 'A2:E3', 'Category Rules')).map((r) => [r[0], r[1], r[4]])).toEqual([['contains', 'TESCO', 'Groceries'], ['contains', 'COSTA', 'Coffee']])

  // ---- reconcile against a small ledger on Sheet1: one unmatched item on each side
  await page.evaluate(() => {
    const sheet = window.__sheet!.getActiveWorkbook()!.getSheetByName('Sheet1') as unknown as { activate(): void }
    sheet.activate()
  })
  await expect.poll(() => activeSheetName(page)).toBe('Sheet1')
  await setValues(page, 'A1', [
    ['Date', 'Reference', 'Description', 'Amount'],
    ['2024-01-03', 'INV-1', 'Tesco groceries', -23.45],
    ['2024-01-06', 'PAY-1', 'Acme salary', 2500],
    ['2024-01-08', 'EXP-2', 'Coffee', -3.2],
    ['2024-01-13', 'EXP-3', 'Tesco groceries', -41.1],
    ['2024-01-15', 'SUB-1', 'Netflix subscription', -9.99],
    ['2024-01-19', 'EXP-4', 'Fuel', -55],
    ['2024-01-22', 'EXP-5', 'Coffee', -3.2],
    ['2024-01-30', 'EXP-9', 'Office chair', -120],
  ])
  await ribbon(page, 'Finance', 'bank.reconcile')
  const recon = page.getByRole('dialog', { name: 'Reconcile with Ledger' })
  await recon.getByLabel('Ledger', { exact: true }).selectOption('range')
  await recon.getByLabel('Ledger range').fill('Sheet1!A1:D9')
  await expect(recon.getByLabel('Ledger amount column')).toHaveValue('3')
  await recon.getByRole('button', { name: 'Reconcile', exact: true }).click()
  const summary = recon.getByTestId('bank-recon-summary')
  await expect(summary).toContainText('7 matched · 1 unmatched bank item · 1 unmatched ledger item')
  await expect(recon.getByRole('region', { name: 'Unmatched bank items' })).toContainText('COUNCIL TAX DD')
  await expect(recon.getByRole('region', { name: 'Unmatched ledger items' })).toContainText('Office chair')
  expect(await scanDialog(page, '[data-testid=bank-reconcile]')).toEqual([])
  // Manual decisions are kept (in the workbook) and survive running again.
  await recon.getByRole('button', { name: 'Unmatch NETFLIX.COM' }).click()
  await expect(summary).toContainText('6 matched · 2 unmatched bank items · 2 unmatched ledger items')
  await recon.getByRole('button', { name: 'Run again' }).click()
  await expect(summary).toContainText('6 matched · 2 unmatched bank items · 2 unmatched ledger items')
  await recon.getByLabel('Pick bank item NETFLIX.COM').check()
  await recon.getByLabel('Pick ledger item Netflix subscription').check()
  await recon.getByRole('button', { name: 'Match the picked items' }).click()
  await expect(summary).toContainText('7 matched · 1 unmatched bank item · 1 unmatched ledger item')
  await expect(recon.getByRole('region', { name: 'Matched pairs' })).toContainText('Manual')
  await recon.getByRole('button', { name: 'Close' }).last().click()
  await expect.poll(() => activeSheetName(page)).toBe('Reconciliation')
  const grid = (await cellValues(page, 'A1:C40', 'Reconciliation')).map((r) => r.filter((v) => v !== null).join(' | ')).filter(Boolean)
  expect(grid).toEqual(expect.arrayContaining(['Unmatched bank items (1)', 'Unmatched ledger items (1)', 'Unexplained difference | 0']))

  // ---- duplicates review (none here) is scanned too
  await ribbon(page, 'Finance', 'bank.duplicates')
  const dupes = page.getByRole('dialog', { name: 'Duplicate Transactions' })
  await expect(dupes).toContainText('No likely duplicates found.')
  expect(await scanDialog(page, '[data-testid=bank-duplicates]')).toEqual([])
  await page.keyboard.press('Escape')
  await expect(dupes).toBeHidden()
})
