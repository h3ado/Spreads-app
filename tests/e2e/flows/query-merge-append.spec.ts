import type { Locator, Page } from '@playwright/test'
import { cellValues, expect, ribbon, ribbonMenu, test } from '../fixtures'

/**
 * Merge and append queries end to end: two CSV files imported as data tables, a connection-only
 * query over each, then Data › Get Data › Combine: Merge Queries… (orders with customers on
 * Customer, as a table column, expanded to Region), Combine: Append Queries… (orders with more
 * orders, a column missing from one), both loaded to sheets; then the orders file changes and
 * Refresh All Queries carries the change through both.
 */
const ORDERS = ['OrderId,Customer,Amount', '1,acme,100', '2,Globex,250', '3,Initech,75', '4,acme,40'].join('\n')
const CUSTOMERS = ['Customer,Region', 'Acme,North', 'Globex,South', 'Umbrella,East'].join('\n')
const MORE = ['OrderId,Customer,Amount,Note', '5,Globex,60,rush'].join('\n')

async function importCsv(page: Page, panel: Locator, name: string, text: string): Promise<void> {
  const chooser = page.waitForEvent('filechooser')
  await panel.getByRole('button', { name: 'Import file…' }).click()
  await (await chooser).setFiles({ name, mimeType: 'text/csv', buffer: Buffer.from(text) })
}

/** A connection-only query over a data table, made from the Queries panel's New Query list. */
async function queryOver(page: Page, table: string): Promise<void> {
  await ribbon(page, 'Automate', 'query.open-panel')
  const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  const picker = panel.getByLabel('New query')
  await expect(picker.locator('option', { hasText: new RegExp(`^${table}$`) })).toHaveCount(1)
  await picker.selectOption({ label: table })
  const editor = page.getByRole('dialog', { name: 'Query Editor' })
  await expect(editor.locator('table')).toContainText('Customer')
  await editor.getByRole('button', { name: 'Close & Load To…' }).click()
  const loadTo = page.getByRole('dialog', { name: 'Load To' })
  await loadTo.getByLabel('Only create the query (other queries can use it)').check()
  await loadTo.getByRole('button', { name: 'Load', exact: true }).click()
  await expect(editor).toBeHidden()
}

async function loadToNewSheet(page: Page, editor: Locator): Promise<void> {
  await editor.getByRole('button', { name: 'Close & Load', exact: true }).click()
  const loadTo = page.getByRole('dialog', { name: 'Load To' })
  await loadTo.getByRole('button', { name: 'Load', exact: true }).click()
  await expect(editor).toBeHidden()
}

test('merge two CSV queries, expand the table column, append, load, and refresh after the file changes', async ({ app: page }) => {
  await ribbon(page, 'Automate', 'sheet-data.open-panel')
  const data = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  await importCsv(page, data, 'orders.csv', ORDERS)
  await expect(data.locator('[data-table="orders"]')).toContainText('4 rows')
  await importCsv(page, data, 'customers.csv', CUSTOMERS)
  await expect(data.locator('[data-table="customers"]')).toContainText('3 rows')
  await importCsv(page, data, 'more.csv', MORE)
  await expect(data.locator('[data-table="more"]')).toContainText('1 row')
  await queryOver(page, 'orders')
  await queryOver(page, 'customers')

  // ---- Merge as new: orders + customers on Customer, ignoring case.
  await ribbonMenu(page, 'Data', 'connections.menu.get-data', /Combine: Merge Queries/)
  const combine = page.getByRole('dialog', { name: 'Merge Queries' })
  await combine.getByLabel('First query or table').selectOption({ label: 'orders' })
  await combine.getByRole('button', { name: 'Next…' }).click()
  const editor = page.getByRole('dialog', { name: 'Query Editor' })
  const form = page.getByRole('dialog', { name: 'Merged queries' })
  await form.getByLabel('Merge with').selectOption({ label: 'customers' })
  await form.getByLabel('Key 1 in this query').selectOption('Customer')
  await form.getByLabel('Key 1 in customers').selectOption('Customer')
  // Exact text: only Globex matches; ignoring case adds both acme orders.
  await expect(form.getByTestId('merge-match')).toContainText('1 of 4 rows matched')
  await form.getByLabel('Ignore case').check()
  await expect(form.getByTestId('merge-match')).toContainText('3 of 4 rows matched; 2 of 3 rows of customers have a match')
  await form.getByLabel('As a table column, to expand later').check()
  await form.getByRole('button', { name: 'OK' }).click()
  await expect(editor.getByLabel('Applied Steps')).toContainText('Merged queries')
  await expect(editor.getByTestId('merge-report')).toContainText('3 of 4')
  await expect(editor.locator('table')).toContainText('Table (1 row)')
  await expect(editor.locator('table')).toContainText('Table (0 rows)')

  // Expand the table column into Region (without a prefix).
  await editor.getByRole('button', { name: 'Column customers menu' }).click()
  await editor.getByRole('menu').getByRole('menuitem', { name: /^Expand/ }).click()
  const expand = page.getByRole('dialog', { name: 'Expanded table column' })
  await expand.getByRole('checkbox', { name: 'Customer', exact: true }).uncheck()
  await expand.getByLabel('Use the column name as prefix').uncheck()
  await expand.getByRole('button', { name: 'OK' }).click()
  await expect(editor.getByLabel('Applied Steps')).toContainText('Expanded table column')
  await expect(editor.getByLabel('Query name')).toHaveValue('Merge1')
  await loadToNewSheet(page, editor)
  await expect.poll(() => cellValues(page, 'A1:D5', 'Merge1')).toEqual([
    ['OrderId', 'Customer', 'Amount', 'Region'], [1, 'acme', 100, 'North'], [2, 'Globex', 250, 'South'], [3, 'Initech', 75, null], [4, 'acme', 40, 'North'],
  ])

  // ---- Append as new: orders + more (Note is blank for the orders rows).
  await ribbonMenu(page, 'Data', 'connections.menu.get-data', /Combine: Append Queries/)
  const appendFirst = page.getByRole('dialog', { name: 'Append Queries' })
  await appendFirst.getByLabel('First query or table').selectOption({ label: 'orders' })
  await appendFirst.getByRole('button', { name: 'Next…' }).click()
  const append = page.getByRole('dialog', { name: 'Appended queries' })
  await append.getByLabel('Add a table to append').selectOption({ label: 'more' })
  await append.getByRole('button', { name: 'OK' }).click()
  await expect(editor.getByLabel('Query name')).toHaveValue('Append1')
  await loadToNewSheet(page, editor)
  await expect.poll(() => cellValues(page, 'A1:D6', 'Append1')).toEqual([
    ['OrderId', 'Customer', 'Amount', 'Note'], [1, 'acme', 100, null], [2, 'Globex', 250, null], [3, 'Initech', 75, null], [4, 'acme', 40, null], [5, 'Globex', 60, 'rush'],
  ])

  // ---- The orders file changes: Refresh All Queries re-reads it and both combined queries follow.
  await page.evaluate(async (text) => {
    const controller = await (window as unknown as { __dataReady(): Promise<{ importFile(file: File, options: { replaceId: string }): Promise<unknown>; tables(): Array<{ table: { id: string; name: string } }> }> }).__dataReady()
    const orders = controller.tables().find((t) => t.table.name === 'orders')!.table
    await controller.importFile(new File([text], 'orders.csv', { type: 'text/csv' }), { replaceId: orders.id })
  }, `${ORDERS}\n6,Umbrella,500`)
  await ribbon(page, 'Automate', 'query.refresh-all')
  await expect.poll(() => cellValues(page, 'A6:D6', 'Merge1')).toEqual([[6, 'Umbrella', 500, 'East']])
  await expect.poll(() => cellValues(page, 'A6:D7', 'Append1')).toEqual([[6, 'Umbrella', 500, null], [5, 'Globex', 60, 'rush']])
})
