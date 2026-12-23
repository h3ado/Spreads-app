import type { Page } from '@playwright/test'
import { cellValues, expect, expectCell, ribbon, ribbonCommand, ribbonTab, select, setValues, sheetNames, test, typeInCell } from '../fixtures'
import { closeAll, expectSurface, menuItems, onSheet, opens, pick } from './ribbon-excel'

/**
 * Data: every enabled button and every dropdown entry does its job.
 *
 * Button (entry)                          → what is asserted
 * ------------------------------------------------------------------------------------------------
 * Get Data (Power Query) ▾ eight entries  → the connection, import or combine dialog of each
 * Refresh All                             → with nothing to refresh says so; with a PivotTable refreshes it
 * Queries & Connections ▾ Queries, Connections → their panels
 * Properties                              → no connection: says so; else opens that connection for editing
 * Workbook Links                          → the Edit Links dialog
 * Stocks, Geography                       → the selected text becomes linked data (its fields answer formulas)
 * Currencies                              → greyed, "Not available in Spreads yet" (ribbon-excel-parity.spec.ts)
 * Sort A to Z, Sort Z to A                → the selection is sorted
 * Sort                                    → the Custom Sort dialog
 * Filter                                  → the filter goes on and off
 * Clear, Reapply                          → greyed without a filter; clear the criteria; filter again after an edit
 * Advanced ▾ Advanced Filter…, Clear Advanced Filter → the dialog; rows hidden by a filter come back
 * Text to Columns, Remove Duplicates, Consolidate → their dialogs
 * Flash Fill                              → the example's pattern is filled down
 * Data Validation ▾ both entries          → the validation panel (list, new rule)
 * What-If Analysis ▾ five entries         → the dialog of each
 * Group ▾ Rows, Columns, Auto Outline     → outline levels appear; Auto Outline reads the summary formulas
 * Ungroup ▾ Rows, Columns, Clear Outline  → they go
 * Subtotal                                → the Subtotal dialog
 * Show Detail, Hide Detail                → the group at the selection folds and opens
 * Analysis Tools                          → the Data Analysis dialog
 */

const DATA = 'Data'
const rowVisible = (page: Page, row: number) => onSheet<boolean>(page, `sheet.getSheet().getRowVisible(${row})`)
const outline = (page: Page) => page.evaluate(() => JSON.stringify((window as any).__tools.outline?.() ?? (window as any).__tools.levels?.() ?? null))

test('Get & Transform, Queries & Connections, Data Types', async ({ app: page }) => {
  await setValues(page, 'A1', [['Region', 'Sales'], ['East', 120], ['West', 80], ['East', 95]])
  const titles: Array<[item: string, title: RegExp]> = [
    ['From URL (CSV/JSON)', /Data Connections/], ['From REST API', /Data Connections/], ['From Google Sheets', /Data Connections/], ['From Database (Postgres)', /Data Connections/],
    ['Bank / Accounting File…', /Import Bank or Accounting File/], ['Company Financials (SEC)…', /Company Financials/], ['Combine: Merge Queries…', /Merge Queries/], ['Combine: Append Queries…', /Append Queries/],
  ]
  expect(await menuItems(page, DATA, 'connections.menu.get-data')).toEqual(titles.map(([item]) => item))
  for (const [item, title] of titles) {
    await pick(page, DATA, 'connections.menu.get-data', item)
    await expectSurface(page, title)
    await closeAll(page)
  }

  // Refresh All: nothing yet; then a PivotTable.
  await ribbon(page, DATA, 'xl.refresh-all')
  await expect(page.getByText(/Nothing to refresh/).first()).toBeVisible()
  await select(page, 'A1')
  await ribbon(page, 'Insert', 'sheet-data.pivot')
  await expect.poll(async () => (await sheetNames(page)).length, { timeout: 30_000 }).toBe(2)
  await page.evaluate(async () => {
    const controller = await (window as any).__dataReady()
    await controller.pivots.update(controller.pivots.list()[0].id, { rows: [{ column: 'Region' }], values: [{ column: 'Sales', aggregate: 'sum' }] })
  })
  await closeAll(page)
  const pivotSheet = (await sheetNames(page))[1]
  await expect.poll(async () => JSON.stringify(await cellValues(page, 'A1:B5', pivotSheet))).toContain('215')
  // The source changes; Refresh All brings the PivotTable up to date.
  await page.evaluate(async () => {
    const controller = await (window as any).__dataReady()
    await controller.pivots.setRefreshOnChange(controller.pivots.list()[0].id, false)
    ;(window.__sheet as any).getActiveWorkbook().getSheets()[0].getRange('B2').setValue(1120)
  })
  await ribbon(page, DATA, 'xl.refresh-all')
  await expect(page.getByText('Refreshing PivotTables.').first()).toBeVisible()
  await expect.poll(async () => JSON.stringify(await cellValues(page, 'A1:B5', pivotSheet)), { timeout: 30_000 }).toContain('1215')
  await page.evaluate(() => void (window.__sheet as any).getActiveWorkbook().setActiveSheet((window.__sheet as any).getActiveWorkbook().getSheets()[0]))

  expect(await menuItems(page, DATA, 'xl.queries-connections')).toEqual(['Queries', 'Connections'])
  await pick(page, DATA, 'xl.queries-connections', 'Queries')
  await expectSurface(page, /Queries/)
  await closeAll(page)
  await pick(page, DATA, 'xl.queries-connections', 'Connections')
  await expectSurface(page, /Data Connections/)
  await closeAll(page)

  // Properties: no connection, then the workbook's one connection opened for editing.
  await ribbon(page, DATA, 'xl.connection-properties')
  await expect(page.getByText(/This workbook has no data connections/).first()).toBeVisible()
  await page.evaluate(() => {
    const controller = (window as any).__connections
    const draft = controller.draft('url-csv')
    controller.save({ ...draft, name: 'Monthly rates', settings: { ...draft.settings, url: 'https://example.com/rates.csv' } })
  })
  await expect.poll(() => page.evaluate(() => (window as any).__connections.list().length)).toBe(1)
  await ribbon(page, DATA, 'xl.connection-properties')
  await expectSurface(page, /Data Connections/)
  await expect.poll(() => page.locator('section[data-u-comp=sidebar] input').evaluateAll((inputs) => inputs.map((input) => (input as HTMLInputElement).value))).toContain('Monthly rates')
  await closeAll(page)

  await opens(page, DATA, 'links.edit-links', /Edit Links/)

  // Data types (the test server's own market and geography data).
  await typeInCell(page, 'E1', 'Microsoft')
  await select(page, 'E1')
  await ribbon(page, DATA, 'linked.convert-stocks')
  await expectCell(page, 'E1', 'Microsoft Corp (XNAS:MSFT)')
  await typeInCell(page, 'E3', 'France')
  await select(page, 'E3')
  await ribbon(page, DATA, 'linked.convert-geography')
  await typeInCell(page, 'F3', '=E3.Capital')
  await expectCell(page, 'F3', 'Paris')
})

test('Sort & Filter: Sort A to Z, Z to A, Sort, Filter, Clear, Reapply, Advanced', async ({ app: page }) => {
  await setValues(page, 'A1', [['Name'], ['Pear'], ['Apple'], ['Fig']])
  await select(page, 'A2:A4')
  await ribbon(page, DATA, 'xl.sort-asc')
  await expect.poll(() => cellValues(page, 'A2:A4')).toEqual([['Apple'], ['Fig'], ['Pear']])
  await select(page, 'A2:A4')
  await ribbon(page, DATA, 'xl.sort-desc')
  await expect.poll(() => cellValues(page, 'A2:A4')).toEqual([['Pear'], ['Fig'], ['Apple']])
  await select(page, 'A1:A4')
  await opens(page, DATA, 'sheet-tools.custom-sort', /Custom Sort/)

  await ribbonTab(page, DATA)
  const [clear, reapply] = [ribbonCommand(page, 'xl.filter-clear'), ribbonCommand(page, 'xl.filter-reapply')]
  await expect(clear).toBeDisabled()
  await expect(reapply).toBeDisabled()
  const filter = ribbonCommand(page, 'sheet.command.smart-toggle-filter')
  await expect(filter.locator('button')).toHaveCount(0) // no ▾: it would open nothing
  await select(page, 'A1:A4')
  await filter.click()
  await expect.poll(() => onSheet<boolean>(page, '!!sheet.getFilter()')).toBe(true)
  await page.evaluate(() => void (window.__sheet as any).getActiveWorkbook().getActiveSheet().getFilter().setColumnFilterCriteria(0, { colId: 0, filters: { filters: ['Pear'] } }))
  await expect.poll(() => rowVisible(page, 2)).toBe(false)
  await expect(clear).toBeEnabled()
  await setValues(page, 'A2', [['Plum']])
  await reapply.click()
  await expect.poll(() => rowVisible(page, 1)).toBe(false)
  await clear.click()
  await expect.poll(async () => [await rowVisible(page, 1), await rowVisible(page, 2), await rowVisible(page, 3)]).toEqual([true, true, true])
  await filter.click()
  await expect.poll(() => onSheet<boolean>(page, '!!sheet.getFilter()')).toBe(false)

  expect(await menuItems(page, DATA, 'sheet-tools.menu.filter')).toEqual(['Advanced Filter…', 'Clear Advanced Filter'])
  await setValues(page, 'A5', [['Fig']])
  await select(page, 'A1:A5')
  await pick(page, DATA, 'sheet-tools.menu.filter', 'Advanced Filter…')
  await expectSurface(page, /Advanced Filter/)
  const advanced = page.locator('[role=dialog]').filter({ visible: true }).last()
  await advanced.getByLabel(/Unique records only/).check()
  await advanced.getByRole('button', { name: /^(OK|Filter|Apply)$/ }).click()
  await expect.poll(() => rowVisible(page, 4)).toBe(false)
  await pick(page, DATA, 'sheet-tools.menu.filter', 'Clear Advanced Filter')
  await expect.poll(() => rowVisible(page, 4)).toBe(true)
})

test('Data Tools, What-If Analysis, Outline, Analysis Tools', async ({ app: page }) => {
  await setValues(page, 'A1', [['Item', 'Amount'], ['a', 1], ['b', 2], ['Total', '=SUM(B2:B3)']])
  await select(page, 'A1:A4')
  await opens(page, DATA, 'sheet-tools.text-to-columns', /Text to Columns/)
  await select(page, 'A1:B4')
  await opens(page, DATA, 'sheet-tools.remove-duplicates', /Remove Duplicates/)
  await opens(page, DATA, 'sheet-tools.consolidate', /Consolidate/)

  await setValues(page, 'D1', [['Ada Lovelace', 'Ada'], ['Grace Hopper', null], ['Alan Turing', null]])
  await select(page, 'E2')
  await ribbon(page, DATA, 'sheet-tools.flash-fill')
  await expect.poll(() => cellValues(page, 'E1:E3')).toEqual([['Ada'], ['Grace'], ['Alan']])

  expect(await menuItems(page, DATA, 'sheet.menu.data-validation')).toEqual(['Data validation management', 'Add Rule'])
  await select(page, 'B2:B3')
  await pick(page, DATA, 'sheet.menu.data-validation', 'Data validation management')
  await expectSurface(page, /Data validation management/)
  await closeAll(page)
  await pick(page, DATA, 'sheet.menu.data-validation', 'Add Rule')
  await expectSurface(page, /data validation/i)
  await closeAll(page)

  const whatIf: Array<[item: string, title: RegExp]> = [['Scenario Manager…', /Scenario Manager/], ['Goal Seek…', /Goal Seek/], ['Data Table…', /Data Table/], ['Sensitivity…', /Sensitivity Analysis/], ['Monte Carlo…', /Monte Carlo Simulation/]]
  expect(await menuItems(page, DATA, 'sheet-whatif.menu')).toEqual(whatIf.map(([item]) => item))
  for (const [item, title] of whatIf) {
    await select(page, 'B4')
    await pick(page, DATA, 'sheet-whatif.menu', item)
    await expectSurface(page, title)
    await closeAll(page)
  }

  // Outline: group and ungroup rows and columns, Auto Outline from the SUM, Clear Outline; fold and open.
  expect(await menuItems(page, DATA, 'sheet-tools.menu.group')).toEqual(['Group Rows', 'Group Columns', 'Auto Outline'])
  expect(await menuItems(page, DATA, 'sheet-tools.menu.ungroup')).toEqual(['Ungroup Rows', 'Ungroup Columns', 'Clear Outline'])
  const levels = () => page.evaluate(() => {
    const snapshot = (window.__sheet as any).getActiveWorkbook().save()
    const resource = (snapshot.resources ?? []).find((r: { name: string; data: string }) => /OUTLINE|TOOLS/i.test(r.name) && /level|group/i.test(r.data))
    return resource ? String(resource.data) : ''
  })
  const none = await levels()
  await select(page, 'A2:A3')
  await pick(page, DATA, 'sheet-tools.menu.group', 'Group Rows')
  await expect.poll(levels).not.toBe(none)
  const rows = await levels()
  await select(page, 'A2')
  await ribbon(page, DATA, 'sheet-tools.hide-detail')
  await expect.poll(async () => [await rowVisible(page, 1), await rowVisible(page, 2)]).toEqual([false, false])
  await select(page, 'A4')
  await ribbon(page, DATA, 'sheet-tools.show-detail')
  await expect.poll(async () => [await rowVisible(page, 1), await rowVisible(page, 2)]).toEqual([true, true])
  await select(page, 'A1:B1')
  await pick(page, DATA, 'sheet-tools.menu.group', 'Group Columns')
  await expect.poll(levels).not.toBe(rows)
  await select(page, 'A1:B1')
  await pick(page, DATA, 'sheet-tools.menu.ungroup', 'Ungroup Columns')
  await expect.poll(levels).toBe(rows)
  await select(page, 'A2:A3')
  await pick(page, DATA, 'sheet-tools.menu.ungroup', 'Ungroup Rows')
  await expect.poll(levels).toBe(none)
  await select(page, 'A1')
  await pick(page, DATA, 'sheet-tools.menu.group', 'Auto Outline')
  await expect.poll(levels).not.toBe(none)
  await pick(page, DATA, 'sheet-tools.menu.ungroup', 'Clear Outline')
  await expect.poll(levels).toBe(none)

  await select(page, 'A1:B4')
  await opens(page, DATA, 'sheet-tools.subtotal', /Subtotal/)
  await opens(page, DATA, 'sheet-analysis.data-analysis', /Data Analysis/)
  void outline
})
