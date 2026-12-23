import { cellValues, dialog, expect, ribbon, ribbonCommand, ribbonTab, select, setValues, test, waitForApp } from '../fixtures'
import { closeAll, expectSurface, menuItems, onSheet, pick } from './ribbon-excel'

/**
 * View: every enabled button and every dropdown entry does its job.
 *
 * Button (entry)                          → what is asserted
 * ------------------------------------------------------------------------------------------------
 * Normal, Page Break Preview              → the sheet's view (the button of the view in use is pressed)
 * Page Layout                             → the pages to work on (page-layout-view.spec.ts), pressed while in it
 * Custom Views                            → the Custom Views dialog
 * Ruler                                   → greyed until Page Layout, where it hides and shows the rulers
 * Gridlines, Formula Bar, Headings        → each tick box hides and shows its part of the window
 * Zoom ▾ every percentage                 → the sheet's zoom
 * Zoom to 100%                            → zoom 1
 * Zoom to Selection                       → the selection fills the window: zoom in for a few cells, out for many
 * New Window                              → a second window opens holding the same workbook
 * Arrange All, Split, Hide, Unhide, Switch Windows → greyed (ribbon-excel-parity.spec.ts)
 * Freeze Panes ▾ every entry              → the frozen rows and columns
 * Freeze Top Row, Freeze First Column     → one frozen row / column
 * View Macros                             → the script editor
 * Record Macro                            → recording starts (the button reads Stop Recording), and stops
 * Use Relative References                 → the switch is on, then off
 */

const VIEW = 'View'
const frozen = (page: import('@playwright/test').Page) => onSheet<[number, number]>(page, '[sheet.getFrozenRows(), sheet.getFrozenColumns()]')
const zoom = (page: import('@playwright/test').Page) => onSheet<number>(page, 'sheet.getZoom()')

test('Workbook Views and Show', async ({ app: page }) => {
  await ribbonTab(page, VIEW)
  const normal = ribbonCommand(page, 'print.view.normal')
  const preview = ribbonCommand(page, 'print.view.break-preview')
  await expect(normal).toHaveAttribute('aria-pressed', 'true')
  await preview.click()
  await expect(preview).toHaveAttribute('aria-pressed', 'true')
  await expect(normal).toHaveAttribute('aria-pressed', 'false')
  await normal.click()
  await expect(normal).toHaveAttribute('aria-pressed', 'true')

  const pageLayout = ribbonCommand(page, 'xl.view.page-layout')
  const ruler = ribbonCommand(page, 'xl.show.ruler')
  await expect(ruler).toBeDisabled()
  await pageLayout.click()
  await expect(pageLayout).toHaveAttribute('aria-pressed', 'true')
  await expect(normal).toHaveAttribute('aria-pressed', 'false')
  await expect(page.getByRole('region', { name: 'Page Layout view' })).toBeVisible()
  await expect(ruler).toHaveAttribute('aria-pressed', 'true')
  await ruler.click()
  await expect(ruler).toHaveAttribute('aria-pressed', 'false')
  await ruler.click()
  await normal.click()
  await expect(page.getByRole('region', { name: 'Page Layout view' })).toHaveCount(0)
  await expect(ruler).toBeDisabled()
  await ribbon(page, VIEW, 'workbook.custom-views')
  await expectSurface(page, /Custom Views/)
  await closeAll(page)

  const gridlines = ribbonCommand(page, 'sheet.command.toggle-gridlines')
  await expect(gridlines).toHaveAttribute('aria-pressed', 'true')
  await gridlines.click()
  await expect.poll(() => onSheet<boolean>(page, 'sheet.hasHiddenGridLines()')).toBe(true)
  await expect(gridlines).toHaveAttribute('aria-pressed', 'false')
  await gridlines.click()
  await expect.poll(() => onSheet<boolean>(page, 'sheet.hasHiddenGridLines()')).toBe(false)

  const formulaBar = page.locator('[data-u-comp=formula-bar]')
  await expect(formulaBar).toBeVisible()
  await ribbon(page, VIEW, 'xl.formula-bar')
  await expect(formulaBar).toBeHidden()
  await expect(ribbonCommand(page, 'xl.formula-bar')).toHaveAttribute('aria-pressed', 'false')
  await ribbon(page, VIEW, 'xl.formula-bar')
  await expect(formulaBar).toBeVisible()

  const headings = ribbonCommand(page, 'xl.show.headings')
  const hidden = () => page.evaluate(() => (window as any).__xl.headingsHidden() as boolean)
  await expect(headings).toHaveAttribute('aria-pressed', 'true')
  await headings.click()
  await expect.poll(hidden).toBe(true)
  await expect.poll(() => onSheet<number>(page, 'sheet.getSkeleton().columnHeaderHeight')).toBe(0)
  await expect(headings).toHaveAttribute('aria-pressed', 'false')
  // Page Layout › Headings › View is the same switch.
  await ribbonTab(page, 'Page Layout')
  await expect(ribbonCommand(page, 'xl.headings-view')).toHaveAttribute('aria-pressed', 'false')
  await ribbon(page, VIEW, 'xl.show.headings')
  await expect.poll(hidden).toBe(false)
})

test('Zoom: every percentage, Zoom to 100%, Zoom to Selection', async ({ app: page }) => {
  const items = ['50%', '75%', '100%', '125%', '150%', '175%', '200%', '400%']
  expect(await menuItems(page, VIEW, 'sheet.menu.zoom-ratio')).toEqual(items)
  for (const item of [...items.slice(3), ...items.slice(0, 2)]) {
    await pick(page, VIEW, 'sheet.menu.zoom-ratio', item)
    await expect.poll(() => zoom(page), { message: item }).toBe(Number.parseInt(item, 10) / 100)
    // The button shows the zoom in effect.
    await expect.poll(() => ribbonCommand(page, 'sheet.menu.zoom-ratio').locator('> span').evaluate((el) => getComputedStyle(el, '::after').content)).toBe(`"${item}"`)
  }
  await ribbon(page, VIEW, 'xl.zoom-100')
  await expect.poll(() => zoom(page)).toBe(1)
  await pick(page, VIEW, 'sheet.menu.zoom-ratio', '100%')
  await expect.poll(() => zoom(page)).toBe(1)

  // A few cells: zoomed in until they fill the window. Many: zoomed out. Never beyond 10% to 400%.
  await select(page, 'B2:D6')
  await ribbon(page, VIEW, 'xl.zoom-selection')
  await expect.poll(() => zoom(page)).toBeGreaterThan(1.5)
  const visible = await onSheet<{ startRow: number; endRow: number; startColumn: number; endColumn: number }>(page, 'sheet.getVisibleRange()')
  expect(visible.startRow).toBeLessThanOrEqual(1)
  expect(visible.endRow).toBeGreaterThanOrEqual(5)
  expect(visible.endColumn).toBeGreaterThanOrEqual(3)
  await select(page, 'A1:AZ120')
  await ribbon(page, VIEW, 'xl.zoom-selection')
  await expect.poll(() => zoom(page)).toBeLessThan(0.8)
  expect(await zoom(page)).toBeGreaterThanOrEqual(0.1)
  await select(page, 'A1')
  await ribbon(page, VIEW, 'xl.zoom-selection')
  await expect.poll(() => zoom(page)).toBe(4)
})

test('Window: New Window, Freeze Panes and its entries, Freeze Top Row, Freeze First Column', async ({ app: page, context }) => {
  await setValues(page, 'A1', [['Kept', 1], ['in', 2], ['both', 3]])
  await ribbonTab(page, VIEW)
  const opened = context.waitForEvent('page')
  await ribbonCommand(page, 'xl.new-window').click()
  const second = await opened
  await waitForApp(second)
  await expect.poll(() => cellValues(second, 'A1:B3'), { timeout: 30_000 }).toEqual([['Kept', 1], ['in', 2], ['both', 3]])
  // The key in the address is used once.
  expect(new URL(second.url()).searchParams.has('window')).toBe(false)
  // A copy: a later change in one window is not in the other.
  await setValues(page, 'A1', [['Changed']])
  await second.waitForTimeout(300)
  expect(await cellValues(second, 'A1')).toEqual([['Kept']])
  await second.close()

  await ribbon(page, VIEW, 'xl.freeze-top-row')
  await expect.poll(() => frozen(page)).toEqual([1, 0])
  const items = await menuItems(page, VIEW, 'sheet.toolbar.sheet-frozen')
  expect(items.length).toBe(6)
  await pick(page, VIEW, 'sheet.toolbar.sheet-frozen', 'Cancel freeze')
  await expect.poll(() => frozen(page)).toEqual([0, 0])
  await ribbon(page, VIEW, 'xl.freeze-first-column')
  await expect.poll(() => frozen(page)).toEqual([0, 1])
  await pick(page, VIEW, 'sheet.toolbar.sheet-frozen', 'Cancel freeze')
  await select(page, 'C4')
  await pick(page, VIEW, 'sheet.toolbar.sheet-frozen', /^Freeze to active cell/)
  await expect.poll(() => frozen(page)).toEqual([3, 2])
  await pick(page, VIEW, 'sheet.toolbar.sheet-frozen', 'Cancel freeze')
  await select(page, 'C4')
  await pick(page, VIEW, 'sheet.toolbar.sheet-frozen', /^Freeze to row/)
  await expect.poll(() => frozen(page)).toEqual([3, 0])
  await pick(page, VIEW, 'sheet.toolbar.sheet-frozen', 'Cancel freeze')
  await select(page, 'C4')
  await pick(page, VIEW, 'sheet.toolbar.sheet-frozen', /^Freeze to column/)
  await expect.poll(() => frozen(page)).toEqual([0, 2])
  await pick(page, VIEW, 'sheet.toolbar.sheet-frozen', 'Freeze first row')
  await expect.poll(() => frozen(page)).toEqual([1, 0])
  await pick(page, VIEW, 'sheet.toolbar.sheet-frozen', 'Freeze first column')
  await expect.poll(() => frozen(page)).toEqual([0, 1])
})

test('Macros: View Macros, Record Macro, Use Relative References', async ({ app: page }) => {
  await ribbonTab(page, VIEW)
  const relative = ribbonCommand(page, 'xl.macros.relative')
  await expect(relative).toHaveAttribute('aria-pressed', 'false')
  await relative.click()
  await expect(relative).toHaveAttribute('aria-pressed', 'true')
  await relative.click()
  await expect(relative).toHaveAttribute('aria-pressed', 'false')

  // Record Macro: recording starts (Developer › Stop Recording becomes available), then is stopped.
  await ribbonCommand(page, 'xl.macros.record').click()
  await ribbonTab(page, 'Developer')
  const stop = ribbonCommand(page, 'scripts.stop-recording')
  await expect(stop).toBeEnabled({ timeout: 20_000 })
  await stop.click()
  await closeAll(page)
  await expect(ribbonCommand(page, 'scripts.stop-recording')).toBeDisabled()

  await ribbon(page, VIEW, 'xl.macros.view')
  await expect(page.locator('.scripts-panel, [data-testid=scripts-panel], [aria-label*="Script" i]').first()).toBeVisible({ timeout: 30_000 })
  void dialog
})
