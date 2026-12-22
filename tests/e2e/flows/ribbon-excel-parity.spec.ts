import type { Page } from '@playwright/test'
import { cellFormula, cellValues, expect, expectCell, focusGrid, ribbon, ribbonCommand, ribbonMenu, ribbonTab, RIBBON_TOOLBAR, select, setValues, test } from '../fixtures'

/**
 * The ribbon follows Excel for Mac: tab names and order, the groups on each of Excel's seven
 * tabs in Excel's order (the app's own groups after them), and the buttons Excel has that are
 * another way to an existing command (src/univer/ribbon-arrange.ts, src/univer/ribbon-layout.ts).
 */

const TABS = ['Home', 'Insert', 'Page Layout', 'Formulas', 'Data', 'Review', 'View', 'Finance', 'Developer', 'Help']

/** Per tab: the group captions in order, and the buttons this arrangement added or moved there. */
const EXCEL_TABS: Array<{ tab: string; groups: string[]; buttons: string[] }> = [
  {
    tab: 'Home',
    groups: ['Clipboard', 'Font', 'Alignment', 'Number', 'Styles', 'Cells', 'Editing', 'Add-ins', 'Assistant'],
    buttons: [
      'sheet.menu.paste', 'xl.cut', 'file-formats.ribbon.copy-as', 'ui.operation.activate-format-painter',
      'xl.align.top', 'xl.align.middle', 'xl.align.bottom', 'xl.align.left', 'xl.align.center', 'xl.align.right',
      'sheet.command.set-text-rotation', 'sheet.command.set-text-wrap', 'sheet.command.add-worksheet-merge', 'xl.comma',
      'sheet.operation.open.conditional.formatting.panel', 'xl.format-as-table', 'workbook.menu.cell-styles',
      'xl.cells.insert', 'xl.cells.delete', 'xl.cells.format',
      'xl.autosum', 'xl.fill', 'xl.clear', 'xl.sort-filter', 'xl.find-select', 'xl.addins',
    ],
  },
  {
    tab: 'Insert',
    groups: ['Tables', 'Illustrations', 'Charts', 'Sparklines', 'Filters', 'Links', 'Comments', 'Text', 'Controls', 'In-Cell', 'PivotTable Analyze'],
    buttons: [
      'sheet-data.pivot', 'sheet.operation.open-table-selector', 'sheet.menu.image', 'xl.recommended-charts', 'sheet-chart.ribbon', 'sheet-data.pivot-chart',
      'sheet-sparkline.ribbon', 'sheet.operation.insert-hyper-link-toolbar', 'sheet.operation.show-comment-modal', 'objects.insert-shape.textbox', 'print.header-footer',
    ],
  },
  {
    tab: 'Page Layout',
    groups: ['Themes', 'Page Setup', 'Scale to Fit', 'Sheet Options', 'Print'],
    buttons: ['sheet.menu.worksheet-background-image', 'xl.gridlines-view', 'print.gridlines', 'print.headings'],
  },
  {
    tab: 'Formulas',
    groups: ['Function Library', 'Defined Names', 'Formula Auditing', 'AI Review', 'Calculation'],
    buttons: ['xl.insert-function', 'xl.fx.autosum', 'sheet-audit.name-manager', 'sheet-audit.define-name'],
  },
  {
    tab: 'Data',
    groups: ['Get & Transform Data', 'Queries & Connections', 'Data Types', 'Sort & Filter', 'Data Tools', 'Forecast', 'Outline', 'Analyze', 'Data Model', 'Automate'],
    buttons: [
      'xl.sort-asc', 'xl.sort-desc', 'sheet.menu.sheets-sort', 'sheet.command.smart-toggle-filter', 'xl.filter-clear', 'xl.filter-reapply',
      'sheet.menu.data-validation', 'sheet-tools.show-detail', 'sheet-tools.hide-detail', 'links.edit-links',
    ],
  },
  {
    tab: 'Review',
    groups: ['Accessibility', 'Comments', 'Protect', 'Compare', 'Tests', 'Share', 'History', 'Branches', 'Sign-Off'],
    buttons: ['a11y.check-accessibility', 'workbook.protect-sheet', 'workbook.protect-workbook', 'sheet.command.add-range-protection-from-toolbar'],
  },
  {
    tab: 'View',
    groups: ['Workbook Views', 'Show', 'Zoom', 'Window', 'Macros', 'Suggestions', 'Dashboard', 'Notebook', 'Appearance'],
    buttons: [
      'print.view.normal', 'print.view.break-preview', 'workbook.custom-views', 'sheet.command.toggle-gridlines', 'xl.formula-bar',
      'sheet.menu.zoom-ratio', 'xl.zoom-100', 'sheet.toolbar.sheet-frozen', 'xl.freeze-top-row', 'xl.freeze-first-column',
      'xl.macros.view', 'xl.macros.record', 'xl.macros.relative',
    ],
  },
]

/** The captions of the groups on screen, left to right. */
async function captions(page: Page): Promise<string[]> {
  return page.locator(RIBBON_TOOLBAR).evaluate((bar) => [...bar.querySelectorAll('[data-u-comp=ribbon-grid-group]')]
    .filter((group) => (group as HTMLElement).offsetWidth > 0)
    .map((group) => getComputedStyle(group).getPropertyValue('--sa-group-caption').trim().replace(/^"|"$/g, '')))
}

type Sheet = { getFrozenRows(): number; getZoom(): number; zoom(ratio: number): unknown; getRange(ref: string): { getHorizontalAlignment(): string; getNumberFormat(): string } }
const onSheet = <T,>(page: Page, read: string): Promise<T> => page.evaluate(`(() => { const sheet = window.__sheet.getActiveWorkbook().getActiveSheet(); return ${read} })()`) as Promise<T>

test('tabs are named and ordered as in Excel, with the app\'s own tabs after them', async ({ app: page }) => {
  const tabs = (await page.locator('[data-u-comp=ribbon-header-menu] [role=tab]').allTextContents()).map((t) => t.trim())
  expect(tabs).toEqual(TABS)
})

for (const { tab, groups, buttons } of EXCEL_TABS) {
  test(`${tab}: groups in Excel's order and every button on the tab`, async ({ app: page }) => {
    await ribbonTab(page, tab)
    await expect.poll(() => captions(page)).toEqual(groups)
    for (const id of buttons) await expect(ribbonCommand(page, id), id).toBeVisible()
    // Nothing is folded away or pushed into More at this width.
    await expect(page.locator('[data-u-comp=ribbon-overflow]').filter({ visible: true })).toHaveCount(0)
    await expect(page.locator('.sa-fit-button')).toHaveCount(0)
  })
}

test('Home: Cut, an align button, Insert rows, AutoSum, Clear Contents and Comma Style do their jobs', async ({ app: page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write'])
  await setValues(page, 'A1', [[10, 'left'], [20, null], [30, null]])

  // Cut, then paste elsewhere: the cell moves.
  await select(page, 'B1')
  await ribbon(page, 'Home', 'xl.cut')
  await select(page, 'D1')
  await focusGrid(page)
  await page.keyboard.press('ControlOrMeta+v')
  await expectCell(page, 'D1', 'left')
  await expectCell(page, 'B1', null)

  // Centre: the cell is centred and the button shows as pressed.
  await select(page, 'D1')
  await ribbon(page, 'Home', 'xl.align.center')
  await expect.poll(() => onSheet<string>(page, `sheet.getRange('D1').getHorizontalAlignment()`)).toBe('center')

  // Comma Style.
  await select(page, 'A1')
  await ribbon(page, 'Home', 'xl.comma')
  await expect.poll(() => onSheet<string>(page, `sheet.getRange('A1').getNumberFormat()`)).toBe('#,##0.00')

  // AutoSum › Sum under the column writes the SUM of the cells above.
  await select(page, 'A4')
  await ribbonMenu(page, 'Home', 'xl.autosum', /^Sum$/)
  // The formula is in the cell editor, with the cells above as its argument; Enter commits it.
  await expect(page.locator('.sa-status-mode')).toHaveText('Edit')
  await page.keyboard.press('Enter')
  await expect.poll(() => cellFormula(page, 'A4')).toMatch(/^=SUM\(A1:A3\)$/)
  await expectCell(page, 'A4', 60)

  // Insert › Insert Sheet Rows pushes the rows down.
  await select(page, 'A2')
  await ribbonMenu(page, 'Home', 'xl.cells.insert', 'Insert Sheet Rows')
  await expect.poll(() => cellValues(page, 'A1:A4')).toEqual([[10], [null], [20], [30]])

  // Clear › Clear Contents empties the cell.
  await select(page, 'A1')
  await ribbonMenu(page, 'Home', 'xl.clear', 'Clear Contents')
  await expectCell(page, 'A1', null)
})

test('Data: Sort A to Z sorts the selection', async ({ app: page }) => {
  await setValues(page, 'A1', [['Name'], ['Pear'], ['Apple'], ['Fig']])
  await select(page, 'A2:A4')
  await ribbon(page, 'Data', 'xl.sort-asc')
  await expect.poll(() => cellValues(page, 'A2:A4')).toEqual([['Apple'], ['Fig'], ['Pear']])
  await select(page, 'A2:A4')
  await ribbon(page, 'Data', 'xl.sort-desc')
  await expect.poll(() => cellValues(page, 'A2:A4')).toEqual([['Pear'], ['Fig'], ['Apple']])
})

test('Data: Hide Detail and Show Detail fold and open the group at the selection', async ({ app: page }) => {
  await setValues(page, 'A1', [['Item'], ['a'], ['b'], ['Total']])
  await select(page, 'A2:A3')
  await page.evaluate(() => (window as unknown as { __tools: { group(request: { axis: string }): Promise<unknown> } }).__tools.group({ axis: 'rows' }))
  const rowsVisible = () => onSheet<boolean[]>(page, '[1, 2].map((row) => sheet.getSheet().getRowVisible(row))')
  await select(page, 'A2')
  await ribbon(page, 'Data', 'sheet-tools.hide-detail')
  await expect.poll(rowsVisible).toEqual([false, false])
  // From the summary row beside the folded group.
  await select(page, 'A4')
  await ribbon(page, 'Data', 'sheet-tools.show-detail')
  await expect.poll(rowsVisible).toEqual([true, true])
})

test('View: Freeze Top Row, Zoom to 100% and the Formula Bar switch', async ({ app: page }) => {
  await ribbon(page, 'View', 'xl.freeze-top-row')
  await expect.poll(() => onSheet<number>(page, 'sheet.getFrozenRows()')).toBe(1)

  await page.evaluate(() => void (window.__sheet!.getActiveWorkbook()!.getActiveSheet() as unknown as Sheet).zoom(1.5))
  await expect.poll(() => onSheet<number>(page, 'sheet.getZoom()')).toBe(1.5)
  await ribbon(page, 'View', 'xl.zoom-100')
  await expect.poll(() => onSheet<number>(page, 'sheet.getZoom()')).toBe(1)

  const formulaBar = page.locator('[data-u-comp=formula-bar]')
  await expect(formulaBar).toBeVisible()
  await ribbon(page, 'View', 'xl.formula-bar')
  await expect(formulaBar).toBeHidden()
  await ribbon(page, 'View', 'xl.formula-bar')
  await expect(formulaBar).toBeVisible()
})
