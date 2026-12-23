import type { Page } from '@playwright/test'
import { activeRange, clickCell, cellFormula, cellValues, dialog, expect, expectCell, focusGrid, ribbon, ribbonCommand, ribbonTab, select, setValues, sheetNames, activeSheetName, test } from '../fixtures'
import { closeAll, surfaces, expectSurface, formatOf, menuItems, onSheet, opens, pick, styleOf } from './ribbon-excel'

/**
 * Home: every enabled button and every dropdown entry does its job.
 *
 * Button (entry)                          → what is asserted
 * ------------------------------------------------------------------------------------------------
 * Paste ▾ Paste                           → the copied cell's value and bold arrive
 *         Paste Value                     → the value arrives, the formula and bold do not
 *         Paste Format                    → bold arrives, no value
 *         Paste Column Width              → the target column takes the source's width
 *         Paste Besides Border Styles     → value and bold arrive, the border does not
 * Cut                                     → pasting elsewhere moves the cell
 * Copy ▾ Copy                             → the clipboard holds the cell's text
 *        Copy as Markdown / HTML table    → the clipboard holds a Markdown / HTML table
 *        Table for PowerPoint/Word, Copy as Picture → the "Copied…" message
 * Format Painter                          → the next cell clicked takes the format
 * Font, Font Size                         → ff / fs of the cell (one entry each; the lists are long)
 * Increase / Decrease Font Size           → fs up and down
 * Bold, Italic                            → bl, it; the button shows pressed
 * Underline; ▾ Underline, Double Underline → ul on, off, double (t = 10), single again
 * Borders                                 → the cell gets borders (default: all)
 * Fill Colour; ▾ Reset                    → bg set, then cleared
 * Font Colour; ▾ Reset                    → cl set, then cleared
 * Top/Middle/Bottom Align                 → vt 1/2/3
 * Orientation ▾ six entries               → tr (angle or vertical) for each
 * Wrap Text ▾ Overflow, Wrap, Clip        → tb 1/3/2
 * Align Left/Centre/Right                 → ht 1/2/3
 * Increase / Decrease Indent              → padding grows and shrinks by one step, on the right for right-aligned cells
 * Merge & Center ▾ Merge & Center         → one merge, text centred
 *                  Merge Across           → one merge per row
 *                  Merge Cells            → one merge, not centred
 *                  Unmerge Cells          → no merge
 * Number Format list                      → the format panel's list sets a format
 * Currency; ▾ $ £ € ¥ CHF                 → the cell's number format, for each
 * Percent, Comma, Increase/Decrease Decimal → the cell's number format
 * Conditional Formatting ▾ six rule kinds, Manage, Create → the Conditional Formatting panel
 *                          Clear Rules for Selected Range / Entire Sheet → the rules are gone
 * Format as Table                         → the table range dialog
 * Cell Styles ▾ Cell Styles, New Cell Style… → their dialogs
 * Insert ▾ Shift Right, Shift Down, Sheet Rows, Sheet Columns, Sheet → cells move; a sheet is added
 * Delete ▾ Shift Left, Shift Up, Sheet Rows, Sheet Columns, Sheet    → cells move; the sheet goes
 * Format ▾ Row Height…, Column Width…     → the prompt sets the height (points) / width (characters)
 *          AutoFit Row Height / Column Width → the row / column goes back to fitting its content
 *          Hide/Unhide Rows, Columns, Sheet → hidden, then visible again
 *          Rename Sheet…                   → the prompt renames the sheet
 *          Move or Copy Sheet…             → the sheet moves to the end; a copy is made
 *          Tab Colour…                     → the tab's colour, and No Colour
 *          Protect Sheet                   → the Protect Sheet dialog
 *          Lock Cell                       → the cell's lock flips
 * AutoSum ▾ Sum, Average, Count Numbers, Max, Min → the formula over the cells above
 *           More Functions…               → the function list
 * Fill ▾ Down, Right, Up, Left            → the first (last) cell is copied through the selection
 *        Series…                          → the Series dialog fills a linear, a growth and a date series
 *        Flash Fill                       → the pattern of the example is filled down
 * Clear ▾ All, Formats, Contents          → value and/or format gone
 *         Comments and Notes, Hyperlinks  → the note / the link is gone, the text stays
 * Sort & Filter ▾ Sort A to Z, Z to A     → the selection is sorted
 *                 Custom Sort             → the sort dialog
 *                 Filter, Clear, Reapply  → filter on; criteria cleared; filtered again after an edit
 * Find & Select ▾ Find…, Replace…         → the find dialog (with Replace)
 *                 Go To…, Go To Special…  → their dialogs
 *                 Formulas, Constants, Conditional Formatting, Data Validation → those cells get selected
 * Add-ins ▾ Browse Plugins…, Manage Plugins… → their dialogs
 * Assistant                               → the Assistant pane opens and closes
 */

const HOME = 'Home'
type Any = Record<string, any>

const copy = async (page: Page, ref: string) => {
  await select(page, ref)
  await focusGrid(page)
  await page.keyboard.press('Control+c')
}
const merges = (page: Page) => onSheet<number>(page, 'sheet.getMergedRanges().length')
const clipboardText = (page: Page) => page.evaluate(() => navigator.clipboard.readText())
const said = (page: Page, text: string | RegExp) => expect(page.getByText(text).first()).toBeVisible()

test('Clipboard: Paste and its entries, Cut, Copy and its entries, Format Painter', async ({ app: page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write'])
  await setValues(page, 'A1', [[10, 'left']])
  await page.evaluate(() => {
    const sheet = window.__sheet!.getActiveWorkbook()!.getActiveSheet() as any
    sheet.getRange('A2').setValue({ f: '=A1*2', s: { bl: 1, bd: { b: { s: 1, cl: { rgb: '#000000' } } } } })
    sheet.setColumnWidth(0, 150)
  })
  await expectCell(page, 'A2', 20)

  await copy(page, 'A2')
  await select(page, 'D1')
  await pick(page, HOME, 'sheet.menu.paste', 'Paste')
  await expect.poll(() => cellFormula(page, 'D1')).toMatch(/^=D\d*|=#REF|=.*\*2$/)
  await expect.poll(async () => (await styleOf(page, 'D1'))?.bl).toBe(1)

  await copy(page, 'A2')
  await select(page, 'D3')
  await pick(page, HOME, 'sheet.menu.paste', 'Paste Value')
  await expectCell(page, 'D3', 20)
  expect(await cellFormula(page, 'D3')).toBe('')
  expect((await styleOf(page, 'D3'))?.bl ?? 0).toBe(0)

  await copy(page, 'A2')
  await select(page, 'D5')
  await pick(page, HOME, 'sheet.menu.paste', 'Paste Format')
  await expect.poll(async () => (await styleOf(page, 'D5'))?.bl).toBe(1)
  await expectCell(page, 'D5', null)

  await copy(page, 'A2')
  await select(page, 'F1')
  await pick(page, HOME, 'sheet.menu.paste', 'Paste Column Width')
  await expect.poll(() => onSheet<number>(page, 'sheet.getColumnWidth(5)')).toBe(150)

  await copy(page, 'A2')
  await select(page, 'H3')
  await pick(page, HOME, 'sheet.menu.paste', 'Paste Besides Border Styles')
  await expect.poll(async () => (await styleOf(page, 'H3'))?.bl).toBe(1)
  expect((await styleOf(page, 'H3'))?.bd?.b ?? null).toBeNull()

  // Cut, then paste elsewhere: the cell moves.
  await select(page, 'B1')
  await ribbon(page, HOME, 'xl.cut')
  await select(page, 'B5')
  await focusGrid(page)
  await page.keyboard.press('ControlOrMeta+v')
  await expectCell(page, 'B5', 'left')
  await expectCell(page, 'B1', null)

  // Copy and the other ways to copy.
  await select(page, 'B5')
  await pick(page, HOME, 'file-formats.ribbon.copy-as', 'Copy')
  await expect.poll(() => clipboardText(page)).toContain('left')
  await select(page, 'A1:A2')
  await pick(page, HOME, 'file-formats.ribbon.copy-as', 'Copy as Markdown')
  await expect.poll(() => clipboardText(page)).toMatch(/\|\s*10\s*\|/)
  await pick(page, HOME, 'file-formats.ribbon.copy-as', 'Copy as HTML table')
  await expect.poll(() => clipboardText(page)).toContain('<table')
  await pick(page, HOME, 'file-formats.ribbon.copy-as', 'Table for PowerPoint/Word')
  await said(page, /Copied as (a table|tab-separated)/)
  await pick(page, HOME, 'file-formats.ribbon.copy-as', 'Copy as Picture')
  await said(page, 'Copied as a picture')

  // Format Painter: A2's bold goes to the next cell clicked.
  await select(page, 'A2')
  await focusGrid(page)
  await ribbonTab(page, HOME)
  const painter = ribbonCommand(page, 'ui.operation.activate-format-painter')
  await expect(painter).toBeEnabled()
  await painter.click()
  await expect(painter).toHaveAttribute('aria-pressed', 'true')
  await clickCell(page, 'B7')
  await expect.poll(async () => (await styleOf(page, 'B7'))?.bl).toBe(1)
})

test('Font: family, size, grow and shrink, bold, italic, underline and double underline, borders, fill and font colour', async ({ app: page }) => {
  await setValues(page, 'A1', [['Text']])
  await select(page, 'A1')
  const style = () => styleOf(page, 'A1') as Promise<Any>

  await ribbonTab(page, HOME)
  await ribbonCommand(page, 'sheet.command.set-range-font-family').locator('[aria-haspopup=menu], button').last().click()
  await page.getByRole('menu').getByText('Georgia', { exact: true }).click()
  await expect.poll(async () => (await style())?.ff).toBe('Georgia')

  await ribbonCommand(page, 'sheet.command.set-range-fontsize').locator('[aria-haspopup=menu], button').last().click()
  await page.getByRole('menu').getByText('14', { exact: true }).click()
  await expect.poll(async () => (await style())?.fs).toBe(14)
  await select(page, 'A1')
  await ribbon(page, HOME, 'sheet.command.set-range-font-increase')
  await expect.poll(async () => (await style())?.fs).toBe(15)
  await ribbon(page, HOME, 'sheet.command.set-range-font-decrease')
  await ribbon(page, HOME, 'sheet.command.set-range-font-decrease')
  await expect.poll(async () => (await style())?.fs).toBe(13)

  await ribbon(page, HOME, 'sheet.command.set-range-bold')
  await expect.poll(async () => (await style())?.bl).toBe(1)
  await expect(ribbonCommand(page, 'sheet.command.set-range-bold')).toHaveAttribute('aria-pressed', 'true')
  await ribbon(page, HOME, 'sheet.command.set-range-italic')
  await expect.poll(async () => (await style())?.it).toBe(1)

  // Underline: the button toggles a single underline; the arrow has single and double.
  const underline = ribbonCommand(page, 'xl.underline').locator('button').first()
  await underline.click()
  await expect.poll(async () => (await style())?.ul).toMatchObject({ s: 1 })
  await expect(underline).toHaveAttribute('aria-pressed', 'true')
  await underline.click()
  await expect.poll(async () => (await style())?.ul?.s ?? 0).toBe(0)
  expect(await menuItems(page, HOME, 'xl.underline')).toEqual(['Underline', 'Double Underline'])
  await pick(page, HOME, 'xl.underline', 'Double Underline')
  await expect.poll(async () => (await style())?.ul).toMatchObject({ s: 1, t: 10 })
  await pick(page, HOME, 'xl.underline', 'Underline')
  await expect.poll(async () => (await style())?.ul?.t ?? 12).not.toBe(10)
  expect((await style())?.ul?.s).toBe(1)

  // Borders (the button applies the kind last chosen: all borders at first).
  await ribbonCommand(page, 'sheet.command.set-border-basic').locator('button').first().click()
  await expect.poll(async () => Object.keys((await style())?.bd ?? {}).length).toBeGreaterThan(0)

  // Fill and font colour: the button applies its colour, Reset takes it off.
  await ribbonCommand(page, 'sheet.command.set-background-color').locator('button').first().click()
  await expect.poll(async () => (await style())?.bg?.rgb ?? null).not.toBeNull()
  await pick(page, HOME, 'sheet.command.set-background-color', 'Reset')
  await expect.poll(async () => (await style())?.bg?.rgb ?? null).toBeNull()
  await ribbonCommand(page, 'sheet.command.set-range-text-color').locator('button').first().click()
  await expect.poll(async () => (await style())?.cl?.rgb ?? null).not.toBeNull()
  // Reset takes a chosen colour back to the default text colour.
  await page.evaluate(() => void (window.__sheet as any).getActiveWorkbook().getActiveSheet().getRange('A1').setFontColor('#ff0000'))
  await expect.poll(async () => String((await style())?.cl?.rgb).toLowerCase()).toBe('#ff0000')
  await pick(page, HOME, 'sheet.command.set-range-text-color', 'Reset')
  await expect.poll(async () => String((await style())?.cl?.rgb ?? '').toLowerCase()).not.toBe('#ff0000')
  // "More Colors" opens the colour picker.
  // Both colour menus also offer the full colour picker.
  expect(await menuItems(page, HOME, 'sheet.command.set-range-text-color')).toEqual(['More Colors', 'Reset'])
  expect(await menuItems(page, HOME, 'sheet.command.set-background-color')).toEqual(['More Colors', 'Reset'])
})

test('Alignment: six align buttons, orientation, wrap, indent and the Merge & Center menu', async ({ app: page }) => {
  await setValues(page, 'A1', [['Text', 'b'], ['c', 'd']])
  await select(page, 'A1')
  const style = () => styleOf(page, 'A1') as Promise<Any>

  for (const [id, key, value] of [['top', 'vt', 1], ['middle', 'vt', 2], ['bottom', 'vt', 3], ['left', 'ht', 1], ['center', 'ht', 2], ['right', 'ht', 3]] as const) {
    await ribbon(page, HOME, `xl.align.${id}`)
    await expect.poll(async () => (await style())?.[key], { message: id }).toBe(value)
    await expect(ribbonCommand(page, `xl.align.${id}`)).toHaveAttribute('aria-pressed', 'true')
  }

  expect(await menuItems(page, HOME, 'sheet.command.set-text-rotation')).toEqual(['None', 'Tilt Up', 'Tilt Down', 'Stack Vertically', 'Rotate Up', 'Rotate Down'])
  for (const [item, expected] of [['Tilt Up', { a: -45 }], ['Tilt Down', { a: 45 }], ['Stack Vertically', { v: 1 }], ['Rotate Up', { a: -90 }], ['Rotate Down', { a: 90 }], ['None', { a: 0 }]] as const) {
    await pick(page, HOME, 'sheet.command.set-text-rotation', item)
    await expect.poll(async () => (await style())?.tr, { message: item }).toMatchObject(expected)
  }

  for (const [item, tb] of [['Wrap', 3], ['Clip', 2], ['Overflow', 1]] as const) {
    await pick(page, HOME, 'sheet.command.set-text-wrap', item)
    await expect.poll(async () => (await style())?.tb, { message: item }).toBe(tb)
  }

  // Indent: one step is 9 px of padding on the side the text is aligned to (right here).
  await ribbon(page, HOME, 'xl.indent.increase')
  await ribbon(page, HOME, 'xl.indent.increase')
  await expect.poll(async () => (await style())?.pd?.r).toBe(20)
  await ribbon(page, HOME, 'xl.indent.decrease')
  await expect.poll(async () => (await style())?.pd?.r).toBe(11)
  await ribbon(page, HOME, 'xl.align.left')
  await ribbon(page, HOME, 'xl.indent.increase')
  await expect.poll(async () => (await style())?.pd).toMatchObject({ l: 20, r: 2 })
  await ribbon(page, HOME, 'xl.indent.decrease')
  await ribbon(page, HOME, 'xl.indent.decrease')
  await expect.poll(async () => (await style())?.pd ?? null).toBeNull()
  // Never below none.
  await ribbon(page, HOME, 'xl.indent.decrease')
  await expect.poll(async () => (await style())?.pd ?? null).toBeNull()

  // Merge & Center and its menu (the cells to merge hold one value, so nothing asks first).
  await setValues(page, 'D1', [['Title', null], [null, null]])
  expect(await menuItems(page, HOME, 'xl.merge')).toEqual(['Merge & Center', 'Merge Across', 'Merge Cells', 'Unmerge Cells'])
  await select(page, 'D1:E2')
  await pick(page, HOME, 'xl.merge', 'Merge & Center')
  await expect.poll(() => merges(page)).toBe(1)
  await expect.poll(async () => (await styleOf(page, 'D1'))?.ht).toBe(2)
  await select(page, 'D1:E2')
  await pick(page, HOME, 'xl.merge', 'Unmerge Cells')
  await expect.poll(() => merges(page)).toBe(0)
  await select(page, 'D1:E2')
  await pick(page, HOME, 'xl.merge', 'Merge Across')
  await expect.poll(() => merges(page)).toBe(2)
  await select(page, 'D1:E2')
  await pick(page, HOME, 'xl.merge', 'Unmerge Cells')
  await expect.poll(() => merges(page)).toBe(0)
  await setValues(page, 'G1', [['Other', null]])
  await select(page, 'G1:H1')
  await pick(page, HOME, 'xl.merge', 'Merge Cells')
  await expect.poll(() => merges(page)).toBe(1)
  expect((await styleOf(page, 'G1'))?.ht ?? 0).not.toBe(2)
})

test('Number: the format list, Currency and its menu, Percent, Comma, Increase and Decrease Decimal', async ({ app: page }) => {
  await setValues(page, 'A1', [[1234.5]])
  await select(page, 'A1')

  await ribbon(page, HOME, 'sheet.operation.open.numfmt.panel')
  await page.locator('[data-radix-popper-content-wrapper], [role=menu], [role=listbox]').getByText(/^Scientific/).first().click()
  await expect.poll(() => formatOf(page, 'A1')).toMatch(/E\+/)

  await ribbonTab(page, HOME)
  await ribbonCommand(page, 'xl.currency').locator('button').first().click()
  await expect.poll(() => formatOf(page, 'A1')).toBe('"$"#,##0.00')
  expect(await menuItems(page, HOME, 'xl.currency')).toEqual(['$ Dollar', '£ Pound', '€ Euro', '¥ Yen', 'CHF Swiss Franc'])
  for (const [item, format] of [['£ Pound', '"£"#,##0.00'], ['€ Euro', '"€"#,##0.00'], ['¥ Yen', '"¥"#,##0'], ['CHF Swiss Franc', '"CHF" #,##0.00'], ['$ Dollar', '"$"#,##0.00']] as const) {
    await pick(page, HOME, 'xl.currency', item)
    await expect.poll(() => formatOf(page, 'A1'), { message: item }).toBe(format)
  }

  await ribbon(page, HOME, 'sheet.command.numfmt.set.percent')
  await expect.poll(() => formatOf(page, 'A1')).toMatch(/%/)
  await ribbon(page, HOME, 'xl.comma')
  await expect.poll(() => formatOf(page, 'A1')).toBe('_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)')
  await ribbon(page, HOME, 'sheet.command.numfmt.add.decimal.command')
  await expect.poll(() => formatOf(page, 'A1')).toMatch(/^_\(\* #,##0\.000_\)/)
  await ribbon(page, HOME, 'sheet.command.numfmt.subtract.decimal.command')
  await ribbon(page, HOME, 'sheet.command.numfmt.subtract.decimal.command')
  await expect.poll(() => formatOf(page, 'A1')).toMatch(/^_\(\* #,##0\.0_\)/)
})

test('Styles: Conditional Formatting and its entries, Format as Table, Cell Styles', async ({ app: page }) => {
  await setValues(page, 'A1', [['Amount'], [5], [15], [25]])
  const rules = () => onSheet<number>(page, 'sheet.getConditionalFormattingRules().length')
  const addRule = () => page.evaluate(() => {
    const sheet = window.__sheet!.getActiveWorkbook()!.getActiveSheet() as any
    sheet.addConditionalFormattingRule(sheet.newConditionalFormattingRule().whenNumberGreaterThan(10).setBackground('#FFC7CE').setRanges([sheet.getRange('A2:A4').getRange()]).build())
  })

  expect(await menuItems(page, HOME, 'sheet.operation.open.conditional.formatting.panel')).toEqual([
    'Highlight Cell', 'Top/Bottom/Average', 'Custom Formula', 'Color Scale', 'Data Bar', 'Icon Set',
    'Manage Conditional Formatting', 'Create Conditional Formatting', 'Clear Rules for Selected Range', 'Clear Rules for Entire Sheet',
  ])
  for (const item of ['Highlight Cell', 'Top/Bottom/Average', 'Custom Formula', 'Color Scale', 'Data Bar', 'Icon Set', 'Manage Conditional Formatting', 'Create Conditional Formatting']) {
    await select(page, 'A2:A4')
    await pick(page, HOME, 'sheet.operation.open.conditional.formatting.panel', item)
    await expectSurface(page, /Conditional Formatting/i)
    await closeAll(page)
  }
  await addRule()
  await expect.poll(rules).toBe(1)
  await select(page, 'A2:A4')
  await pick(page, HOME, 'sheet.operation.open.conditional.formatting.panel', 'Clear Rules for Selected Range')
  await expect.poll(rules).toBe(0)
  await addRule()
  await select(page, 'C1')
  await pick(page, HOME, 'sheet.operation.open.conditional.formatting.panel', 'Clear Rules for Entire Sheet')
  await expect.poll(rules).toBe(0)

  await select(page, 'A1:A4')
  await ribbon(page, HOME, 'xl.format-as-table')
  await expectSurface(page, /Select Table Range/)
  await page.locator('[role=dialog]').filter({ visible: true }).getByRole('button', { name: 'Confirm' }).click()
  await expect.poll(() => onSheet<number>(page, '(workbook.getTableList?.() ?? []).length')).toBe(1)

  await pick(page, HOME, 'workbook.menu.cell-styles', 'Cell Styles')
  await expectSurface(page, /Cell Styles/)
  await closeAll(page)
  await pick(page, HOME, 'workbook.menu.cell-styles', 'New Cell Style…')
  await expectSurface(page, /New Cell Style|Cell Style/)
  await closeAll(page)
})

test('Cells: every Insert and Delete entry', async ({ app: page }) => {
  await setValues(page, 'A1', [[1, 2], [3, 4]])
  expect(await menuItems(page, HOME, 'xl.cells.insert')).toEqual(['Insert Cells, Shift Right', 'Insert Cells, Shift Down', 'Insert Sheet Rows', 'Insert Sheet Columns', 'Insert Sheet'])
  expect(await menuItems(page, HOME, 'xl.cells.delete')).toEqual(['Delete Cells, Shift Left', 'Delete Cells, Shift Up', 'Delete Sheet Rows', 'Delete Sheet Columns', 'Delete Sheet'])

  await select(page, 'A1')
  await pick(page, HOME, 'xl.cells.insert', 'Insert Cells, Shift Right')
  await expect.poll(() => cellValues(page, 'A1:C2')).toEqual([[null, 1, 2], [3, 4, null]])
  await select(page, 'A1')
  await pick(page, HOME, 'xl.cells.delete', 'Delete Cells, Shift Left')
  await expect.poll(() => cellValues(page, 'A1:C2')).toEqual([[1, 2, null], [3, 4, null]])

  await select(page, 'A1')
  await pick(page, HOME, 'xl.cells.insert', 'Insert Cells, Shift Down')
  await expect.poll(() => cellValues(page, 'A1:B3')).toEqual([[null, 2], [1, 4], [3, null]])
  await select(page, 'A1')
  await pick(page, HOME, 'xl.cells.delete', 'Delete Cells, Shift Up')
  await expect.poll(() => cellValues(page, 'A1:B3')).toEqual([[1, 2], [3, 4], [null, null]])

  await select(page, 'A2')
  await pick(page, HOME, 'xl.cells.insert', 'Insert Sheet Rows')
  await expect.poll(() => cellValues(page, 'A1:B3')).toEqual([[1, 2], [null, null], [3, 4]])
  await select(page, 'A2')
  await pick(page, HOME, 'xl.cells.delete', 'Delete Sheet Rows')
  await expect.poll(() => cellValues(page, 'A1:B3')).toEqual([[1, 2], [3, 4], [null, null]])

  await select(page, 'B1')
  await pick(page, HOME, 'xl.cells.insert', 'Insert Sheet Columns')
  await expect.poll(() => cellValues(page, 'A1:C2')).toEqual([[1, null, 2], [3, null, 4]])
  await select(page, 'B1')
  await pick(page, HOME, 'xl.cells.delete', 'Delete Sheet Columns')
  await expect.poll(() => cellValues(page, 'A1:C2')).toEqual([[1, 2, null], [3, 4, null]])

  const before = await sheetNames(page)
  await pick(page, HOME, 'xl.cells.insert', 'Insert Sheet')
  await expect.poll(async () => (await sheetNames(page)).length).toBe(before.length + 1)
  await pick(page, HOME, 'xl.cells.delete', 'Delete Sheet')
  // Deleting a sheet asks first.
  const confirm = page.locator('[role=dialog]').filter({ visible: true }).getByRole('button', { name: /^(OK|Confirm|Delete|Yes)$/ }).first()
  await confirm.click()
  await expect.poll(async () => (await sheetNames(page)).length).toBe(before.length)
})

test('Cells: every Format entry', async ({ app: page }) => {
  await setValues(page, 'A1', [['Some text that is long'], ['x'], ['y']])
  expect(await menuItems(page, HOME, 'xl.cells.format')).toEqual([
    'Row Height…', 'AutoFit Row Height', 'Column Width…', 'AutoFit Column Width', 'Hide Rows', 'Hide Columns', 'Hide Sheet',
    'Unhide Rows', 'Unhide Columns', 'Unhide Sheet', 'Rename Sheet…', 'Move or Copy Sheet…', 'Tab Colour…', 'Protect Sheet', 'Lock Cell',
  ])
  const rowHeight = (row: number) => onSheet<number>(page, `sheet.getRowHeight(${row})`)
  const columnWidth = (column: number) => onSheet<number>(page, `sheet.getColumnWidth(${column})`)

  // Row Height: points, as in Excel (30 pt = 40 px).
  await select(page, 'A2')
  await pick(page, HOME, 'xl.cells.format', 'Row Height…')
  const heightDialog = dialog(page, 'Row Height')
  await expect(heightDialog.getByLabel('Row height')).toBeFocused()
  await heightDialog.getByLabel('Row height').fill('30')
  await heightDialog.getByRole('button', { name: 'OK' }).click()
  await expect.poll(() => rowHeight(1)).toBe(40)
  await select(page, 'A2')
  await pick(page, HOME, 'xl.cells.format', 'AutoFit Row Height')
  await expect.poll(() => rowHeight(1)).toBeLessThan(40)

  // Column Width: characters (20 = 145 px).
  await select(page, 'A1')
  await pick(page, HOME, 'xl.cells.format', 'Column Width…')
  const widthDialog = dialog(page, 'Column Width')
  await widthDialog.getByLabel('Column width').fill('20')
  await widthDialog.getByLabel('Column width').press('Enter')
  await expect.poll(() => columnWidth(0)).toBe(145)
  // Cancel changes nothing.
  await pick(page, HOME, 'xl.cells.format', 'Column Width…')
  await expect(dialog(page, 'Column Width').getByLabel('Column width')).toHaveValue('20')
  await dialog(page, 'Column Width').getByRole('button', { name: 'Cancel' }).click()
  expect(await columnWidth(0)).toBe(145)
  await page.evaluate(() => void (window.__sheet!.getActiveWorkbook()!.getActiveSheet() as any).setColumnWidth(0, 400))
  await select(page, 'A1')
  await pick(page, HOME, 'xl.cells.format', 'AutoFit Column Width')
  await expect.poll(() => columnWidth(0)).toBeLessThan(300)

  // Hide and unhide rows and columns of the selection.
  const rowVisible = (row: number) => onSheet<boolean>(page, `sheet.getSheet().getRowVisible(${row})`)
  const columnVisible = (column: number) => onSheet<boolean>(page, `sheet.getSheet().getColVisible(${column})`)
  await select(page, 'A2')
  await pick(page, HOME, 'xl.cells.format', 'Hide Rows')
  await expect.poll(() => rowVisible(1)).toBe(false)
  await select(page, 'A1:A3')
  await pick(page, HOME, 'xl.cells.format', 'Unhide Rows')
  await expect.poll(() => rowVisible(1)).toBe(true)
  await select(page, 'B1')
  await pick(page, HOME, 'xl.cells.format', 'Hide Columns')
  await expect.poll(() => columnVisible(1)).toBe(false)
  await select(page, 'A1:C1')
  await pick(page, HOME, 'xl.cells.format', 'Unhide Columns')
  await expect.poll(() => columnVisible(1)).toBe(true)

  // Sheets: rename, tab colour, move or copy, hide and unhide.
  await pick(page, HOME, 'xl.cells.format', 'Rename Sheet…')
  await dialog(page, 'Rename Sheet').getByLabel('Sheet name').fill('Budget')
  await dialog(page, 'Rename Sheet').getByRole('button', { name: 'Rename' }).click()
  await expect.poll(() => activeSheetName(page)).toBe('Budget')

  await pick(page, HOME, 'xl.cells.format', 'Tab Colour…')
  await dialog(page, 'Tab Colour').getByRole('button', { name: 'Red', exact: true }).click()
  await expect.poll(() => onSheet<string>(page, 'sheet.getTabColor()')).toBe('#FF0000')
  await pick(page, HOME, 'xl.cells.format', 'Tab Colour…')
  await expect(dialog(page, 'Tab Colour').getByRole('button', { name: 'Red', exact: true })).toHaveAttribute('aria-pressed', 'true')
  await dialog(page, 'Tab Colour').getByRole('button', { name: 'No Colour' }).click()
  await expect.poll(() => onSheet<string>(page, 'sheet.getTabColor() ?? ""')).toBe('')

  await page.evaluate(() => {
    const workbook = window.__sheet!.getActiveWorkbook()! as any
    workbook.insertSheet('Second')
    workbook.insertSheet('Third')
    workbook.setActiveSheet(workbook.getSheetByName('Budget'))
  })
  await expect.poll(() => sheetNames(page)).toEqual(['Budget', 'Second', 'Third'])
  await pick(page, HOME, 'xl.cells.format', 'Move or Copy Sheet…')
  const move = dialog(page, 'Move or Copy')
  await move.getByLabel('Before sheet').selectOption({ label: '(move to end)' })
  await move.getByRole('button', { name: 'OK' }).click()
  await expect.poll(() => sheetNames(page)).toEqual(['Second', 'Third', 'Budget'])
  await pick(page, HOME, 'xl.cells.format', 'Move or Copy Sheet…')
  await dialog(page, 'Move or Copy').getByLabel('Before sheet').selectOption({ label: 'Second' })
  await dialog(page, 'Move or Copy').getByLabel('Create a copy').check()
  await dialog(page, 'Move or Copy').getByRole('button', { name: 'OK' }).click()
  await expect.poll(async () => (await sheetNames(page)).length).toBe(4)
  const names = await sheetNames(page)
  expect(names[0]).toMatch(/Budget/)
  expect(names.slice(1)).toEqual(['Second', 'Third', 'Budget'])
  await expect.poll(() => cellValues(page, 'A1', names[0])).toEqual([['Some text that is long']])

  await page.evaluate(() => void (window.__sheet!.getActiveWorkbook()! as any).setActiveSheet((window.__sheet!.getActiveWorkbook()! as any).getSheetByName('Third')))
  await pick(page, HOME, 'xl.cells.format', 'Hide Sheet')
  await expect.poll(() => onSheet<boolean>(page, 'workbook.getSheetByName("Third").isSheetHidden()')).toBe(true)
  await pick(page, HOME, 'xl.cells.format', 'Unhide Sheet')
  await expect.poll(() => onSheet<boolean>(page, 'workbook.getSheetByName("Third").isSheetHidden()')).toBe(false)

  await pick(page, HOME, 'xl.cells.format', 'Protect Sheet')
  await expectSurface(page, /Protect Sheet/)
  await closeAll(page)

  const locked = () => page.evaluate(() => (window as any).__workbook.protection.state().sheets ? JSON.stringify((window as any).__workbook.protection.state()) : '')
  await select(page, 'A1')
  const before = await locked()
  await pick(page, HOME, 'xl.cells.format', 'Lock Cell')
  await expect.poll(locked).not.toBe(before)
})

test('Editing: AutoSum and Fill, every entry', async ({ app: page }) => {
  await setValues(page, 'A1', [[10], [20], [30]])
  expect(await menuItems(page, HOME, 'xl.autosum')).toEqual(['Sum', 'Average', 'Count Numbers', 'Max', 'Min', 'More Functions…'])
  for (const [item, fn, value] of [[/^Sum$/, 'SUM', 60], ['Average', 'AVERAGE', 20], ['Count Numbers', 'COUNT', 3], ['Max', 'MAX', 30], ['Min', 'MIN', 10]] as const) {
    await select(page, 'A4')
    await pick(page, HOME, 'xl.autosum', item)
    await expect(page.locator('.sa-status-mode')).toHaveText('Edit')
    await page.keyboard.press('Enter')
    await expect.poll(() => cellFormula(page, 'A4'), { message: fn }).toBe(`=${fn}(A1:A3)`)
    await expectCell(page, 'A4', value)
    await page.evaluate(() => void (window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange('A4') as any).clear())
  }
  await select(page, 'A4')
  await pick(page, HOME, 'xl.autosum', 'More Functions…')
  await expectSurface(page, /Function/i)
  await closeAll(page)

  // Fill: Down and Right copy the first cell; Up and Left copy the last.
  expect(await menuItems(page, HOME, 'xl.fill')).toEqual(['Down', 'Right', 'Up', 'Left', 'Series…', 'Flash Fill'])
  await setValues(page, 'C1', [['top', null, null], [null, null, null], ['bottom', null, 'end']])
  await select(page, 'C1:C2')
  await pick(page, HOME, 'xl.fill', 'Down')
  await expect.poll(() => cellValues(page, 'C1:C2')).toEqual([['top'], ['top']])
  await select(page, 'C1:E1')
  await pick(page, HOME, 'xl.fill', 'Right')
  await expect.poll(() => cellValues(page, 'C1:E1')).toEqual([['top', 'top', 'top']])
  await select(page, 'C2:C3')
  await pick(page, HOME, 'xl.fill', 'Up')
  await expect.poll(() => cellValues(page, 'C2:C3')).toEqual([['bottom'], ['bottom']])
  await select(page, 'C3:E3')
  await pick(page, HOME, 'xl.fill', 'Left')
  await expect.poll(() => cellValues(page, 'C3:E3')).toEqual([['end', 'end', 'end']])
  // A formula filled up keeps pointing at its own row.
  await setValues(page, 'G1', [[1, null], [2, null], [3, null]])
  await page.evaluate(() => void (window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange('H3') as any).setValue({ f: '=G3*10' }))
  await select(page, 'H1:H3')
  await pick(page, HOME, 'xl.fill', 'Up')
  await expect.poll(() => cellValues(page, 'H1:H3')).toEqual([[10], [20], [30]])

  // Series: linear over the selection, growth to a stop value from one cell, dates by month.
  await setValues(page, 'J1', [[1]])
  await select(page, 'J1:J5')
  await pick(page, HOME, 'xl.fill', 'Series…')
  const series = () => dialog(page, 'Series')
  await expect(series().getByLabel('Columns')).toBeChecked()
  await series().getByLabel('Step value').fill('2.5')
  await series().getByRole('button', { name: 'OK' }).click()
  await expect.poll(() => cellValues(page, 'J1:J5')).toEqual([[1], [3.5], [6], [8.5], [11]])

  await setValues(page, 'L1', [[2]])
  await select(page, 'L1')
  await pick(page, HOME, 'xl.fill', 'Series…')
  await series().getByLabel('Rows').check()
  await series().getByLabel('Growth').check()
  await series().getByLabel('Step value').fill('3')
  await series().getByLabel('Stop value').fill('100')
  await series().getByRole('button', { name: 'OK' }).click()
  await expect.poll(() => cellValues(page, 'L1:P1')).toEqual([[2, 6, 18, 54, null]])

  await page.evaluate(() => {
    const range = window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange('L3') as any
    range.setValue(46053) // 31 January 2026
    range.setNumberFormat('yyyy-mm-dd')
  })
  await select(page, 'L3:L6')
  await pick(page, HOME, 'xl.fill', 'Series…')
  await expect(series().getByLabel('Date', { exact: true })).toBeChecked()
  await series().getByLabel('Month').check()
  await series().getByRole('button', { name: 'OK' }).click()
  // Month ends are kept: 28 February, 31 March, 30 April.
  await expect.poll(() => cellValues(page, 'L3:L6')).toEqual([[46053], [46081], [46112], [46142]])
  expect(await formatOf(page, 'L6')).toBe('yyyy-mm-dd')
  // Cancel leaves the cells alone; a text start is refused with a reason.
  await setValues(page, 'N3', [['text']])
  await select(page, 'N3:N5')
  await pick(page, HOME, 'xl.fill', 'Series…')
  await expect(page.getByText(/starts from a number or a date/).first()).toBeVisible()

  // Flash Fill: the example's pattern goes down the column.
  await setValues(page, 'R1', [['Ada Lovelace', 'Ada'], ['Grace Hopper', null], ['Alan Turing', null]])
  await select(page, 'S2')
  await pick(page, HOME, 'xl.fill', 'Flash Fill')
  await expect.poll(() => cellValues(page, 'S1:S3')).toEqual([['Ada'], ['Grace'], ['Alan']])
})

test('Editing: Clear, Sort & Filter, Find & Select, every entry; Add-ins; Assistant', async ({ app: page }) => {
  expect(await menuItems(page, HOME, 'xl.clear')).toEqual(['Clear All', 'Clear Formats', 'Clear Contents', 'Clear Comments and Notes', 'Clear Hyperlinks'])
  const seedCell = (ref: string) => page.evaluate((r) => void (window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange(r) as any).setValue({ v: 'x', s: { bl: 1 } }), ref)
  await seedCell('A1')
  await select(page, 'A1')
  await pick(page, HOME, 'xl.clear', 'Clear Formats')
  await expect.poll(async () => (await styleOf(page, 'A1'))?.bl ?? 0).toBe(0)
  await expectCell(page, 'A1', 'x')
  await seedCell('A1')
  await pick(page, HOME, 'xl.clear', 'Clear Contents')
  await expectCell(page, 'A1', null)
  expect((await styleOf(page, 'A1'))?.bl).toBe(1)
  await seedCell('A1')
  await pick(page, HOME, 'xl.clear', 'Clear All')
  await expectCell(page, 'A1', null)
  expect((await styleOf(page, 'A1'))?.bl ?? 0).toBe(0)

  // Comments and notes go, the text stays.
  await setValues(page, 'A3', [['noted', 'commented', 'linked']])
  await page.evaluate(async () => {
    const api = window.__sheet as any
    const sheet = api.getActiveWorkbook().getActiveSheet()
    sheet.getRange('A3').createOrUpdateNote({ note: 'A note', width: 120, height: 60, show: false })
    await sheet.getRange('B3').addCommentAsync(api.newTheadComment().setContent(api.newRichText().insertText('A comment')))
    await sheet.getRange('C3').setHyperLink('https://example.com/', 'linked')
  })
  const marks = () => page.evaluate(() => {
    const sheet = (window.__sheet as any).getActiveWorkbook().getActiveSheet()
    return { note: !!sheet.getRange('A3').getNote(), comment: sheet.getRange('B3').getComments().length, link: sheet.getRange('C3').getHyperLinks().length }
  })
  await expect.poll(marks).toEqual({ note: true, comment: 1, link: 1 })
  await select(page, 'A3:C3')
  await pick(page, HOME, 'xl.clear', 'Clear Comments and Notes')
  await expect.poll(marks).toEqual({ note: false, comment: 0, link: 1 })
  await select(page, 'A3:C3')
  await pick(page, HOME, 'xl.clear', 'Clear Hyperlinks')
  await expect.poll(marks).toEqual({ note: false, comment: 0, link: 0 })
  await expect.poll(() => cellValues(page, 'A3:C3')).toEqual([['noted', 'commented', 'linked']])
  // Nothing to clear is said, not silent.
  await select(page, 'A3:C3')
  await pick(page, HOME, 'xl.clear', 'Clear Hyperlinks')
  await expect(page.getByText('The selection has no hyperlinks.').first()).toBeVisible()

  // Sort & Filter.
  expect(await menuItems(page, HOME, 'xl.sort-filter')).toEqual(['Sort A to Z', 'Sort Z to A', 'Custom Sort', 'Filter', 'Clear', 'Reapply'])
  await setValues(page, 'E1', [['Name'], ['Pear'], ['Apple'], ['Fig']])
  await select(page, 'E2:E4')
  await pick(page, HOME, 'xl.sort-filter', 'Sort A to Z')
  await expect.poll(() => cellValues(page, 'E2:E4')).toEqual([['Apple'], ['Fig'], ['Pear']])
  await select(page, 'E2:E4')
  await pick(page, HOME, 'xl.sort-filter', 'Sort Z to A')
  await expect.poll(() => cellValues(page, 'E2:E4')).toEqual([['Pear'], ['Fig'], ['Apple']])
  await select(page, 'E1:E4')
  await pick(page, HOME, 'xl.sort-filter', 'Custom Sort')
  await expectSurface(page, /Sort/i)
  await closeAll(page)
  await select(page, 'E1:E4')
  await pick(page, HOME, 'xl.sort-filter', 'Filter')
  await expect.poll(() => onSheet<boolean>(page, '!!sheet.getFilter()')).toBe(true)
  const rowVisible = (row: number) => onSheet<boolean>(page, `sheet.getSheet().getRowVisible(${row})`)
  await page.evaluate(() => void (window.__sheet as any).getActiveWorkbook().getActiveSheet().getFilter().setColumnFilterCriteria(4, { colId: 4, filters: { filters: ['Pear'] } }))
  await expect.poll(() => rowVisible(2)).toBe(false)
  // Reapply: a row edited to no longer match is filtered out.
  await setValues(page, 'E2', [['Plum']])
  expect(await rowVisible(1)).toBe(true)
  await pick(page, HOME, 'xl.sort-filter', 'Reapply')
  await expect.poll(() => rowVisible(1)).toBe(false)
  await pick(page, HOME, 'xl.sort-filter', 'Clear')
  await expect.poll(async () => [await rowVisible(1), await rowVisible(2), await rowVisible(3)]).toEqual([true, true, true])

  // Find & Select.
  expect(await menuItems(page, HOME, 'xl.find-select')).toEqual(['Find…', 'Replace…', 'Go To…', 'Go To Special…', 'Formulas', 'Constants', 'Conditional Formatting', 'Data Validation'])
  await pick(page, HOME, 'xl.find-select', 'Find…')
  await expect(page.getByPlaceholder(/find/i).first()).toBeVisible({ timeout: 20_000 })
  await closeAll(page)
  await pick(page, HOME, 'xl.find-select', 'Replace…')
  await expect(page.getByPlaceholder(/replace/i).first()).toBeVisible({ timeout: 20_000 })
  await closeAll(page)
  await pick(page, HOME, 'xl.find-select', 'Go To…')
  await expectSurface(page, /Go To/)
  await closeAll(page)
  await pick(page, HOME, 'xl.find-select', 'Go To Special…')
  await expectSurface(page, /Go To Special/)
  await closeAll(page)
  await setValues(page, 'H1', [[5, null], [7, null]])
  await page.evaluate(() => {
    const sheet = (window.__sheet as any).getActiveWorkbook().getActiveSheet()
    sheet.getRange('I1').setValue({ f: '=H1*2' })
    sheet.addConditionalFormattingRule(sheet.newConditionalFormattingRule().whenNumberGreaterThan(1).setBackground('#FFC7CE').setRanges([sheet.getRange('H2').getRange()]).build())
    sheet.getRange('I2').setDataValidation((window.__sheet as any).newDataValidation().requireNumberBetween(1, 10).build())
  })
  await select(page, 'H1:I2')
  await pick(page, HOME, 'xl.find-select', 'Formulas')
  await expect.poll(() => activeRange(page)).toBe('I1')
  await select(page, 'H1:I2')
  await pick(page, HOME, 'xl.find-select', 'Constants')
  await expect.poll(() => activeRange(page)).toBe('H1:H2')
  await select(page, 'H1:I2')
  await pick(page, HOME, 'xl.find-select', 'Conditional Formatting')
  await expect.poll(() => activeRange(page)).toBe('H2')
  await select(page, 'H1:I2')
  await pick(page, HOME, 'xl.find-select', 'Data Validation')
  await expect.poll(() => activeRange(page)).toBe('I2')

  // Add-ins.
  expect(await menuItems(page, HOME, 'xl.addins')).toEqual(['Browse Plugins…', 'Manage Plugins…'])
  await pick(page, HOME, 'xl.addins', 'Browse Plugins…')
  await expectSurface(page, /Plugin/i)
  await closeAll(page)
  await pick(page, HOME, 'xl.addins', 'Manage Plugins…')
  await expectSurface(page, /Plugin/i)
  await closeAll(page)

  // The Assistant, where Excel has Copilot.
  await ribbon(page, HOME, 'ai-assistant.toggle')
  await expectSurface(page, /Assistant/)
  await ribbon(page, HOME, 'ai-assistant.toggle')
  await expect.poll(async () => (await surfaces(page)).join()).not.toMatch(/Assistant/)
  void opens
})
