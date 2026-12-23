import AxeBuilder from '@axe-core/playwright'
import type { Locator, Page } from '@playwright/test'
import { activeRange, cellFormula, cellValue, expect, expectCell, focusGrid, openApp, redo, ribbon, ribbonCommand, ribbonTab, select, setValues, test, undo } from '../fixtures'
import { onSheet, pick } from './ribbon-excel'

/**
 * Page Layout view (src/print/pagelayout): the sheet as the pages it prints on, to work on. The
 * selection, the cell editor and every command are the grid's own.
 */
const view = (page: Page) => page.getByRole('region', { name: 'Page Layout view' })
const views = (page: Page) => page.getByRole('group', { name: 'Page views' })
const printed = (page: Page) => view(page).getByRole('group', { name: /^Page \d/ })
const settings = (page: Page) => page.evaluate(() => (window as any).__print.settings())
const zoom = (page: Page) => onSheet<number>(page, 'sheet.getZoom()')

async function enter(page: Page): Promise<void> {
  await views(page).getByRole('button', { name: 'Page Layout' }).click()
  await expect(view(page)).toBeVisible()
  await expect(view(page).getByRole('group').first()).toBeVisible()
}

/** Where a cell is on the pages (client pixels), scrolled to when asked. */
async function box(page: Page, ref: string, reveal = false): Promise<{ left: number; top: number; right: number; bottom: number; x: number; y: number }> {
  const at = await page.evaluate(({ ref, reveal }) => {
    const range = window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange(ref)
    return (window as any).__pageLayout.screenBox(range.getRow(), range.getColumn(), reveal)
  }, { ref, reveal })
  return { ...at, x: (at.left + at.right) / 2, y: (at.top + at.bottom) / 2 }
}
async function clickCell(page: Page, ref: string, options: { modifiers?: Array<'Shift' | 'ControlOrMeta'> } = {}): Promise<void> {
  const at = await box(page, ref, true)
  for (const key of options.modifiers ?? []) await page.keyboard.down(key)
  await page.mouse.click(at.x, at.y)
  for (const key of options.modifiers ?? []) await page.keyboard.up(key)
}
/** The drawn text of a page that reads exactly this. */
const text = (scope: Locator, value: string) => scope.locator('.pp-text').filter({ hasText: new RegExp(`^${value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}$`) })
const DATA = [['Item', 'Jan', 'Feb'], ['Rent', 100, 120], ['Food', 60, 70], ['Total', '=SUM(B2:B3)', '=SUM(C2:C3)']]

test.use({ viewport: { width: 1600, height: 1000 } })

test('opens from the status bar and the ribbon, shown as pressed, and Normal leaves it with the panes frozen as before', async ({ app: page }) => {
  await onSheet(page, 'sheet.setFrozenRows(2)')
  const status = views(page).getByRole('button', { name: 'Page Layout' })
  await expect(status).toHaveAttribute('aria-pressed', 'false')
  await expect(status).toHaveAttribute('title', /page by page/)
  await enter(page)
  await expect(status).toHaveAttribute('aria-pressed', 'true')
  await expect(views(page).getByRole('button', { name: 'Normal', exact: true })).toHaveAttribute('aria-pressed', 'false')
  await ribbonTab(page, 'View')
  const button = ribbonCommand(page, 'xl.view.page-layout')
  await expect(button).toHaveAttribute('aria-pressed', 'true')
  await expect(button).not.toHaveAttribute('aria-label', /preview|not available/i)
  await expect(page.getByRole('dialog').filter({ hasText: 'Print' })).toHaveCount(0)

  await ribbonCommand(page, 'print.view.normal').click()
  await expect(view(page)).toHaveCount(0)
  await expect(button).toHaveAttribute('aria-pressed', 'false')
  expect(await onSheet(page, 'sheet.getFrozenRows()')).toBe(2)
  // The grid answers the pointer again.
  await expect(page.locator('[data-page-layout]')).toHaveCount(0)

  await button.click()
  await expect(view(page)).toBeVisible()
  await ribbonCommand(page, 'print.view.break-preview').click()
  await expect(view(page)).toHaveCount(0)
  await expect(ribbonCommand(page, 'print.view.break-preview')).toHaveAttribute('aria-pressed', 'true')
})

test('clicks and drags select in Univer; the keyboard and the name box move the pages', async ({ app: page }) => {
  await setValues(page, 'A1', DATA)
  await enter(page)
  await clickCell(page, 'C3')
  expect(await activeRange(page)).toBe('C3')
  await expect(page.locator('[data-u-comp=defined-name] input').first()).toHaveValue('C3')
  await page.keyboard.press('ArrowDown')
  await expect.poll(() => activeRange(page)).toBe('C4')
  await page.keyboard.press('Shift+ArrowLeft')
  await expect.poll(() => activeRange(page)).toBe('B4:C4')

  const [from, to] = [await box(page, 'B2'), await box(page, 'D6')]
  await page.mouse.move(from.x, from.y)
  await page.mouse.down()
  await page.mouse.move(to.x - 20, to.y - 10, { steps: 4 })
  await page.mouse.move(to.x, to.y)
  await page.mouse.up()
  await expect.poll(() => activeRange(page)).toBe('B2:D6')
  await clickCell(page, 'E9', { modifiers: ['Shift'] })
  await expect.poll(() => activeRange(page)).toBe('B2:E9')
  await clickCell(page, 'G1', { modifiers: ['ControlOrMeta'] })
  expect(await onSheet<number>(page, 'sheet.getSelection().getActiveRangeList().length')).toBe(2)

  // A column letter and a row number select the whole column and row.
  const at = await box(page, 'B1')
  const strips = await view(page).locator('.pl-top .pl-h').first().boundingBox()
  await page.mouse.click(at.x, strips!.y + strips!.height / 2)
  await expect.poll(() => onSheet<number>(page, 'sheet.getActiveRange().getHeight()')).toBeGreaterThan(900)

  await select(page, 'Q124')
  const far = await box(page, 'Q124')
  const area = (await view(page).boundingBox())!
  expect(far.left).toBeGreaterThan(area.x)
  expect(far.right).toBeLessThanOrEqual(area.x + area.width)
  expect(far.bottom).toBeLessThanOrEqual(area.y + area.height)
  const active = view(page).locator('.pl-page--active')
  await expect(active).toHaveCount(1)
  await expect(active.locator('.pl-hint')).toHaveText('')
  // The cell is announced as on the grid.
  await focusGrid(page)
  await page.keyboard.press('ArrowUp')
  await expect(page.locator('#sa-grid-live')).toHaveText(/^Q123/)
})

test('typing: Enter, Tab, a formula with a clicked cell, F2 and Esc, undo and redo', async ({ app: page }) => {
  await setValues(page, 'A1', DATA)
  await enter(page)
  await clickCell(page, 'E2')
  await page.keyboard.type('12')
  // The editor is over the cell, and stays with it when the pages scroll.
  const cell = await box(page, 'E2')
  const editor = await page.locator('[data-page-layout] > section > .univer-z-10.univer-flex').boundingBox()
  expect(Math.abs(editor!.x - cell.left)).toBeLessThan(3)
  expect(Math.abs(editor!.y - cell.top)).toBeLessThan(3)
  await view(page).locator('.pl-scroll').evaluate((el) => el.scrollTo(0, 60))
  await expect.poll(async () => Math.round((await page.locator('[data-page-layout] > section > .univer-z-10.univer-flex').boundingBox())!.y - editor!.y)).toBe(-60)
  await view(page).locator('.pl-scroll').evaluate((el) => el.scrollTo(0, 0))
  await page.keyboard.press('Enter')
  await expectCell(page, 'E2', 12)
  await expect.poll(() => activeRange(page)).toBe('E3')
  await page.keyboard.type('30')
  await page.keyboard.press('Tab')
  await expectCell(page, 'E3', 30)
  await expect.poll(() => activeRange(page)).toBe('F3')
  await expect(text(printed(page), '30')).toBeVisible()

  await clickCell(page, 'E4')
  await page.keyboard.type('=E2+')
  await page.waitForTimeout(300)
  await clickCell(page, 'E3')
  await page.waitForTimeout(300)
  await page.keyboard.press('Enter')
  await expect.poll(() => cellFormula(page, 'E4')).toBe('=E2+E3')
  await expectCell(page, 'E4', 42)
  await expect(text(printed(page), '42')).toBeVisible()

  await clickCell(page, 'E2')
  await page.keyboard.press('F2')
  await page.keyboard.type('5')
  await page.keyboard.press('Escape')
  expect(await cellValue(page, 'E2')).toBe(12)
  const at = await box(page, 'E2')
  await page.mouse.dblclick(at.x, at.y)
  await page.waitForTimeout(300)
  await page.keyboard.type('0')
  // A click elsewhere commits, as on the grid.
  await clickCell(page, 'A8')
  await expectCell(page, 'E2', 120)
  await expect.poll(() => activeRange(page)).toBe('A8')
  await undo(page)
  await expectCell(page, 'E2', 12)
  await redo(page)
  await expectCell(page, 'E2', 120)
  await clickCell(page, 'E2')
  await page.keyboard.press('Delete')
  await expectCell(page, 'E2', null)
  await expect(text(printed(page), '120')).toHaveCount(1) // C2 is still there
})

test('a blank page becomes a page when it gets data', async ({ app: page }) => {
  await setValues(page, 'A1', DATA)
  await enter(page)
  await expect(printed(page)).toHaveCount(1)
  const blank = view(page).getByRole('group', { name: /^Blank page, H1/ })
  await expect(blank).toContainText('Click to add data')
  await clickCell(page, 'I3')
  await expect(blank).not.toContainText('Click to add data')
  await page.keyboard.type('More')
  await page.keyboard.press('Enter')
  await expect(printed(page)).toHaveCount(2)
  await expect(view(page).getByRole('group', { name: /^Page 2, H1/ })).toBeVisible()
  expect(await page.evaluate(() => (window as any).__print.paginate().pages.length)).toBe(2)
  await undo(page)
  await expect(printed(page)).toHaveCount(1)
})

test('headers and footers are edited on the page, one undo step each', async ({ app: page }) => {
  await setValues(page, 'A1', DATA)
  await enter(page)
  const first = printed(page).first()
  await first.getByRole('button', { name: 'Add header' }).click()
  const field = view(page).getByRole('textbox', { name: 'Centre header' })
  await expect(field).toBeFocused()
  await page.keyboard.type('Budget ')
  await view(page).getByRole('toolbar', { name: 'Insert' }).getByRole('button', { name: 'Page number' }).click()
  await expect(field).toHaveValue('Budget &P')
  await page.keyboard.press('Tab')
  await expect(view(page).getByRole('textbox', { name: 'Right header' })).toBeFocused()
  await page.keyboard.type('&A')
  await page.keyboard.press('Enter')
  await expect.poll(async () => (await settings(page)).headerFooter).toEqual({ oddHeader: '&CBudget &P&R&A' })
  await expect(first.locator('.pp-hf').filter({ hasText: 'Budget 1' })).toBeVisible()
  await expect(first.locator('.pp-hf').filter({ hasText: 'Sheet1' })).toBeVisible()
  // No key reached the grid.
  expect(await activeRange(page)).toBe('A1')
  expect(await cellValue(page, 'A1')).toBe('Item')

  await undo(page)
  await expect.poll(async () => (await settings(page)).headerFooter).toEqual({ oddHeader: '&CBudget &P' })
  await first.getByRole('button', { name: 'Edit centre header' }).click()
  await expect(field).toHaveValue('Budget &P')
  await page.keyboard.type('gone')
  await page.keyboard.press('Escape')
  await expect(field).toHaveCount(0)
  expect((await settings(page)).headerFooter).toEqual({ oddHeader: '&CBudget &P' })

  await view(page).locator('.pl-scroll').evaluate((el) => el.scrollTo(0, 500))
  await first.getByRole('button', { name: 'Add footer' }).click()
  await page.keyboard.type('Private')
  await clickCell(page, 'B30')
  await expect.poll(async () => (await settings(page)).headerFooter?.oddFooter).toBe('&CPrivate')
})

test('the rulers: the Ruler tick box, and margins dragged with undo', async ({ app: page }) => {
  await setValues(page, 'A1', DATA)
  await ribbonTab(page, 'View')
  const tick = ribbonCommand(page, 'xl.show.ruler')
  await expect(tick).toBeDisabled()
  await enter(page)
  await expect(tick).toBeEnabled()
  await expect(tick).toHaveAttribute('aria-pressed', 'true')
  await expect(view(page).locator('.pl-ruler')).toHaveCount(2)
  await tick.click()
  await expect(tick).toHaveAttribute('aria-pressed', 'false')
  await expect(view(page).locator('.pl-ruler')).toHaveCount(0)
  await tick.click()
  await expect(view(page).locator('.pl-ruler')).toHaveCount(2)

  const before = await box(page, 'A1')
  const marker = (await view(page).locator('[data-margin=left]').boundingBox())!
  await page.mouse.move(marker.x + marker.width / 2, marker.y + 12)
  await page.mouse.down()
  await page.mouse.move(marker.x + marker.width / 2 + 30, marker.y + 12, { steps: 3 })
  await page.mouse.move(marker.x + marker.width / 2 + 48, marker.y + 12)
  await page.mouse.up()
  await expect.poll(async () => (await settings(page)).margins?.left).toBeCloseTo(1.2, 1)
  await expect.poll(async () => Math.round((await box(page, 'A1')).left - before.left)).toBe(48)
  await undo(page)
  await expect.poll(async () => (await settings(page)).margins).toBeUndefined()
  // The rulers are drawn afresh with the page: wait for it to be back.
  await expect.poll(async () => Math.round((await box(page, 'A1')).left - before.left)).toBe(0)
  await page.waitForTimeout(200)

  const top = (await view(page).locator('[data-margin=top]').boundingBox())!
  await page.mouse.move(top.x + 12, top.y + top.height / 2)
  await page.mouse.down()
  await page.mouse.move(top.x + 12, top.y - 900, { steps: 3 })
  await page.mouse.up()
  // Never below nothing.
  await expect.poll(async () => (await settings(page)).margins?.top).toBe(0)

  await views(page).getByRole('button', { name: 'Normal', exact: true }).click()
  await expect(tick).toBeDisabled()
})

test('zoom: the ribbon, Ctrl + wheel about the pointer', async ({ app: page }) => {
  await setValues(page, 'A1', DATA)
  await enter(page)
  const before = await box(page, 'C3')
  await pick(page, 'View', 'sheet.menu.zoom-ratio', '150%')
  await expect.poll(() => zoom(page)).toBe(1.5)
  await expect.poll(async () => { const b = await box(page, 'C3'); return (b.right - b.left) / (before.right - before.left) }).toBeCloseTo(1.5, 1)
  // Far out the window fills with pages, which go again further in.
  await pick(page, 'View', 'sheet.menu.zoom-ratio', '50%')
  await expect.poll(() => view(page).getByRole('group').count()).toBeGreaterThan(5)
  await pick(page, 'View', 'sheet.menu.zoom-ratio', '200%')
  await expect.poll(() => view(page).getByRole('group').count()).toBeLessThan(5)
  await pick(page, 'View', 'sheet.menu.zoom-ratio', '100%')
  await expect.poll(() => zoom(page)).toBe(1)
  await select(page, 'D20')
  const at = await box(page, 'D20', true)
  await page.mouse.move(at.x, at.y)
  await page.keyboard.down('Control')
  for (let i = 0; i < 4; i++) await page.mouse.wheel(0, -100)
  await page.keyboard.up('Control')
  await expect.poll(async () => { const z = await zoom(page); return Math.abs(z * 100 - Math.round(z * 100)) < 1e-6 && z > 1.4 }).toBe(true)
  await page.waitForTimeout(300)
  const after = await box(page, 'D20')
  expect(Math.abs(after.x - at.x)).toBeLessThan(20)
  expect(Math.abs(after.y - at.y)).toBeLessThan(20)
})

test('the ribbon works on the selection; columns and rows are resized; gridlines and headings; fill', async ({ app: page }) => {
  await setValues(page, 'A1', DATA)
  await enter(page)
  await clickCell(page, 'A2')
  await ribbon(page, 'Home', 'sheet.command.set-range-bold')
  await expect.poll(() => text(printed(page), 'Rent').evaluate((el) => getComputedStyle(el).fontWeight)).toBe('700')
  await undo(page)
  await expect.poll(() => text(printed(page), 'Rent').evaluate((el) => getComputedStyle(el).fontWeight)).toBe('400')

  // A conditional format, worked out by formula, before and after a value changes.
  await page.evaluate(() => {
    const sheet = window.__sheet!.getActiveWorkbook()!.getActiveSheet() as any
    sheet.addConditionalFormattingRule(sheet.newConditionalFormattingRule().whenFormulaSatisfied('=B2>90').setRanges([sheet.getRange('B2:C3').getRange()]).setBackground('#ff0000').build())
  })
  const red = () => printed(page).first().locator('.pp-abs').evaluateAll((all) => all.filter((el) => getComputedStyle(el).backgroundColor === 'rgb(255, 0, 0)').length)
  await expect.poll(red).toBe(2)
  await setValues(page, 'B3', [[95]])
  await expect.poll(red).toBe(3)
  await undo(page)
  await expect.poll(red).toBe(2)

  const drag = async (x: number, y: number, dx: number, dy: number) => {
    await page.mouse.move(x, y)
    await page.mouse.down()
    await page.mouse.move(x + dx / 2, y + dy / 2)
    await page.mouse.move(x + dx, y + dy)
    await page.mouse.up()
  }
  const b = await box(page, 'B1')
  const letters = (await view(page).locator('.pl-top .pl-h').first().boundingBox())!
  const width = await onSheet<number>(page, 'sheet.getColumnWidth(1)')
  await drag(b.right, letters.y + letters.height / 2, 40, 0)
  await expect.poll(() => onSheet<number>(page, 'sheet.getColumnWidth(1)')).toBe(width + 40)
  await expect.poll(async () => { const now = await box(page, 'B1'); return Math.round(now.right - now.left) }).toBe(width + 40)
  await undo(page)
  await expect.poll(() => onSheet<number>(page, 'sheet.getColumnWidth(1)')).toBe(width)
  const numbers = (await view(page).locator('.pl-left .pl-h').first().boundingBox())!
  const row = await box(page, 'A3')
  const height = await onSheet<number>(page, 'sheet.getRowHeight(2)')
  await drag(numbers.x + numbers.width / 2, row.bottom, 0, 16)
  await expect.poll(() => onSheet<number>(page, 'sheet.getRowHeight(2)')).toBe(height + 16)

  const lines = printed(page).first().locator('.pl-lines path')
  await expect(lines).toHaveCount(1)
  await ribbon(page, 'View', 'sheet.command.toggle-gridlines')
  await expect(lines).toHaveCount(0)
  await ribbonCommand(page, 'xl.show.headings').click()
  await expect(view(page).locator('.pl-h')).toHaveCount(0)
  await ribbonCommand(page, 'xl.show.headings').click()
  await expect(view(page).locator('.pl-h').first()).toBeVisible()

  await clickCell(page, 'B2')
  const handle = (await view(page).locator('.pl-handle').boundingBox())!
  const end = await box(page, 'E2')
  await drag(handle.x + 3, handle.y + 3, end.x - handle.x, 0)
  await expect.poll(() => cellValue(page, 'E2')).not.toBeNull()
  await undo(page)
  await expectCell(page, 'E2', null)
})

test('copy and paste, a validated cell, the cell menu, a chart that stays put, and dashboard mode', async ({ app: page, context }) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write'])
  await setValues(page, 'A1', DATA)
  await page.evaluate(() => {
    const api = window.__sheet as any
    const sheet = api.getActiveWorkbook().getActiveSheet()
    sheet.getRange('E2').setDataValidation(api.newDataValidation().requireValueInList(['One', 'Two']).build())
    sheet.getRange('F2').setDataValidation(api.newDataValidation().requireNumberBetween(1, 5).setAllowInvalid(false).build())
  })
  await enter(page)
  await select(page, 'B2:C4')
  await focusGrid(page)
  await page.keyboard.press('Control+c')
  await expect.poll(() => page.evaluate(() => navigator.clipboard.readText())).toContain('100\t120')
  await clickCell(page, 'B11')
  await page.keyboard.press('ControlOrMeta+v')
  await expect.poll(() => cellFormula(page, 'C13')).toBe('=SUM(C11:C12)')
  await expect(text(printed(page), '190')).toHaveCount(2)

  // The list opens under its cell on the page, and a refused number stays out.
  const list = await box(page, 'E2')
  await page.mouse.dblclick(list.x, list.y)
  const choice = page.getByText('Two', { exact: true })
  await expect(choice).toBeVisible()
  const popup = (await choice.boundingBox())!
  expect(popup.x).toBeGreaterThan(list.left - 5)
  expect(popup.x).toBeLessThan(list.left + 60)
  expect(popup.y).toBeGreaterThan(list.bottom)
  expect(popup.y).toBeLessThan(list.bottom + 150)
  await choice.click()
  await expectCell(page, 'E2', 'Two')
  await clickCell(page, 'F2')
  await page.keyboard.type('99')
  await page.keyboard.press('Enter')
  await expect(page.getByText('Value must be between 1 and 5')).toBeVisible()
  await page.keyboard.press('Escape')
  await expect(page.getByText('Value must be between 1 and 5')).toBeHidden()
  expect(await cellValue(page, 'F2')).toBeNull()

  const at = await box(page, 'B3')
  await page.mouse.click(at.x, at.y, { button: 'right' })
  await expect(page.getByRole('button', { name: /Paste Linked Picture/ })).toBeVisible()
  expect(await activeRange(page)).toBe('B3')
  await page.keyboard.press('Escape')

  // The grid's own drawings are out of sight; the page shows the chart as it prints.
  await select(page, 'A1:C4')
  await ribbon(page, 'Insert', 'xl.recommended-charts')
  await expect(printed(page).first().locator('img')).toHaveCount(1)
  await expect(page.locator('.sc-chart').first()).toBeHidden()

  await page.evaluate(() => (window.__sheet as any).executeCommand('dashboard.toggle-mode'))
  await expect(page.locator('body')).toHaveClass(/sa-dashboard-mode/)
  await expect(view(page)).toHaveCount(0)
  await page.keyboard.press('Escape')
  await expect(view(page)).toBeVisible()
})

test('the view belongs to its sheet: switching away and back, and the scroll place', async ({ app: page }) => {
  await setValues(page, 'A1', DATA)
  await enter(page)
  await view(page).locator('.pl-scroll').evaluate((el) => el.scrollTo(0, 400))
  await page.waitForTimeout(200)
  await page.evaluate(() => { (window.__sheet!.getActiveWorkbook() as any).insertSheet('Other') })
  await expect(view(page)).toHaveCount(0)
  await expect(views(page).getByRole('button', { name: 'Normal', exact: true })).toHaveAttribute('aria-pressed', 'true')
  await page.locator('[data-u-comp=slide-tab-item]').filter({ hasText: 'Sheet1' }).click()
  await expect(view(page)).toBeVisible()
  await expect.poll(() => view(page).locator('.pl-scroll').evaluate((el) => el.scrollTop)).toBe(400)
  // A new workbook starts in Normal.
  page.once('dialog', (d) => void d.accept())
  await page.getByRole('button', { name: 'New', exact: true }).click()
  await expect(view(page)).toHaveCount(0)
})

test('an xlsx keeps the view: saved in it, it opens in it', async ({ app: page }, testInfo) => {
  await setValues(page, 'A1', DATA)
  await enter(page)
  await page.getByRole('button', { name: /^Export/ }).click()
  const downloading = page.waitForEvent('download')
  await page.getByRole('menuitem', { name: 'Excel workbook (.xlsx)' }).click()
  const path = testInfo.outputPath('pages.xlsx')
  await (await downloading).saveAs(path)
  await views(page).getByRole('button', { name: 'Normal', exact: true }).click()
  await expect(view(page)).toHaveCount(0)
  page.once('dialog', (d) => void d.accept())
  const choosing = page.waitForEvent('filechooser')
  await page.getByRole('button', { name: 'Open', exact: true }).click()
  await (await choosing).setFiles(path)
  await expect(page.locator('.app-bar__name')).toHaveText(/pages/)
  await expect(view(page)).toBeVisible()
  await expect(text(printed(page), 'Rent')).toBeVisible()
  await expect(page.getByText(/page layout view; shown here/)).toHaveCount(0)
})

test('cells are where the print preview puts them, chart included', async ({ app: page }) => {
  await setValues(page, 'A1', DATA)
  await page.evaluate(() => (window as any).__print.update({ printTitles: { rows: '1:1' }, horizontalCentered: true, scale: 90, margins: { left: 1, right: 0.5, top: 1, bottom: 1, header: 0.3, footer: 0.3 } }))
  await setValues(page, 'A60', [['Far down', 7]])
  await select(page, 'A1:C4')
  await ribbon(page, 'Insert', 'xl.recommended-charts')
  await page.waitForTimeout(1500)
  await enter(page)
  await expect(printed(page).first()).toBeVisible()
  await expect(printed(page).first().locator('img')).toHaveCount(1)
  const layouts = await page.evaluate(async () => ((await (window as any).__print.layouts()) as Array<{ items: Array<{ t: string; text?: string; box?: { x: number; y: number } }> }>).map((l) => l.items.filter((i) => i.t === 'text').map((i) => ({ text: i.text!, x: i.box!.x, y: i.box!.y }))))
  expect(layouts.length).toBeGreaterThan(1)
  for (const [index, word] of [[0, 'Rent'], [0, 'Total'], [1, 'Item'], [1, 'Far down']] as const) {
    if (index === 1) await select(page, 'A60')
    const sheet = view(page).getByRole('group', { name: new RegExp(`^Page ${index + 1},`) })
    const at = await text(sheet, word).evaluate((el) => {
      const paper = el.closest('.pl-page')!.getBoundingClientRect()
      const cell = el.getBoundingClientRect()
      return { x: (cell.left - paper.left) * 0.75, y: (cell.top - paper.top) * 0.75 }
    })
    const want = layouts[index].find((item) => item.text === word)!
    expect(Math.abs(at.x - want.x), `${word} x`).toBeLessThan(0.6)
    expect(Math.abs(at.y - want.y), `${word} y`).toBeLessThan(0.6)
  }
})

test('a sheet of 10,000 rows opens at once, scrolls, and typing in it stays quick', async ({ app: page }) => {
  await page.evaluate(() => {
    const sheet = window.__sheet!.getActiveWorkbook()!.getActiveSheet() as any
    sheet.insertRowsAfter(sheet.getMaxRows() - 1, 10_000 - sheet.getMaxRows())
    sheet.getRange(0, 0, 10_000, 12).setValues(Array.from({ length: 10_000 }, (_, r) => Array.from({ length: 12 }, (_, c) => ({ v: c ? r * c : `Row ${r + 1}` }))))
  })
  // From the click to the pages painted, the view's code already loaded (as it is after its first use).
  await enter(page)
  await views(page).getByRole('button', { name: 'Normal', exact: true }).click()
  await expect(view(page)).toHaveCount(0)
  const opened = await page.evaluate(async () => {
    const started = performance.now()
    ;(document.querySelector('.sa-status-views [aria-label="Page Layout"]') as HTMLElement).click()
    while (!document.querySelector('.pl-page .pp-text')) await new Promise((done) => requestAnimationFrame(done))
    await new Promise((done) => requestAnimationFrame(() => requestAnimationFrame(done)))
    return performance.now() - started
  })
  const scroll = await view(page).locator('.pl-scroll').evaluate(async (el) => {
    const frames: number[] = []
    let last = performance.now()
    for (let i = 0; i < 90; i++) {
      el.scrollBy(0, 120)
      await new Promise((done) => requestAnimationFrame(done))
      const now = performance.now()
      frames.push(now - last)
      last = now
    }
    frames.sort((a, b) => a - b)
    return { median: frames[45], p95: frames[85], max: frames[89] }
  })
  await select(page, 'B9000')
  await focusGrid(page)
  await page.keyboard.type('5')
  const typed = await page.evaluate(() => {
    const view = (window as any).__pageLayout
    return view.stats.lastMs as number
  })
  await page.keyboard.press('Enter')
  await expectCell(page, 'B9000', 5)
  await expect(view(page).locator('.pl-page--active')).toHaveAttribute('aria-label', /^Page \d+/)
  const after = await page.evaluate(() => (window as any).__pageLayout.stats.lastMs as number)
  console.log(`10,000 rows: opened in ${opened.toFixed(0)} ms; scroll frames median ${scroll.median.toFixed(1)}, p95 ${scroll.p95.toFixed(1)}, max ${scroll.max.toFixed(1)} ms; draw while typing ${typed.toFixed(1)} ms, after Enter ${after.toFixed(1)} ms`)
  expect(opened).toBeLessThan(1000)
  expect(scroll.median).toBeLessThan(34)
  expect(after).toBeLessThan(200)
})

for (const theme of ['light', 'terminal'] as const) {
  test(`axe: the view has no WCAG A/AA violations, ${theme}`, async ({ page, problems }) => {
    void problems
    await page.addInitScript((name) => localStorage.setItem('spreadsheet.ui', JSON.stringify({ theme: name })), theme)
    await openApp(page)
    await setValues(page, 'A1', DATA)
    await select(page, 'B2:C3')
    await enter(page)
    await page.waitForTimeout(500)
    // Paper is white with the cells' own colours in every theme (Terminal draws numbers green on its black grid only).
    expect(await text(printed(page), '100').evaluate((el) => getComputedStyle(el).color)).toBe('rgb(0, 0, 0)')
    const scan = async () => (await new AxeBuilder({ page }).withTags(['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa']).include('.pl').analyze()).violations.map((v) => `${v.id}: ${v.nodes.slice(0, 3).map((n) => `${n.target.join(' ')} ${n.failureSummary}`).join(' | ')}`)
    expect(await scan()).toEqual([])
    await printed(page).first().getByRole('button', { name: 'Add header' }).click()
    expect(await scan()).toEqual([])
  })
}
