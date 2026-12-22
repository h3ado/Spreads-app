import type { Page } from '@playwright/test'
import { activeRange, activeSheetName, cellPoint, cellValue, cellValues, expect, expectCell, horizontalOverflow, openPhoneApp, RIBBON_TOOLBAR, setValues, tapCell, test } from '../fixtures'

/**
 * The phone layout (src/phone), in the phone-iphone and phone-pixel projects: Playwright's
 * iPhone 13 and Pixel 7 descriptors (390×664 and 412×839 CSS px, touch, mobile user agent)
 * on Chromium. Auto picks the phone layout there: narrow viewport and a coarse pointer.
 */
test.beforeEach(async ({ page, problems }) => {
  void problems
  await openPhoneApp(page)
})

const tools = (page: Page) => page.getByRole('region', { name: 'Tools' })

async function toolGroup(page: Page, name: 'Edit' | 'Data' | 'Insert' | 'View' | 'Dashboard'): Promise<void> {
  await tools(page).getByRole('tab', { name }).tap()
  await expect(tools(page).getByRole('tab', { name })).toHaveAttribute('aria-selected', 'true')
}

/** Waits until the Tools sheet is at rest: no height transition running (it animates for 180 ms after each snap). */
async function sheetSettled(page: Page): Promise<void> {
  await expect.poll(() => tools(page).evaluate((element) => element.getAnimations().length + (element.classList.contains('is-dragging') ? 1 : 0))).toBe(0)
}

async function noSidewaysScroll(page: Page, where: string): Promise<void> {
  expect(await horizontalOverflow(page), `${where}: page wider than the window`).toBeLessThanOrEqual(0)
}

test('phone layout: no ribbon or file bar, tap selects, the editor sheet writes the cell', async ({ page }) => {
  await expect(page.locator(RIBBON_TOOLBAR)).toBeHidden()
  await expect(page.locator('.app-bar')).toBeHidden()
  await expect(page.locator('[data-phone-shell]')).toContainText('Untitled')
  await noSidewaysScroll(page, 'main screen')
  // Sheets start at the phone zoom (Customise › Phone zoom, 115 % by default).
  await expect.poll(() => page.evaluate(() => (window.__sheet!.getActiveWorkbook()!.getActiveSheet() as unknown as { getZoom(): number }).getZoom())).toBeCloseTo(1.15)

  await tapCell(page, 'B2')
  await expect.poll(() => activeRange(page)).toBe('B2')
  await expect(page.getByLabel('Active cell')).toHaveText('B2')

  await page.locator('[data-phone-shell]').getByRole('button', { name: 'Edit' }).tap()
  const editor = page.getByRole('dialog', { name: /Edit B2/ })
  await expect(editor).toBeVisible()
  const field = editor.getByRole('textbox', { name: /Value or formula for B2/ })
  await expect(field).toBeFocused()
  await field.fill('42')
  await editor.getByRole('button', { name: 'Done' }).tap()
  await expect(editor).toBeHidden()
  await expectCell(page, 'B2', 42)

  // A formula, through a double tap on the cell below.
  await tapCell(page, 'B3')
  await expect.poll(() => activeRange(page)).toBe('B3')
  await tapCell(page, 'B3')
  const second = page.getByRole('dialog', { name: /Edit B3/ })
  await expect(second).toBeVisible()
  await second.getByRole('textbox').fill('=B2*2')
  await second.getByRole('button', { name: 'Done' }).tap()
  await expectCell(page, 'B3', 84)

  // A number cell opens with the number keyboard; Cancel leaves it alone.
  await tapCell(page, 'B2')
  await expect.poll(() => activeRange(page)).toBe('B2')
  await page.locator('[data-phone-shell]').getByRole('button', { name: 'Edit' }).tap()
  const again = page.getByRole('dialog', { name: /Edit B2/ })
  await expect(again.getByRole('textbox')).toHaveAttribute('inputmode', 'decimal')
  await expect(again.getByRole('textbox')).toHaveValue('42')
  await again.getByRole('textbox').fill('7')
  await again.getByRole('button', { name: 'Cancel' }).tap()
  await expectCell(page, 'B2', 42)
})

test('the editor sheet shows formula checks as you type, with Fix', async ({ page }) => {
  await setValues(page, 'A1', [['=SUM(B1:B9)', '=SUM(C1:C9)', null]])
  await tapCell(page, 'C1')
  await expect.poll(() => activeRange(page)).toBe('C1')
  await page.locator('[data-phone-shell]').getByRole('button', { name: 'Edit' }).tap()
  const editor = page.getByRole('dialog', { name: /Edit C1/ })
  await editor.getByRole('textbox').fill('=SUM(D1:D8)')
  const check = editor.getByRole('region', { name: 'Formula check' })
  await expect(check).toContainText('one row shorter')
  await check.getByRole('button', { name: 'Extend to D1:D9' }).tap()
  await expect(editor.getByRole('textbox')).toHaveValue('=SUM(D1:D9)')
  await expect(check).toBeHidden()
  await editor.getByRole('button', { name: 'Done' }).tap()
  await expect.poll(() => page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange('C1').getFormula())).toBe('=SUM(D1:D9)')
})

test('sort a column from the bottom sheet, with a range picked in select-range mode', async ({ page }) => {
  await setValues(page, 'A1', [[3], [1], [4], [2]])
  await tapCell(page, 'A1')
  await expect.poll(() => activeRange(page)).toBe('A1')
  await toolGroup(page, 'Edit')
  await tools(page).getByRole('button', { name: 'Select range' }).tap()
  await expect(tools(page).getByRole('button', { name: 'Select range' })).toHaveAttribute('aria-pressed', 'true')
  await tapCell(page, 'A4')
  await expect.poll(() => activeRange(page)).toBe('A1:A4')
  await tools(page).getByRole('button', { name: 'Select range' }).tap()

  await toolGroup(page, 'Data')
  await tools(page).getByRole('button', { name: 'Sort A→Z' }).tap()
  await expect.poll(() => cellValues(page, 'A1:A4')).toEqual([[1], [2], [3], [4]])
  await tools(page).getByRole('button', { name: 'Sort Z→A' }).tap()
  await expect.poll(() => cellValues(page, 'A1:A4')).toEqual([[4], [3], [2], [1]])
  // Undo from the top bar.
  await page.getByRole('button', { name: 'Undo' }).tap()
  await expect.poll(() => cellValues(page, 'A1:A4')).toEqual([[1], [2], [3], [4]])

  // The sheet opens to half and full by its handle (and back), and never makes the page scroll sideways.
  const handle = tools(page).getByRole('button', { name: 'Show more tools' })
  await handle.tap()
  await expect(tools(page)).toHaveAttribute('data-snap', 'half')
  await noSidewaysScroll(page, 'tools sheet half open')
  await tools(page).getByRole('button', { name: 'Show fewer tools' }).press('ArrowUp')
  await expect(tools(page)).toHaveAttribute('data-snap', 'full')
  await page.keyboard.press('Escape')
  await expect(tools(page)).toHaveAttribute('data-snap', 'peek')

  // Dragged up by its handle with a finger, it settles at the nearest height; dragged down, back to peek.
  // The sheet animates its height (180 ms) after every snap change, and the grip rides on its top
  // edge: measure the grip only once the transition has finished, or the finger lands where the
  // grip was mid-animation (on the grid) and the sheet never moves.
  await sheetSettled(page)
  const grip = (await tools(page).locator('.ph-sheet__grip').boundingBox())!
  const x = grip.x + grip.width / 2
  const y = grip.y + grip.height / 2
  const cdp = await page.context().newCDPSession(page)
  const drag = async (from: number, to: number) => {
    await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x, y: from }] })
    for (let i = 1; i <= 8; i++) {
      await cdp.send('Input.dispatchTouchEvent', { type: 'touchMove', touchPoints: [{ x, y: from + ((to - from) * i) / 8 }] })
      await page.waitForTimeout(40)
    }
    await page.waitForTimeout(150)
    await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] })
  }
  const height = page.viewportSize()!.height
  await drag(y, y - height * 0.4)
  await expect(tools(page)).toHaveAttribute('data-snap', 'half')
  await sheetSettled(page)
  const top = (await tools(page).locator('.ph-sheet__grip').boundingBox())!
  await drag(top.y + top.height / 2, height - 20)
  await expect(tools(page)).toHaveAttribute('data-snap', 'peek')
})

test('switch sheets from the strip and the sheet list', async ({ page }) => {
  await page.evaluate(() => (window.__sheet!.getActiveWorkbook() as unknown as { insertSheet(name: string): unknown }).insertSheet('Second'))
  await expect.poll(() => activeSheetName(page)).toBe('Second')
  const strip = page.getByRole('navigation', { name: 'Sheets' })
  await strip.getByRole('button', { name: 'Sheet1' }).tap()
  await expect.poll(() => activeSheetName(page)).toBe('Sheet1')
  await expect(strip.getByRole('button', { name: 'Sheet1' })).toHaveAttribute('aria-current', 'page')

  await strip.getByRole('button', { name: 'All sheets' }).tap()
  const list = page.getByRole('dialog', { name: 'Sheets' })
  await expect(list).toBeVisible()
  await list.getByRole('button', { name: 'Second' }).tap()
  await expect(list).toBeHidden()
  await expect.poll(() => activeSheetName(page)).toBe('Second')
})

test('the ⋯ menu opens Customise full screen; Layout switches live', async ({ page }) => {
  await page.getByRole('button', { name: 'More', exact: true }).tap()
  const menu = page.getByRole('menu', { name: 'File' })
  await expect(menu).toBeVisible()
  for (const item of ['Open…', 'Save', 'Save As…', 'Share…', 'Version History', 'Export', 'Settings', 'Report a problem']) {
    await expect(menu.getByRole('menuitem', { name: item, exact: true })).toBeVisible()
  }
  await noSidewaysScroll(page, 'menu open')
  await menu.getByRole('menuitem', { name: 'Settings', exact: true }).tap()
  const panel = page.getByRole('dialog', { name: 'Settings', exact: true })
  await expect(panel).toBeVisible()
  const box = await panel.boundingBox()
  const size = page.viewportSize()!
  expect(box!.width).toBeGreaterThanOrEqual(size.width - 1)
  expect(box!.x).toBeLessThanOrEqual(0.5)
  await noSidewaysScroll(page, 'Customise')

  // Desktop layout, live: the ribbon comes back without a reload; Auto brings the phone layout back.
  const layout = panel.getByRole('radiogroup', { name: 'Layout', exact: true })
  await layout.getByRole('radio', { name: 'Desktop' }).tap()
  await expect(page.locator(RIBBON_TOOLBAR)).toBeVisible()
  await expect(page.locator('[data-phone-shell]')).toHaveCount(0)
  await layout.getByRole('radio', { name: 'Auto' }).tap()
  await expect(page.locator('[data-phone-shell]')).toBeVisible()
  await expect(page.locator(RIBBON_TOOLBAR)).toBeHidden()

  await page.getByRole('dialog', { name: 'Settings', exact: true }).getByRole('button', { name: 'Close' }).tap()
  await expect(page.getByRole('dialog', { name: 'Settings', exact: true })).toBeHidden()
})

test('dashboard with a slicer: a tap on a slicer item filters, dashboard mode fits the width', async ({ page }) => {
  await page.getByRole('button', { name: 'More', exact: true }).tap()
  await page.getByRole('menuitem', { name: 'New from Template…' }).tap()
  const gallery = page.getByRole('dialog', { name: 'New from Template' })
  await expect(gallery).toBeVisible()
  await noSidewaysScroll(page, 'template gallery')
  await gallery.getByRole('button', { name: /Sales dashboard/ }).tap()
  await expect(gallery).toBeHidden()
  await expect.poll(() => activeSheetName(page)).toBe('Dashboard')
  await expectCell(page, 'A5', 99710)

  await toolGroup(page, 'Data')
  await tools(page).getByRole('button', { name: 'Slicers' }).tap()
  const slicers = page.getByRole('dialog', { name: 'Slicers' })
  await expect(slicers).toBeVisible()
  const region = slicers.getByRole('group', { name: 'Region' })
  const east = region.getByRole('button', { name: /^East/ })
  await expect(east).toBeVisible()
  const target = await east.boundingBox()
  expect(target!.height).toBeGreaterThanOrEqual(43.5) // 44 px touch target; sub-pixel rounding on scaled screens
  await east.tap()
  await expect(east).toHaveAttribute('aria-pressed', 'true')
  await expectCell(page, 'A5', 24525)
  await slicers.getByRole('region', { name: 'Region' }).getByRole('button', { name: 'Clear' }).tap()
  await expectCell(page, 'A5', 99710)
  await slicers.getByRole('button', { name: 'Close' }).tap()

  // Dashboard mode: only the dashboard, zoomed to the width, the slicer frames tappable.
  await toolGroup(page, 'View')
  await tools(page).getByRole('button', { name: 'Dashboard mode' }).tap()
  await expect(tools(page).getByRole('tab', { name: 'Dashboard' })).toBeVisible()
  await noSidewaysScroll(page, 'dashboard mode')
  const frame = page.locator('.dsl').filter({ hasText: 'Region' }).first()
  await expect(frame).toBeVisible()
  await frame.getByRole('option', { name: 'West', exact: true }).tap()
  await expect.poll(() => cellValue(page, 'A5')).not.toBe(99710)
  await frame.getByRole('button', { name: 'Clear filter' }).tap()
  await expectCell(page, 'A5', 99710)
  await page.locator('[data-phone-shell]').getByRole('button', { name: 'Exit' }).tap()
  await expect(tools(page).getByRole('tab', { name: 'Edit' })).toBeVisible()
})

test('long press opens the cell actions; panels open full screen with a close button', async ({ page }) => {
  await setValues(page, 'C3', [['hello']])
  const point = await cellPoint(page, 'C3')
  const cdp = await page.context().newCDPSession(page)
  await cdp.send('Input.dispatchTouchEvent', { type: 'touchStart', touchPoints: [{ x: point.x, y: point.y }] })
  await page.waitForTimeout(700)
  await cdp.send('Input.dispatchTouchEvent', { type: 'touchEnd', touchPoints: [] })
  const actions = page.getByRole('dialog', { name: /Cell C3/ })
  await expect(actions).toBeVisible()
  await actions.getByRole('button', { name: 'Clear contents' }).tap()
  await expect(actions).toBeHidden()
  await expectCell(page, 'C3', null)

  // Version History from the menu: full width, closes with its own button or Esc.
  await page.getByRole('button', { name: 'More', exact: true }).tap()
  await page.getByRole('menuitem', { name: 'Version History' }).tap()
  const history = page.getByRole('dialog', { name: /Version History/ })
  await expect(history).toBeVisible()
  const box = await history.boundingBox()
  expect(box!.width).toBeGreaterThanOrEqual(page.viewportSize()!.width - 1)
  await noSidewaysScroll(page, 'Version History')
  await page.keyboard.press('Escape')
  await expect(history).toBeHidden()

  // A side panel (the assistant, in Univer's sidebar) fills the screen and closes with its button.
  await toolGroup(page, 'View')
  await tools(page).getByRole('button', { name: 'Assistant' }).tap()
  const sidebar = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  await expect(sidebar).toBeVisible()
  const panelBox = await sidebar.boundingBox()
  expect(panelBox!.width).toBeGreaterThanOrEqual(page.viewportSize()!.width - 1)
  await noSidewaysScroll(page, 'assistant panel')
  await sidebar.getByRole('button', { name: 'Close sidebar' }).tap()
  await expect(sidebar).toBeHidden()
})

test('a notebook page reads at phone width', async ({ page }) => {
  await setValues(page, 'A1', [['Region', 'Sales'], ['East', 10], ['West', 20]])
  await toolGroup(page, 'View')
  await tools(page).getByRole('button', { name: 'Notebook' }).tap()
  await page.getByRole('button', { name: 'New notebook' }).tap()
  await page.getByRole('button', { name: /^Insert a block at position/ }).last().tap()
  await page.getByRole('menuitem', { name: /^Range or table/ }).tap()
  await page.getByRole('textbox', { name: 'Range, table or name' }).fill('A1:B3')
  await page.getByRole('button', { name: 'Done' }).tap()
  await expect(page.getByRole('cell', { name: 'West' })).toBeVisible()
  await page.getByRole('radio', { name: 'Read' }).tap()
  const pageBox = await page.locator('.nb-page').boundingBox()
  expect(pageBox!.width).toBeLessThanOrEqual(page.viewportSize()!.width)
  await noSidewaysScroll(page, 'notebook')
})

test('scenario dialogs open full screen', async ({ page }) => {
  await setValues(page, 'A1', [['Growth rate', 0.05], ['NPV', '=B1*100']])
  await page.evaluate(() => (window as unknown as { __scenarios: { open(kind: string): Promise<void> } }).__scenarios.open('manager'))
  const dialog = page.getByRole('dialog', { name: 'Scenarios' })
  await expect(dialog).toBeVisible()
  const box = (await dialog.boundingBox())!
  const size = page.viewportSize()!
  expect(box.width).toBeGreaterThanOrEqual(size.width - 1)
  expect(box.x).toBeLessThanOrEqual(0.5)
  await noSidewaysScroll(page, 'Scenarios')
  await dialog.getByRole('button', { name: 'Close' }).last().tap()
  await expect(dialog).toBeHidden()
})

test('valuation builder on a phone: the LBO dialog fills the screen, builds, the IRR calculates', async ({ page }) => {
  await page.evaluate(() => (window.__sheet as unknown as { executeCommand(id: string): Promise<boolean> }).executeCommand('finance.build.lbo'))
  const dialog = page.getByRole('dialog', { name: 'LBO Model' })
  await expect(dialog).toBeVisible()
  const box = await dialog.boundingBox()
  expect(box!.width).toBeGreaterThanOrEqual(page.viewportSize()!.width - 1)
  await noSidewaysScroll(page, 'LBO builder')
  // Finger-sized controls.
  expect((await dialog.getByRole('button', { name: 'Build' }).boundingBox())!.height).toBeGreaterThanOrEqual(43.5)
  await dialog.getByRole('button', { name: 'Build' }).tap()
  await expect(dialog).toBeHidden({ timeout: 30_000 })
  await expect.poll(() => activeSheetName(page)).toBe('LBO')
  await expect.poll(() => page.evaluate(() => {
    const s = window.__sheet!.getActiveWorkbook()!.getSheetByName('LBO')!
    const labels = s.getRange('A1:A200').getValues().map((r) => String(r[0] ?? ''))
    return typeof s.getRange(`B${labels.findIndex((t) => t.startsWith('IRR (XIRR')) + 1}`).getValue()
  })).toBe('number')
})

test('variance analysis on a phone: the dialog fills the screen without sideways scrolling and builds', async ({ page }) => {
  await setValues(page, 'A1', [['Line', 'Actual', 'Budget'], ['Revenue', 120, 100], ['Cost of sales', 50, 40], ['Net income', '=B2-B3', '=C2-C3']])
  await page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange('A1:C4').activate())
  await page.evaluate(() => (window.__sheet as unknown as { executeCommand(id: string): Promise<boolean> }).executeCommand('finance.variance.open'))
  const dialog = page.getByRole('dialog', { name: 'Variance Analysis' })
  await expect(dialog).toBeVisible()
  await expect(dialog.locator('.msb-preview')).toContainText('all matched')
  expect((await dialog.boundingBox())!.width).toBeGreaterThanOrEqual(page.viewportSize()!.width - 1)
  await noSidewaysScroll(page, 'Variance Analysis')
  expect((await dialog.getByRole('button', { name: 'Build' }).boundingBox())!.height).toBeGreaterThanOrEqual(43.5)
  await dialog.getByRole('button', { name: 'Build' }).tap()
  await expect(dialog).toBeHidden({ timeout: 30_000 })
  await expect.poll(() => activeSheetName(page)).toBe('Variance')
})

test('the assistant pane on a phone: 44 px controls, a 16 px message box, no sideways scrolling, the formula action switched off', async ({ page }) => {
  await toolGroup(page, 'View')
  await tools(page).getByRole('button', { name: 'Assistant' }).tap()
  const sidebar = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  await expect(sidebar.getByRole('group', { name: 'Guided actions' })).toBeVisible()
  await noSidewaysScroll(page, 'assistant, empty')

  const height = async (name: string | RegExp) => (await sidebar.getByRole('button', { name }).first().boundingBox())!.height
  expect(await height('Send')).toBeGreaterThanOrEqual(43.5)
  expect(await height('Actions')).toBeGreaterThanOrEqual(43.5)
  expect(await height('New conversation')).toBeGreaterThanOrEqual(43.5)
  // 16 px type: the phone does not zoom in when the box takes focus.
  expect(await sidebar.getByLabel('Message to Claude').evaluate((el) => getComputedStyle(el).fontSize)).toBe('16px')

  // The fx box lives by the formula bar, which this layout hides: the card says so and does nothing.
  const formula = sidebar.getByRole('group', { name: 'Guided actions' }).getByRole('button', { name: /^Formula from a description/ })
  await expect(formula).toHaveAttribute('aria-disabled', 'true')
  await expect(formula).toContainText('Needs the formula bar')

  await sidebar.getByRole('button', { name: 'Actions' }).tap()
  const menu = sidebar.getByRole('menu', { name: 'Actions' })
  await expect(menu.getByRole('menuitem')).toHaveCount(14)
  await noSidewaysScroll(page, 'assistant, Actions menu')
  await expect(menu.getByRole('menuitem', { name: /^Formula from a description/ })).toHaveAttribute('aria-disabled', 'true')
  await page.keyboard.press('Escape')
  await expect(menu).toHaveCount(0)
  await expect(sidebar).toBeVisible()
})
