import type { Page } from '@playwright/test'
import { expect, focusGrid, openApp, test, undo, waitForShortcuts } from '../fixtures'

/** A short description of the focused element, for polling. */
function focused(page: Page): Promise<string> {
  return page.evaluate(() => {
    const el = document.activeElement
    if (!el || el === document.body) return 'body'
    const label = el.getAttribute('aria-label') ?? ''
    return `${el.getAttribute('role') ?? el.tagName.toLowerCase()}|${el.getAttribute('data-u-command') ?? ''}|${label}|${(el.textContent ?? '').trim().slice(0, 40)}`
  })
}

const GRID = /^application\|\|Sheet grid\|/

/** Presses a key until the focused element matches (or gives up). */
async function pressUntil(page: Page, key: string, target: RegExp, limit = 40): Promise<void> {
  for (let i = 0; i < limit; i++) {
    if (target.test(await focused(page))) return
    await page.keyboard.press(key)
  }
  expect(await focused(page)).toMatch(target)
}

/**
 * Lines of an ARIA snapshot that are controls without an accessible name: `- button`,
 * `- button [pressed]:` and the like, with nothing in quotes after the role.
 */
function unnamedControls(snapshot: string): string[] {
  return snapshot.split('\n').filter((line) => /^\s*- (button|textbox|combobox|checkbox|radio|slider|spinbutton|tab|menuitem|switch)(\s*\[[^\]]*\])*:?\s*$/.test(line))
}

async function expectNamedControls(page: Page, where: string): Promise<void> {
  const snapshot = await page.locator('body').ariaSnapshot()
  expect(unnamedControls(snapshot), `controls without a name (${where})`).toEqual([])
}

test('keyboard only: type, F6 to the ribbon, Check Accessibility, add alt text to a chart, Esc back to the grid', async ({ app: page }) => {
  await waitForShortcuts(page)
  await focusGrid(page)
  expect(await focused(page)).toMatch(GRID)

  // Type a small table with the keyboard.
  for (const [month, revenue] of [['Month', 'Revenue'], ['Jan', '120'], ['Feb', '150'], ['Mar', '170']]) {
    await page.keyboard.type(month)
    await page.keyboard.press('Tab')
    await page.keyboard.type(revenue)
    await page.keyboard.press('Enter')
  }
  await expect.poll(() => page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange('A1:B4').getValues())).toEqual([['Month', 'Revenue'], ['Jan', 120], ['Feb', 150], ['Mar', 170]])

  // The live region says where the cursor is.
  for (let i = 0; i < 4; i++) await page.keyboard.press('ArrowUp')
  await expect.poll(() => page.locator('#sa-grid-live').textContent()).toBe('A1, Month')
  for (let i = 0; i < 3; i++) await page.keyboard.press('Shift+ArrowDown')
  await page.keyboard.press('Shift+ArrowRight')
  await expect.poll(() => page.locator('#sa-grid-live').textContent()).toBe('A1, Month, A1:B4 selected, 8 cells')

  // Alt+F1 inserts a chart of the data (no alt text yet).
  await page.keyboard.press('Alt+F1')
  await expect(page.locator('.sc-chart')).toHaveCount(1)
  // Esc leaves the chart editor; focus is back on the grid.
  await page.keyboard.press('Escape')
  await focusGrid(page)

  // F6 moves between the app's areas until the ribbon's selected tab has focus.
  await pressUntil(page, 'F6', /^tab\|\|\|Start$/, 10)
  // Arrow keys move along the tabs; Enter opens Review.
  await pressUntil(page, 'ArrowRight', /^tab\|\|\|Review$/, 12)
  await page.keyboard.press('Enter')
  await expect(page.getByRole('tab', { name: 'Review', exact: true })).toHaveAttribute('aria-selected', 'true')
  // Tab into the Review tab's buttons, to Check Accessibility.
  await pressUntil(page, 'Tab', /\|a11y\.check-accessibility\|Check Accessibility/, 40)
  await page.keyboard.press('Enter')

  const panel = page.getByRole('complementary', { name: 'Accessibility' })
  await expect(panel).toBeVisible()
  await expect(panel.getByRole('button', { name: /Errors \(1\)/ })).toBeVisible()
  await expect(panel.getByRole('button', { name: /Missing alternative text \(1\)/ })).toBeVisible()
  await expect(page.locator('.a11y-status')).toHaveText('Accessibility: Investigate')
  // Focus starts on the first issue, the chart.
  await expect.poll(() => focused(page)).toMatch(/chart · Sheet1$/)
  await expectNamedControls(page, 'panel open')

  // Enter opens the issue and puts focus in its alt-text box; Enter saves.
  await page.keyboard.press('Enter')
  await expect.poll(() => focused(page)).toMatch(/^textarea/)
  await page.keyboard.type('Revenue rose from January to March')
  await page.keyboard.press('Enter')
  await expect(panel.getByText('No accessibility issues found.')).toBeVisible()
  await expect(page.locator('.a11y-status')).toHaveText('Accessibility: Good to go')
  // Focus stays in the panel after the fixed row disappears.
  await expect.poll(() => focused(page)).toMatch(/Close Accessibility panel/)

  // Esc closes the panel and returns focus to the grid.
  await page.keyboard.press('Escape')
  await expect(panel).toBeHidden()
  await expect.poll(() => focused(page)).toMatch(GRID)

  // The alt text is one undo step.
  await undo(page)
  await expect(page.locator('.a11y-status')).toHaveText('Accessibility: Investigate', { timeout: 10_000 })
})

test('F6 and Shift+F6 cycle through the grid, sheet tabs, app bar, ribbon and formula bar', async ({ app: page }) => {
  await focusGrid(page)
  const seen: string[] = []
  for (let i = 0; i < 5; i++) {
    await page.keyboard.press('F6')
    seen.push(await focused(page))
  }
  expect(seen[0]).toMatch(/^tab\|\|\|Sheet1$/)
  expect(seen[1]).toMatch(/^button\|\|\|New$/)
  expect(seen[2]).toMatch(/^tab\|\|\|Start$/)
  expect(seen[3]).toMatch(/^input\|\|Name Box\|$/)
  expect(seen[4]).toMatch(GRID)
  await page.keyboard.press('Shift+F6')
  expect(await focused(page)).toMatch(/^input\|\|Name Box\|$/)
})

test('every visible control has an accessible name on each ribbon tab', async ({ app: page }) => {
  const tabs = await page.locator('[data-u-comp=ribbon-header-menu] [role=tab]').allTextContents()
  expect(tabs.length).toBeGreaterThan(5)
  for (const name of tabs) {
    await page.getByRole('tab', { name, exact: true }).click()
    await expectNamedControls(page, `${name} tab`)
  }
  // Hand-written checks in the spirit of axe: the grid has a role and a name with key help,
  // the live region is polite, every visible dialog is named.
  const grid = page.locator('#__editor___INTERNAL_EDITOR__DOCS_NORMAL')
  await expect(grid).toHaveAttribute('role', 'application')
  await expect(grid).toHaveAccessibleName('Sheet grid')
  await expect(grid).toHaveAccessibleDescription(/Arrow keys move between cells/)
  await expect(page.locator('#sa-grid-live')).toHaveAttribute('aria-live', 'polite')
  for (const dialog of await page.locator('[role=dialog]').filter({ visible: true }).all()) await expect(dialog).toHaveAccessibleName(/\S/)
})

test('the command palette works from the keyboard alone', async ({ app: page }) => {
  await waitForShortcuts(page)
  await focusGrid(page)
  await page.keyboard.press('Control+Shift+P')
  const palette = page.getByRole('dialog', { name: 'Command Palette' })
  await expect(palette).toBeVisible()
  await expect(palette).toHaveAttribute('aria-modal', 'true')
  await page.keyboard.type('check accessibility')
  await expect(palette.getByRole('option').first()).toContainText(/Check Accessibility/)
  await page.keyboard.press('Enter')
  await expect(palette).toBeHidden()
  await expect(page.getByRole('complementary', { name: 'Accessibility' })).toBeVisible()
  await page.keyboard.press('Escape')
  await expect.poll(() => focused(page)).toMatch(GRID)
})

test('F6 brings an auto-hidden file bar into view, and it hides again when focus leaves', async ({ page }) => {
  await page.addInitScript(() => localStorage.setItem('spreadsheet.ui', JSON.stringify({ autoHideBar: true })))
  await openApp(page)
  const bar = page.locator('header.app-bar')
  await expect(bar).toHaveAttribute('data-hidden', 'true')
  await focusGrid(page)
  await pressUntil(page, 'F6', /^button\|\|\|New$/, 6)
  await expect(bar).not.toHaveAttribute('data-hidden', 'true')
  await page.keyboard.press('F6')
  expect(await focused(page)).toMatch(/^tab\|\|\|Start$/)
  await expect(bar).toHaveAttribute('data-hidden', 'true')
})

test("Univer's popup triggers: the Name Box arrow opens from the keyboard, menus report their state on the button", async ({ app: page }) => {
  const arrow = page.getByRole('button', { name: 'Defined names' })
  await arrow.focus()
  await page.keyboard.press('Enter')
  await expect(arrow).toHaveAttribute('aria-expanded', 'true')
  await page.keyboard.press('Escape')
  await expect(arrow).toHaveAttribute('aria-expanded', 'false')
  // aria-expanded moves from Univer's plain-div trigger to the font list's button (src/a11y/labels.ts).
  const font = page.locator('[data-u-comp=ribbon-toolbar] [data-u-command="sheet.command.set-range-font-family"] button[aria-haspopup]')
  await expect(font).toHaveAttribute('aria-expanded', 'false')
  await font.click()
  await expect(font).toHaveAttribute('aria-expanded', 'true')
  await page.keyboard.press('Escape')
  await expect(font).toHaveAttribute('aria-expanded', 'false')
})
