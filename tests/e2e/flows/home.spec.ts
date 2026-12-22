import AxeBuilder from '@axe-core/playwright'
import { devices, type Page } from '@playwright/test'
import { expect, expectCell, horizontalOverflow, openApp, openPhoneApp, test, typeInCell } from '../fixtures'
import { installDesktopStub, type StubHomeFile } from './desktop-helpers'

/**
 * The Home page (src/app/home): all your files over the workbook. In the browser the Spreads
 * folder is a folder in the origin-private file system (navigator.storage.getDirectory(): real
 * FileSystemDirectoryHandles, private to the test's browser context) handed over by a stand-in
 * for showDirectoryPicker, and Open… by a stand-in for showOpenFilePicker. Nothing touches the
 * user's own folders. The desktop shell's side is tested in tests/desktop/home.test.ts and
 * `npm run desktop:smoke`; here a stub bridge stands in for it.
 */

const home = (page: Page) => page.getByRole('region', { name: 'Home' })
const homeButton = (page: Page) => page.locator('.app-bar__actions').getByRole('button', { name: 'Home' })
const rows = (page: Page) => home(page).locator('.hm-row__open')
const byName = (page: Page) => home(page).getByRole('combobox', { name: 'Sort by' }).selectOption('name')
const rowNames = (page: Page) => home(page).locator('.hm-row__name').evaluateAll((els) => els.map((e) => e.firstChild?.textContent ?? ''))

/** Makes a Spreads folder in the private file system, and the pickers that hand it (and its files) to the page. */
async function fakeFolder(page: Page): Promise<void> {
  await page.evaluate(async () => {
    const root = await navigator.storage.getDirectory()
    const folder = await root.getDirectoryHandle('Spreads', { create: true })
    const write = async (dir: FileSystemDirectoryHandle, name: string, text: string) => {
      const writable = await (await dir.getFileHandle(name, { create: true })).createWritable()
      await writable.write(text)
      await writable.close()
    }
    await write(folder, 'Sales.csv', 'Region,Total\nNorth,42\nSouth,7\n')
    await write(folder, 'Costs.csv', 'Item,Cost\nRent,1000\n')
    await write(folder, 'notes.txt', 'not a workbook')
    const archive = await folder.getDirectoryHandle('Archive', { create: true })
    await write(archive, 'Old.csv', 'Year,Value\n2020,1\n')
    await folder.getDirectoryHandle('.hidden', { create: true }).then((h) => write(h, 'Secret.csv', 'x\n1\n'))
    const w = window as unknown as Record<string, unknown>
    w.showDirectoryPicker = async () => folder
    w.showOpenFilePicker = async () => [await folder.getFileHandle('Costs.csv')]
  })
}

test.describe('Home page (browser)', () => {
  test('opens from the file bar; Esc goes back and focus returns to the Home button; New and a template work', async ({ page, problems }) => {
    void problems
    await openApp(page)
    await expect(home(page)).toHaveCount(0)
    await expect(homeButton(page)).toHaveAttribute('title', 'Home: all your files')
    await homeButton(page).click()
    await expect(home(page)).toBeVisible()
    await expect(home(page).getByRole('heading', { level: 1, name: 'Home' })).toBeVisible()
    await expect(home(page).getByRole('button', { name: /^New blank workbook/ })).toBeFocused()
    // The file bar is hidden while Home is open (Home has New, Open and templates).
    await expect(page.locator('header.app-bar')).toBeHidden()
    await expect(home(page).getByText('No recent files yet. Workbooks you open or save appear here.')).toBeVisible()
    await page.keyboard.press('Escape')
    await expect(home(page)).toHaveCount(0)
    await expect(homeButton(page)).toBeFocused()

    // A template from Home, over unsaved work (asks first).
    await typeInCell(page, 'A1', 'unsaved')
    await homeButton(page).click()
    page.once('dialog', (dialog) => void dialog.accept())
    await home(page).getByRole('button', { name: 'Monthly budget' }).click()
    await expect(home(page)).toHaveCount(0)
    await expect(page).toHaveTitle(/Monthly budget – Spreads/)

    // New blank workbook.
    await homeButton(page).click()
    await home(page).getByRole('button', { name: /^New blank workbook/ }).click()
    await expect(home(page)).toHaveCount(0)
    await expect(page).toHaveTitle(/^Untitled – Spreads/)
    await expectCell(page, 'A1', null)

    // More templates… opens the gallery; Back to workbook closes Home.
    await homeButton(page).click()
    await home(page).getByRole('button', { name: 'More templates…' }).click()
    await expect(home(page)).toHaveCount(0)
    await expect(page.getByRole('dialog', { name: /Template/i })).toBeVisible()
    await page.keyboard.press('Escape')
    await homeButton(page).click()
    await home(page).getByRole('button', { name: 'Back to workbook' }).click()
    await expect(home(page)).toHaveCount(0)
    await expect(homeButton(page)).toBeFocused()
  })

  test('Spreads folder: choose, list, subfolders, search, open; then Recent, All without duplicates, keyboard, remove', async ({ page, problems }) => {
    void problems
    await openApp(page)
    await fakeFolder(page)
    await homeButton(page).click()
    await expect(home(page).getByText(/Pick one folder for your workbooks/)).toBeVisible()
    await home(page).getByRole('tab', { name: 'Spreads folder' }).click()
    await expect(home(page).getByText('Choose a Spreads folder above to see every workbook in it.')).toBeVisible()
    await home(page).getByRole('button', { name: 'Choose folder…' }).click()
    await expect(home(page).getByRole('tab', { name: 'Spreads folder' })).toHaveAttribute('aria-selected', 'true')
    await expect(home(page).getByRole('group', { name: 'Spreads folder' })).toContainText('Spreads')
    // One level: not notes.txt, not Archive/, not hidden folders. Newest first (Costs was written last).
    await expect.poll(() => rowNames(page)).toEqual(['Costs.csv', 'Sales.csv'])
    await home(page).getByRole('combobox', { name: 'Sort by' }).selectOption('name')
    await expect.poll(() => rowNames(page)).toEqual(['Costs.csv', 'Sales.csv'])
    await home(page).getByRole('checkbox', { name: 'Include subfolders' }).check()
    await expect.poll(() => rowNames(page)).toEqual(['Costs.csv', 'Old.csv', 'Sales.csv'])
    await expect(home(page).locator('.hm-row', { hasText: 'Old.csv' }).locator('.hm-row__folder')).toHaveText('Spreads/Archive')
    // Coloured icon by type (CSV: teal).
    await expect(home(page).locator('.hm-file-icon[data-ext="csv"] svg').first()).toHaveAttribute('style', /--sa-ic-teal/)

    await home(page).getByRole('searchbox', { name: 'Search files by name' }).fill('sal')
    await expect.poll(() => rowNames(page)).toEqual(['Sales.csv'])
    await rows(page).first().click()
    await expect(home(page)).toHaveCount(0)
    await expect(page).toHaveTitle(/Sales – Spreads/)
    await expectCell(page, 'A2', 'North')

    // Recent has the file now; All shows it once although it is in both lists.
    await homeButton(page).click()
    await byName(page)
    await home(page).getByRole('tab', { name: 'Recent' }).click()
    await expect.poll(() => rowNames(page)).toEqual(['Sales.csv'])
    await home(page).getByRole('tab', { name: 'All' }).click()
    await expect.poll(() => rowNames(page)).toEqual(['Costs.csv', 'Old.csv', 'Sales.csv'])

    // Keyboard: Tab into the list, arrows move, Enter opens.
    await rows(page).first().focus()
    await page.keyboard.press('ArrowDown')
    await expect(rows(page).nth(1)).toBeFocused()
    await page.keyboard.press('End')
    await expect(rows(page).nth(2)).toBeFocused()
    await page.keyboard.press('ArrowUp')
    await page.keyboard.press('ArrowUp')
    await expect(rows(page).first()).toBeFocused()
    await page.keyboard.press('Enter')
    await expect(home(page)).toHaveCount(0)
    await expect(page).toHaveTitle(/Costs – Spreads/)
    await expectCell(page, 'A2', 'Rent')

    // Remove from list: the recent entry goes, the file stays in the folder.
    await homeButton(page).click()
    await byName(page)
    await home(page).getByRole('tab', { name: 'Recent' }).click()
    await expect.poll(() => rowNames(page)).toEqual(['Costs.csv', 'Sales.csv'])
    await home(page).getByRole('button', { name: 'Remove from list: Costs.csv' }).click()
    await expect.poll(() => rowNames(page)).toEqual(['Sales.csv'])
    await home(page).getByRole('tab', { name: 'Spreads folder' }).click()
    await expect.poll(() => rowNames(page)).toEqual(['Costs.csv', 'Old.csv', 'Sales.csv'])

    // Open… from Home goes through the normal Open (the stand-in picker gives Costs.csv).
    await home(page).getByRole('button', { name: /^Open/ }).click()
    await expect(home(page)).toHaveCount(0)
    await expect(page).toHaveTitle(/Costs – Spreads/)
  })

  test('Dark mode switch: a real switch that keeps the chosen theme', async ({ page, problems }) => {
    void problems
    await page.addInitScript(() => {
      if (!sessionStorage.getItem('home-spec-theme')) {
        localStorage.setItem('spreadsheet.ui', JSON.stringify({ theme: 'terminal' }))
        sessionStorage.setItem('home-spec-theme', '1')
      }
    })
    await openApp(page)
    await homeButton(page).click()
    // The switches live in the Settings panel, not on the rail.
    await expect(home(page).getByRole('switch', { name: 'Dark mode' })).toHaveCount(0)
    await home(page).getByRole('button', { name: /^Settings & API keys/ }).click()
    const dark = home(page).getByRole('switch', { name: 'Dark mode' })
    const theme = () => page.evaluate(() => `${document.documentElement.dataset.theme}/${document.documentElement.dataset.variant ?? '-'}`)
    await expect(dark).toBeChecked()
    // Drawn as a switch (a pill wider than it is tall), not the browser's tick box.
    expect(await dark.evaluate((el) => { const s = getComputedStyle(el); return [s.appearance, s.width, s.height] })).toEqual(['none', '34px', '20px'])
    await dark.click()
    await expect(dark).not.toBeChecked()
    expect(await theme()).toBe('light/-')
    // Back on: Terminal again, not plain Dark.
    await dark.click()
    await expect(dark).toBeChecked()
    expect(await theme()).toBe('dark/terminal')
    // The keyboard works it too, and the other rail setting is drawn the same way.
    await dark.focus()
    await page.keyboard.press('Space')
    expect(await theme()).toBe('light/-')
    expect(await home(page).getByRole('checkbox', { name: 'Show Home at start' }).evaluate((el) => getComputedStyle(el).appearance)).toBe('none')
  })

  for (const [theme, line] of [['light', '#3a3f47'], ['dark', '#3a3f47'], ['blackout', '#3a3f47'], ['terminal', '#f2f2f2']] as const) {
    test(`rail icons in ${theme}: outlined as in the light theme wherever the rail is green`, async ({ page, problems }) => {
      void problems
      await page.addInitScript((value) => localStorage.setItem('spreadsheet.ui', JSON.stringify({ theme: value })), theme)
      await openApp(page)
      await homeButton(page).click()
      // The icon kit's outline colour (src/icons/icons.css) as the rail's icons see it.
      const outline = await home(page).locator('.hm-rail__item svg').first().evaluate((svg) => getComputedStyle(svg).getPropertyValue('--ico-line').trim())
      expect(outline).toBe(line)
    })
  }

  test('Show Home at start: shown when on, kept in the browser', async ({ page, problems }) => {
    void problems
    await page.addInitScript(() => {
      if (!sessionStorage.getItem('home-spec-set')) {
        localStorage.setItem('spreads.home', JSON.stringify({ atStart: true }))
        sessionStorage.setItem('home-spec-set', '1')
      }
    })
    await openApp(page)
    await expect(home(page)).toBeVisible()
    // The file bar is hidden while Home is open; Home starts at the top.
    await expect(page.locator('header.app-bar')).toBeHidden()
    expect((await home(page).boundingBox())!.y).toBeLessThanOrEqual(1)
    await home(page).getByRole('button', { name: /^Settings & API keys/ }).click()
    const box = home(page).getByRole('checkbox', { name: 'Show Home at start' })
    await expect(box).toBeChecked()
    await box.uncheck()
    expect(await page.evaluate(() => localStorage.getItem('spreads.home'))).toBe('{"atStart":false}')
    await page.reload()
    await page.waitForFunction(() => !!(window as unknown as { __sheet?: { getActiveWorkbook(): unknown } }).__sheet?.getActiveWorkbook())
    await page.waitForTimeout(500)
    await expect(home(page)).toHaveCount(0)
    // Home's own New closes Home and brings the file bar back.
    await homeButton(page).click()
    await expect(home(page)).toBeVisible()
    await home(page).getByRole('button', { name: /^New blank workbook/ }).click()
    await expect(home(page)).toHaveCount(0)
    await expect(page.locator('header.app-bar')).toBeVisible()
  })

  for (const theme of ['light', 'dark'] as const) {
    test(`axe: Home with a Spreads folder (${theme} theme)`, async ({ page, problems }) => {
      void problems
      await page.addInitScript((value) => localStorage.setItem('spreadsheet.ui', JSON.stringify({ theme: value })), theme)
      await openApp(page)
      await fakeFolder(page)
      await homeButton(page).click()
      await home(page).getByRole('button', { name: 'Choose folder…' }).click()
      await expect.poll(() => rowNames(page)).toEqual(['Costs.csv', 'Sales.csv'])
      await rows(page).first().focus()
      const results = await new AxeBuilder({ page }).withTags(['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa']).include('[data-testid="home"]').analyze()
      expect(results.violations.map((v) => `${v.id}: ${v.nodes.slice(0, 3).map((n) => n.target.join(' ')).join(' | ')}`)).toEqual([])
    })
  }
})

test.describe('Home page (desktop shell stand-in)', () => {
  const day = 86_400_000
  const file = (path: string, extra: Partial<StubHomeFile> = {}): StubHomeFile => ({ path, name: path.split('/').pop()!, ext: path.split('.').pop()!, folder: path.split('/').slice(0, -1).join('/').replace('/Users/me', '~'), modified: Date.now() - day, size: 2048, exists: true, ...extra })
  const homeData = {
    recent: [file('/Users/me/Documents/Spreads/Budget.sheet'), file('/Users/me/Desktop/Old report.xlsx', { exists: false, modified: null, size: null })],
    folder: { path: '/Users/me/Documents/Spreads', name: 'Spreads', display: '~/Documents/Spreads' },
    folderFiles: [file('/Users/me/Documents/Spreads/Budget.sheet'), file('/Users/me/Documents/Spreads/Sales.csv', { modified: Date.now() - 2 * day })],
  }

  test('shown at start when the shell says so; files from the shell; Show in Finder, remove, open', async ({ page, problems }) => {
    void problems
    await installDesktopStub(page, { home: homeData })
    await openApp(page)
    await expect(home(page)).toBeVisible()
    await home(page).getByRole('button', { name: /^Settings & API keys/ }).click()
    await expect(home(page).getByRole('checkbox', { name: 'Show Home at start' })).toBeChecked()
    await expect(home(page).getByRole('group', { name: 'Spreads folder' })).toContainText('~/Documents/Spreads')
    await expect.poll(() => rowNames(page)).toEqual(['Budget.sheet', 'Sales.csv', 'Old report.xlsx'])
    const missing = home(page).locator('.hm-row--missing')
    await expect(missing).toContainText('Moved or deleted')
    await home(page).getByRole('button', { name: 'Show Budget.sheet in Finder' }).click()
    await missing.getByRole('button', { name: 'Remove from list: Old report.xlsx' }).click()
    await expect.poll(() => rowNames(page)).toEqual(['Budget.sheet', 'Sales.csv'])
    await home(page).getByRole('checkbox', { name: 'Show Home at start' }).uncheck()
    // In the desktop app the keys are in the Settings window; the panel has the button for it.
    await home(page).getByRole('button', { name: 'Open Settings…' }).click()
    await home(page).getByRole('button', { name: 'Make Spreads the default app for .sheet files' }).click()
    await expect(home(page).locator('.hm-default [role=status]')).toHaveText(/development run/)
    await home(page).locator('.hm-row', { hasText: 'Sales.csv' }).locator('.hm-row__open').click()
    await expect(home(page)).toHaveCount(0)
    await expect(page).toHaveTitle(/Sales – Spreads/)
    await expectCell(page, 'A2', 'North')
    const calls = await page.evaluate(() => (window as unknown as { __desktopCalls: unknown[][] }).__desktopCalls)
    expect(calls.filter((c) => String(c[0]).startsWith('home.') && c[0] !== 'home.list')).toEqual([
      ['home.reveal', '/Users/me/Documents/Spreads/Budget.sheet'],
      ['home.forget', '/Users/me/Desktop/Old report.xlsx'],
      ['home.open', '/Users/me/Documents/Spreads/Sales.csv'],
    ])
    expect(calls.filter((c) => !String(c[0]).startsWith('home.'))).toEqual([['setShowAtStart', false], ['openSettings'], ['makeDefault']])
  })

  test('not shown at start when the shell says no', async ({ page, problems }) => {
    void problems
    await installDesktopStub(page, { welcome: false })
    await openApp(page)
    await page.waitForTimeout(500)
    await expect(home(page)).toHaveCount(0)
    // Home's own New closes Home and brings the file bar back.
    await homeButton(page).click()
    await expect(home(page)).toBeVisible()
    await home(page).getByRole('button', { name: /^New blank workbook/ }).click()
    await expect(home(page)).toHaveCount(0)
    await expect(page.locator('header.app-bar')).toBeVisible()
  })

  for (const theme of ['system', 'light', 'dark', 'blackout', 'paper', 'stealth'] as const) {
    test(`axe: desktop Home (${theme} theme)`, async ({ page, problems }) => {
      void problems
      if (theme === 'system') await page.emulateMedia({ colorScheme: 'dark' })
      await page.addInitScript((value) => localStorage.setItem('spreadsheet.ui', JSON.stringify({ theme: value })), theme)
      await installDesktopStub(page, { home: homeData })
      await openApp(page)
      await expect.poll(() => rowNames(page)).toEqual(['Budget.sheet', 'Sales.csv', 'Old report.xlsx'])
      // The Settings panel is open for the scan too: its switches and the default-app link are checked.
      await home(page).getByRole('button', { name: /^Settings & API keys/ }).click()
      await home(page).getByRole('button', { name: 'Make Spreads the default app for .sheet files' }).click()
      await expect(home(page).locator('.hm-default [role=status]')).not.toBeEmpty()
      await rows(page).first().focus()
      const results = await new AxeBuilder({ page }).withTags(['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa']).include('[data-testid="home"]').analyze()
      expect(results.violations.map((v) => `${v.id}: ${v.nodes.slice(0, 3).map((n) => n.target.join(' ')).join(' | ')}`)).toEqual([])
    })
  }
})

// The phone layout: Home from the ⋯ menu, one column, no sideways scrolling.
const { defaultBrowserType: _browser, ...iPhone } = devices['iPhone 13']
void _browser
test.describe('Home page (phone layout)', () => {
  test.use({ ...iPhone })
  test('opens from the menu as one column and goes back', async ({ page, problems }) => {
    void problems
    await openPhoneApp(page)
    await page.getByRole('button', { name: 'More', exact: true }).tap()
    await page.getByRole('menuitem', { name: 'Home' }).tap()
    await expect(home(page)).toBeVisible()
    const box = await home(page).boundingBox()
    expect(box?.y).toBe(0)
    // One column: the file list is under the start actions.
    const side = await home(page).locator('.hm-rail').boundingBox()
    const main = await home(page).locator('.hm-main').boundingBox()
    expect(main!.y).toBeGreaterThanOrEqual(side!.y + side!.height - 1)
    expect(await horizontalOverflow(page)).toBeLessThanOrEqual(0)
    const results = await new AxeBuilder({ page }).withTags(['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa']).include('[data-testid="home"]').analyze()
    expect(results.violations.map((v) => v.id)).toEqual([])
    await home(page).getByRole('button', { name: 'Back to workbook' }).tap()
    await expect(home(page)).toHaveCount(0)
  })
})
