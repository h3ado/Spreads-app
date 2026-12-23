import { type Browser, type BrowserContext, expect, type Locator, type Page, test as base } from '@playwright/test'

/** Options set per Playwright project (playwright.config.ts). */
export interface AppOptions {
  /** The app's own colour scheme, chosen through View → Appearance before the test body runs. */
  appTheme: 'light' | 'dark'
  /**
   * The ribbon style (Customise → Ribbon style), stored before the app loads. Defaults to the
   * app's default (Excel) unless E2E_RIBBON=excel|classic|compact is set for the run.
   */
  ribbonStyle: 'excel' | 'classic' | 'compact' | undefined
}

/**
 * The ribbon's toolbar in any style: Univer's 'grid' ribbon (the Excel style) renders
 * `ribbon-grid-toolbar`, the classic and compact ribbons `ribbon-toolbar`.
 */
export const RIBBON_TOOLBAR = '[data-u-comp=ribbon-toolbar], [data-u-comp=ribbon-grid-toolbar]'

const LOCAL_HOSTS = new Set(['localhost', '127.0.0.1', '[::1]', '::1'])

/**
 * Console errors that are not the app's fault. Keep this list short and explain every entry.
 * Anything else logged at error level, and every uncaught exception, fails the test.
 */
const IGNORED_CONSOLE_ERRORS: RegExp[] = [
  // Chromium logs a blocked request made by the test itself (route.abort) as a console error; the
  // request is reported separately, with its URL, as an outside network call.
  /net::ERR_FAILED/,
]

/** Records what a page does that a test should never see: console errors, uncaught exceptions, outside requests. */
export class Problems {
  readonly console: string[] = []
  readonly exceptions: string[] = []
  readonly outside: string[] = []
  /** Error-level console messages matching these are expected by the running test. */
  readonly allowed: RegExp[] = []

  allow(pattern: RegExp): void {
    this.allowed.push(pattern)
  }

  watch(page: Page): void {
    page.on('console', (message) => {
      if (message.type() !== 'error') return
      const text = message.text()
      if (IGNORED_CONSOLE_ERRORS.some((re) => re.test(text)) || this.allowed.some((re) => re.test(text))) return
      this.console.push(`${text.slice(0, 500)} (${message.location().url}:${message.location().lineNumber})`)
    })
    page.on('pageerror', (error) => this.exceptions.push(`${error.name}: ${error.message}\n${error.stack ?? ''}`.slice(0, 1500)))
  }

  /** Aborts and records every request that would leave this machine (pages, workers, fetches). */
  async guard(context: BrowserContext): Promise<void> {
    await context.route(
      (url) => !isLocal(url),
      async (route) => {
        this.outside.push(route.request().url())
        await route.abort('blockedbyclient')
      },
    )
    await context.routeWebSocket(
      (url) => !isLocal(url),
      (ws) => {
        this.outside.push(ws.url())
        void ws.close()
      },
    )
  }

  /** Clears what was recorded so far (for a test that provokes an expected error on purpose). */
  reset(): void {
    this.console.length = 0
    this.exceptions.length = 0
  }

  assertClean(where = ''): void {
    const prefix = where ? `${where}: ` : ''
    expect(this.outside, `${prefix}requests to outside hosts`).toEqual([])
    expect(this.exceptions, `${prefix}uncaught exceptions`).toEqual([])
    expect(this.console, `${prefix}console errors`).toEqual([])
  }
}

function isLocal(url: URL): boolean {
  if (url.protocol === 'data:' || url.protocol === 'blob:' || url.protocol === 'about:') return true
  return LOCAL_HOSTS.has(url.hostname)
}

/** Waits until the grid, the formula worker and the dev-build test hooks are up. */
export async function waitForApp(page: Page): Promise<void> {
  await page.waitForFunction(() => {
    const api = (window as unknown as { __sheet?: { getActiveWorkbook(): unknown } }).__sheet
    return !!api?.getActiveWorkbook() && !!document.querySelector('[data-u-comp=ribbon-toolbar], [data-u-comp=ribbon-grid-toolbar]')
  }, null, { timeout: 60_000 })
  // The Home tab, or in the compact ribbon (no tabs, a menu instead) its toolbar.
  const compact = await page.evaluate(() => document.documentElement.dataset.ribbon === 'compact')
  await expect(compact ? page.locator('[data-u-comp=ribbon-toolbar]') : page.getByRole('tab', { name: 'Home', exact: true })).toBeVisible()
}

/**
 * Opens the app in a fresh page. The browser's file pickers are removed first so that Open, Save As
 * and Export use the app's own fallbacks (an <input type=file> and a download), which Playwright can
 * drive without system dialogs.
 */
export async function openApp(page: Page, path = '/'): Promise<void> {
  await page.addInitScript(() => {
    // Every file command on the bar, as the tests click them there (a new profile starts with
    // Home, Save, Undo and Redo, the rest under "…": src/app/quick-access.ts).
    if (!localStorage.getItem('spreads.quickAccess')) localStorage.setItem('spreads.quickAccess', JSON.stringify(['home', 'new', 'template', 'open', 'save', 'saveAs', 'share', 'openShared', 'history', 'print', 'export']))
    const w = window as unknown as Record<string, unknown>
    delete w.showOpenFilePicker
    delete w.showSaveFilePicker
    delete w.showDirectoryPicker
  })
  await page.goto(path)
  await waitForApp(page)
  // Univer's toasts (sonner) sit over the ribbon tabs for a few seconds; let clicks pass through them
  // so a test does not stall behind a message it may still read.
  await page.addStyleTag({ content: '[data-sonner-toaster], [data-sonner-toast] { pointer-events: none !important; }' })
}

/** Waits until the grid and the phone layout's top bar are up (src/phone). */
export async function waitForPhone(page: Page): Promise<void> {
  await page.waitForFunction(() => !!(window as unknown as { __sheet?: { getActiveWorkbook(): unknown } }).__sheet?.getActiveWorkbook() && document.documentElement.dataset.layout === 'phone', null, { timeout: 60_000 })
  await expect(page.locator('[data-phone-shell]')).toBeVisible()
  await expect(page.getByRole('region', { name: 'Tools' })).toBeVisible()
  // The sheet has its phone zoom (taps are aimed at cells after that).
  await expect(page.locator('[data-phone-shell]')).toHaveAttribute('data-ready', 'true')
}

/** Opens the app in the phone layout (a phone-sized, touch project; see playwright.config.ts). */
export async function openPhoneApp(page: Page, path = '/'): Promise<void> {
  await page.addInitScript(() => {
    if (!localStorage.getItem('spreads.quickAccess')) localStorage.setItem('spreads.quickAccess', JSON.stringify(['home', 'new', 'template', 'open', 'save', 'saveAs', 'share', 'openShared', 'history', 'print', 'export']))
    const w = window as unknown as Record<string, unknown>
    delete w.showOpenFilePicker
    delete w.showSaveFilePicker
    delete w.showDirectoryPicker
  })
  await page.goto(path)
  await waitForPhone(page)
  await page.addStyleTag({ content: '[data-sonner-toaster], [data-sonner-toast] { pointer-events: none !important; }' })
}

/** Taps a cell on the grid canvas with a finger (the cell must be in view). */
export async function tapCell(page: Page, ref: string): Promise<void> {
  const point = await cellPoint(page, ref)
  await page.touchscreen.tap(point.x, point.y)
}

/** Whether the page scrolls sideways (anything wider than the window). */
export async function horizontalOverflow(page: Page): Promise<number> {
  return page.evaluate(() => (document.scrollingElement?.scrollWidth ?? 0) - window.innerWidth)
}

/**
 * Waits until the app's extra Excel shortcuts are bound. They are registered with Univer once the
 * grid is "steady" (about 3 s after it first renders); a key pressed earlier reaches only Univer's
 * own bindings (e.g. Ctrl/Cmd+Shift+P then also opens Univer's "Search features").
 */
export async function waitForShortcuts(page: Page): Promise<void> {
  await expect
    .poll(() => page.evaluate(() => {
      const wb = (window as unknown as { __workbook?: { shortcuts(): Array<{ status: string }> } }).__workbook
      return wb?.shortcuts().some((r) => r.status === 'added') ?? false
    }), { message: 'app shortcuts registered', timeout: 20_000 })
    .toBe(true)
}

/** Sets the app's colour scheme the way a user does: Spreads → Appearance → Light/Dark. */
export async function chooseAppearance(page: Page, scheme: 'light' | 'dark' | 'system'): Promise<void> {
  await ribbonTab(page, 'Spreads')
  await ribbonCommand(page, 'workbook.menu.scheme').click()
  const label = scheme === 'system' ? 'Match System' : scheme === 'light' ? 'Light' : 'Dark'
  await page.getByRole('menuitem', { name: label, exact: true }).click()
  if (scheme !== 'system') await expect(page.locator('html')).toHaveAttribute('data-theme', scheme)
  await ribbonTab(page, 'Home')
}

export async function ribbonTab(page: Page, name: string): Promise<void> {
  if (await page.evaluate(() => document.documentElement.dataset.ribbon === 'compact')) {
    // The compact ribbon has no tabs: a menu button beside the toolbar lists them.
    const toolbar = page.locator('[data-u-comp=ribbon-toolbar]')
    if ((await toolbar.getAttribute('aria-label')) === name) return
    await toolbar.locator('xpath=preceding-sibling::div[1]//button').first().click()
    await page.locator('[data-u-comp=ribbon-group-btn]').filter({ has: page.getByText(name, { exact: true }) }).first().click()
    await expect(toolbar).toHaveAttribute('aria-label', name)
    return
  }
  const tab = page.getByRole('tab', { name, exact: true })
  if ((await tab.getAttribute('aria-selected')) === 'true') return
  await tab.click()
  await expect(tab).toHaveAttribute('aria-selected', 'true')
}

/** A ribbon control by its Univer command id (`data-u-command`). */
export function ribbonCommand(page: Page, id: string): Locator {
  return page.locator(RIBBON_TOOLBAR).locator(`[data-u-command="${id}"]`)
}

/** Clicks a ribbon control on the given tab. */
export async function ribbon(page: Page, tab: string, id: string): Promise<void> {
  await ribbonTab(page, tab)
  await ribbonCommand(page, id).click()
}

/** Opens a ribbon dropdown and picks an item from it by its visible name. */
export async function ribbonMenu(page: Page, tab: string, id: string, item: string | RegExp): Promise<void> {
  await ribbon(page, tab, id)
  await page.getByRole('menuitem', { name: item }).first().click()
}

/** The visible dialogs (Univer's and the app's own). */
export function dialogs(page: Page): Locator {
  return page.locator('[role=dialog]').filter({ visible: true })
}

/** Finds a visible dialog by its accessible name or heading. */
export function dialog(page: Page, title: string | RegExp): Locator {
  return dialogs(page).filter({ has: page.getByText(title).first() }).last()
}

// ---------------------------------------------------------------------------------------------
// Grid helpers. Values are read through the Univer facade the dev build exposes as window.__sheet.

/** Selects a cell or range through the name box, like a user typing it there. */
export async function select(page: Page, ref: string): Promise<void> {
  const box = page.locator('[data-u-comp=defined-name] input').first()
  if (await box.count()) {
    await box.click()
    await box.fill(ref)
    await box.press('Enter')
  } else {
    await page.evaluate((r) => window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange(r).activate(), ref)
  }
  await expect.poll(() => activeRange(page)).toBe(ref.includes(':') ? ref.toUpperCase() : `${ref.toUpperCase()}`)
}

/** The A1 notation of the active selection's range. */
export async function activeRange(page: Page): Promise<string> {
  return page.evaluate(() => {
    const range = window.__sheet!.getActiveWorkbook()!.getActiveSheet().getActiveRange()
    if (!range) return ''
    const a1 = range.getA1Notation()
    return range.getWidth() === 1 && range.getHeight() === 1 ? a1.split(':')[0] : a1
  })
}

/** Types into the selected cell through the keyboard (opens the cell editor) and commits with Enter. */
export async function typeInCell(page: Page, ref: string, text: string, commit: 'Enter' | 'Tab' = 'Enter'): Promise<void> {
  await select(page, ref)
  await focusGrid(page)
  await page.keyboard.type(text)
  await page.keyboard.press(commit)
}

/** Types a block of rows starting at a cell (Tab between cells, Enter at row end). */
export async function typeRows(page: Page, start: string, rows: Array<Array<string | number>>): Promise<void> {
  const [col, row] = splitRef(start)
  for (let r = 0; r < rows.length; r++) {
    await select(page, `${col}${row + r}`)
    await focusGrid(page)
    for (let c = 0; c < rows[r].length; c++) {
      await page.keyboard.type(String(rows[r][c]))
      await page.keyboard.press(c === rows[r].length - 1 ? 'Enter' : 'Tab')
    }
  }
}

/** Fills cells directly (fast set-up for flows whose subject is something else). One undo step per call. */
export async function setValues(page: Page, start: string, rows: Array<Array<string | number | null>>): Promise<void> {
  await page.evaluate(({ start, rows }) => {
    const sheet = window.__sheet!.getActiveWorkbook()!.getActiveSheet()
    const anchor = sheet.getRange(start)
    const range = sheet.getRange(anchor.getRow(), anchor.getColumn(), rows.length, Math.max(...rows.map((r) => r.length)))
    range.setValues(rows.map((r) => r.map((v) => (typeof v === 'string' && v.startsWith('=') ? { f: v } : { v }))) as never)
  }, { start, rows })
}

/** The page coordinates of the centre of a cell on the active sheet (the cell must be in view). */
export async function cellPoint(page: Page, ref: string, at: 'center' | 'right' = 'center'): Promise<{ x: number; y: number }> {
  const rect = await page.evaluate((ref) => {
    const sheet = window.__sheet!.getActiveWorkbook()!.getActiveSheet() as unknown as { getRange(ref: string): { getCellRect(): DOMRect }; getZoom?(): number }
    const r = sheet.getRange(ref).getCellRect()
    // The rectangle is at 100 %; the canvas draws the sheet (headers included) at the sheet's zoom.
    const zoom = sheet.getZoom?.() ?? 1
    return { x: r.x * zoom, y: r.y * zoom, width: r.width * zoom, height: r.height * zoom }
  }, ref)
  const canvas = await page.locator('canvas[id^=univer-sheet-main-canvas]').first().boundingBox()
  if (!canvas) throw new Error('grid canvas not found')
  const x = at === 'right' ? rect.x + rect.width - 9 : rect.x + rect.width / 2
  return { x: canvas.x + x, y: canvas.y + rect.y + rect.height / 2 }
}

/** Clicks a cell on the grid canvas. */
export async function clickCell(page: Page, ref: string, options: { button?: 'left' | 'right'; at?: 'center' | 'right' } = {}): Promise<void> {
  const point = await cellPoint(page, ref, options.at)
  await page.mouse.click(point.x, point.y, { button: options.button ?? 'left' })
}

/** Opens the grid's context menu on a cell and returns its root element. */
export async function contextMenu(page: Page, ref: string): Promise<Locator> {
  await clickCell(page, ref, { button: 'right' })
  const menu = page.locator('section[dir=ltr]').filter({ has: page.getByRole('button', { name: /Paste Linked Picture/ }) }).last()
  await expect(menu).toBeVisible()
  return menu
}

/** Gives keyboard focus to the grid without moving the selection. */
export async function focusGrid(page: Page): Promise<void> {
  await page.evaluate(() => {
    // Univer listens for typing on a hidden content-editable that normally holds focus while the grid is active.
    document.getElementById('__editor___INTERNAL_EDITOR__DOCS_NORMAL')?.focus()
  })
}

/** The calculated value of a cell. */
export async function cellValue(page: Page, ref: string, sheetName?: string): Promise<unknown> {
  return page.evaluate(({ ref, sheetName }) => {
    const wb = window.__sheet!.getActiveWorkbook()!
    const sheet = sheetName ? wb.getSheetByName(sheetName)! : wb.getActiveSheet()
    return sheet.getRange(ref).getValue()
  }, { ref, sheetName })
}

/** Polls a cell until it shows the expected value (formulas calculate in a worker). */
export async function expectCell(page: Page, ref: string, expected: unknown, sheetName?: string): Promise<void> {
  await expect.poll(() => cellValue(page, ref, sheetName), { message: `value of ${sheetName ? `${sheetName}!` : ''}${ref}` }).toEqual(expected)
}

export async function cellValues(page: Page, range: string, sheetName?: string): Promise<unknown[][]> {
  return page.evaluate(({ range, sheetName }) => {
    const wb = window.__sheet!.getActiveWorkbook()!
    const sheet = sheetName ? wb.getSheetByName(sheetName)! : wb.getActiveSheet()
    return sheet.getRange(range).getValues()
  }, { range, sheetName })
}

export async function cellFormula(page: Page, ref: string): Promise<string> {
  return page.evaluate((ref) => window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange(ref).getFormula(), ref)
}

export async function sheetNames(page: Page): Promise<string[]> {
  return page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getSheets().map((s) => s.getSheetName()))
}

export async function activeSheetName(page: Page): Promise<string> {
  return page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getActiveSheet().getSheetName())
}

export async function undo(page: Page): Promise<void> {
  await focusGrid(page)
  await page.keyboard.press('Control+z')
}

export async function redo(page: Page): Promise<void> {
  await focusGrid(page)
  await page.keyboard.press('Control+y')
}

function splitRef(ref: string): [string, number] {
  const m = /^([A-Z]+)(\d+)$/i.exec(ref)
  if (!m) throw new Error(`not a cell reference: ${ref}`)
  return [m[1].toUpperCase(), Number(m[2])]
}

// The facade's type is only used inside page.evaluate callbacks, where it is the real object.
interface FRangeLike {
  getValue(): unknown
  getValues(): unknown[][]
  getFormula(): string
  getA1Notation(): string
  getRow(): number
  getColumn(): number
  getWidth(): number
  getHeight(): number
  setValues(v: unknown): unknown
  activate(): unknown
}
interface FSheetLike {
  getRange(a: string | number, b?: number, c?: number, d?: number): FRangeLike
  getActiveRange(): FRangeLike | null
  getSheetName(): string
}
interface FWorkbookLike {
  getActiveSheet(): FSheetLike
  getSheetByName(name: string): FSheetLike | null
  getSheets(): FSheetLike[]
  getId(): string
}
declare global {
  interface Window {
    __sheet?: { getActiveWorkbook(): FWorkbookLike | null }
  }
}
/**
 * A second browser user: a new context (own cookies and storage) on another origin, with the same
 * network guard and error recording as the main page. Call `problems.assertClean()` at the end.
 */
export async function openUser(browser: Browser, origin: string, path = '/'): Promise<{ context: BrowserContext; page: Page; problems: Problems }> {
  const context = await browser.newContext({ baseURL: origin, viewport: { width: 1600, height: 900 }, locale: 'en-US', timezoneId: 'UTC' })
  const problems = new Problems()
  await problems.guard(context)
  const page = await context.newPage()
  problems.watch(page)
  await page.addInitScript(() => {
    if (!localStorage.getItem('spreads.quickAccess')) localStorage.setItem('spreads.quickAccess', JSON.stringify(['home', 'new', 'template', 'open', 'save', 'saveAs', 'share', 'openShared', 'history', 'print', 'export']))
    const w = window as unknown as Record<string, unknown>
    delete w.showOpenFilePicker
    delete w.showSaveFilePicker
  })
  await page.goto(path)
  await waitForApp(page)
  await page.addStyleTag({ content: '[data-sonner-toaster], [data-sonner-toast] { pointer-events: none !important; }' })
  return { context, page, problems }
}

// ---------------------------------------------------------------------------------------------

interface Fixtures {
  problems: Problems
  /** A page with the app loaded, the theme applied and the problem recorder attached. */
  app: Page
}

export const test = base.extend<Fixtures & AppOptions>({
  appTheme: ['light', { option: true }],
  ribbonStyle: [(process.env.E2E_RIBBON as AppOptions['ribbonStyle']) || undefined, { option: true }],
  problems: async ({ context, page }, use) => {
    const problems = new Problems()
    await problems.guard(context)
    problems.watch(page)
    context.on('page', (other) => {
      if (other !== page) problems.watch(other)
    })
    await use(problems)
    problems.assertClean('after test')
  },
  app: async ({ page, problems, appTheme, ribbonStyle }, use) => {
    void problems
    if (ribbonStyle) {
      await page.addInitScript((style) => {
        const stored = JSON.parse(localStorage.getItem('spreadsheet.ui') ?? '{}') as Record<string, unknown>
        if (!stored.ribbonStyle) localStorage.setItem('spreadsheet.ui', JSON.stringify({ ...stored, ribbonStyle: style }))
      }, ribbonStyle)
    }
    await openApp(page)
    if (appTheme === 'dark') await chooseAppearance(page, 'dark')
    await use(page)
  },
})

export { expect }
