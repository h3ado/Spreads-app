import { writeFileSync } from 'node:fs'
import type { Locator, Page } from '@playwright/test'
import { expect, RIBBON_TOOLBAR, ribbonTab, setValues, test } from './fixtures'

/**
 * Smoke test over every ribbon tab: every enabled control is clicked, every dropdown opened, and
 * every dropdown item that opens a dialog (its label ends in "…") is chosen; each dialog or side
 * panel must render a title and close again with Esc (or its Cancel/Close button). Any console
 * error or uncaught exception fails the tab. Runs in the light and the dark project, in the
 * default (Excel) ribbon style; E2E_RIBBON=classic or compact runs it in another style.
 */

const TABS = ['Home', 'Insert', 'Page Layout', 'Formulas', 'Data', 'Review', 'View', 'Finance', 'Automate', 'Collaborate', 'Spreads', 'Developer', 'Help']

/**
 * Controls deliberately not clicked, with the reason. Matched against `data-u-command` for ribbon
 * controls and against "<command> › <item>" for dropdown items.
 */
export const SKIPPED: Record<string, string> = {
  'base-ui.operation.toggle-fullscreen': 'asks the browser for full screen, which headless Chromium refuses; not app behaviour worth asserting',
  'sheet.menu.image › *': 'both items open the system file picker for a picture',
  'sheet.menu.worksheet-background-image › Add Background Image': 'opens the system file picker for a picture',
  'finance.menu.templates › *': 'each item replaces the open workbook with a template (covered by the Monte Carlo and dashboard flows)',
  'scripts.record-macro': 'starts the macro recorder, which records every later click of this smoke run; the recorder is covered by unit tests',
  'scripts.stop-recording': 'only meaningful after Record Macro (skipped above)',
  'xl.macros.record': 'View › Macros › Record Macro is the same recorder (skipped above)',
  'xl.new-window': 'opens a second browser window; covered by ribbon-excel-view.spec.ts',
  'xl.cut': 'writes to the system clipboard, which this run has no permission for (a console error); covered by ribbon-excel-parity.spec.ts',
}

/** Dropdown items that are chosen even though their label has no "…" (they open a dialog or panel). */
const EXTRA_ITEMS = /^(Data validation management|Add Rule|Highlight Cell|Custom Formula|Edit sparklines)$/

function skipReason(command: string, item?: string): string | undefined {
  if (item === undefined) return SKIPPED[command]
  return SKIPPED[`${command} › ${item}`] ?? SKIPPED[`${command} › *`]
}

/** What opened: visible dialogs and side panels, each with the title the user sees. */
async function openSurfaces(page: Page): Promise<Array<{ kind: 'dialog' | 'popup' | 'panel'; title: string }>> {
  return page.evaluate(() => {
    const visible = (el: Element) => {
      const box = el.getBoundingClientRect()
      return box.width > 0 && box.height > 0
    }
    const text = (el: Element | null | undefined) => (el?.textContent ?? '').replace(/\s+/g, ' ').trim()
    const out: Array<{ kind: 'dialog' | 'popup' | 'panel'; title: string }> = []
    for (const el of document.querySelectorAll('[role=dialog]')) {
      if (!visible(el)) continue
      // A popover anchored to a control (e.g. the number-format list) has content but no title bar.
      if (el.closest('[data-radix-popper-content-wrapper]') || /popover/.test(el.getAttribute('data-slot') ?? '')) {
        out.push({ kind: 'popup', title: text(el).slice(0, 60) })
        continue
      }
      const labelledBy = el.getAttribute('aria-labelledby')
      const title =
        el.getAttribute('aria-label') ||
        (labelledBy ? text(document.getElementById(labelledBy)) : '') ||
        text(el.querySelector('h1, h2, h3, [data-slot=dialog-title], header')) ||
        ''
      out.push({ kind: 'dialog', title })
    }
    for (const el of document.querySelectorAll('section[data-u-comp=sidebar][aria-expanded=true]')) {
      if (!visible(el)) continue
      out.push({ kind: 'panel', title: text(el.querySelector('header')) })
    }
    return out
  })
}

const CLOSE_BUTTON = /^(Cancel|Close|Done|×|✕|Not now|Exit)$/

/**
 * Closes menus, dialogs and side panels: Esc first, then a dialog's Cancel/Close button. Repeats
 * until nothing is open (a dialog whose code loads late can appear while this runs). Returns the
 * titles of dialogs that Esc did not close.
 */
async function closeEverything(page: Page): Promise<string[]> {
  const stubborn = new Set<string>()
  const dialogsOpen = page.locator('[role=dialog]').filter({ visible: true })
  const menusOpen = page.locator('[role=menu]').filter({ visible: true })
  await expect(async () => {
    for (let i = 0; i < 3; i++) {
      if ((await dialogsOpen.count()) === 0 && (await menusOpen.count()) === 0) break
      await page.keyboard.press('Escape')
      await page.waitForTimeout(100)
    }
    for (const dlg of await dialogsOpen.all()) {
      const title = ((await dlg.getAttribute('aria-label').catch(() => null)) ?? (await dlg.innerText().catch(() => '')).split('\n')[0]) || '(untitled)'
      stubborn.add(title)
      const button = dlg.getByRole('button', { name: CLOSE_BUTTON }).or(dlg.locator('button[aria-label*="lose" i]')).first()
      if (await button.count()) await button.click({ timeout: 2_000 }).catch(() => {})
    }
    const sidebarClose = page.locator('button[aria-label="Close sidebar"]').filter({ visible: true })
    while (await sidebarClose.count()) await sidebarClose.first().click({ timeout: 2_000 })
    await page.waitForTimeout(150)
    expect(await dialogsOpen.count(), 'a dialog stayed open').toBe(0)
    expect(await menusOpen.count(), 'a menu stayed open').toBe(0)
  }).toPass({ timeout: 20_000 })
  return [...stubborn]
}

async function describe(control: Locator) {
  return control.evaluate((el) => ({
    command: el.getAttribute('data-u-command') ?? '',
    label: el.getAttribute('aria-label') || (el.textContent ?? '').trim().slice(0, 60),
    disabled: el.hasAttribute('disabled') || el.getAttribute('aria-disabled') === 'true',
    menu: el.getAttribute('aria-haspopup') === 'menu',
  }))
}

/**
 * Clicks a control. Some dialogs open late (their code or DuckDB loads first, slower under load)
 * and cover the ribbon after the previous control was checked: close whatever is in the way and
 * try once more instead of waiting out the test timeout.
 */
async function press(page: Page, target: Locator) {
  try {
    await target.click({ timeout: 5_000 })
  } catch {
    await closeEverything(page)
    await target.click({ timeout: 10_000 })
  }
}

/** Opens a ribbon dropdown. Combo boxes (font, size) have an input plus a separate arrow button. */
async function openDropdown(page: Page, control: Locator) {
  const arrow = control.locator('button[aria-haspopup=menu]')
  await press(page, (await arrow.count()) ? arrow.first() : control)
}

/** Controls whose dialog or panel waits for DuckDB or a lazy chunk before it appears. */
const SLOW = /^(sheet-data\.|query\.|connections\.open-panel|sheet-analysis\.|scripts\.open-editor|sheet-audit\.(name-manager|create-names|go-to-special|watch-window|model-map)|finance\.(model-check|integrity-status)|compare\.open|workbook\.(palette|shortcuts|versions|custom-views))/

/** Selects the seeded table through the facade (no click, so nothing on screen can block it). */
async function selectTable(page: Page) {
  await page.evaluate(() => {
    ;(window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange('A1:D6') as unknown as { activate(): void }).activate()
  })
}

/** Puts a small table on the sheet and selects it, so data tools have something to work on. */
async function seed(page: Page) {
  await setValues(page, 'A1', [
    ['Region', 'Product', 'Sales', 'Date'],
    ['East', 'Apples', 120, '2026-01-05'],
    ['West', 'Pears', 80, '2026-02-10'],
    ['East', 'Pears', 95, '2026-03-15'],
    ['North', 'Apples', 60, '2026-04-20'],
    ['West', 'Apples', 150, '2026-05-25'],
  ])
}

for (const tabName of TABS) {
  test(`ribbon tab ${tabName}: every control opens and closes cleanly`, async ({ app: page, problems }, testInfo) => {
    test.setTimeout(240_000)
    page.on('filechooser', () => {}) // a registered listener stops a real picker from appearing
    page.on('dialog', (d) => void d.dismiss()) // window.confirm/alert from a control
    await seed(page)
    await ribbonTab(page, tabName)
    const toolbar = page.locator(RIBBON_TOOLBAR)
    await expect(toolbar).toHaveAttribute('aria-label', tabName)
    // The viewport is wide enough that every group is whole and nothing falls into the overflow
    // menu (in the Excel style, narrower windows shrink and collapse groups first, see
    // src/univer/ribbon-fit.ts, and only then offer the rest under More).
    await expect(page.locator('[data-u-comp=ribbon-overflow]').filter({ visible: true })).toHaveCount(0)
    await expect(page.locator('[data-u-comp=ribbon-grid-group][aria-hidden=true]')).toHaveCount(0)
    await expect(page.locator('[data-u-comp=ribbon-grid-group][data-sa-fit]:not([data-sa-fit=full])')).toHaveCount(0)

    const log: string[] = []
    const stubborn: string[] = []
    try {
      await runTab()
    } finally {
      // Kept as files in test-results/ as well as in the HTML report.
      const write = async (name: string, lines: string[]) => {
        const path = testInfo.outputPath(name)
        writeFileSync(path, lines.join('\n') + '\n')
        await testInfo.attach(name, { path, contentType: 'text/plain' })
      }
      await write('controls.txt', log)
      if (stubborn.length) await write('closed-with-button.txt', stubborn)
    }

    async function runTab() {
      const controls = toolbar.locator('[data-u-command]')
      const count = await controls.count()
      expect(count, 'controls on the tab').toBeGreaterThan(0)

      const check = async (what: string, wait: number) => {
        // Give a dialog or panel time to appear (some load a chunk first), without waiting long when none is coming.
        await expect.poll(async () => (await openSurfaces(page)).length, { timeout: wait }).toBeGreaterThan(0).catch(() => {})
        await page.waitForTimeout(150)
        const surfaces = await openSurfaces(page)
        for (const s of surfaces) expect(s.title, `${what}: ${s.kind} has a title`).not.toBe('')
        log.push(`${what} -> ${surfaces.map((s) => `${s.kind}:${s.title.slice(0, 40)}`).join(', ') || '(no dialog)'}`)
        stubborn.push(...(await closeEverything(page)).map((t) => `${what}: ${t}`))
        problems.assertClean(what)
        await ribbonTab(page, tabName)
      }

      for (let i = 0; i < count; i++) {
        await closeEverything(page) // anything that opened late belongs to the previous control
        await selectTable(page)
        await ribbonTab(page, tabName)
        const control = controls.nth(i)
        const info = await describe(control)
        const what = `${tabName} › ${info.command} (${info.label})`
        if (process.env.SMOKE_TRACE) console.log(`[${testInfo.project.name}] ${what}`)
        if (info.disabled) {
          log.push(`${what} -> disabled`)
          continue
        }
        const reason = skipReason(info.command)
        if (reason) {
          log.push(`${what} -> skipped: ${reason}`)
          continue
        }

        if (!info.menu) {
          await press(page, control)
          if (info.command === 'dashboard.toggle-mode') {
            // Dashboard mode hides the ribbon; Esc leaves it.
            await expect(page.locator(RIBBON_TOOLBAR)).toBeHidden()
            await page.keyboard.press('Escape')
            await expect(page.locator(RIBBON_TOOLBAR)).toBeVisible()
          }
          await check(what, SLOW.test(info.command) ? 6000 : 700)
          continue
        }

        // A dropdown: open it, read its items, then choose each item that opens a dialog.
        await openDropdown(page, control)
        const menu = page.locator('[role=menu]').filter({ visible: true }).last()
        await expect(menu, `${what}: menu opens`).toBeVisible()
        const items = (await menu.getByRole('menuitem').allInnerTexts()).map((t) => t.replace(/\s+/g, ' ').trim())
        log.push(`${what} -> menu [${items.join(' | ')}]`)
        await closeEverything(page)
        for (const item of items) {
          if (!(/(…|\.\.\.)$/.test(item) || EXTRA_ITEMS.test(item))) continue
          const itemWhat = `${what} › ${item}`
          if (process.env.SMOKE_TRACE) console.log(`[${testInfo.project.name}] ${itemWhat}`)
          const itemReason = skipReason(info.command, item)
          if (itemReason) {
            log.push(`${itemWhat} -> skipped: ${itemReason}`)
            continue
          }
          await selectTable(page)
          await ribbonTab(page, tabName)
          await openDropdown(page, controls.nth(i))
          const entry = page.locator('[role=menu]').filter({ visible: true }).last().getByRole('menuitem', { name: item, exact: true }).first()
          if (await entry.getAttribute('aria-disabled') === 'true') {
            log.push(`${itemWhat} -> disabled`)
            await closeEverything(page)
            continue
          }
          await entry.click({ timeout: 10_000 })
          await check(itemWhat, 3000)
        }
      }
    }
  })
}
