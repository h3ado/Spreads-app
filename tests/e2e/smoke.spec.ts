import type { Locator, Page } from '@playwright/test'
import { expect, ribbonTab, select, setValues, test } from './fixtures'

/**
 * Smoke test over every ribbon tab: every enabled control is clicked, every dropdown opened, and
 * every dropdown item that opens a dialog (its label ends in "…") is chosen; each dialog or side
 * panel must render a title and close again with Esc (or its Cancel/Close button). Any console
 * error or uncaught exception fails the tab. Runs in the light and the dark project.
 */

const TABS = ['Start', 'Insert', 'Page Layout', 'Formulas', 'Data', 'View', 'Finance', 'Review', 'Developer', 'Help']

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

/** Closes menus, dialogs and side panels. Returns the titles that did not close with Esc. */
async function closeEverything(page: Page): Promise<string[]> {
  const stubborn: string[] = []
  for (let i = 0; i < 3; i++) {
    const surfaces = await openSurfaces(page)
    const menus = await page.locator('[role=menu]').filter({ visible: true }).count()
    if (!surfaces.some((s) => s.kind !== 'panel') && menus === 0) break
    await page.keyboard.press('Escape')
    await page.waitForTimeout(100)
  }
  for (const dlg of await page.locator('[role=dialog]').filter({ visible: true }).all()) {
    const title = (await dlg.getAttribute('aria-label')) ?? (await dlg.innerText()).split('\n')[0]
    stubborn.push(title)
    const button = dlg.getByRole('button', { name: CLOSE_BUTTON }).or(dlg.locator('button[aria-label*="lose" i]')).first()
    if (await button.count()) await button.click()
  }
  const sidebarClose = page.locator('button[aria-label="Close sidebar"]').filter({ visible: true })
  while (await sidebarClose.count()) await sidebarClose.first().click()
  await expect(page.locator('[role=dialog]').filter({ visible: true }), 'a dialog stayed open').toHaveCount(0)
  await expect(page.locator('[role=menu]').filter({ visible: true }), 'a menu stayed open').toHaveCount(0)
  return stubborn
}

async function describe(control: Locator) {
  return control.evaluate((el) => ({
    command: el.getAttribute('data-u-command') ?? '',
    label: el.getAttribute('aria-label') || (el.textContent ?? '').trim().slice(0, 60),
    disabled: el.hasAttribute('disabled') || el.getAttribute('aria-disabled') === 'true',
    menu: el.getAttribute('aria-haspopup') === 'menu',
  }))
}

/** Opens a ribbon dropdown. Combo boxes (font, size) have an input plus a separate arrow button. */
async function openDropdown(control: Locator) {
  const arrow = control.locator('button[aria-haspopup=menu]')
  await ((await arrow.count()) ? arrow.first() : control).click()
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
    const toolbar = page.locator('[data-u-comp=ribbon-toolbar]')
    await expect(toolbar).toHaveAttribute('aria-label', tabName)
    // The viewport is wide enough that nothing falls into the overflow menu.
    await expect(page.locator('[data-u-comp=ribbon-overflow]').filter({ visible: true })).toHaveCount(0)

    const log: string[] = []
    const stubborn: string[] = []
    try {
      await runTab()
    } finally {
      await testInfo.attach('controls.txt', { body: log.join('\n'), contentType: 'text/plain' })
      if (stubborn.length) await testInfo.attach('closed-with-button.txt', { body: stubborn.join('\n'), contentType: 'text/plain' })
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
      await select(page, 'A1:D6')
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
        await control.click()
        if (info.command === 'dashboard.toggle-mode') {
          // Dashboard mode hides the ribbon; Esc leaves it.
          await expect(page.locator('[data-u-comp=ribbon-toolbar]')).toBeHidden()
          await page.keyboard.press('Escape')
          await expect(page.locator('[data-u-comp=ribbon-toolbar]')).toBeVisible()
        }
        await check(what, 700)
        continue
      }

      // A dropdown: open it, read its items, then choose each item that opens a dialog.
      await openDropdown(control)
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
        await select(page, 'A1:D6')
        await ribbonTab(page, tabName)
        await openDropdown(controls.nth(i))
        const entry = page.locator('[role=menu]').filter({ visible: true }).last().getByRole('menuitem', { name: item, exact: true }).first()
        if (await entry.getAttribute('aria-disabled') === 'true') {
          log.push(`${itemWhat} -> disabled`)
          await closeEverything(page)
          continue
        }
        await entry.click()
        await check(itemWhat, 3000)
      }
    }
    }
  })
}
