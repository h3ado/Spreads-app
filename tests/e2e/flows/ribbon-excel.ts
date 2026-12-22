/**
 * Shared by the ribbon-excel-*.spec.ts files: what is on screen in a ribbon group, cell styles and
 * sheet state read through the facade, and the surfaces a button opens (dialogs, side panels, messages).
 */
import type { Locator, Page } from '@playwright/test'
import { dialogs, expect, RIBBON_TOOLBAR, ribbon, ribbonCommand, ribbonTab } from '../fixtures'

export const NOT_AVAILABLE = 'Not available in Spreads yet'

/** The groups on screen, left to right: caption and the buttons in reading order (rows of a row group, else column by column). */
export async function groupsOnScreen(page: Page): Promise<Array<{ caption: string; buttons: string[] }>> {
  return page.locator(RIBBON_TOOLBAR).evaluate((bar) => [...bar.querySelectorAll('[data-u-comp=ribbon-grid-group]')]
    .filter((group) => (group as HTMLElement).offsetWidth > 0)
    .map((group) => {
      const style = getComputedStyle(group)
      const byRows = style.getPropertyValue('--sa-group-rows').trim() === '2'
      const cells = [...group.querySelectorAll('[data-u-command]')]
        .filter((el) => (el as HTMLElement).offsetWidth > 0)
        .map((el) => {
          const cell = (el.closest('[data-testid=ribbon-grid-group-grid] > div') ?? el).getBoundingClientRect()
          return { id: el.getAttribute('data-u-command')!, x: Math.round(cell.left), y: Math.round(cell.top) }
        })
      cells.sort((a, b) => (byRows ? a.y - b.y || a.x - b.x : a.x - b.x || a.y - b.y))
      return { caption: style.getPropertyValue('--sa-group-caption').trim().replace(/^"|"$/g, ''), buttons: cells.map((c) => c.id) }
    }))
}

/** Evaluates `read` with `sheet` (the active FWorksheet) and `workbook` in scope. */
export const onSheet = <T,>(page: Page, read: string): Promise<T> =>
  page.evaluate(`(() => { const workbook = window.__sheet.getActiveWorkbook(); const sheet = workbook.getActiveSheet(); return ${read} })()`) as Promise<T>

/** The style of a cell as Univer stores it (bl, it, ul, pd, ht, n, …). */
export const styleOf = (page: Page, ref: string) => onSheet<Record<string, any> | null>(page, `sheet.getRange('${ref}').getCellStyleData()`)
export const formatOf = (page: Page, ref: string) => onSheet<string>(page, `sheet.getRange('${ref}').getNumberFormat()`)

/** Titles of the open dialogs and side panels. */
export async function surfaces(page: Page): Promise<string[]> {
  return page.evaluate(() => {
    const visible = (el: Element) => {
      const box = el.getBoundingClientRect()
      return box.width > 0 && box.height > 0
    }
    const text = (el: Element | null | undefined) => (el?.textContent ?? '').replace(/\s+/g, ' ').trim()
    const out: string[] = []
    for (const el of document.querySelectorAll('[role=dialog]')) {
      if (!visible(el)) continue
      const labelledBy = el.getAttribute('aria-labelledby')
      out.push(el.getAttribute('aria-label') || (labelledBy ? text(document.getElementById(labelledBy)) : '') || text(el.querySelector('h1, h2, h3, [data-slot=dialog-title], header')) || text(el).slice(0, 60))
    }
    for (const el of document.querySelectorAll('section[data-u-comp=sidebar][aria-expanded=true]')) if (visible(el)) out.push(text(el.querySelector('header')))
    return out
  })
}

/** Waits for a dialog or side panel whose title matches. */
export async function expectSurface(page: Page, title: RegExp): Promise<void> {
  await expect.poll(async () => (await surfaces(page)).join(' | '), { timeout: 20_000, message: `a dialog or panel titled ${title}` }).toMatch(title)
}

/** Closes menus, dialogs and side panels (Esc, then a Cancel/Close button, then the side panel's close). */
export async function closeAll(page: Page): Promise<void> {
  const open = dialogs(page)
  const menus = page.locator('[role=menu]').filter({ visible: true })
  await expect(async () => {
    for (let i = 0; i < 3 && ((await open.count()) || (await menus.count())); i++) {
      await page.keyboard.press('Escape')
      await page.waitForTimeout(100)
    }
    for (const dlg of await open.all()) {
      const button = dlg.getByRole('button', { name: /^(Cancel|Close|Done|×|✕|Not now|Exit)$/ }).or(dlg.locator('button[aria-label*="lose" i]')).first()
      if (await button.count()) await button.click({ timeout: 2_000 }).catch(() => {})
    }
    const sidebarClose = page.locator('button[aria-label="Close sidebar"]').filter({ visible: true })
    while (await sidebarClose.count()) await sidebarClose.first().click({ timeout: 2_000 })
    expect(await open.count()).toBe(0)
    expect(await menus.count()).toBe(0)
  }).toPass({ timeout: 15_000 })
}

/** A button that opens a dialog or panel: clicks it, checks the title, closes it again. */
export async function opens(page: Page, tab: string, id: string, title: RegExp): Promise<void> {
  await ribbon(page, tab, id)
  await expectSurface(page, title)
  await closeAll(page)
}

/** Opens a dropdown (a split button's arrow, or the button itself) and returns its items. */
export async function openMenu(page: Page, tab: string, id: string): Promise<Locator> {
  await ribbonTab(page, tab)
  const control = ribbonCommand(page, id)
  const arrow = control.locator('[aria-haspopup=menu]')
  await ((await arrow.count()) ? arrow.first() : control).click()
  const menu = page.locator('[role=menu]').filter({ visible: true }).last()
  await expect(menu).toBeVisible()
  return menu
}

/** Picks an entry of a dropdown by its exact name. */
export async function pick(page: Page, tab: string, id: string, item: string | RegExp): Promise<void> {
  const menu = await openMenu(page, tab, id)
  await menu.getByRole('menuitem', { name: item, exact: typeof item === 'string' }).first().click()
}

/** The names of a dropdown's entries; closes it again. */
export async function menuItems(page: Page, tab: string, id: string): Promise<string[]> {
  const menu = await openMenu(page, tab, id)
  const names = (await menu.locator('[role=menuitem],[role=menuitemradio],[role=menuitemcheckbox]').allTextContents()).map((t) => t.replace(/\s+/g, ' ').trim())
  await page.keyboard.press('Escape')
  await expect(menu).toBeHidden()
  return names
}

/** A button Excel has that is not built: greyed, and its accessible name says so. */
export async function expectNotAvailable(page: Page, id: string, name: string): Promise<void> {
  const button = ribbonCommand(page, id)
  await expect(button, id).toBeVisible()
  await expect(button, id).toBeDisabled()
  await expect(button, id).toHaveAttribute('aria-label', `${name}: ${NOT_AVAILABLE}`)
}

/** The latest message (toast) on screen. */
export const message = (page: Page, text: string | RegExp) => page.locator('[data-sonner-toast], [role=status], [data-u-comp=message]').filter({ hasText: text }).first()
