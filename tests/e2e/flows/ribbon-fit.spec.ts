import type { Locator, Page } from '@playwright/test'
import { EXCEL_RIBBON, groupCells } from '../../../src/univer/ribbon-layout'
import { cellValues, expect, ribbonTab, select, setValues, test, waitForApp } from '../fixtures'

/**
 * Excel-style collapsing ribbon groups (src/univer/ribbon-fit.ts, ribbon-fit-dom.ts): at narrow
 * widths groups shrink (large → small, then icon only) and finally collapse into one button that
 * opens the group's own buttons in a popover, instead of falling into Univer's "More" menu.
 */

const TOOLBAR = '[data-u-comp=ribbon-grid-toolbar]'
const TAB_KEYS: Record<string, string> = { Home: 'ribbon.start', Data: 'ribbon.data' }

interface FitInfo {
  tab: string | null
  states: Record<string, string>
  fits: boolean
  open: string | null
}

async function fitInfo(page: Page): Promise<FitInfo> {
  return page.evaluate(() => (window as unknown as { __ribbonFit: { info(): FitInfo } }).__ribbonFit.info())
}

/** Resizes the window and waits until the ribbon has settled for the new width. */
async function resize(page: Page, width: number): Promise<void> {
  await page.setViewportSize({ width, height: 900 })
  await expect.poll(async () => (await page.locator(TOOLBAR).boundingBox())?.width).toBeLessThanOrEqual(width)
  // Settled: the same states over a few frames.
  let last = ''
  await expect
    .poll(async () => {
      const now = JSON.stringify((await fitInfo(page)).states)
      const same = now === last
      last = now
      return same
    }, { intervals: [100, 100, 100, 200] })
    .toBe(true)
}

async function expectNoMore(page: Page): Promise<void> {
  await expect(page.locator('[data-u-comp=ribbon-overflow]').filter({ visible: true })).toHaveCount(0)
  await expect(page.locator('[data-u-comp=ribbon-grid-group][aria-hidden=true]')).toHaveCount(0)
}

/** The commands of the layout table for a tab that the page draws at full width (some are hidden by design, e.g. switched-off AI buttons). */
async function drawnCommands(page: Page, tabKey: string): Promise<string[]> {
  const ids = [...new Set(EXCEL_RIBBON.find((t) => t.key === tabKey)!.groups.flatMap((g) => groupCells(g).map((c) => c.id)))]
  return page.evaluate(({ ids, toolbar }) => ids.filter((id) => document.querySelector(`${toolbar} [data-u-command="${id}"]`)), { ids, toolbar: TOOLBAR })
}

function visibleBox(locator: Locator) {
  return locator.evaluate((el) => {
    const box = el.getBoundingClientRect()
    const style = getComputedStyle(el)
    return box.width > 0 && box.height > 0 && style.visibility !== 'hidden' && box.right <= window.innerWidth + 1 && box.left >= -1
  })
}

/** Checks each command is on the ribbon or in its collapsed group's popover; returns those found only in a popover. */
async function expectReachable(page: Page, ids: string[]): Promise<string[]> {
  const inPopover: string[] = []
  const missing: string[] = []
  for (const id of ids) {
    const control = page.locator(`${TOOLBAR} [data-u-command="${id}"]`).first()
    if (await visibleBox(control)) continue
    const groupKey = await control.evaluate((el) => el.closest<HTMLElement>('[data-u-comp=ribbon-grid-group]')?.dataset.groupKey ?? '')
    const button = page.locator(`${TOOLBAR} [data-sa-fit-button="${groupKey}"]`)
    if (!(await button.count())) {
      missing.push(id)
      continue
    }
    await button.click()
    await expect(button).toHaveAttribute('aria-expanded', 'true')
    if (await visibleBox(control)) inPopover.push(id)
    else missing.push(id)
    await page.keyboard.press('Escape')
    await expect(button).toHaveAttribute('aria-expanded', 'false')
  }
  expect(missing, 'commands neither on the ribbon nor in a collapsed group').toEqual([])
  return inPopover
}

test('2200 px: every group of every tab is whole (the smoke tests rely on it)', async ({ app: page }) => {
  const tabs = (await page.locator('[data-u-comp=ribbon-header-menu] [role=tab]').allTextContents()).map((t) => t.trim())
  for (const tab of tabs) {
    await ribbonTab(page, tab)
    await expect.poll(async () => (await fitInfo(page)).tab).not.toBeNull()
    const info = await fitInfo(page)
    expect(Object.values(info.states).filter((s) => s !== 'full'), `${tab}: shrunk groups`).toEqual([])
    expect(await page.locator('.sa-fit-button').count()).toBe(0)
    await expectNoMore(page)
  }
})

for (const tab of ['Data', 'Home']) {
  test(`${tab} tab at 1280 and 1024 px: no More menu, groups shrink, every command reachable, back to full at 2200`, async ({ app: page }) => {
    await ribbonTab(page, tab)
    const ids = await drawnCommands(page, TAB_KEYS[tab])
    expect(ids.length).toBeGreaterThan(8)
    for (const width of [1280, 1024]) {
      await resize(page, width)
      await expectNoMore(page)
      const info = await fitInfo(page)
      expect(info.fits, `${tab} at ${width}`).toBe(true)
      const shrunk = Object.entries(info.states).filter(([, s]) => s !== 'full')
      // Home fits at 1280 as it is (Univer narrows the font list); everything else must shrink.
      if (!(tab === 'Home' && width === 1280)) expect(shrunk.length, `${tab} at ${width}: shrunk groups`).toBeGreaterThan(0)
      // The most used groups keep their full form longest.
      // (At 1024 px Home's nine groups leave no room for Alignment's names either: Clipboard and Font stay whole.)
      if (tab === 'Home') for (const key of ['ribbon.start.history', 'ribbon.start.format', ...(width === 1024 ? [] : ['ribbon.start.layout'])]) expect(info.states[key], `${key} at ${width}`).toBe('full')
      // (Data, now Excel's own shorter tab, still fits at 1024 px with names dropped; Home needs to fold groups.)
      if (width === 1024 && tab === 'Home') expect(Object.values(info.states)).toContain('collapsed')
      // The attribute on the page says the same.
      for (const [key, state] of Object.entries(info.states)) {
        await expect(page.locator(`${TOOLBAR} [data-group-key="${key}"]`)).toHaveAttribute('data-sa-fit', state)
      }
      const viaPopover = await expectReachable(page, ids)
      if (width === 1024 && tab === 'Home') expect(viaPopover.length, `${tab} at 1024: commands in popovers`).toBeGreaterThan(0)
    }
    await resize(page, 2200)
    const info = await fitInfo(page)
    expect(Object.values(info.states).every((s) => s === 'full')).toBe(true)
    await expect(page.locator('.sa-fit-button')).toHaveCount(0)
    await expectNoMore(page)
  })
}

test('a command runs from a collapsed group: Data › Data Tools › Data Validation and Flash Fill', async ({ app: page }) => {
  await setValues(page, 'A1', [['Ada Lovelace', 'Ada'], ['Grace Hopper', null], ['Alan Turing', null]])
  await select(page, 'B2')
  await ribbonTab(page, 'Data')
  await resize(page, 800)
  expect((await fitInfo(page)).states['ribbon.data.tools']).toBe('collapsed')
  const button = page.locator(`${TOOLBAR} [data-sa-fit-button="ribbon.data.tools"]`)
  await expect(button).toHaveAccessibleName('Data Tools')
  await expect(button).toHaveAttribute('aria-haspopup', 'true')
  await button.click()
  const popover = page.getByRole('group', { name: 'Data Tools' })
  await expect(popover).toBeVisible()
  // The popover sits under its button, inside the window.
  const [b, p] = [await button.boundingBox(), await popover.boundingBox()]
  expect(p!.y).toBeGreaterThanOrEqual(b!.y + b!.height - 1)
  expect(p!.x + p!.width).toBeLessThanOrEqual(800)
  // A plain button in the popover (Flash Fill) runs and closes it.
  await popover.locator('[data-u-command="sheet-tools.flash-fill"]').click()
  await expect.poll(() => cellValues(page, 'B1:B3')).toEqual([['Ada'], ['Grace'], ['Alan']])
  await expect(button).toHaveAttribute('aria-expanded', 'false')
  await expect(popover).toBeHidden()

  // Univer's own Data Validation dropdown, opened from the popover; choosing closes the popover.
  await button.click()
  await popover.locator('[data-u-command="sheet.menu.data-validation"]').click()
  await page.getByRole('menuitem', { name: 'Data validation management' }).first().click()
  await expect(button).toHaveAttribute('aria-expanded', 'false')
  await expect(page.locator('section[data-u-comp=sidebar][aria-expanded=true] header')).toContainText('Data validation management')
  await page.locator('button[aria-label="Close sidebar"]').filter({ visible: true }).first().click()

  // A click elsewhere closes an open popover.
  await button.click()
  await expect(popover).toBeVisible()
  await page.mouse.click(400, 600)
  await expect(popover).toBeHidden()
})

test('keyboard: into a collapsed group popover with Enter, arrows and Tab between its buttons, Escape back to the group button', async ({ app: page }) => {
  await ribbonTab(page, 'Data')
  await resize(page, 800)
  const button = page.locator(`${TOOLBAR} [data-sa-fit-button="ribbon.data.queries"]`)
  await expect(button).toBeVisible()
  await button.focus()
  await page.keyboard.press('Enter')
  await expect(button).toHaveAttribute('aria-expanded', 'true')
  const popover = page.getByRole('group', { name: 'Queries & Connections' })
  await expect(popover).toBeVisible()
  const focusedCommand = () => page.evaluate(() => document.activeElement?.closest('[data-u-command]')?.getAttribute('data-u-command') ?? document.activeElement?.tagName ?? '')
  // Focus moves to the first button in the popover.
  await expect.poll(focusedCommand).toBe('xl.refresh-all')
  await page.keyboard.press('ArrowRight')
  await expect.poll(focusedCommand).toBe('xl.queries-connections')
  await page.keyboard.press('ArrowLeft')
  await expect.poll(focusedCommand).toBe('xl.refresh-all')
  await page.keyboard.press('End')
  await expect.poll(focusedCommand).toBe('links.edit-links')
  await page.keyboard.press('Escape')
  await expect(button).toHaveAttribute('aria-expanded', 'false')
  await expect(popover).toBeHidden()
  await expect(button).toBeFocused()

  // ArrowDown opens it too; Tab goes from the group button into the popover.
  await page.keyboard.press('ArrowDown')
  await expect(button).toHaveAttribute('aria-expanded', 'true')
  await page.keyboard.press('Shift+Tab')
  await expect(button).toBeFocused()
  await page.keyboard.press('Tab')
  await expect.poll(focusedCommand).toBe('xl.refresh-all')
  await page.keyboard.press('Escape')
  await expect(button).toBeFocused()
  await expect(popover).toBeHidden()

  // Switching tabs closes it.
  await button.click()
  await expect(popover).toBeVisible()
  await ribbonTab(page, 'Home')
  await expect.poll(async () => (await fitInfo(page)).open).toBeNull()
})

test('Classic ribbon style: nothing collapses', async ({ app: page }) => {
  await page.evaluate(() => {
    const stored = JSON.parse(localStorage.getItem('spreadsheet.ui') ?? '{}') as Record<string, unknown>
    localStorage.setItem('spreadsheet.ui', JSON.stringify({ ...stored, ribbonStyle: 'classic' }))
  })
  await page.reload()
  await waitForApp(page)
  await expect(page.locator('html')).toHaveAttribute('data-ribbon', 'classic')
  await page.setViewportSize({ width: 1024, height: 900 })
  await ribbonTab(page, 'Data')
  await page.waitForTimeout(300)
  await expect(page.locator('.sa-fit-button')).toHaveCount(0)
  expect(await page.locator('#sa-ribbon-fit').evaluate((el) => el.textContent)).toBe('')
})
