import type { Page } from '@playwright/test'
import { activeRange, clickCell, expect, ribbon, RIBBON_TOOLBAR, test } from '../fixtures'

/**
 * Smoother movement (CLAUDE.md): panels and dialogs fade and scale or slide in, and a closed one
 * fades out as a lifeless copy while focus goes back at once (src/app/motion.ts); with Animations
 * off (or the system's reduced motion) nothing animates.
 */

async function setAnimations(page: Page, on: boolean) {
  await page.getByRole('button', { name: 'Settings', exact: true }).click()
  const panel = page.getByRole('dialog', { name: 'Settings', exact: true })
  const toggle = panel.getByRole('switch', { name: 'Animations' })
  if ((await toggle.isChecked()) !== on) await toggle.click()
  await page.keyboard.press('Escape')
  await expect(panel).toBeHidden()
  if (on) await expect(page.locator('html')).not.toHaveAttribute('data-reduce-motion')
  else await expect(page.locator('html')).toHaveAttribute('data-reduce-motion', '')
}

/** The longest running animation or transition on the element (ms), from computed styles. */
async function motionMs(page: Page, selector: string): Promise<number> {
  return page.locator(selector).first().evaluate((el) => {
    const ms = (v: string) => Math.max(...v.split(',').map((p) => (p.trim().endsWith('ms') ? parseFloat(p) : parseFloat(p) * 1000)))
    const style = getComputedStyle(el)
    return Math.max(style.animationName === 'none' ? 0 : ms(style.animationDuration), ms(style.transitionDuration))
  })
}

test('Settings fades in, closes at once with focus back, and is still with Animations off', async ({ app: page }) => {
  const cog = page.getByRole('button', { name: 'Settings', exact: true })
  await cog.click()
  const panel = page.getByRole('dialog', { name: 'Settings', exact: true })
  await expect(panel).toBeVisible()
  expect(await motionMs(page, '.cz-panel:not([data-sa-exit])')).toBeGreaterThanOrEqual(120)
  await page.keyboard.press('Escape')
  // The real panel is gone at once (a fading copy may remain, hidden from assistive technology and inert).
  await expect(panel).toBeHidden()
  await expect(page.locator('.cz-panel:not([data-sa-exit])')).toHaveCount(0)
  await expect(page.locator('.cz-panel[data-sa-exit]')).toHaveCount(0)

  await setAnimations(page, false)
  await cog.click()
  await expect(panel).toBeVisible()
  expect(await motionMs(page, '.cz-panel:not([data-sa-exit])')).toBe(0)
  await page.keyboard.press('Escape')
  await expect(panel).toBeHidden()
  // No fading copy when animations are off.
  expect(await page.locator('[data-sa-exit]').count()).toBe(0)
})

test('the Rename dialog pops in, keeps focus, and returns it when closed', async ({ app: page }) => {
  await page.locator('.app-bar__name').click()
  const dialog = page.getByRole('dialog', { name: /Rename/ })
  await expect(dialog).toBeVisible()
  await expect(dialog.locator('input')).toBeFocused()
  expect(await motionMs(page, '.io-modal:not([data-sa-exit]) .io-modal__box')).toBeGreaterThanOrEqual(120)
  await page.keyboard.press('Escape')
  await expect(dialog).toBeHidden()
  // A fading copy is not a dialog to assistive technology and cannot take focus.
  const ghost = page.locator('.io-modal[data-sa-exit]')
  if (await ghost.count()) {
    await expect(ghost).toHaveAttribute('aria-hidden', 'true')
    await expect(ghost).toHaveAttribute('inert', '')
  }
  await expect(ghost).toHaveCount(0)
  await expect(page.locator(':focus')).not.toHaveCount(0)
})

test('with the system set to reduce motion nothing animates and nothing glides', async ({ app: page }) => {
  await page.emulateMedia({ reducedMotion: 'reduce' })
  await expect(page.locator('html')).toHaveAttribute('data-reduce-motion', '')
  await page.locator('.app-bar__name').click()
  const dialog = page.getByRole('dialog', { name: /Rename/ })
  await expect(dialog).toBeVisible()
  expect(await motionMs(page, '.io-modal:not([data-sa-exit]) .io-modal__box')).toBe(0)
  expect(await motionMs(page, '.io-modal:not([data-sa-exit])')).toBe(0)
  await page.keyboard.press('Escape')
  await expect(dialog).toBeHidden()
  expect(await page.locator('[data-sa-exit]').count()).toBe(0)
  await page.getByRole('button', { name: 'Settings', exact: true }).click()
  expect(await motionMs(page, '.cz-panel')).toBe(0)
  await page.keyboard.press('Escape')
})

test('Home fades in and, closed with Esc, gives focus back to its button at once', async ({ app: page }) => {
  const button = page.locator('.app-bar__actions').getByRole('button', { name: 'Home' })
  await button.click()
  const home = page.getByRole('region', { name: 'Home' })
  await expect(home).toBeVisible()
  expect(await motionMs(page, '.hm:not([data-sa-exit])')).toBeGreaterThanOrEqual(120)
  await page.keyboard.press('Escape')
  await expect(home).toHaveCount(0)
  await expect(button).toBeFocused()
  await expect(page.locator('.hm[data-sa-exit]')).toHaveCount(0)
})

test('a data tool dialog fades in where Univer placed it, and the side panel slides in', async ({ app: page }) => {
  const open = () => page.evaluate(() => (window as unknown as { __tools: { openDialog(n: string): void } }).__tools.openDialog('removeDuplicates'))
  const toolDialog = '[role=dialog]:has(> .univer-contents > .st-dialog)'
  await open()
  await expect(page.locator('.st-dialog')).toBeVisible()
  expect(await motionMs(page, toolDialog)).toBeGreaterThanOrEqual(120)
  // Its position (an inline transform from Univer's dragging) is left alone.
  expect(await page.locator(toolDialog).evaluate((el) => (el as HTMLElement).style.transform)).toMatch(/^translate/)
  await page.locator('.st-dialog').getByRole('button', { name: 'Cancel' }).click()
  await expect(page.locator('.st-dialog')).toHaveCount(0)

  await page.locator(RIBBON_TOOLBAR).getByRole('button', { name: /^Assistant, Ask Claude/ }).click()
  const sidebar = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  await expect(sidebar.locator('header')).toContainText('Assistant')
  expect(await motionMs(page, 'section[data-u-comp=sidebar][aria-expanded=true]')).toBeGreaterThanOrEqual(120)

  await setAnimations(page, false)
  await open()
  await expect(page.locator('.st-dialog')).toBeVisible()
  expect(await motionMs(page, toolDialog)).toBe(0)
})

test('Escape closes what is in front, not the side panel behind it', async ({ app: page }) => {
  const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  await ribbon(page, 'Home', 'ai-assistant.toggle')
  await expect(panel.getByRole('textbox').first()).toBeFocused() // opened, and done taking the focus

  // Cancelling an edit.
  await clickCell(page, 'C5')
  await expect.poll(() => activeRange(page)).toBe('C5')
  await page.keyboard.type('abc')
  await expect(page.locator('.sa-status-mode')).toHaveText('Edit')
  await page.keyboard.press('Escape')
  await expect(page.locator('.sa-status-mode')).toHaveText('Ready')
  await expect(panel).toBeVisible()

  // Settings, and a ribbon menu.
  await page.locator('header.app-bar').getByRole('button', { name: 'Settings' }).click()
  const settings = page.getByRole('dialog', { name: 'Settings' })
  await expect(settings).toBeVisible()
  await page.keyboard.press('Escape')
  await expect(settings).toHaveCount(0)
  await expect(panel).toBeVisible()
  await ribbon(page, 'Home', 'xl.fill')
  await expect(page.getByRole('menu')).toBeVisible()
  await page.keyboard.press('Escape')
  await expect(page.getByRole('menu')).toHaveCount(0)
  await expect(panel).toBeVisible()

  // With nothing in front, Escape closes the panel as before.
  await clickCell(page, 'C5')
  await page.keyboard.press('Escape')
  await expect(panel).toHaveCount(0)
})
