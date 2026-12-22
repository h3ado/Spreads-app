import { expect, openApp, test } from '../fixtures'

/** The title bar's quick access toolbar (src/app/quick-access.ts), as a new profile sees it. */
test('title bar: Home, Save, Undo, Redo, and the rest under "…" where a tick pins it', async ({ page, problems }) => {
  void problems
  await page.addInitScript(() => {
    if (!sessionStorage.getItem('qa-set')) {
      localStorage.setItem('spreads.quickAccess', JSON.stringify(['home', 'save', 'undo', 'redo']))
      sessionStorage.setItem('qa-set', '1')
    }
  })
  await openApp(page)
  const bar = page.locator('header.app-bar')
  await expect(bar.getByRole('button', { name: 'Home' })).toBeVisible()
  await expect(bar.getByRole('button', { name: 'Save', exact: true })).toBeVisible()
  await expect(bar.getByRole('button', { name: 'Undo' })).toBeVisible()
  await expect(bar.getByRole('button', { name: 'Redo' })).toBeVisible()
  await expect(bar.getByRole('button', { name: 'Print' })).toHaveCount(0)
  // The name is in the middle of the bar.
  const [barBox, nameBox] = [await bar.boundingBox(), await bar.locator('.app-bar__name').boundingBox()]
  expect(Math.abs(nameBox!.x + nameBox!.width / 2 - (barBox!.x + barBox!.width / 2))).toBeLessThan(8)

  // Undo and Redo work from the bar.
  await page.evaluate(() => (window as unknown as { __sheet: { getActiveWorkbook(): { getActiveSheet(): { getRange(a: string): { setValue(v: number): void } } } } }).__sheet.getActiveWorkbook().getActiveSheet().getRange('A1').setValue(7))
  const a1 = () => page.evaluate(() => (window as unknown as { __sheet: { getActiveWorkbook(): { getActiveSheet(): { getRange(a: string): { getValue(): unknown } } } } }).__sheet.getActiveWorkbook().getActiveSheet().getRange('A1').getValue() ?? null)
  await bar.getByRole('button', { name: 'Undo' }).click()
  await expect.poll(a1).toBeNull()
  await bar.getByRole('button', { name: 'Redo' }).click()
  await expect.poll(a1).toBe(7)

  // "…": a command runs from the menu, and a tick keeps it on the bar across a reload.
  await bar.getByRole('button', { name: 'Customize Quick Access Toolbar' }).click()
  const menu = page.getByRole('menu', { name: 'Quick access toolbar' })
  await menu.getByRole('checkbox', { name: 'Keep Print on the bar' }).check()
  await expect(bar.getByRole('button', { name: 'Print' })).toBeVisible()
  await menu.getByRole('menuitem', { name: 'New from Template…' }).click()
  await expect(page.getByRole('dialog', { name: 'New from Template' })).toBeVisible()
  await page.keyboard.press('Escape')
  await page.reload()
  await page.waitForFunction(() => !!(window as unknown as { __sheet?: { getActiveWorkbook(): unknown } }).__sheet?.getActiveWorkbook())
  await expect(page.locator('header.app-bar').getByRole('button', { name: 'Print' })).toBeVisible()
  // The search button opens the command palette.
  await page.locator('header.app-bar').getByRole('button', { name: 'Search commands' }).click()
  await expect(page.getByRole('dialog').filter({ hasText: /command|search/i }).first()).toBeVisible()
})
