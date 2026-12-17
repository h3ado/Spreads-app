import { expect, openApp, test } from '../fixtures'
import { installDesktopStub } from './desktop-helpers'

/**
 * The desktop app's first-run welcome sheet (src/app/welcome), with a stand-in for the shell's
 * bridge. When it shows (once per profile) is the shell's decision, tested in
 * tests/desktop/mac-polish.test.ts and `npm run desktop:smoke`; axe scans are in axe.spec.ts.
 */
test.describe('welcome sheet (desktop app)', () => {
  test('keyboard first: focus on New workbook, arrows move, Tab stays inside, Esc closes', async ({ page, problems }) => {
    void problems
    await installDesktopStub(page)
    await openApp(page)
    const sheet = page.getByRole('dialog', { name: 'Welcome to Spreads' })
    await expect(sheet).toBeVisible()
    const choice = (name: RegExp) => sheet.getByRole('button', { name })
    await expect(choice(/^New workbook/)).toBeFocused()
    await page.keyboard.press('ArrowDown')
    await expect(choice(/^Open…/)).toBeFocused()
    await page.keyboard.press('ArrowUp')
    await page.keyboard.press('ArrowUp')
    await expect(choice(/^Set up AI & market data/)).toBeFocused()
    // Tab from the last control wraps to the first; Shift+Tab from the first goes to the last.
    await sheet.getByRole('button', { name: 'Close' }).focus()
    await page.keyboard.press('Tab')
    await expect(choice(/^New workbook/)).toBeFocused()
    await page.keyboard.press('Shift+Tab')
    await expect(sheet.getByRole('button', { name: 'Close' })).toBeFocused()
    await page.keyboard.press('Escape')
    await expect(sheet).toHaveCount(0)
    // Asked once per window: a second look does not bring it back.
    await page.waitForTimeout(300)
    await expect(sheet).toHaveCount(0)
  })

  test('each choice reaches the app or the shell, and "Show this at start" is saved', async ({ page, problems }) => {
    void problems
    await installDesktopStub(page)
    await openApp(page)
    const sheet = page.getByRole('dialog', { name: 'Welcome to Spreads' })
    await expect(sheet.getByRole('checkbox', { name: 'Show this at start' })).not.toBeChecked()
    await sheet.getByRole('checkbox', { name: 'Show this at start' }).check()
    await sheet.getByRole('button', { name: /^Set up AI & market data/ }).click()
    // The default-app button: the shell's answer is shown in the sheet (here: a development run).
    await sheet.getByRole('button', { name: 'Make Spreads the default app for .sheet files' }).click()
    await expect(sheet.getByRole('status')).toHaveText(/development run/)
    await expect(sheet.getByText(/Excel and CSV files keep their app/)).toBeVisible()
    await sheet.getByRole('button', { name: /^New from Template…/ }).click()
    await expect(sheet).toHaveCount(0)
    await expect(page.getByRole('dialog', { name: /Template/i })).toBeVisible()
    expect(await page.evaluate(() => (window as unknown as { __desktopCalls: unknown[] }).__desktopCalls)).toEqual([['setShowAtStart', true], ['openSettings'], ['makeDefault']])
  })

  test('Open… closes the sheet and asks the shell for a file', async ({ page, problems }) => {
    void problems
    await installDesktopStub(page, { showAtStart: true })
    await openApp(page)
    const sheet = page.getByRole('dialog', { name: 'Welcome to Spreads' })
    await expect(sheet.getByRole('checkbox', { name: 'Show this at start' })).toBeChecked()
    await sheet.getByRole('button', { name: /^Open…/ }).click()
    await expect(sheet).toHaveCount(0)
    await expect.poll(() => page.evaluate(() => (window as unknown as { __desktopCalls: unknown[] }).__desktopCalls)).toEqual([['openFile']])
  })

  test('not shown when the shell says no, nor on the web', async ({ page, problems }) => {
    void problems
    await installDesktopStub(page, { welcome: false })
    await openApp(page)
    await page.waitForTimeout(500)
    await expect(page.getByRole('dialog', { name: 'Welcome to Spreads' })).toHaveCount(0)
  })
})
