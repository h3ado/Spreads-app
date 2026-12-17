import AxeBuilder from '@axe-core/playwright'
import { expect, test, type Page } from '@playwright/test'
import { fileURLToPath, pathToFileURL } from 'node:url'

/**
 * The desktop shell's Settings window (electron/settings/settings.html) on its own: loaded as a
 * file, as Electron loads it, with a stand-in for its preload API (window.spreadsSettings). The
 * real window, IPC and Keychain are covered by `npm run desktop:smoke` and tests/desktop/settings.test.ts.
 * Only obviously fake keys are used.
 */

const SETTINGS = pathToFileURL(fileURLToPath(new URL('../../../electron/settings/settings.html', import.meta.url))).href
const FAKE_KEY = 'test-key-not-real-0123456789abcdef'

/** Installs the stand-in API; it records calls in window.__calls and never echoes a key. */
async function openSettings(page: Page, initial: { aiKey?: boolean; marketKey?: boolean; source?: string } = {}) {
  await page.addInitScript((init) => {
    const state = {
      secrets: { aiKey: !!init.aiKey, marketKey: !!init.marketKey },
      values: { marketProvider: 'none', fxProvider: null, secUserAgent: null, lan: false, relayUrl: null },
      providers: ['none', 'fmp', 'alphavantage', 'polygon'],
      ai: { source: init.source ?? 'none' },
    } as Record<string, any>
    const calls: unknown[] = []
    ;(window as any).__calls = calls
    const reply = () => ({ ok: true, state: JSON.parse(JSON.stringify(state)) })
    ;(window as any).spreadsSettings = {
      get: async () => JSON.parse(JSON.stringify(state)),
      set: async (field: string, value: unknown) => {
        calls.push(['set', field, typeof value === 'string' && field.endsWith('Key') ? `<${value.length} chars>` : value])
        if (field === 'secUserAgent' && typeof value === 'string' && /@example\.com/.test(value)) return { ok: false, message: 'That is the example address: use your own e-mail address.' }
        if (field === 'aiKey' || field === 'marketKey') state.secrets[field] = true
        else state.values[field] = value
        if (field === 'aiKey') state.ai.source = 'settings'
        return reply()
      },
      clear: async (field: string) => {
        calls.push(['clear', field])
        if (field === 'aiKey' || field === 'marketKey') state.secrets[field] = false
        else state.values[field] = field === 'lan' ? false : null
        if (field === 'aiKey') state.ai.source = 'none'
        return reply()
      },
      test: async (field: string) => {
        calls.push(['test', field])
        return field === 'ai' ? { ok: true, message: 'OK — Claude credentials found (API key in the Keychain).' } : { ok: false, message: 'Market data is not set up: choose a provider.' }
      },
      makeDefault: async () => {
        calls.push(['makeDefault'])
        return { ok: true, message: 'Spreads now opens .sheet files. Excel and CSV files keep their current app (use Open With for those).' }
      },
    }
  }, initial)
  const errors: string[] = []
  page.on('console', (m) => { if (m.type() === 'error') errors.push(m.text()) })
  page.on('pageerror', (e) => errors.push(e.message))
  const outside: string[] = []
  page.on('request', (r) => { if (!r.url().startsWith('file:')) outside.push(r.url()) })
  await page.goto(SETTINGS)
  await expect(page.getByTestId('ai-source')).not.toHaveText('Checking…')
  return { errors, outside }
}

async function axe(page: Page): Promise<string[]> {
  const results = await new AxeBuilder({ page }).withTags(['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa']).analyze()
  return results.violations.map((v) => `${v.id}: ${v.nodes.map((n) => n.target.join(' ')).join(', ')}`)
}

test.describe('Settings window (desktop shell)', () => {
  for (const scheme of ['light', 'dark'] as const) {
    test(`axe: settings page, empty and with saved keys and help open (${scheme})`, async ({ page }) => {
      await page.emulateMedia({ colorScheme: scheme })
      const { errors, outside } = await openSettings(page)
      expect(await axe(page)).toEqual([])
      await page.getByRole('button', { name: 'Sign in with ant auth login…' }).click()
      await page.getByRole('button', { name: 'Test' }).first().click()
      await page.locator('#market-test').click()
      await expect(page.locator('#market-test-result')).toHaveText(/not set up/)
      await page.getByLabel('API key', { exact: true }).fill(FAKE_KEY)
      await page.locator('#ai-key-save').click()
      await expect(page.getByText('API key: Saved in Keychain')).toBeVisible()
      expect(await axe(page)).toEqual([])
      // axe-core re-reads the page's stylesheet with fetch(); the page's CSP (no connections at all) refuses it, as it should.
      expect(errors.filter((e) => !/^Connecting to 'file:[^']*settings\.css' violates/.test(e))).toEqual([])
      expect(outside).toEqual([])
    })
  }

  test('keys are write-only: saved, cleared from the field, never shown again; Remove brings the field back', async ({ page }) => {
    await openSettings(page)
    await expect(page.getByTestId('ai-source')).toHaveText(/None/)
    const field = page.getByLabel('API key', { exact: true })
    await expect(field).toHaveAttribute('type', 'password')
    await expect(field).toHaveAttribute('autocomplete', 'off')
    await field.fill(FAKE_KEY)
    await field.press('Enter')
    await expect(page.getByText('API key: Saved in Keychain')).toBeVisible()
    await expect(field).toBeHidden()
    expect(await field.inputValue()).toBe('')
    await expect(page.getByTestId('ai-source')).toHaveText(/Keychain/)
    expect(await page.content()).not.toContain(FAKE_KEY)
    await page.getByRole('button', { name: 'Remove' }).first().click()
    await expect(field).toBeVisible()
    expect(await page.evaluate(() => (window as any).__calls)).toEqual([['set', 'aiKey', `<${FAKE_KEY.length} chars>`], ['clear', 'aiKey']])
  })

  test('the sign-in help shows the terminal command and the Claude Code /login note', async ({ page }) => {
    await openSettings(page)
    const button = page.getByRole('button', { name: 'Sign in with ant auth login…' })
    await expect(button).toHaveAttribute('aria-expanded', 'false')
    await button.click()
    await expect(button).toHaveAttribute('aria-expanded', 'true')
    await expect(page.getByLabel('Terminal command')).toHaveText('ant auth login')
    await expect(page.locator('#ai-signin-help')).toContainText('/login')
  })

  test('General: Make Spreads the default app for .sheet files asks the shell once and shows its answer', async ({ page }) => {
    await openSettings(page)
    await expect(page.getByRole('heading', { name: 'General' })).toBeVisible()
    await page.getByRole('button', { name: 'Make Spreads the default app for .sheet files' }).click()
    await expect(page.locator('#default-app-result')).toHaveText(/now opens \.sheet files.*Excel and CSV files keep/)
    expect(await page.evaluate(() => (window as any).__calls)).toEqual([['makeDefault']])
  })

  test('shows the reason a value is refused', async ({ page }) => {
    await openSettings(page)
    await page.locator('#sec-ua').fill('MyApp/1.0 me@example.com')
    await page.locator('#sec-ua-save').click()
    await expect(page.locator('#sec-ua-result')).toHaveText(/example address/)
  })

  test('without the shell bridge the page says so and does nothing', async ({ page }) => {
    await page.goto(SETTINGS)
    await expect(page.getByRole('alert')).toHaveText(/only be opened from the Spreads menu/)
  })
})
