import AxeBuilder from '@axe-core/playwright'
import { existsSync, readFileSync, statSync } from 'node:fs'
import { join } from 'node:path'
import type { Page } from '@playwright/test'
import { expect, test } from '../fixtures'

/**
 * Settings › API keys in the browser version (src/app/customise/ApiKeysForm.tsx,
 * server/settings-keys.mjs): keys typed once, saved by the server in `.env.local` under the
 * e2e server's SPREADS_ENV_ROOT (a temporary folder, playwright.config.ts), never shown again.
 * Fake keys only; the AI, market-data and EDGAR stand-ins stay in use.
 */
const FAKE_CLAUDE = 'sk-ant-test-0000-e2e-not-a-real-key'
const FAKE_MARKET = 'fakemarket0000e2e'
const envFile = () => join(process.env.E2E_ENV_ROOT ?? '', '.env.local')

test.describe.configure({ mode: 'serial' })

async function openKeys(page: Page) {
  await page.getByRole('button', { name: 'Settings', exact: true }).click()
  const panel = page.getByRole('dialog', { name: 'Settings', exact: true })
  await expect(panel).toBeVisible()
  await expect(panel.getByLabel('Claude API key')).toBeVisible()
  return panel
}

test('API keys: save and remove a Claude key, save market data, refuse a bad SEC user agent; the key never comes back', async ({ app: page, problems }) => {
  expect(process.env.E2E_ENV_ROOT, 'the e2e server writes .env.local in a temporary folder').toBeTruthy()
  problems.allow(/status of 400/)
  const bodies: Array<Promise<{ url: string; text: string }>> = []
  const leaks: string[] = []
  page.on('response', (response) => {
    bodies.push(response.body().then((body) => ({ url: response.url(), text: body.toString('latin1') }), () => ({ url: response.url(), text: '' })))
  })
  page.on('request', (request) => {
    const isSave = request.method() === 'POST' && new URL(request.url()).pathname === '/api/settings/keys'
    if (request.url().includes(FAKE_CLAUDE) || request.url().includes(FAKE_MARKET)) leaks.push(`url: ${request.url()}`)
    const body = request.postData() ?? ''
    if (!isSave && (body.includes(FAKE_CLAUDE) || body.includes(FAKE_MARKET))) leaks.push(`body: ${request.url()}`)
  })

  const panel = await openKeys(page)
  const claude = panel.getByRole('group', { name: 'Claude' })
  const market = panel.getByRole('group', { name: 'Market data' })
  const sec = panel.getByRole('group', { name: 'SEC EDGAR' })
  await expect(panel.getByText('Keys are saved to .env.local on this computer and never shown again.')).toBeVisible()
  await expect(claude.getByTestId('api-key-status-claude')).toHaveText('Not set')

  // Claude: save; the field clears, the status says where it is, the AI status endpoint is configured.
  const claudeField = claude.getByLabel('Claude API key')
  await expect(claudeField).toHaveAttribute('type', 'password')
  await expect(claudeField).toHaveAttribute('autocomplete', 'off')
  await claudeField.fill(FAKE_CLAUDE)
  await claude.getByRole('button', { name: 'Save' }).click()
  await expect(claude.getByTestId('api-key-status-claude')).toHaveText('Set (from .env.local)')
  await expect(claudeField).toHaveValue('')
  await expect(claude.getByRole('status')).toContainText('Saved')
  expect(readFileSync(envFile(), 'utf8')).toContain(`ANTHROPIC_API_KEY=${FAKE_CLAUDE}`)
  expect(statSync(envFile()).mode & 0o777).toBe(0o600)
  expect(await page.evaluate(() => fetch('/api/ai/status').then((r) => r.json()))).toMatchObject({ configured: true })
  await claude.getByRole('button', { name: 'Test' }).click()
  await expect(claude.getByRole('status')).toContainText('Ready')

  // Remove it.
  await claude.getByRole('button', { name: 'Remove' }).click()
  await expect(claude.getByTestId('api-key-status-claude')).toHaveText('Not set')
  expect(readFileSync(envFile(), 'utf8')).not.toContain('ANTHROPIC_API_KEY')

  // Market data: a provider and a key.
  await market.getByLabel('Provider').selectOption('fmp')
  await market.getByLabel('Market data key').fill(FAKE_MARKET)
  await market.getByRole('button', { name: 'Save' }).click()
  await expect(market.getByTestId('api-key-status-market-data')).toHaveText('Set (from .env.local) · Financial Modeling Prep')
  await expect(market.getByLabel('Market data key')).toHaveValue('')
  const saved = readFileSync(envFile(), 'utf8')
  expect(saved).toContain('MARKET_PROVIDER=fmp')
  expect(saved).toContain(`MARKET_API_KEY=${FAKE_MARKET}`)

  // SEC EDGAR: the documentation's example address is refused, with the reason.
  await sec.getByLabel('Name and e-mail').fill('Spreads/1.0 you@example.com')
  await sec.getByRole('button', { name: 'Save' }).click()
  await expect(sec.getByRole('alert')).toContainText('example address')
  await expect(sec.getByTestId('api-key-status-sec-edgar')).toHaveText('Not set')
  await sec.getByLabel('Name and e-mail').fill('Spreads/1.0 e2e@mail.test')
  await sec.getByRole('button', { name: 'Save' }).click()
  await expect(sec.getByTestId('api-key-status-sec-edgar')).toHaveText('Set (from .env.local): Spreads/1.0 e2e@mail.test')

  // The status the page reads has no key in it, and nothing was kept in the page's storage.
  const status = await page.evaluate(() => fetch('/api/settings/keys').then((r) => r.text()))
  expect(status).not.toContain(FAKE_MARKET)
  const storage = await page.evaluate(() => JSON.stringify({ ...localStorage }) + JSON.stringify({ ...sessionStorage }))
  expect(storage).not.toContain(FAKE_CLAUDE)
  expect(storage).not.toContain(FAKE_MARKET)

  // Clean up: remove everything this test saved.
  await market.getByRole('button', { name: 'Remove' }).click()
  await expect(market.getByTestId('api-key-status-market-data')).toHaveText('Not set')
  await sec.getByRole('button', { name: 'Remove' }).click()
  await expect(sec.getByTestId('api-key-status-sec-edgar')).toHaveText('Not set')
  expect(existsSync(envFile()) ? readFileSync(envFile(), 'utf8') : '').toBe('')

  const scanned = await Promise.all(bodies)
  expect(scanned.length).toBeGreaterThan(0)
  expect(scanned.filter((r) => r.text.includes(FAKE_CLAUDE) || r.text.includes(FAKE_MARKET)).map((r) => r.url)).toEqual([])
  expect(leaks).toEqual([])
})

for (const theme of ['light', 'dark'] as const) {
  test.describe(() => {
    test.use({ appTheme: theme })
    test(`axe: Settings › API keys (${theme} theme)`, async ({ app: page }) => {
      const panel = await openKeys(page)
      await panel.getByRole('group', { name: 'SEC EDGAR' }).getByLabel('Name and e-mail').fill('x')
      const results = await new AxeBuilder({ page }).withTags(['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa']).include('.cz-panel').analyze()
      expect(results.violations.map((v) => `${v.id}: ${v.nodes.slice(0, 3).map((n) => n.target.join(' ')).join(' | ')}`)).toEqual([])
    })
  })
}
