import { mkdtempSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { defineConfig, devices } from '@playwright/test'
import type { AppOptions } from './tests/e2e/fixtures'

/**
 * End-to-end UI tests (tests/e2e/, docs/testing.md). Playwright starts its own dev server on a
 * fixed port with the fake AI, market-data and SEC EDGAR providers and a throwaway collaboration store, so
 * nothing leaves the machine. The browser is the Chromium build Playwright 1.59.1 pins (revision
 * 1217); it is never downloaded by this project (PLAYWRIGHT_SKIP_BROWSER_DOWNLOAD=1).
 */
const PORT = Number(process.env.E2E_PORT) || 5310
// Shared workbooks, accounts and cell history go here, never into the repo's .collab-data/.
/**
 * Phone projects (tests/e2e/flows/phone.spec.ts): the iPhone 13 and Pixel 7 descriptors
 * (viewport, device scale, touch, mobile user agent) on Chromium. WebKit is not installed here
 * and is never downloaded, so Safari's own engine is not covered.
 */
const onChromium = (name: 'iPhone 13' | 'Pixel 7') => {
  const { defaultBrowserType: _ignored, ...device } = devices[name]
  void _ignored
  return { ...device, browserName: 'chromium' as const }
}
const collabDir = process.env.E2E_COLLAB_DIR ?? (process.env.E2E_COLLAB_DIR = mkdtempSync(join(tmpdir(), 'sheet-e2e-collab-')))
// Settings › API keys writes `.env.local` here (server/settings-keys.mjs), never in the project.
const envRoot = process.env.E2E_ENV_ROOT ?? (process.env.E2E_ENV_ROOT = mkdtempSync(join(tmpdir(), 'sheet-e2e-env-')))

export default defineConfig<AppOptions>({
  testDir: 'tests/e2e',
  testMatch: '**/*.spec.ts',
  snapshotPathTemplate: '{testDir}/__screenshots__/{testFilePath}/{arg}-{platform}{ext}',
  timeout: 90_000,
  expect: {
    timeout: 15_000,
    toHaveScreenshot: { maxDiffPixelRatio: 0.02, threshold: 0.25, animations: 'disabled', caret: 'hide' },
  },
  fullyParallel: true,
  workers: process.env.E2E_WORKERS ? Number(process.env.E2E_WORKERS) : 4,
  retries: 0,
  forbidOnly: !!process.env.CI,
  reporter: [['list'], ['html', { outputFolder: 'playwright-report', open: 'never' }]],
  outputDir: 'test-results',
  use: {
    baseURL: `http://localhost:${PORT}`,
    viewport: { width: 2200, height: 1000 },
    trace: 'retain-on-failure',
    screenshot: 'only-on-failure',
    acceptDownloads: true,
    locale: 'en-US',
    timezoneId: 'UTC',
    colorScheme: 'light',
  },
  projects: [
    { name: 'smoke-light', testMatch: 'smoke.spec.ts', use: { ...devices['Desktop Chrome'], viewport: { width: 2200, height: 1000 }, appTheme: 'light' } },
    { name: 'smoke-dark', testMatch: 'smoke.spec.ts', use: { ...devices['Desktop Chrome'], viewport: { width: 2200, height: 1000 }, appTheme: 'dark' } },
    { name: 'flows', testIgnore: ['smoke.spec.ts', 'perf.spec.ts', 'perf-large.spec.ts', 'offline.spec.ts', 'phone.spec.ts', 'perf/**'], use: { ...devices['Desktop Chrome'], viewport: { width: 2200, height: 1000 }, appTheme: 'light' } },
    { name: 'phone-iphone', testMatch: 'phone.spec.ts', use: { ...onChromium('iPhone 13'), appTheme: 'light' } },
    { name: 'phone-pixel', testMatch: 'phone.spec.ts', use: { ...onChromium('Pixel 7'), appTheme: 'light' } },
  ],
  webServer: {
    command: `npx vite --port ${PORT} --strictPort --bypass-lock`,
    url: `http://127.0.0.1:${PORT}/`,
    reuseExistingServer: false,
    timeout: 120_000,
    stdout: 'pipe',
    stderr: 'ignore',
    env: {
      AI_FAKE: '1',
      // MARKET_FAKE=1 alone picks the fake provider; MARKET_PROVIDER stays unset so Settings › API keys can save one.
      MARKET_FAKE: '1',
      EDGAR_FAKE: '1',
      COLLAB_DATA_DIR: collabDir,
      SPREADS_ENV_ROOT: envRoot,
      BROWSER: 'none',
    },
  },
})
