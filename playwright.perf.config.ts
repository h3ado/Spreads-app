import { mkdtempSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { defineConfig, devices } from '@playwright/test'

/**
 * Start-up timing against the PRODUCTION build (docs/performance.md): `npm run build && npm run test:perf`.
 * Serves dist/ with server/index.mjs (the same server as `npm run serve`) on its own port, so the normal
 * e2e suite (playwright.config.ts) keeps using the dev server. Uses the Chromium build Playwright 1.59.1
 * pins; it is never downloaded by this project.
 */
const PORT = Number(process.env.PERF_PORT) || 4391
const collabDir = process.env.E2E_COLLAB_DIR ?? (process.env.E2E_COLLAB_DIR = mkdtempSync(join(tmpdir(), 'sheet-perf-collab-')))

export default defineConfig({
  testDir: 'tests/e2e',
  testMatch: process.env.PERF_MATCH ?? 'perf.spec.ts',
  timeout: 300_000,
  fullyParallel: false,
  workers: 1,
  retries: 0,
  reporter: [['list']],
  outputDir: 'test-results/perf',
  use: {
    baseURL: `http://localhost:${PORT}`,
    locale: 'en-US',
    timezoneId: 'UTC',
    colorScheme: 'light',
  },
  projects: [{ name: 'perf', use: { ...devices['Desktop Chrome'], viewport: { width: 1600, height: 900 } } }],
  webServer: {
    command: 'node server/index.mjs',
    url: `http://127.0.0.1:${PORT}/`,
    reuseExistingServer: false,
    timeout: 60_000,
    stdout: 'ignore',
    stderr: 'pipe',
    env: { PORT: String(PORT), COLLAB_DATA_DIR: collabDir, MARKET_PROVIDER: 'none' },
  },
})
