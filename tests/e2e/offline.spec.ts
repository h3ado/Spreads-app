import { type ChildProcess, spawn } from 'node:child_process'
import { mkdtempSync, readFileSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, test, type BrowserContext, type Page } from '@playwright/test'

/**
 * The installable offline app against the PRODUCTION build (src/sw/, scripts/sw-build.mjs):
 * `npm run build && npm run test:offline` (playwright.perf.config.ts serves dist/ with the
 * production server). The dev server has no service worker, so these cannot run in the normal suite.
 *
 * 1. One online visit installs the worker; offline, the app still loads, takes edits, autosaves
 *    to browser storage, recovers that work after a reload, saves a file and opens it again.
 *    Server features show the offline state, and nothing under /api/ is ever cached.
 * 2. A new build (here: dist/sw.js rewritten with another version) shows "Update available" and
 *    reloads into the new version only when the user clicks Reload.
 */

const SW = join(process.cwd(), 'dist', 'sw.js')

/**
 * A production server of this test's own, so "offline" can be real: Playwright's offline
 * emulation covers the page but not the service worker's own requests, so the test also stops
 * the server (connections refused), which no worker can get round.
 */
async function startServer(port: number): Promise<ChildProcess> {
  const child = spawn(process.execPath, ['server/index.mjs'], {
    cwd: process.cwd(),
    env: { ...process.env, PORT: String(port), COLLAB_DATA_DIR: mkdtempSync(join(tmpdir(), 'sheet-offline-collab-')), MARKET_PROVIDER: 'none' },
    stdio: 'ignore',
  })
  for (let i = 0; i < 200; i++) {
    if (await fetch(`http://127.0.0.1:${port}/`).then((r) => r.ok, () => false)) return child
    await new Promise((resolve) => setTimeout(resolve, 100))
  }
  child.kill()
  throw new Error('The production server did not start.')
}

async function stopServer(child: ChildProcess): Promise<void> {
  if (child.exitCode !== null || child.signalCode !== null) return
  const exited = new Promise((resolve) => child.once('exit', resolve))
  child.kill()
  await exited
}

async function newApp(context: BrowserContext): Promise<Page> {
  const page = await context.newPage()
  // Open / Save As use the app's fallbacks (file input, download), which Playwright can drive.
  await page.addInitScript(() => {
    const w = window as unknown as Record<string, unknown>
    delete w.showOpenFilePicker
    delete w.showSaveFilePicker
    delete w.showDirectoryPicker
    // Autosave every 5 s (the setting's minimum) so the test does not wait 30 s.
    localStorage.setItem('spreadsheet.autosaveSeconds', '5')
  })
  return page
}

/** The grid is up (and, with `focus`, Univer's cell editor has the keyboard, so typing lands in A1). */
async function ready(page: Page, focus = true): Promise<void> {
  await page.waitForFunction((needFocus) => {
    const api = (window as unknown as { __sheet?: { getActiveWorkbook(): unknown } }).__sheet
    return !!api?.getActiveWorkbook() && !!document.querySelector('canvas[id^=univer-sheet-main-canvas]') && (!needFocus || document.activeElement?.id === '__editor___INTERNAL_EDITOR__DOCS_NORMAL')
  }, focus, { polling: 50, timeout: 60_000 })
}

/** Waits until a service worker controls the page and its precache is complete (`warm`: and the rest of the app's code is cached too). */
async function offlineReady(page: Page, warm = false): Promise<string> {
  await page.waitForFunction(() => !!navigator.serviceWorker.controller, null, { timeout: 60_000 })
  return page.evaluate((needWarm) => new Promise<string>((resolve) => {
    const ask = () => {
      const channel = navigator.serviceWorker
      const onMessage = (event: MessageEvent) => {
        const data = event.data as { type?: string; version?: string; precached?: number; expected?: number; warmed?: boolean }
        if (data?.type !== 'sa-sw:status') return
        channel.removeEventListener('message', onMessage)
        if (data.precached && data.precached === data.expected && (!needWarm || data.warmed)) resolve(String(data.version))
        else setTimeout(ask, 200)
      }
      channel.addEventListener('message', onMessage)
      channel.controller!.postMessage({ type: 'sa-sw:status?' })
    }
    ask()
  }), warm)
}

async function cell(page: Page, ref: string): Promise<unknown> {
  return page.evaluate((r) => (window as unknown as { __sheet: { getActiveWorkbook(): { getActiveSheet(): { getRange(a: string): { getValue(): unknown } } } } }).__sheet.getActiveWorkbook().getActiveSheet().getRange(r).getValue(), ref)
}

async function cachedUrls(page: Page): Promise<string[]> {
  return page.evaluate(async () => {
    const out: string[] = []
    for (const name of await caches.keys()) for (const request of await (await caches.open(name)).keys()) out.push(request.url)
    return out
  })
}

test('after one online visit the app opens, edits, autosaves, recovers, saves and reopens offline', async ({ browser }, testInfo) => {
  const port = (Number(process.env.PERF_PORT) || 4391) + 1
  const server = await startServer(port)
  const context = await browser.newContext({ baseURL: `http://localhost:${port}`, viewport: { width: 1600, height: 900 }, locale: 'en-US', acceptDownloads: true })
  const errors: string[] = []
  const apiFromWorker: string[] = []
  context.on('response', (response) => {
    if (new URL(response.url()).pathname.startsWith('/api/') && response.fromServiceWorker()) apiFromWorker.push(response.url())
  })
  try {
    const page = await newApp(context)
    page.on('pageerror', (e) => errors.push(e.message))
    await page.goto('/?perf')
    await ready(page)
    const version = await offlineReady(page, true)
    expect(version).toMatch(/^[0-9a-f]{16}$/)
    await expect(page.locator('.app-bar__offline')).toHaveCount(0)

    // The API answers from the server (twice, so a cached copy would show), and nothing under /api/ is ever stored.
    for (let i = 0; i < 2; i++) expect(await page.evaluate(async () => (await fetch('/api/ai/status', { credentials: 'same-origin' })).status)).toBe(200)
    const kept = await cachedUrls(page)
    expect(kept.some((u) => /\/assets\/setup-[\w-]+\.js$/.test(u)), 'the grid chunk is precached').toBe(true)
    expect(kept.some((u) => /\/index\.html$/.test(u)), 'the app shell is precached').toBe(true)
    expect(kept.filter((u) => new URL(u).pathname.startsWith('/api/'))).toEqual([])

    // Offline: the app still starts. The page is offline and the server is gone.
    await stopServer(server)
    await context.setOffline(true)
    await page.reload()
    await ready(page)
    await expect(page.locator('.app-bar__offline')).toHaveText('Offline')
    // Really offline, for the worker too: a file it has not cached (network-first) cannot be fetched.
    expect(await page.evaluate(() => fetch('/manifest.webmanifest?probe=1').then(() => 'fetched', () => 'failed'))).toBe('failed')
    // Features that need the server say "offline" instead of a network error.
    const message = await page.evaluate(async () => {
      try {
        await fetch('/api/market/status', { credentials: 'same-origin' })
        return 'answered'
      } catch (error) {
        return error instanceof Error ? error.message : String(error)
      }
    })
    expect(message).toMatch(/^You're offline\. Market data needs a connection/)

    // Edit, then let autosave write to browser storage.
    await page.keyboard.type('42')
    await page.keyboard.press('Enter')
    await page.keyboard.type('=A1*2')
    await page.keyboard.press('Enter')
    await expect.poll(() => cell(page, 'A2')).toBe(84)
    await page.waitForTimeout(7000)

    // Reload (still offline): the unsaved work comes back from browser storage. (Leaving with
    // unsaved changes asks first; the test agrees.)
    page.once('dialog', (dialog) => void dialog.accept())
    await page.reload()
    await ready(page, false)
    const recover = page.getByRole('dialog', { name: 'Recover unsaved work?' })
    await expect(recover).toBeVisible({ timeout: 20_000 })
    await recover.getByRole('button', { name: 'Recover' }).click()
    await expect.poll(() => cell(page, 'A1')).toBe(42)
    await expect.poll(() => cell(page, 'A2')).toBe(84)

    // Save to a file (the download fallback), start over, open it again: all offline.
    const download = page.waitForEvent('download')
    await page.getByRole('button', { name: 'Save As', exact: true }).click()
    const file = testInfo.outputPath('Offline.sheet')
    await (await download).saveAs(file)
    expect(JSON.parse(readFileSync(file, 'utf8')).app).toBe('spreadsheet-app')
    page.once('dialog', (dialog) => void dialog.accept())
    await page.getByRole('button', { name: 'New', exact: true }).click()
    await expect.poll(() => cell(page, 'A1')).toBe(null)
    const chooser = page.waitForEvent('filechooser')
    await page.getByRole('button', { name: 'Open', exact: true }).click()
    await (await chooser).setFiles(file)
    await expect.poll(() => cell(page, 'A1')).toBe(42)
    await expect.poll(() => cell(page, 'A2')).toBe(84)

    // Back online: the chip goes.
    await context.setOffline(false)
    await expect(page.locator('.app-bar__offline')).toHaveCount(0)
    expect(apiFromWorker, '/api/ responses served by the service worker').toEqual([])
    expect((await cachedUrls(page)).filter((u) => new URL(u).pathname.startsWith('/api/'))).toEqual([])
    expect(errors).toEqual([])
  } finally {
    await context.close()
    await stopServer(server)
  }
})

test('a new version waits, shows "Update available", and reloads into it only on Reload', async ({ browser }) => {
  const context = await browser.newContext({ viewport: { width: 1600, height: 900 }, locale: 'en-US' })
  const original = readFileSync(SW, 'utf8')
  try {
    const page = await newApp(context)
    await page.goto('/?perf')
    await ready(page)
    const before = await offlineReady(page)
    expect(original).toContain(before)

    // "Build again": the same worker with another version string (what a changed build gives).
    const next = before.split('').reverse().join('')
    writeFileSync(SW, original.replaceAll(before, next))
    await page.evaluate(async () => {
      const registration = await navigator.serviceWorker.getRegistration()
      await registration!.update()
    })
    const toast = page.getByRole('status', { name: 'Update available' })
    await expect(toast).toBeVisible({ timeout: 60_000 })
    // Nothing reloads on its own: the old version keeps running.
    await page.waitForTimeout(1500)
    expect(await page.evaluate(() => (window as unknown as { __marker?: number }).__marker = 1)).toBe(1)
    await expect(toast).toBeVisible()

    // Unsaved changes: Reload asks first; Cancel keeps the page.
    await page.keyboard.type('7')
    await page.keyboard.press('Enter')
    page.once('dialog', (dialog) => {
      expect(dialog.message()).toMatch(/unsaved changes/)
      void dialog.dismiss()
    })
    await toast.getByRole('button', { name: 'Reload' }).click()
    await page.waitForTimeout(1000)
    expect(await page.evaluate(() => (window as unknown as { __marker?: number }).__marker)).toBe(1)

    // Agreeing reloads into the new version.
    page.once('dialog', (dialog) => void dialog.accept())
    const reloaded = page.waitForEvent('load')
    await toast.getByRole('button', { name: 'Reload' }).click()
    await reloaded
    await ready(page)
    expect(await page.evaluate(() => (window as unknown as { __marker?: number }).__marker)).toBeUndefined()
    expect(await offlineReady(page)).toBe(next)
    await expect(page.getByRole('status', { name: 'Update available' })).toHaveCount(0)
    // The old precache was deleted on activate.
    const names = await page.evaluate(() => caches.keys())
    expect(names).toContain(`sa-precache-${next}`)
    expect(names).not.toContain(`sa-precache-${before}`)
  } finally {
    writeFileSync(SW, original)
    await context.close()
  }
})
