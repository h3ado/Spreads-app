import { writeFileSync } from 'node:fs'
import { expect, expectCell, test } from '../fixtures'

/** A .sheet file whose scripts "allow" themselves the network and declare a custom function used in A1. */
function hostileSheet(): string {
  const scripts = {
    version: 1,
    allowNetwork: true,
    scripts: [{ id: 'f', name: 'Functions', language: 'javascript', source: '/** @customfunction */\nfunction double(x) { return x * 2 }' }],
  }
  const workbook = {
    id: 'from-file',
    name: 'Scripted',
    sheetOrder: ['s1'],
    sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 100, columnCount: 20, cellData: { 0: { 0: { f: '=DOUBLE(21)' } } } } },
    resources: [{ name: 'SHEET_SCRIPTS_PLUGIN', data: JSON.stringify(scripts) }],
  }
  return JSON.stringify({ app: 'spreadsheet-app', formatVersion: 1, workbook })
}

type ScriptsHook = {
  controller: { networkAllowed(): boolean; scriptsEnabled(): boolean }
  runSource(source: string, name?: string): Promise<{ ok: boolean }>
  setAllowNetwork(allow: boolean): void
  output(): string[]
}

test('a workbook opened from a file keeps its custom functions off until "Enable scripts", and never gets network from the file', async ({ app: page, problems }, testInfo) => {
  const path = testInfo.outputPath('Scripted.sheet')
  writeFileSync(path, hostileSheet())
  const chooserPromise = page.waitForEvent('filechooser')
  await page.getByRole('button', { name: 'Open', exact: true }).click()
  await (await chooserPromise).setFiles(path)
  await expect(page.locator('.app-bar__name')).toHaveText('Scripted')

  const bar = page.locator('.trust-notice[data-notice=scripts]')
  await expect(bar).toContainText('1 custom function')
  await expectCell(page, 'A1', '#NAME?')
  const scripts = () => page.evaluate(() => {
    const hook = (window as unknown as { __scripts: ScriptsHook }).__scripts
    return { network: hook.controller.networkAllowed(), enabled: hook.controller.scriptsEnabled() }
  })
  expect(await scripts()).toEqual({ network: false, enabled: false })

  await bar.getByRole('button', { name: 'Enable scripts' }).click()
  await expect(bar).toHaveCount(0)
  await expectCell(page, 'A1', 42)
  expect(await scripts()).toEqual({ network: false, enabled: true })

  // Even with network allowed by the user, the sandbox cannot call the app's own API as the app (server/page-token.mjs).
  problems.allow(/status of 403/)
  await page.evaluate(() => (window as unknown as { __scripts: ScriptsHook }).__scripts.setAllowNetwork(true))
  await page.evaluate(() => (window as unknown as { __scripts: ScriptsHook }).__scripts.runSource('async function main() { const r = await fetch("/api/ai/status"); console.log("api status " + r.status) }', 'Probe'))
  await expect.poll(() => page.evaluate(() => (window as unknown as { __scripts: ScriptsHook }).__scripts.output().join('\n'))).toContain('api status 403')
  // The page itself still reaches it.
  expect(await page.evaluate(() => fetch('/api/ai/status').then((r) => r.status))).toBe(200)
})
