import { createHash, generateKeyPairSync, sign } from 'node:crypto'
import { readFileSync, writeFileSync } from 'node:fs'
import { canonicalJson, SIGNATURE_CONTEXT } from '../../../src/plugins/directory/signature'
import { cellValues, expect, expectCell, ribbon, ribbonCommand, ribbonMenu, ribbonTab, select, setValues, test, typeInCell } from '../fixtures'
import type { Page } from '@playwright/test'

/**
 * The plugin directory (src/plugins/directory/): Developer › Plugins ▾ › Browse Plugins…, every
 * example plugin running in the real sandbox, and signed plugin files.
 */

const PUBLIC_PLUGINS = new URL('../../../public/plugins/', import.meta.url)
const packageOf = (id: string) => JSON.parse(readFileSync(new URL(`${id}.saplugin.json`, PUBLIC_PLUGINS), 'utf8')) as Record<string, unknown>
const panelButton = (pluginId: string, panelId: string) => `plugin.${pluginId}.panel.${panelId}`

type Hooks = {
  installFromDirectory(id: string): Promise<string | null>
  install(text: string, scope?: 'user' | 'workbook'): Promise<string | null>
  entries(): Promise<Array<{ id: string; version: string; status: string; error: string | null; functions: string[] }>>
  directory(): Promise<Array<{ id: string }>>
  trustTestKey(name: string, publicKey: string): Promise<void>
}
const hooks = (page: Page) => page.evaluateHandle(() => (window as unknown as { __plugins: Hooks }).__plugins)

async function entries(page: Page) {
  return page.evaluate(() => (window as unknown as { __plugins: Hooks }).__plugins.entries())
}

test('browse the directory: install with consent, use it in a panel, update with new permissions, then remove', async ({ app: page }) => {
  await ribbonMenu(page, 'Developer', 'plugins.menu', 'Browse Plugins…')
  const browse = page.getByRole('dialog', { name: 'Browse Plugins' })
  await expect(browse.locator('[data-directory-plugin]')).toHaveCount(6)

  // Search and categories.
  await browse.getByRole('searchbox', { name: 'Search' }).fill('json')
  await expect(browse.locator('[data-directory-plugin]')).toHaveCount(1)
  await browse.getByRole('searchbox', { name: 'Search' }).fill('')
  await browse.getByRole('button', { name: 'Finance', exact: true }).click()
  await expect(browse.locator('[data-directory-plugin]')).toHaveCount(1)
  await expect(browse.locator('[data-directory-plugin]')).toHaveAttribute('data-directory-plugin', 'com.spreadsheetapp.loancalc')
  await browse.getByRole('button', { name: 'All', exact: true }).click()

  // Install JSON to Table: fetched from this app, checked against the index, then the usual consent.
  const json = browse.locator('[data-directory-plugin="com.spreadsheetapp.jsontable"]')
  await json.getByRole('button', { name: 'Details' }).click()
  await expect(json).toContainText('JSONTABLE.GET')
  await expect(json).toContainText(/SHA-256[0-9a-f]{64}/)
  await json.getByRole('button', { name: 'Install JSON to Table' }).click()
  await expect(browse.getByRole('heading', { name: 'Install “JSON to Table” 1.0.0?' })).toBeVisible()
  await expect(browse.getByText('Verified: from this app\'s plugin directory')).toBeVisible()
  await expect(browse.locator('.pl-chip--sensitive')).toHaveText(['!Change your workbooks'])
  await browse.getByRole('button', { name: 'Install', exact: true }).click()
  await expect(browse.getByRole('status')).toHaveText('JSON to Table 1.0.0 installed.')
  await expect(json).toContainText('Installed')
  await browse.getByRole('button', { name: 'Close' }).click()

  // Use it: its panel writes a table at the active cell (one undo step).
  await select(page, 'B2')
  await ribbon(page, 'Plugins', panelButton('com.spreadsheetapp.jsontable', 'import'))
  const panel = page.getByRole('complementary', { name: 'JSON to Table' })
  await panel.getByLabel('JSON', { exact: true }).fill('[{"name":"Ada","team":{"name":"Core"}},{"name":"Grace","age":85}]')
  await panel.getByRole('button', { name: 'Preview' }).click()
  await expect(panel.getByRole('table')).toContainText('team.name')
  await panel.getByRole('button', { name: 'Insert at the active cell' }).click()
  await expect(panel).toContainText('2 rows × 3 columns written to')
  expect(await cellValues(page, 'B2:D4')).toEqual([['name', 'team.name', 'age'], ['Ada', 'Core', null], ['Grace', null, 85]])
  await panel.getByRole('button', { name: 'Close JSON to Table' }).click()

  // An older Loan Quick-Calc (as an earlier app version shipped it) with fewer permissions.
  const old = { ...packageOf('com.spreadsheetapp.loancalc'), version: '1.0.0', permissions: ['ui'] }
  expect(await (await hooks(page)).evaluate((h, text) => h.install(text), JSON.stringify(old))).toBeNull()
  await ribbonMenu(page, 'Developer', 'plugins.menu', 'Manage Plugins…')
  const manager = page.getByRole('dialog', { name: 'Plugins' })
  await expect(manager.locator('[data-plugin="com.spreadsheetapp.loancalc"]')).toContainText('Update available: 1.0.0 → 1.1.0')
  await manager.locator('[data-plugin="com.spreadsheetapp.loancalc"]').getByRole('button', { name: 'Update…' }).click()

  // Update only on click; the new permission is marked and consent is asked again.
  const loan = browse.locator('[data-directory-plugin="com.spreadsheetapp.loancalc"]')
  await expect(loan).toContainText('Update available')
  await expect(loan.locator('.pl-chip', { hasText: 'Change your workbooks' })).toContainText('(new)')
  expect((await entries(page)).find((e) => e.id === 'com.spreadsheetapp.loancalc')?.version).toBe('1.0.0')
  await loan.getByRole('button', { name: 'Update Loan Quick-Calc from 1.0.0 to 1.1.0' }).click()
  await expect(browse.getByRole('heading', { name: 'Update “Loan Quick-Calc” from 1.0.0 to 1.1.0?' })).toBeVisible()
  await expect(browse.getByRole('note')).toContainText('asks for more than the one installed')
  await browse.getByRole('button', { name: 'Update', exact: true }).click()
  await expect(browse.getByRole('status')).toHaveText('Loan Quick-Calc 1.1.0 updated.')
  await expect(loan).toContainText('Installed')
  await expect.poll(async () => (await entries(page)).find((e) => e.id === 'com.spreadsheetapp.loancalc')?.status).toBe('running')
  await browse.getByRole('button', { name: 'Close' }).click()

  // The updated version can write: its schedule lands at the active cell.
  await select(page, 'F1')
  await ribbon(page, 'Plugins', panelButton('com.spreadsheetapp.loancalc', 'loan'))
  const loanPanel = page.getByRole('complementary', { name: 'Loan Quick-Calc' })
  await expect(loanPanel.getByRole('table')).toContainText('1,461.48')
  await loanPanel.getByRole('button', { name: 'Insert schedule at the active cell' }).click()
  await expect(loanPanel).toContainText('Schedule of 300 payments written to')
  await expectCell(page, 'F1', 'Period')
  await expectCell(page, 'G2', 1461.48)
  await expectCell(page, 'J301', 0)
  await loanPanel.getByRole('button', { name: 'Close Loan Quick-Calc' }).click()

  // Remove both from the directory.
  await ribbonMenu(page, 'Developer', 'plugins.menu', 'Browse Plugins…')
  await browse.getByRole('button', { name: 'Remove Loan Quick-Calc' }).click()
  await browse.getByRole('button', { name: 'Remove JSON to Table' }).click()
  await expect(browse.getByRole('button', { name: 'Install Loan Quick-Calc' })).toBeVisible()
  await expect(browse.getByRole('button', { name: 'Install JSON to Table' })).toBeVisible()
  expect(await entries(page)).toEqual([])
  await expect(page.getByRole('tab', { name: 'Plugins', exact: true })).toHaveCount(0)
})

test('every directory plugin loads in the real sandbox and does its job', async ({ app: page }) => {
  const ids = (await (await hooks(page)).evaluate((h) => h.directory())).map((e) => e.id)
  expect(ids).toHaveLength(6)
  for (const id of ids) expect(await (await hooks(page)).evaluate((h, pluginId) => h.installFromDirectory(pluginId), id), id).toBeNull()
  await expect.poll(async () => (await entries(page)).map((e) => `${e.id}:${e.status}`).sort()).toEqual(ids.map((id) => `${id}:running`).sort())
  for (const e of await entries(page)) expect(e.error, e.id).toBeNull()

  // Functions, through the formula worker → UI thread → each plugin's sandbox.
  await typeInCell(page, 'A1', '=ROUND(UNITCONVERT.CONVERT(5,"km","mi"),4)')
  await expectCell(page, 'A1', 3.1069)
  await typeInCell(page, 'A2', '=UNITCONVERT.CONVERT(100,"C","F")')
  await expectCell(page, 'A2', 212)
  await typeInCell(page, 'A3', '=DATACLEANER.CLEAN("  big   red  dog ","proper")')
  await expectCell(page, 'A3', 'Big Red Dog')
  await typeInCell(page, 'A4', '=IF(AND(RANDOMSAMPLE.SEEDED(42,1)=RANDOMSAMPLE.SEEDED(42,1),RANDOMSAMPLE.SEEDED(42,1)<1),"same","different")')
  await expectCell(page, 'A4', 'same')
  await typeInCell(page, 'A5', '=LOANCALC.PAYMENT(100000,6%,30)')
  await expectCell(page, 'A5', 599.55)
  await typeInCell(page, 'A6', '=JSONTABLE.GET("{""items"":[{""price"":7}]}","items[0].price")')
  await expectCell(page, 'A6', 7)

  // Data Cleaner's ribbon buttons tidy the selected text cells.
  await setValues(page, 'C1', [['  hello    world  '], ['MIXED case']])
  await select(page, 'C1:C2')
  await ribbonTab(page, 'Plugins')
  await ribbonCommand(page, 'plugin.com.spreadsheetapp.datacleaner.trim').click()
  await expectCell(page, 'C1', 'hello world')
  await ribbonCommand(page, 'plugin.com.spreadsheetapp.datacleaner.upper').click()
  await expectCell(page, 'C2', 'MIXED CASE')

  // Random Sample copies rows (with the header) to a new sheet.
  await setValues(page, 'E1', [['Item'], ['a'], ['b'], ['c'], ['d'], ['e']])
  await select(page, 'E1:E6')
  await ribbon(page, 'Plugins', panelButton('com.spreadsheetapp.randomsample', 'sample'))
  const sample = page.getByRole('complementary', { name: 'Random Sample' })
  await sample.getByLabel('Sample size').fill('3')
  await sample.getByLabel('Seed (optional)').fill('7')
  await sample.getByRole('button', { name: 'Sample to a new sheet' }).click()
  await expect(sample).toContainText('3 of 5 rows from')
  const sampled = await cellValues(page, 'A1:A4', 'Sample 3')
  expect(sampled[0]).toEqual(['Item'])
  expect(new Set(sampled.slice(1).map((r) => r[0])).size).toBe(3)
  await sample.getByRole('button', { name: 'Close Random Sample' }).click()
  await page.evaluate(() => {
    const wb = (window as unknown as { __sheet: { getActiveWorkbook(): { setActiveSheet(s: unknown): void; getSheets(): unknown[] } } }).__sheet.getActiveWorkbook()
    wb.setActiveSheet(wb.getSheets()[0])
  })

  // Cell Colour Legend: finds the fills and writes a named legend next to the selection.
  await page.evaluate(() => {
    const sheet = (window as unknown as { __sheet: { getActiveWorkbook(): { getActiveSheet(): { getRange(a: string): { setBackgroundColor(c: string): void } } } } }).__sheet.getActiveWorkbook().getActiveSheet()
    sheet.getRange('G1:G2').setBackgroundColor('#ffcc00')
    sheet.getRange('G3').setBackgroundColor('#00b0f0')
  })
  await select(page, 'G1:G3')
  await ribbon(page, 'Plugins', panelButton('com.spreadsheetapp.colorlegend', 'legend'))
  const legend = page.getByRole('complementary', { name: 'Colour Legend' })
  await legend.getByRole('button', { name: 'Scan the selection' }).click()
  await expect(legend.getByRole('table')).toContainText('#ffcc00')
  await legend.getByLabel('Name for #ffcc00').fill('Input')
  await legend.getByRole('button', { name: 'Insert legend to the right' }).click()
  await expect(legend).toContainText('Legend written to')
  expect(await cellValues(page, 'I1:K3')).toEqual([['Colour', 'Meaning', 'Cells'], [null, 'Input', 2], [null, '#00b0f0', 1]])
  await legend.getByRole('button', { name: 'Close Colour Legend' }).click()

  // Unit Converter's panel converts the selected numbers in place.
  await setValues(page, 'M1', [[1], [2]])
  await select(page, 'M1:M2')
  await ribbon(page, 'Plugins', panelButton('com.spreadsheetapp.unitconvert', 'converter'))
  const converter = page.getByRole('complementary', { name: 'Unit Converter' })
  await expect(converter).toContainText('1 km = 0.6213711922 mi')
  await converter.getByRole('button', { name: 'Convert selected cells' }).click()
  await expect(converter).toContainText('2 cell(s) converted from km to mi')
  await expectCell(page, 'M1', 0.6213711922)
})

test('plugin files: a trusted signature is "Verified", a changed file is refused, an unknown key is unverified', async ({ app: page }, testInfo) => {
  const { publicKey, privateKey } = generateKeyPairSync('ed25519')
  const raw = Buffer.from(publicKey.export({ format: 'jwk' }).x!, 'base64url')
  const other = generateKeyPairSync('ed25519')
  const keyId = async (bytes: Buffer) => createHash('sha256').update(bytes).digest().subarray(0, 8).toString('hex')
  const signWith = async (pkg: Record<string, unknown>, key: typeof privateKey, pub: Buffer) => ({
    ...pkg,
    signature: { alg: 'Ed25519', keyId: await keyId(pub), value: sign(null, Buffer.from(SIGNATURE_CONTEXT + canonicalJson(pkg)), key).toString('base64') },
  })
  const base = packageOf('com.spreadsheetapp.datacleaner')
  const signed = await signWith(base, privateKey, raw)
  const tampered = { ...signed, description: `${base.description as string} Now with extras.` }
  const unknown = await signWith(base, other.privateKey, Buffer.from(other.publicKey.export({ format: 'jwk' }).x!, 'base64url'))
  const write = (name: string, value: unknown) => {
    const path = testInfo.outputPath(name)
    writeFileSync(path, JSON.stringify(value, null, 1))
    return path
  }
  // The app ships no trusted keys; this run's key is trusted in test mode only.
  await (await hooks(page)).evaluate((h, key) => h.trustTestKey('Test Publisher', key), raw.toString('base64'))

  await ribbonMenu(page, 'Developer', 'plugins.menu', 'Manage Plugins…')
  const manager = page.getByRole('dialog', { name: 'Plugins' })
  const pick = async (path: string) => {
    const chooser = page.waitForEvent('filechooser')
    await manager.getByRole('button', { name: 'Install from file…' }).click()
    await (await chooser).setFiles(path)
  }

  // Changed after signing: refused outright.
  await pick(write('tampered.saplugin.json', tampered))
  await expect(manager.getByRole('alert')).toContainText('does not match this file')

  // Signed by a key the app does not trust: the unverified step.
  await pick(write('unknown.saplugin.json', unknown))
  await expect(manager.getByRole('heading', { name: '“Data Cleaner” is not verified' })).toBeVisible()
  await expect(manager.getByRole('note')).toContainText('a key this app does not trust')
  await manager.getByRole('button', { name: 'Cancel' }).click()

  // Trusted: straight to consent, marked verified, and the installed list says so.
  await pick(write('signed.saplugin.json', signed))
  await expect(manager.getByRole('heading', { name: 'Install “Data Cleaner” 1.0.0?' })).toBeVisible()
  await expect(manager.getByText('Verified: signed by Test Publisher (test key)')).toBeVisible()
  await manager.getByRole('button', { name: 'Install', exact: true }).click()
  await expect(manager.locator('[data-plugin="com.spreadsheetapp.datacleaner"]')).toContainText('Verified: signed by Test Publisher (test key)')
  await expect(manager.locator('[data-plugin="com.spreadsheetapp.datacleaner"]')).toContainText('Running')
})

test('the directory refuses a package that does not match its checksum', async ({ app: page }) => {
  await page.route('**/plugins/com.spreadsheetapp.jsontable.saplugin.json', async (route) => {
    const response = await route.fetch()
    const text = (await response.text()).replace('Paste JSON', 'Paste JS0N')
    await route.fulfill({ response, body: text })
  })
  await ribbonMenu(page, 'Developer', 'plugins.menu', 'Browse Plugins…')
  const browse = page.getByRole('dialog', { name: 'Browse Plugins' })
  await browse.getByRole('button', { name: 'Install JSON to Table' }).click()
  await expect(browse.getByRole('alert')).toContainText('does not match the directory\'s checksum (SHA-256). It was not installed.')
  await expect(browse.getByRole('heading', { name: /Install “JSON to Table”/ })).toHaveCount(0)
  expect(await entries(page)).toEqual([])
})

