import { writeFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import { expect, expectCell, focusGrid, ribbon, ribbonCommand, ribbonMenu, ribbonTab, select, setValues, test, typeInCell, undo, waitForShortcuts } from '../fixtures'

const EXAMPLE = fileURLToPath(new URL('../../../examples/plugins/text-tools.saplugin.json', import.meta.url))
const TITLE_CASE = 'plugin.com.example.texttools.titleCase'
const WORD_COUNT = 'plugin.com.example.texttools.panel.wordcount'

test('plugins: install the example from a file, use its function, ribbon button and panel, then turn it off and remove it', async ({ app: page }) => {
  await setValues(page, 'A1', [['the quick brown fox'], ['hello WORLD']])

  // Developer › Plugins ▾ › Manage Plugins… → Install from file → "not verified" (an unsigned
  // file: explicit tick, Cancel focused) → consent (write highlighted) → Install.
  await ribbonMenu(page, 'Developer', 'plugins.menu', 'Manage Plugins…')
  const manager = page.getByRole('dialog', { name: 'Plugins' })
  await expect(manager.getByText('No plugins installed.')).toBeVisible()
  const chooser = page.waitForEvent('filechooser')
  await manager.getByRole('button', { name: 'Install from file…' }).click()
  await (await chooser).setFiles(EXAMPLE)
  await expect(manager.getByRole('heading', { name: '“Text tools” is not verified' })).toBeVisible()
  await expect(manager.getByRole('button', { name: 'Cancel' })).toBeFocused()
  await expect(manager.getByRole('button', { name: 'Continue' })).toBeDisabled()
  await manager.getByLabel('I trust where this file came from').check()
  await manager.getByRole('button', { name: 'Continue' }).click()
  await expect(manager.getByRole('heading', { name: 'Install “Text tools” 1.0.0?' })).toBeVisible()
  await expect(manager.getByText('Unverified: installed from a file')).toBeVisible()
  await expect(manager.locator('.pl-chip--sensitive')).toHaveText(['!Change your workbooks'])
  await manager.getByRole('button', { name: 'Install', exact: true }).click()
  await expect(manager.getByRole('status')).toHaveText('Text tools 1.0.0 installed.')
  const item = manager.locator('[data-plugin="com.example.texttools"]')
  await expect(item).toContainText('Running')
  await expect(item).toContainText('TEXTTOOLS.SLUG, TEXTTOOLS.WORDCOUNT')
  await manager.getByRole('button', { name: 'Close' }).click()
  await expect(manager).toHaveCount(0)

  // Its function.
  await typeInCell(page, 'B1', '=TEXTTOOLS.WORDCOUNT(A1)')
  await expectCell(page, 'B1', 4)
  await typeInCell(page, 'B2', '=TEXTTOOLS.SLUG(A2)')
  await expectCell(page, 'B2', 'hello-world')

  // Its ribbon button, on a Plugins tab, in a group named after it: one undo step.
  await select(page, 'A1:A2')
  await ribbonTab(page, 'Plugins')
  await expect(page.locator(`[data-u-comp=ribbon-grid-group]:has([data-u-command="${TITLE_CASE}"])`)).toHaveAttribute('data-group-key', /^plugins\.group\./)
  await ribbonCommand(page, TITLE_CASE).click()
  await expectCell(page, 'A1', 'The Quick Brown Fox')
  await expectCell(page, 'A2', 'Hello World')
  await undo(page)
  await expectCell(page, 'A1', 'the quick brown fox')
  await expectCell(page, 'A2', 'hello WORLD')

  // Its panel, drawn by the app from the plugin's description.
  await select(page, 'A1:A2')
  await ribbon(page, 'Plugins', WORD_COUNT)
  const panel = page.getByRole('complementary', { name: 'Word Count' })
  await expect(panel).toContainText('A1:A2: 6 words in 2 cell(s)')
  await expect(panel.getByRole('table')).toContainText('hello WORLD')
  await panel.getByLabel('Count', { exact: true }).selectOption('characters')
  await expect(panel).toContainText('A1:A2: 30 characters in 2 cell(s)')
  await panel.getByRole('button', { name: 'Close Word Count' }).click()
  await expect(panel).toHaveCount(0)

  // The command palette lists its command and runs it.
  await waitForShortcuts(page)
  await focusGrid(page)
  await page.keyboard.press('Control+Shift+P')
  const palette = page.getByLabel('Command Palette')
  await palette.getByLabel('Search commands').fill('Title Case')
  await expect(palette.getByRole('option').first()).toContainText('Title Case')
  await expect(palette.getByRole('option').first()).toContainText('Plugins: Text tools')
  await palette.getByLabel('Search commands').press('Enter')
  await expect(palette).toBeHidden()
  await expectCell(page, 'A1', 'The Quick Brown Fox')

  // Turned off: #NAME? and the buttons go.
  await ribbonMenu(page, 'Developer', 'plugins.menu', 'Manage Plugins…')
  await manager.getByRole('switch', { name: 'Enabled' }).click()
  await expect(manager.getByRole('switch', { name: 'Enabled' })).not.toBeChecked()
  await expect(item).toContainText('Turned off')
  await expectCell(page, 'B1', '#NAME?')
  await expect(page.getByRole('tab', { name: 'Plugins', exact: true })).toHaveCount(0)

  // Back on, then removed.
  await manager.getByRole('switch', { name: 'Enabled' }).click()
  await expect(manager.getByRole('switch', { name: 'Enabled' })).toBeChecked()
  await expect(item).toContainText('Running')
  await expectCell(page, 'B1', 4)
  await expect(page.getByRole('tab', { name: 'Plugins', exact: true })).toHaveCount(1)
  await manager.getByRole('button', { name: 'Remove Text tools' }).click()
  await expect(manager.getByText('No plugins installed.')).toBeVisible()
  await expectCell(page, 'B1', '#NAME?')
  await expect(page.getByRole('tab', { name: 'Plugins', exact: true })).toHaveCount(0)
  await expect(page.locator(`[data-u-command="${TITLE_CASE}"]`)).toHaveCount(0)
})

test('plugins: a plugin carried by a workbook from a file waits for "Enable plugins"', async ({ app: page }, testInfo) => {
  const manifest = JSON.parse((await import('node:fs')).readFileSync(EXAMPLE, 'utf8'))
  const workbook = {
    id: 'with-plugin',
    name: 'Carried',
    sheetOrder: ['s1'],
    sheets: { s1: { id: 's1', name: 'Sheet1', rowCount: 100, columnCount: 20, cellData: { 0: { 0: { v: 'one two three' }, 1: { f: '=TEXTTOOLS.WORDCOUNT(A1)' } } } } },
    resources: [{ name: 'SHEET_PLUGINS_PLUGIN', data: JSON.stringify({ version: 1, plugins: [{ manifest, enabled: true }] }) }],
  }
  const path = testInfo.outputPath('Carried.sheet')
  writeFileSync(path, JSON.stringify({ app: 'spreadsheet-app', formatVersion: 1, workbook }))
  const chooser = page.waitForEvent('filechooser')
  await page.getByRole('button', { name: 'Open', exact: true }).click()
  await (await chooser).setFiles(path)
  await expect(page.locator('.app-bar__name')).toHaveText('Carried')

  const bar = page.locator('.trust-notice[data-notice=plugins]')
  await expect(bar).toContainText('Text tools (read your workbooks, change your workbooks, add buttons and panels)')
  await expectCell(page, 'B1', '#NAME?')
  await expect(page.getByRole('tab', { name: 'Plugins', exact: true })).toHaveCount(0)
  await bar.getByRole('button', { name: 'Enable plugins' }).click()
  await expect(bar).toHaveCount(0)
  await expectCell(page, 'B1', 3)
  await expect(page.getByRole('tab', { name: 'Plugins', exact: true })).toHaveCount(1)
})
