import AxeBuilder from '@axe-core/playwright'
import { devices, type Page } from '@playwright/test'
import { mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import { relayConfig } from '../../../server/relay/config.mjs'
import { createRelay } from '../../../server/relay/relay.mjs'
import { expect, openApp, openPhoneApp, ribbon, ribbonMenu, ribbonTab, select, setValues, tapCell, test } from '../fixtures'
import { openFixture } from './model-helpers'
import { addSections, budgetModel, rollingModel } from './planning-helpers'

/**
 * axe-core (WCAG 2.1 A/AA rules) over the app's own UI: the file bar, ribbon, formula
 * bar, sheet tabs, status bar and the panels opened below, in the light and dark schemes.
 * The grid itself is a canvas Univer draws; axe sees only its hidden editor, which src/a11y
 * names. Univer's own markup that breaks a rule is repaired in src/a11y/labels.ts.
 */
async function scan(page: Page, include?: string): Promise<string[]> {
  // Scan the settled UI, not a frame of a colour change:
  // 1. Univer's Steady stage (a timer ~3 s after the grid renders) enables some ribbon buttons,
  //    e.g. Find & Replace, whose provider registers only then. Until then the button is
  //    `disabled` (axe skips it); when it is enabled its label runs a 150 ms colour transition
  //    from the disabled grey, and axe measured it mid-way (2.1:1) when Steady landed during a
  //    scan, which under load happened on the Data tab.
  await page.waitForFunction(() => ((window as unknown as { __sheet?: { getCurrentLifecycleStage(): number } }).__sheet?.getCurrentLifecycleStage() ?? 0) >= 3, null, { timeout: 30_000 })
  // 2. Univer fades ribbon controls in when a tab opens and colours change with CSS transitions;
  //    a half-faded label would be measured as low contrast. Wait until no finite animation or
  //    transition has run for several consecutive frames (one that starts a frame after a
  //    re-render is caught too). Spinners and carets loop forever and are ignored.
  await page.waitForFunction(
    () => {
      const w = window as unknown as { __axeQuietFrames?: number }
      const busy = document.getAnimations().some((a) => a.playState === 'running' && a.effect?.getComputedTiming().iterations !== Infinity)
      w.__axeQuietFrames = busy ? 0 : (w.__axeQuietFrames ?? 0) + 1
      return w.__axeQuietFrames >= 5
    },
    null,
    { polling: 'raf' },
  )
  await page.evaluate(() => delete (window as unknown as { __axeQuietFrames?: number }).__axeQuietFrames)
  const builder = new AxeBuilder({ page }).withTags(['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'])
  // `include` limits the scan to one part of the page (a CSS selector).
  const results = await (include ? builder.include(include) : builder).analyze()
  // One known exception: Univer renders some Radix menu triggers (font, font size, number format,
  // borders, all sheets) as a plain div or link (usually wrapping a real button), with
  // aria-expanded/aria-haspopup on it. Radix owns those attributes; moving them to the button stopped menus from closing.
  // Only that rule, on only role-less div/a/span triggers carrying those attributes, is skipped.
  const radixWrapper = (html: string) => /^<(div|a|span)\b[^>]*\baria-(expanded|haspopup)=/.test(html) && !/^<[^>]*\brole=/.test(html)
  for (const v of results.violations) if (v.id === 'aria-allowed-attr') v.nodes = v.nodes.filter((n) => !radixWrapper(n.html))
  results.violations = results.violations.filter((v) => v.nodes.length > 0)
  return results.violations.map((v) => `${v.id} (${v.impact}): ${v.help} — ${v.nodes.slice(0, 5).map((n) => n.target.join(' ')).join(' | ')}${v.nodes.length > 5 ? ` …+${v.nodes.length - 5}` : ''}`)
}

for (const theme of ['light', 'dark'] as const) {
  test.describe(`${theme} scheme`, () => {
    test.use({ appTheme: theme })

    test('axe: main screen has no WCAG A/AA violations', async ({ app: page }) => {
      expect(await scan(page)).toEqual([])
    })

    test('axe: every ribbon tab has no WCAG A/AA violations', async ({ app: page }) => {
      const found: string[] = []
      for (const tab of ['Home', 'Insert', 'Page Layout', 'Formulas', 'Data', 'Review', 'View', 'Finance', 'Developer', 'Help']) {
        await ribbonTab(page, tab)
        found.push(...(await scan(page)).map((v) => `${tab}: ${v}`))
      }
      expect([...new Set(found)]).toEqual([])
    })

    test('axe: collapsed ribbon groups and an open group popover (1024 px)', async ({ app: page }) => {
      // src/univer/ribbon-fit.ts: at 1024 px groups lose their names or collapse into one button.
      await page.setViewportSize({ width: 1024, height: 900 })
      const found: string[] = []
      for (const [tab, group] of [['Data', 'Queries & Connections'], ['Home', 'Editing']] as const) {
        await ribbonTab(page, tab)
        const button = page.locator('[data-u-comp=ribbon-grid-toolbar] .sa-fit-button').filter({ hasText: group })
        await expect(button).toBeVisible()
        found.push(...(await scan(page)).map((v) => `${tab} collapsed: ${v}`))
        await button.click()
        await expect(page.getByRole('group', { name: group })).toBeVisible()
        found.push(...(await scan(page)).map((v) => `${tab} popover: ${v}`))
        await page.keyboard.press('Escape')
        await expect(button).toHaveAttribute('aria-expanded', 'false')
      }
      expect([...new Set(found)]).toEqual([])
    })

    test('axe: status bar statistics (Sum ▾) with a range selected, closed and open', async ({ app: page }) => {
      // Univer's grey-400 "Sum: 210" failed colour contrast in light mode (src/a11y/ui/a11y.css fixes it).
      await setValues(page, 'A1', [[10, 20], [30, 40], [50, 60]])
      await select(page, 'A1:B3')
      const picker = page.locator('[data-u-comp=status-bar-statistic-picker]')
      await expect(picker).toContainText('210')
      const selected = await scan(page)
      await picker.click()
      await expect(picker).toHaveAttribute('aria-expanded', 'true')
      await expect(page.locator('[data-slot=popover-content]')).toBeVisible()
      const open = await scan(page)
      await page.keyboard.press('Escape')
      await expect(picker).toHaveAttribute('aria-expanded', 'false')
      expect({ selected, open }).toEqual({ selected: [], open: [] })
    })

    test('axe: Customise panel and Check Accessibility panel', async ({ app: page }) => {
      await page.getByRole('button', { name: 'Settings', exact: true }).click()
      await expect(page.getByRole('dialog', { name: /Settings/ })).toBeVisible()
      const customise = await scan(page)
      await page.keyboard.press('Escape')
      await ribbonTab(page, 'Review')
      await page.getByRole('button', { name: /Check Accessibility/ }).first().click()
      await expect(page.getByText(/Good to go|Investigate|issues?/).first()).toBeVisible()
      const checker = await scan(page)
      expect({ customise, checker }).toEqual({ customise: [], checker: [] })
    })

    test('axe: Encrypt with password dialog (strength hint, mismatch) and the open-password prompt', async ({ app: page }) => {
      await page.getByRole('button', { name: /^Export/ }).click()
      await page.getByRole('menuitem', { name: 'Excel workbook with password (.xlsx)…' }).click()
      const encrypt = page.getByRole('dialog', { name: 'Encrypt with password' })
      await encrypt.getByLabel('Password', { exact: true }).fill('abc')
      await encrypt.getByLabel('Confirm password').fill('abd')
      await encrypt.getByLabel('Confirm password').blur()
      await expect(encrypt.getByRole('alert')).toBeVisible()
      const exportDialog = await scan(page)
      await encrypt.getByRole('button', { name: 'Cancel' }).click()
      const chooserPromise = page.waitForEvent('filechooser')
      await page.getByRole('button', { name: 'Open', exact: true }).click()
      await (await chooserPromise).setFiles(fileURLToPath(new URL('../../fixtures/xlsx/encrypted-agile.xlsx', import.meta.url)))
      const prompt = page.getByRole('dialog', { name: 'Password required' })
      await expect(prompt).toBeVisible()
      const openDialog = await scan(page)
      await prompt.getByRole('button', { name: 'Cancel' }).click()
      expect({ exportDialog, openDialog }).toEqual({ exportDialog: [], openDialog: [] })
    })

    test('axe: Share… › Internet (your own relay server): the form with its how-to, and the encrypted workbook’s link manager', async ({ app: page }) => {
      test.setTimeout(120_000)
      // A relay on loopback for this test only (server/relay/), reached through the app's own server.
      const dataDir = mkdtempSync(join(tmpdir(), 'axe-relay-'))
      const relay = createRelay(relayConfig({ RELAY_PORT: '0', RELAY_DATA_DIR: dataDir, RELAY_OPEN_ROOMS: '1' }), { log: () => {} })
      const { port } = await relay.listen()
      try {
        await page.getByRole('button', { name: 'Share…' }).click()
        const signIn = page.getByRole('dialog', { name: 'Sign in to collaborate' })
        await signIn.getByLabel('Name').fill('Axe')
        await signIn.getByRole('button', { name: 'Continue' }).click()
        const dialog = page.getByRole('dialog', { name: 'Share workbook' })
        await dialog.getByRole('tab', { name: 'Internet (your own relay server)' }).click()
        await dialog.getByLabel('Relay server address').fill(`ws://127.0.0.1:${port}`)
        await dialog.getByRole('button', { name: 'Save', exact: true }).click()
        await expect(dialog.getByLabel('Link passphrase')).toBeVisible()
        await dialog.getByText('How to run your own relay server').click()
        await expect(dialog.getByTestId('relay-howto')).toContainText('npm run relay')
        const form = await scan(page)
        await dialog.getByRole('button', { name: 'Share on the internet' }).click()
        const manage = page.getByRole('dialog', { name: /^Share “/ })
        await expect(manage.getByTestId('relay-connection')).toHaveText('Connected')
        await expect(manage.getByRole('img', { name: 'QR code of the share link' })).toBeVisible()
        const manager = await scan(page)
        await manage.getByRole('button', { name: 'Done' }).click()
        expect({ form, manager }).toEqual({ form: [], manager: [] })
      } finally {
        await relay.close()
        rmSync(dataDir, { recursive: true, force: true })
      }
    })

    test('axe: Export to PowerPoint and Board pack dialogs (presentation output)', async ({ app: page }) => {
      await setValues(page, 'A1', [['Region', 'Sales'], ['East', 1200]])
      // A range: the status bar's statistics ("Sum: 1,200 ▾") are on screen behind the dialogs too.
      await select(page, 'A1:B2')
      await page.getByRole('button', { name: /^Export/ }).click()
      await page.getByRole('menuitem', { name: 'PowerPoint (.pptx)…' }).click()
      const exportDialog = page.getByRole('dialog', { name: 'Export to PowerPoint (.pptx)' })
      await expect(exportDialog.getByRole('radio').first()).toBeChecked()
      const exportScan = await scan(page)
      await exportDialog.getByRole('button', { name: 'Cancel' }).click()
      await page.evaluate(() => {
        const nb = (window as unknown as { __notebook: { create(title: string, blocks: unknown[]): string; open(id: string): void } }).__notebook
        nb.open(nb.create('Pack', [{ id: 'a', type: 'text', text: '# One\n\nText.' }]))
      })
      await page.getByRole('button', { name: 'Export notebook ▾' }).click()
      await page.getByRole('menuitem', { name: 'Board pack (PDF)…' }).click()
      const pack = page.getByRole('dialog', { name: 'Board pack (PDF)' })
      await expect(pack.getByLabel('Title', { exact: true })).toBeFocused()
      const packScan = await scan(page)
      await pack.getByRole('button', { name: 'Cancel' }).click()
      expect({ exportScan, packScan }).toEqual({ exportScan: [], packScan: [] })
    })

    test('axe: Query Editor with Clean by example (examples, ambiguity hint, proposed steps)', async ({ app: page }) => {
      await setValues(page, 'A1', [['Code', 'Qty'], ['10-20-30', 1], ['40-50-60-70', 2], ['1-2-3', 3]])
      await select(page, 'A2')
      await ribbon(page, 'Automate', 'query.clean-by-example')
      const panel = page.getByRole('complementary', { name: 'Clean by example: Code' })
      await panel.getByLabel(/^Result for row 1/).fill('30')
      await expect(panel.getByRole('status')).toContainText('Ambiguous')
      await expect(panel.getByRole('region', { name: 'Proposed steps' })).toContainText('Last part')
      expect(await scan(page)).toEqual([])
    })

    test('axe: Merge Queries dialog, the merge form (fuzzy options, match count), the Expand and Append forms', async ({ app: page }) => {
      await setValues(page, 'A1', [['Name', 'Qty'], ['Ada', 1], ['Bob', 2]])
      await setValues(page, 'D1', [['Name', 'City'], ['ada', 'Paris'], ['Rob', 'Rome']])
      await page.evaluate(() => {
        const q = (window as unknown as { __query: { save(query: unknown): string | null } }).__query
        const sheetId = (window.__sheet!.getActiveWorkbook()!.getActiveSheet() as unknown as { getSheetId(): string }).getSheetId()
        for (const [id, name, column] of [['qa', 'People', 0], ['qb', 'Cities', 3]] as const) {
          q.save({ id, name, source: { kind: 'range', sheetId, area: { row: 0, column, rows: 3, columns: 2 } }, steps: [], destination: { kind: 'none' } })
        }
      })
      await ribbonMenu(page, 'Data', 'connections.menu.get-data', /Combine: Merge Queries/)
      const combine = page.getByRole('dialog', { name: 'Merge Queries' })
      await expect(combine.getByLabel('First query or table')).toHaveValue('qa')
      const chooser = await scan(page)
      await combine.getByRole('button', { name: 'Next…' }).click()
      const form = page.getByRole('dialog', { name: 'Merged queries' })
      await form.getByLabel('Merge with').selectOption({ label: 'Cities' })
      await form.getByLabel('Key 1 in this query').selectOption('Name')
      await form.getByLabel('Key 1 in Cities').selectOption('Name')
      await form.getByLabel('Use fuzzy matching').check()
      await form.getByLabel('Similarity threshold').fill('0.75')
      await expect(form.getByTestId('merge-match')).toContainText('2 of 2 rows matched')
      await expect(form.getByTestId('merge-match')).toContainText('"Bob" → "Rob"')
      const merge = await scan(page)
      await form.getByLabel('As a table column, to expand later').check()
      await form.getByRole('button', { name: 'OK' }).click()
      const editor = page.getByRole('dialog', { name: 'Query Editor' })
      await expect(editor.getByTestId('merge-report')).toContainText('2 of 2')
      await editor.getByRole('button', { name: 'Expand', exact: true }).click()
      const expandForm = page.getByRole('dialog', { name: 'Expanded table column' })
      await expect(expandForm.getByRole('checkbox', { name: 'City', exact: true })).toBeChecked()
      const expand = await scan(page)
      await expandForm.getByRole('button', { name: 'Cancel' }).click()
      await editor.getByRole('button', { name: 'Append Queries', exact: true }).click()
      const appendForm = page.getByRole('dialog', { name: 'Appended queries' })
      await appendForm.getByLabel('Add a table to append').selectOption({ label: 'People' })
      await appendForm.getByLabel('Match columns by position (names from this query)').check()
      const append = await scan(page)
      expect({ chooser, merge, expand, append }).toEqual({ chooser: [], merge: [], expand: [], append: [] })
    })

    test('axe: stock chart editor options (candle colours, volume axis, date axis) and Excel\'s order message', async ({ app: page }) => {
      const rows: Array<Array<string | number>> = [['Day', 'Volume', 'Open', 'High', 'Low', 'Close']]
      for (let d = 0; d < 6; d++) rows.push([`D${d + 1}`, 1000 + 100 * d, 100 + d, 105 + d, 98 + d, 103 + d])
      await setValues(page, 'A1', rows)
      await select(page, 'A1:F7')
      await ribbon(page, 'Insert', 'xl.chart.waterfall')
      await page.getByRole('menuitem', { name: 'Stock: Volume-Open-High-Low-Close', exact: true }).click()
      const chart = page.locator('.sc-chart').first()
      await chart.hover()
      await chart.getByRole('button', { name: 'Edit chart' }).click()
      const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
      await panel.getByRole('tab', { name: 'Type' }).click()
      await expect(panel.getByLabel('Volume axis')).toBeVisible()
      const options = await scan(page)
      await panel.getByRole('button', { name: 'Open-high-low-close', exact: true }).click()
      await expect(panel.getByRole('alert')).toContainText('To create this stock chart')
      const message = await scan(page)
      expect({ options, message }).toEqual({ options: [], message: [] })
    })

    test('axe: Sign Off dialog, Audit Trail panel (sign-offs, input log) and the reason bar', async ({ app: page }) => {
      await setValues(page, 'A1', [['Growth', 0.05], ['Value', '=B1*100']])
      await ribbon(page, 'Collaborate', 'audit-trail.sign-off')
      const box = page.getByRole('dialog', { name: 'Sign Off' })
      await box.getByLabel('Reviewer name').fill('Ann')
      const dialogScan = await scan(page)
      await box.getByRole('button', { name: 'Sign Off', exact: true }).click()
      await expect(box).toBeHidden()
      await setValues(page, 'B1', [[0.09]])
      const bar = page.getByRole('region', { name: 'Reason for the input change' })
      await expect(bar).toBeVisible()
      await ribbon(page, 'Collaborate', 'audit-trail.open')
      const panel = page.getByRole('complementary', { name: 'Audit Trail' })
      await expect(panel.getByTestId('at-log')).toContainText('0.05 → 0.09')
      await expect(panel.getByTestId('at-signoff')).toHaveCount(1)
      const panelScan = await scan(page)
      expect({ dialogScan, panelScan }).toEqual({ dialogScan: [], panelScan: [] })
    })

    test('axe: Undo History panel (undo and redo entries)', async ({ app: page }) => {
      for (const ref of ['A1', 'A2', 'A3']) await setValues(page, ref, [[1]])
      await ribbon(page, 'Collaborate', 'undo-history.open')
      const panel = page.getByRole('complementary', { name: 'Undo History' })
      await panel.getByRole('option', { name: /^Edit A2/ }).click()
      await expect(panel.getByRole('group', { name: 'Redo' }).getByRole('option')).toHaveCount(1)
      expect(await scan(page)).toEqual([])
    })

    test('axe: pivot Calculated Field and Calculated Item dialogs', async ({ app: page }) => {
      await setValues(page, 'A1', [['Region', 'Revenue', 'Cost'], ['North', 100, 60], ['South', 120, 70]])
      await select(page, 'A1:C3')
      await ribbon(page, 'Insert', 'sheet-data.pivot')
      const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
      await panel.getByTitle(/^Region \(/).hover()
      await panel.getByRole('button', { name: 'Add Region to Rows' }).click()
      await panel.getByRole('button', { name: 'Calculated Field…' }).click()
      const field = page.getByRole('dialog', { name: 'Insert Calculated Field' })
      await field.getByLabel('Formula').fill('= Revenue - Nope')
      await field.getByRole('button', { name: 'Add' }).click()
      await expect(field.getByText(/is not a field/)).toBeVisible()
      const fieldScan = await scan(page)
      await page.keyboard.press('Escape')
      await expect(field).toBeHidden()
      await panel.getByRole('button', { name: 'Calculated Item…' }).click()
      const item = page.getByRole('dialog', { name: /Insert Calculated Item/ })
      await expect(item.getByRole('option', { name: 'North' })).toBeAttached()
      const itemScan = await scan(page)
      await page.keyboard.press('Escape')
      expect({ fieldScan, itemScan }).toEqual({ fieldScan: [], itemScan: [] })
    })

    test('axe: Schedules and Alerts dialogs (rules, log, a scheduled connection)', async ({ app: page }) => {
      await page.evaluate(() => {
        const w = window as unknown as {
          __connections: { draft(kind: string): Record<string, unknown>; save(c: unknown): string | null }
          __alerts: { add(rule: unknown): string | null }
        }
        const draft = w.__connections.draft('url-csv')
        w.__connections.save({ ...draft, name: 'Prices', settings: { url: 'http://127.0.0.1:9/prices.csv', csv: { header: true } }, refresh: { mode: 'interval', minutes: 5 } })
        w.__alerts.add({ name: 'Big order', message: 'Call the warehouse', target: { kind: 'cell', sheetId: 'sheet-1', row: 0, column: 0 }, condition: { kind: 'above', threshold: 100 } })
      })
      await setValues(page, 'A1', [[150]])
      await expect.poll(() => page.evaluate(() => (window as unknown as { __alerts: { entries(): unknown[] } }).__alerts.entries().length)).toBe(1)
      await ribbon(page, 'Automate', 'alerts.open')
      const alerts = page.getByRole('dialog', { name: 'Alerts' })
      await expect(alerts.getByRole('table', { name: 'Alert rules' })).toBeVisible()
      const rules = await scan(page)
      await alerts.getByRole('tab', { name: /Log/ }).click()
      await expect(alerts.getByRole('table', { name: 'Alerts fired' })).toBeVisible()
      const log = await scan(page)
      await page.keyboard.press('Escape')
      await ribbon(page, 'Automate', 'schedules.open')
      await expect(page.getByRole('dialog', { name: 'Schedules' }).getByRole('table', { name: 'Scheduled items' })).toBeVisible()
      const schedules = await scan(page)
      expect({ rules, log, schedules }).toEqual({ rules: [], log: [], schedules: [] })
    })

    test('axe: Insert Timeline and Edit Timeline dialogs', async ({ app: page }) => {
      await ribbon(page, 'Finance', 'finance.timeline.insert')
      const insert = page.getByRole('dialog', { name: 'Insert Timeline' })
      await insert.getByLabel('Actuals through (optional)').fill('2024-12-31')
      await expect(insert.locator('.tl-preview')).toContainText('12 months')
      const insertScan = await scan(page)
      await insert.getByRole('button', { name: 'Insert' }).click()
      await expect(insert).toBeHidden()
      await ribbon(page, 'Finance', 'finance.timeline.edit')
      const edit = page.getByRole('dialog', { name: 'Edit Timeline' })
      await edit.getByLabel('Number of periods').fill('14')
      await expect(edit.getByText(/Insert 2 whole columns/)).toBeVisible()
      const editScan = await scan(page)
      await edit.getByRole('button', { name: 'Cancel' }).click()
      await expect(edit).toBeHidden()
      expect({ insertScan, editScan }).toEqual({ insertScan: [], editScan: [] })
    })

    test('axe: bank import dialog (empty, then a file read) and the duplicates review', async ({ app: page }) => {
      await ribbon(page, 'Finance', 'bank.import')
      const dialog = page.getByRole('dialog', { name: 'Import Bank or Accounting File' })
      const empty = await scan(page)
      const chooser = page.waitForEvent('filechooser')
      await dialog.getByLabel('Bank or accounting file').click()
      await (await chooser).setFiles(fileURLToPath(new URL('../../fixtures/bank/generic-bank.csv', import.meta.url)))
      await expect(dialog.getByLabel('Layout')).toHaveValue('generic')
      const read = await scan(page)
      await dialog.getByRole('button', { name: 'Cancel' }).click()
      await expect(dialog).toBeHidden()
      await ribbon(page, 'Finance', 'bank.duplicates')
      const dupes = page.getByRole('dialog', { name: 'Duplicate Transactions' })
      await expect(dupes).toContainText('No likely duplicates found.')
      const review = await scan(page)
      expect({ empty, read, review }).toEqual({ empty: [], read: [], review: [] })
    })

    test('axe: Model Check panel with the integrity sections and the Check Model chip', async ({ app: page }) => {
      await setValues(page, 'A1', [
        [null, '2024A', '2025A', '2026E', '2027E', '2028E'],
        ['Revenue', 100, 110, '=C2*1.1', '=D2*1.1', 150],
        ['Costs', -40, -44, '=-D2*0.4', '=-E2*0.4', '=-F2*0.4'],
        ['Total', '=SUM(B2:B2)', '=SUM(C2:C3)', '=SUM(D2:D3)', '=SUM(E2:E3)', '=SUM(F2:F3)'],
      ])
      await ribbonTab(page, 'Finance')
      await expect(page.locator('[data-u-command="finance.integrity-status"]').getByTestId('integrity-chip')).toHaveAttribute('data-errors', '1', { timeout: 20_000 })
      await ribbon(page, 'Finance', 'finance.model-check')
      const integrity = page.getByRole('region', { name: 'Model integrity' })
      await expect(integrity.getByRole('region', { name: /Totals and checks/ }).getByRole('listitem')).toHaveCount(1, { timeout: 20_000 })
      await integrity.getByText('Integrity rules for this workbook').click()
      await expect(integrity.getByRole('table')).toBeVisible()
      expect(await scan(page)).toEqual([])
    })

    test('axe: Three-Statement Model builder dialog', async ({ app: page }) => {
      await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Three-Statement Model…')
      const dialog = page.getByRole('dialog', { name: 'Three-Statement Model' })
      await expect(dialog.locator('.msb-preview')).toContainText('2 actual')
      const defaults = await scan(page)
      await dialog.getByLabel('Revenue build').selectOption('price-volume')
      await dialog.getByRole('combobox', { name: /^Depreciation/ }).selectOption('straight-line')
      await dialog.getByLabel('Actual periods', { exact: true }).fill('0')
      await expect(dialog.getByRole('button', { name: 'Build' })).toBeDisabled()
      const changed = await scan(page)
      await dialog.getByRole('button', { name: 'Cancel' }).click()
      await expect(dialog).toBeHidden()
      expect({ defaults, changed }).toEqual({ defaults: [], changed: [] })
    })

    test('axe: DCF, Trading Comps and LBO builder dialogs', async ({ app: page }) => {
      const results: Record<string, unknown[]> = {}
      await ribbonMenu(page, 'Finance', 'finance.menu.build', 'DCF…')
      const dcf = page.getByRole('dialog', { name: 'DCF Valuation' })
      await expect(dcf.locator('.msb-preview')).toContainText('WACC')
      results.dcf = await scan(page)
      await dcf.getByLabel('Capital weights').selectOption('market')
      await dcf.getByLabel('Terminal growth (Gordon) (%)').fill('20')
      await expect(dcf.getByRole('button', { name: 'Build' })).toBeDisabled()
      results.dcfChanged = await scan(page)
      await dcf.getByRole('button', { name: 'Cancel' }).click()
      await expect(dcf).toBeHidden()

      await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Trading Comps…')
      const comps = page.getByRole('dialog', { name: 'Trading Comps' })
      await expect(comps.locator('.msb-preview')).toContainText('6 peers')
      results.comps = await scan(page)
      await comps.getByRole('button', { name: 'Cancel' }).click()
      await expect(comps).toBeHidden()

      await ribbonMenu(page, 'Finance', 'finance.menu.build', 'LBO…')
      const lbo = page.getByRole('dialog', { name: 'LBO Model' })
      await expect(lbo.locator('.msb-preview')).toContainText('sponsor equity')
      results.lbo = await scan(page)
      await lbo.getByRole('button', { name: 'Cancel' }).click()
      await expect(lbo).toBeHidden()
      expect(results).toEqual({ dcf: [], dcfChanged: [], comps: [], lbo: [] })
    })

    test('axe: Interest on Average Balance dialog, Circularity panel (loop, breaker, diverging) and its chip', async ({ app: page }) => {
      await setValues(page, 'A1', [
        [null, 'P1', 'P2'],
        ['Interest rate', 0.1, null],
        ['Opening debt', 1000, '=B6'],
        ['Flows', 60, 50],
        ['Interest', null, null],
        ['Closing debt', '=B3+B4-B5', '=C3+C4-C5'],
      ])
      await ribbon(page, 'Finance', 'finance.circularity.interest')
      const dialog = page.getByRole('dialog', { name: 'Interest on Average Balance' })
      await expect(dialog.getByTestId('circ-preview')).toContainText('Writes 2 formulas')
      const dialogScan = await scan(page)
      await dialog.getByTestId('circ-interest-apply').click()
      await expect(dialog).toBeHidden()
      const chip = page.getByTestId('circularity-chip')
      await expect(chip).toHaveText(/converged/, { timeout: 20_000 })
      await setValues(page, 'H1', [['=2*H1+1']])
      await expect(chip).toHaveText(/diverging/, { timeout: 20_000 })
      await chip.click()
      const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
      await expect(panel.getByTestId('circ-loop')).toHaveCount(2)
      await expect(panel.getByTestId('circ-diverging')).toBeVisible()
      const panelScan = await scan(page)
      expect({ dialogScan, panelScan }).toEqual({ dialogScan: [], panelScan: [] })
    })

    test('axe: Market Data dialog, before and after Test connection', async ({ app: page }) => {
      await ribbon(page, 'Finance', 'finance.market-data')
      const dialog = page.getByRole('dialog', { name: 'Market Data' })
      await expect(dialog.getByRole('table', { name: 'Providers and status' })).toBeVisible()
      const status = await scan(page)
      await dialog.getByRole('button', { name: 'Test connection' }).click()
      await expect(dialog.getByRole('status').filter({ hasText: 'Connection works' })).toBeVisible()
      const tested = await scan(page)
      await dialog.getByRole('button', { name: 'Close' }).last().click()
      await expect(dialog).toBeHidden()
      expect({ status, tested }).toEqual({ status: [], tested: [] })
    })

    test('axe: Company Financials (SEC) dialog, before and after a search with its preview', async ({ app: page }) => {
      await ribbonMenu(page, 'Data', 'connections.menu.get-data', 'Company Financials (SEC)…')
      const dialog = page.getByRole('dialog', { name: 'Company Financials (SEC)' })
      await expect(dialog.getByLabel('Company or ticker')).toBeFocused()
      const opened = await scan(page)
      await dialog.getByLabel('Company or ticker').fill('FAKE')
      await dialog.getByRole('button', { name: 'Search' }).click()
      await expect(dialog.getByRole('region', { name: 'Preview' })).toBeVisible()
      const preview = await scan(page)
      await dialog.getByLabel('Number of periods').fill('99')
      await expect(dialog.getByRole('alert')).toContainText('Number of periods')
      const invalid = await scan(page)
      await dialog.getByRole('button', { name: 'Cancel' }).click()
      await expect(dialog).toBeHidden()
      expect({ opened, preview, invalid }).toEqual({ opened: [], preview: [], invalid: [] })
    })

    test('axe: Debt Schedule and Distribution Waterfall dialogs', async ({ app: page }) => {
      await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Debt Schedule…')
      const debt = page.getByRole('dialog', { name: 'Debt Schedule' })
      await expect(debt.locator('.msb-preview')).toContainText('3 tranches')
      const debtDefaults = await scan(page)
      await debt.getByLabel('Put the block on').selectOption('at')
      await debt.getByLabel('Top-left cell').fill('nope')
      await expect(debt.getByRole('button', { name: 'Build' })).toBeDisabled()
      const debtChanged = await scan(page)
      await debt.getByRole('button', { name: 'Cancel' }).click()
      await expect(debt).toBeHidden()
      await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Distribution Waterfall…')
      const waterfall = page.getByRole('dialog', { name: 'Distribution Waterfall' })
      await expect(waterfall.locator('.msb-preview')).toContainText('New sheet Waterfall')
      const waterfallDefaults = await scan(page)
      await waterfall.getByLabel('Cash flows from').selectOption('commitments')
      await waterfall.getByLabel('Second hurdle tier').check()
      await expect(waterfall.getByLabel('LP commitment')).toBeVisible()
      const waterfallChanged = await scan(page)
      await waterfall.getByRole('button', { name: 'Cancel' }).click()
      await expect(waterfall).toBeHidden()
      expect({ debtDefaults, debtChanged, waterfallDefaults, waterfallChanged }).toEqual({ debtDefaults: [], debtChanged: [], waterfallDefaults: [], waterfallChanged: [] })
    })

    test('axe: Consolidation dialog (mapping open), the Schedules menu and the four schedule dialogs', async ({ app: page }) => {
      await setValues(page, 'A1', [['Account', 'FY25', 'FY26'], ['Revenue', 500, 600], ['Cost of sales', -300, -350], ['Cash', 290, 530], ['Share capital', 600, 600]])
      await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Consolidation…')
      const cons = page.getByRole('dialog', { name: 'Consolidation' })
      await expect(cons.locator('.msb-preview')).not.toBeEmpty()
      await cons.getByRole('group', { name: /Entity 1/ }).getByText(/^Mapping:/).click()
      await cons.getByRole('group', { name: 'Entity 2' }).getByLabel('Functional currency').fill('EUR')
      const consolidation = await scan(page)
      await cons.getByRole('button', { name: 'Cancel' }).click()
      await expect(cons).toBeHidden()
      await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Schedules ▸')
      await expect(page.getByRole('menu', { name: 'Schedules' }).getByRole('menuitem').first()).toBeFocused()
      const menu = await scan(page)
      const found: Record<string, string[]> = { consolidation, menu }
      for (const [item, title] of [['Depreciation…', 'Depreciation Schedule'], ['Leases…', 'Lease Schedule'], ['Deferred Revenue…', 'Deferred Revenue Schedule'], ['Cap Table…', 'Cap Table']] as const) {
        if (item !== 'Depreciation…') await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Schedules ▸')
        await page.getByRole('menu', { name: 'Schedules' }).getByRole('menuitem', { name: item, exact: true }).click()
        const d = page.getByRole('dialog', { name: title })
        await expect(d.locator('.msb-preview')).toContainText('One undo step')
        found[title] = await scan(page)
        await d.getByRole('button', { name: 'Cancel' }).click()
        await expect(d).toBeHidden()
      }
      expect(found).toEqual({ consolidation: [], menu: [], 'Depreciation Schedule': [], 'Lease Schedule': [], 'Deferred Revenue Schedule': [], 'Cap Table': [] })
    })

    test('axe: Variance Analysis dialog (matched, then an unmatched source and a third comparison)', async ({ app: page }) => {
      await setValues(page, 'A1', [['Line', 'Actual', 'Budget'], ['Revenue', 120, 100], ['Cost of sales', 50, 40], ['Net income', '=B2-B3', '=C2-C3']])
      // One cell: the dialog takes the block around it.
      await select(page, 'A1')
      await ribbon(page, 'Finance', 'finance.variance.open')
      const dialog = page.getByRole('dialog', { name: 'Variance Analysis' })
      await expect(dialog.locator('.msb-preview')).toContainText('all matched')
      const matched = await scan(page)
      await setValues(page, 'E1', [['Plan'], ['Sales'], ['Cost of sales'], ['Net income']])
      await dialog.getByLabel('Budget: values').fill('Sheet1!E2:E4')
      await dialog.getByLabel('Budget: labels (optional)').fill('Sheet1!E2:E4')
      await dialog.getByLabel('Also compare with').selectOption('prior')
      await dialog.getByLabel('Prior year: values').fill('Sheet1!C2:C4')
      await expect(dialog.locator('.msb-preview')).toContainText('not matched')
      await expect(dialog.getByLabel('Budget label for Revenue (not matched)')).toBeVisible()
      const unmatched = await scan(page)
      await dialog.getByRole('button', { name: 'Cancel' }).click()
      await expect(dialog).toBeHidden()
      expect({ matched, unmatched }).toEqual({ matched: [], unmatched: [] })
    })

    test('axe: budget dialogs (set up with sections, owner templates, an import preview, review)', async ({ app: page }) => {
      await budgetModel(page)
      await addSections(page)
      const results: Record<string, string[]> = {}
      results.setup = await scan(page)
      await page.getByRole('dialog', { name: 'Budget: FY27 budget' }).getByRole('button', { name: 'Close' }).last().click()
      await ribbonMenu(page, 'Finance', 'finance.budget.menu', 'Owner Templates…')
      const templates = page.getByRole('dialog', { name: 'Owner Templates' })
      results.templatesBefore = await scan(page)
      await templates.getByRole('button', { name: 'Create templates' }).click()
      await expect(templates.getByRole('button', { name: 'Save .sheet… for Alice' })).toBeVisible()
      results.templatesReady = await scan(page)
      await templates.getByRole('button', { name: 'Close' }).last().click()
      // A returned file (Alice's template as it was) and one from elsewhere, through the import dialog.
      await page.evaluate(async () => {
        const b = (window as unknown as { __budgets: { templates(): Promise<Array<{ name: string; base64: string }>>; importBytes(files: Array<{ name: string; base64: string }>): Promise<unknown> } }).__budgets
        const [alice] = await b.templates()
        const json = JSON.parse(atob(alice.base64))
        json.workbook.sheets[Object.keys(json.workbook.sheets)[0]].cellData[15][1].v = 999
        await b.importBytes([{ name: 'alice.sheet', base64: btoa(JSON.stringify(json)) }, { name: 'other.sheet', base64: btoa(JSON.stringify({ ...json, workbook: { ...json.workbook, resources: [] } })) }])
      })
      const importer = page.getByRole('dialog', { name: 'Import Submissions' })
      await expect(importer.getByRole('region', { name: 'Submission alice.sheet' })).toContainText('1 cell change')
      await expect(importer.getByRole('region', { name: 'Submission other.sheet' })).toContainText('Refused')
      results.import = await scan(page)
      await importer.getByRole('button', { name: "Apply Alice's submission" }).click()
      await importer.getByRole('button', { name: 'Close' }).last().click()
      await ribbonMenu(page, 'Finance', 'finance.budget.menu', 'Review Sections…')
      const review = page.getByRole('dialog', { name: 'Review Sections: FY27 budget' })
      await review.getByRole('button', { name: 'Reject Sales' }).click()
      await review.getByLabel(/Why/).fill('Too low')
      results.review = await scan(page)
      expect(results).toEqual({ setup: [], templatesBefore: [], templatesReady: [], import: [], review: [] })
    })

    test('axe: rolling-forecast dialogs (roll with a preview, driver proposals)', async ({ app: page }) => {
      await rollingModel(page)
      await ribbonMenu(page, 'Finance', 'finance.rolling.menu', 'Roll Forward One Period…')
      const dialog = page.getByRole('dialog', { name: 'Roll Forward One Period' })
      const empty = await scan(page)
      await dialog.getByRole('radio', { name: 'Paste' }).check()
      await dialog.getByLabel('One line per actual: label, then the number').fill('Revenue\t1100\nCOGS\t450\nOpex\t310')
      await dialog.getByRole('button', { name: 'Preview' }).click()
      await expect(dialog).toContainText('3 lines matched')
      const preview = await scan(page)
      await dialog.getByRole('button', { name: 'Roll forward' }).click()
      await expect(dialog).toBeHidden()
      await ribbonMenu(page, 'Finance', 'finance.rolling.menu', 'Re-forecast Drivers…')
      const drivers = page.getByRole('dialog', { name: 'Re-forecast Drivers' })
      await drivers.getByRole('button', { name: 'Find proposals' }).click()
      await expect(drivers.getByRole('checkbox', { name: 'Apply the proposal for Revenue' })).toBeVisible()
      const proposals = await scan(page)
      expect({ empty, preview, proposals }).toEqual({ empty: [], preview: [], proposals: [] })
    })

    test('axe: Recognise Model Structure dialog (an imported three-statement model)', async ({ app: page }) => {
      await openFixture(page, 'three-statement.xlsx')
      await ribbonMenu(page, 'Finance', 'finance.menu.model', 'Recognise Model Structure…')
      const dialog = page.getByRole('dialog', { name: 'Recognise Model Structure' })
      await expect(dialog.getByLabel('Range of MDL_BS')).toBeVisible()
      await dialog.getByText(/single-cell inputs/).click()
      await expect(dialog.getByRole('checkbox', { name: /MDL_Tax_rate/ })).toBeVisible()
      expect(await scan(page)).toEqual([])
    })

    test('axe: Convert VBA Macros dialog (source with dangerous lines, then the draft)', async ({ app: page }) => {
      await openFixture(page, 'macros.xlsm')
      await ribbonMenu(page, 'Developer', 'scripts.menu.macros', 'Convert VBA Macros…')
      const dialog = page.getByRole('dialog', { name: 'Convert VBA Macros' })
      await expect(dialog.getByLabel('VBA source of Module1')).toContainText('Sub FillSquares()')
      const source = await scan(page)
      await dialog.getByRole('tab', { name: 'Converted draft' }).click()
      await expect(dialog.getByLabel('Converted draft of Module1')).toContainText('async function FillSquares()')
      const draft = await scan(page)
      expect({ source, draft }).toEqual({ source: [], draft: [] })
    })

    test('axe: formula check strip while editing a formula', async ({ app: page }) => {
      await setValues(page, 'A10', [['=SUM(A2:A9)', '=SUM(B2:B9)']])
      await page.locator('[data-u-comp=defined-name] input').first().fill('C10')
      await page.locator('[data-u-comp=defined-name] input').first().press('Enter')
      await page.evaluate(() => document.getElementById('__editor___INTERNAL_EDITOR__DOCS_NORMAL')?.focus())
      await page.keyboard.type('=SUM(C2:C8)')
      await expect(page.getByRole('region', { name: 'Formula check' })).toContainText('one row shorter')
      const found = await scan(page)
      await page.keyboard.press('Escape')
      expect(found).toEqual([])
    })

    test('axe: Branches dialogs (list, new branch, merge with a conflict)', async ({ app: page }) => {
      type Branches = { create(name: string): Promise<unknown>; switchTo(line: string): Promise<unknown> }
      await setValues(page, 'A1', [[1, 2, 3]])
      await page.evaluate(() => (window as unknown as { __branches: Branches }).__branches.create('what-if'))
      const list = page.getByRole('dialog', { name: 'Branches' })
      await expect(list.getByRole('status')).toContainText('Created branch')
      const found: Record<string, string[]> = { list: await scan(page) }
      await list.getByRole('button', { name: 'New Branch…' }).click()
      await expect(page.getByRole('dialog', { name: 'New Branch' })).toBeVisible()
      found.new = await scan(page)
      await page.getByRole('dialog', { name: 'New Branch' }).getByRole('button', { name: 'Cancel' }).click()
      await list.getByRole('button', { name: 'Close', exact: true }).first().click()
      await setValues(page, 'C1', [['branch']])
      await page.evaluate(() => (window as unknown as { __branches: Branches }).__branches.switchTo('main'))
      await page.getByRole('dialog', { name: 'Branches' }).getByRole('button', { name: 'Close', exact: true }).first().click()
      await setValues(page, 'C1', [['main']])
      await ribbon(page, 'Collaborate', 'branches.merge')
      const merge = page.getByRole('dialog', { name: 'Merge what-if into main' })
      await expect(merge.getByRole('group', { name: /Cell C1/ })).toBeVisible()
      found.merge = await scan(page)
      expect(found).toEqual({ list: [], new: [], merge: [] })
    })

    test('axe: Plugins manager (consent, installed list) and a plugin panel', async ({ app: page }) => {
      await setValues(page, 'A1', [['some words here'], ['more']])
      await ribbonMenu(page, 'Developer', 'plugins.menu', 'Manage Plugins…')
      const manager = page.getByRole('dialog', { name: 'Plugins' })
      const empty = await scan(page)
      const chooser = page.waitForEvent('filechooser')
      await manager.getByRole('button', { name: 'Install from file…' }).click()
      await (await chooser).setFiles(fileURLToPath(new URL('../../../examples/plugins/text-tools.saplugin.json', import.meta.url)))
      await expect(manager.getByRole('heading', { name: '“Text tools” is not verified' })).toBeVisible()
      const unverified = await scan(page)
      await manager.getByLabel('I trust where this file came from').check()
      await manager.getByRole('button', { name: 'Continue' }).click()
      await expect(manager.getByRole('heading', { name: /Install “Text tools”/ })).toBeVisible()
      const consent = await scan(page)
      await manager.getByRole('button', { name: 'Install', exact: true }).click()
      await expect(manager.locator('[data-plugin="com.example.texttools"]')).toContainText('Running')
      const list = await scan(page)
      await manager.getByRole('button', { name: 'Open Word Count' }).click()
      await expect(page.getByRole('complementary', { name: 'Word Count' }).getByRole('table')).toBeVisible()
      const panel = await scan(page)
      expect({ empty, unverified, consent, list, panel }).toEqual({ empty: [], unverified: [], consent: [], list: [], panel: [] })
    })

    test('axe: Browse Plugins (list, details, consent for a directory install)', async ({ app: page }) => {
      await ribbonMenu(page, 'Developer', 'plugins.menu', 'Browse Plugins…')
      const browse = page.getByRole('dialog', { name: 'Browse Plugins' })
      await expect(browse.locator('[data-directory-plugin]')).toHaveCount(6)
      const list = await scan(page)
      const loan = browse.locator('[data-directory-plugin="com.spreadsheetapp.loancalc"]')
      await loan.getByRole('button', { name: 'Details' }).click()
      await expect(loan.locator('.pl-facts')).toContainText('LOANCALC.PAYMENT')
      const details = await scan(page)
      await loan.getByRole('button', { name: 'Install Loan Quick-Calc' }).click()
      await expect(browse.getByRole('heading', { name: /Install “Loan Quick-Calc”/ })).toBeVisible()
      const consent = await scan(page)
      await browse.getByRole('button', { name: 'Cancel' }).click()
      expect({ list, details, consent }).toEqual({ list: [], details: [], consent: [] })
    })

    test('axe: data model window (measures with the formula editor and suggestions, date tables)', async ({ app: page }) => {
      await page.evaluate(async () => {
        const controller = await (window as unknown as { __dataReady(): Promise<{
          importFile(file: File): Promise<{ id: string }>
          model: { addMeasure(input: { tableId: string; name: string; expression: string; format?: string }): unknown }
        }> }).__dataReady()
        const csv = 'OrderDate,Amount\n2024-01-05,10\n2024-02-07,20\n'
        const table = await controller.importFile(new File([csv], 'sales.csv', { type: 'text/csv' }))
        controller.model.addMeasure({ tableId: table.id, name: 'Total Sales', expression: 'SUM(sales[Amount])', format: '#,##0.00' })
      })
      await ribbon(page, 'Automate', 'sheet-data.relationships')
      const model = page.getByRole('dialog', { name: 'Data model' })
      await model.getByRole('tab', { name: 'Measures' }).click()
      await model.getByRole('button', { name: 'New measure' }).click()
      await model.getByLabel('Measure formula').pressSequentially('DIVIDE([Tot')
      await expect(model.getByRole('listbox', { name: 'Suggestions' })).toBeVisible()
      const editor = await scan(page)
      await model.getByLabel('Measure formula').press('Escape')
      await model.getByLabel('Measure formula').pressSequentially(', 0')
      await expect(model.getByTestId('measure-problem')).toBeVisible()
      const problem = await scan(page)
      await model.getByRole('tab', { name: 'Date tables' }).click()
      await expect(model.getByRole('button', { name: 'Create Date Table' })).toBeVisible()
      const dates = await scan(page)
      expect({ editor, problem, dates }).toEqual({ editor: [], problem: [], dates: [] })
    })

    test('axe: scenario dialogs (manager with a linked set, compare, tornado with a saved one, grid with progress)', async ({ app: page }) => {
      await setValues(page, 'A1', [['Growth rate', 0.05], ['Discount rate', 0.1], ['NPV', '=NPV(B2,100,105,110)']])
      type Api = { createSet(i: string[]): Promise<unknown>; linkInputs(): Promise<unknown>; tornado(r: object): Promise<unknown>; open(kind: string): Promise<void>; close(): void; grid(r: object): Promise<unknown> }
      const api = (fn: string, ...args: unknown[]) => page.evaluate(([fn, args]) => ((window as unknown as { __scenarios: Record<string, (...a: unknown[]) => Promise<unknown>> }).__scenarios[fn as keyof Api](...(args as unknown[]))), [fn, args] as const)
      await api('createSet', ['B1', 'B2'])
      await api('linkInputs')
      await api('tornado', { output: 'Sheet1!B3' })
      await api('grid', { output: 'Sheet1!B3', rows: { input: 'Growth_rate', generator: { kind: 'around', percent: 0.2, count: 3 } }, columns: { input: 'Discount_rate', generator: { kind: 'around', percent: 0.2, count: 3 } } })
      const found: Record<string, string[]> = {}
      for (const [kind, title] of [['manager', 'Scenarios'], ['compare', 'Compare Scenarios'], ['tornado', 'Tornado Chart'], ['grid', 'Sensitivity Grid']] as const) {
        await api('open', kind)
        await expect(page.getByRole('dialog', { name: title })).toBeVisible()
        found[kind] = await scan(page)
        await page.keyboard.press('Escape')
        await expect(page.getByRole('dialog', { name: title })).toBeHidden()
      }
      expect(found).toEqual({ manager: [], compare: [], tornado: [], grid: [] })
    })

    test('axe: notebook page (read and edit, with a block being edited)', async ({ app: page }) => {
      await setValues(page, 'A1', [['Region', 'Sales'], ['East', 10], ['West', 20]])
      await page.locator('[data-notebook-tab]').click()
      await page.getByRole('button', { name: 'New notebook' }).click()
      await page.getByRole('button', { name: /^Insert a block at position/ }).last().click()
      await page.getByRole('menuitem', { name: /^Range or table/ }).click()
      await page.getByRole('textbox', { name: 'Range, table or name' }).fill('A1:B3')
      await page.getByRole('button', { name: 'Done' }).click()
      await expect(page.getByRole('cell', { name: 'West' })).toBeVisible()
      const edit = await scan(page)
      await page.locator('.nb-block[data-block-type="text"]').first().focus()
      await page.keyboard.press('Enter')
      await expect(page.getByRole('textbox', { name: 'Markdown' })).toBeVisible()
      const editing = await scan(page)
      await page.keyboard.press('Escape')
      await page.getByRole('radio', { name: 'Read' }).click()
      const read = await scan(page)
      expect({ edit, editing, read }).toEqual({ edit: [], editing: [], read: [] })
    })

    test('axe: assistant with an explanation (cell links), an audit fix proposal and the audit report', async ({ app: page }) => {
      await setValues(page, 'A1', [['Revenue', 100, 120, 130], ['Cost', 60, 70, 80], ['Profit', '=B1-B2', 45, '=D1-D2'], ['Total', '=SUM(B3:D3)']])
      await select(page, 'B4')
      await ribbon(page, 'Spreads', 'ai-assistant.explain-number')
      const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
      await expect(panel.locator('.ai-cellref').first()).toBeVisible({ timeout: 30_000 })
      const explain = await scan(page)
      await ribbon(page, 'Spreads', 'ai-assistant.audit-model')
      const apply = panel.getByRole('button', { name: 'Apply all' })
      await expect(apply).toHaveCount(1, { timeout: 30_000 })
      const proposal = await scan(page)
      await apply.click()
      await expect(panel.getByLabel('Audit report')).toBeVisible({ timeout: 30_000 })
      const report = await scan(page)
      // The pane's other states: the empty state's action cards, the Actions menu, the options and the task form.
      await panel.getByRole('button', { name: 'New conversation' }).click()
      await expect(panel.getByRole('group', { name: 'Guided actions' })).toBeVisible()
      const empty = await scan(page)
      await panel.getByRole('button', { name: 'Actions' }).click()
      await expect(panel.getByRole('menu', { name: 'Actions' })).toBeVisible()
      const menu = await scan(page)
      await page.keyboard.press('Escape')
      await panel.getByRole('button', { name: /Effort:/ }).click()
      await expect(panel.getByRole('group', { name: 'Assistant options' })).toBeVisible()
      const options = await scan(page)
      await page.keyboard.press('Escape')
      await panel.getByRole('group', { name: 'Guided actions' }).getByRole('button', { name: /^Run a task/ }).click()
      await expect(panel.locator('.ai-task-form')).toBeVisible()
      const taskForm = await scan(page)
      expect({ explain, proposal, report, empty, menu, options, taskForm }).toEqual({ explain: [], proposal: [], report: [], empty: [], menu: [], options: [], taskForm: [] })
    })
  })
}

// The other themes (Customise › Theme; src/app/ui-settings.ts COLOR_SCHEMES): Blackout and Stealth
// are dark variants, Paper a light one, each with its own palette (src/workbook/darkmode.ts). The
// ribbon (every tab, so each selected tab label), a dialog, and the status bar with a range selected.
// The Assistant pane in the other four themes (Terminal included): the empty state, an answer with
// cell links, a change waiting for approval and the audit report. The scan covers the sidebar only:
// the rest of the page in these themes is scanned below, and Terminal's ribbon (its selected tab's
// label is under 4.5:1) is not scanned anywhere yet.
for (const variant of ['blackout', 'paper', 'stealth', 'terminal'] as const) {
  test(`axe: assistant pane, ${variant} theme`, async ({ page, problems }) => {
    void problems
    await page.addInitScript((theme) => {
      const stored = JSON.parse(localStorage.getItem('spreadsheet.ui') ?? '{}') as Record<string, unknown>
      localStorage.setItem('spreadsheet.ui', JSON.stringify({ ...stored, theme }))
    }, variant)
    await openApp(page)
    await expect(page.locator('html')).toHaveAttribute('data-variant', variant)
    await setValues(page, 'A1', [['Revenue', 100, 120, 130], ['Cost', 60, 70, 80], ['Profit', '=B1-B2', 45, '=D1-D2'], ['Total', '=SUM(B3:D3)']])
    await select(page, 'B4')
    await ribbon(page, 'Home', 'ai-assistant.toggle')
    const PANE = 'section[data-u-comp=sidebar][aria-expanded=true]'
    const panel = page.locator(PANE)
    await expect(panel.getByRole('group', { name: 'Guided actions' })).toBeVisible()
    const empty = await scan(page, PANE)
    await ribbon(page, 'Spreads', 'ai-assistant.explain-number')
    await expect(panel.locator('.ai-cellref').first()).toBeVisible({ timeout: 30_000 })
    const explain = await scan(page, PANE)
    // An audit cannot start while the explanation is still streaming.
    await expect(panel.locator('.ai-chat')).toHaveAttribute('data-busy', 'false', { timeout: 30_000 })
    await ribbon(page, 'Spreads', 'ai-assistant.audit-model')
    const apply = panel.getByRole('button', { name: 'Apply all' })
    await expect(apply).toHaveCount(1, { timeout: 30_000 })
    const proposal = await scan(page, PANE)
    await apply.click()
    await expect(panel.getByLabel('Audit report')).toBeVisible({ timeout: 30_000 })
    const report = await scan(page, PANE)
    expect({ empty, explain, proposal, report }).toEqual({ empty: [], explain: [], proposal: [], report: [] })
  })
}

for (const variant of ['blackout', 'paper', 'stealth'] as const) {
  test.describe(`${variant} theme`, () => {
    test(`axe: ${variant} ribbon tabs, a dialog and the status bar`, async ({ page, problems }) => {
      void problems
      await page.addInitScript((theme) => {
        const stored = JSON.parse(localStorage.getItem('spreadsheet.ui') ?? '{}') as Record<string, unknown>
        localStorage.setItem('spreadsheet.ui', JSON.stringify({ ...stored, theme }))
      }, variant)
      await openApp(page)
      await expect(page.locator('html')).toHaveAttribute('data-variant', variant)
      const found: string[] = []
      for (const tab of ['Home', 'Insert', 'Page Layout', 'Formulas', 'Data', 'Review', 'View', 'Finance', 'Developer', 'Help']) {
        await ribbonTab(page, tab)
        // Measure the selected tab's label as it rests, not in its hover colour.
        await page.mouse.move(5, 600)
        found.push(...(await scan(page)).map((v) => `${tab}: ${v}`))
      }
      await ribbonTab(page, 'Home')

      await page.getByRole('button', { name: /^Export/ }).click()
      await page.getByRole('menuitem', { name: 'Excel workbook with password (.xlsx)…' }).click()
      const encrypt = page.getByRole('dialog', { name: 'Encrypt with password' })
      await encrypt.getByLabel('Password', { exact: true }).fill('abc')
      await encrypt.getByLabel('Confirm password').fill('abd')
      await encrypt.getByLabel('Confirm password').blur()
      await expect(encrypt.getByRole('alert')).toBeVisible()
      found.push(...(await scan(page)).map((v) => `dialog: ${v}`))
      await encrypt.getByRole('button', { name: 'Cancel' }).click()

      await setValues(page, 'A1', [[10, 20], [30, 40], [50, 60]])
      await select(page, 'A1:B3')
      const picker = page.locator('[data-u-comp=status-bar-statistic-picker]')
      await expect(picker).toContainText('210')
      found.push(...(await scan(page)).map((v) => `status bar: ${v}`))
      await picker.click()
      await expect(page.locator('[data-slot=popover-content]')).toBeVisible()
      found.push(...(await scan(page)).map((v) => `status menu: ${v}`))
      await page.keyboard.press('Escape')
      expect([...new Set(found)]).toEqual([])
    })
  })
}

// The phone layout (src/phone) on an iPhone-sized touch screen, in the light and dark schemes.
const { defaultBrowserType: _browser, ...iPhone } = devices['iPhone 13']
void _browser
for (const theme of ['light', 'dark'] as const) {
  test.describe(`phone layout, ${theme} scheme`, () => {
    test.use({ ...iPhone })

    test('axe: phone screens (main, tools sheet, menu, cell editor, sheet list, Customise)', async ({ page, problems }) => {
      void problems
      await page.addInitScript((scheme) => localStorage.setItem('spreadsheet.ui', JSON.stringify({ theme: scheme })), theme)
      await openPhoneApp(page)
      await expect(page.locator('html')).toHaveAttribute('data-theme', theme)
      await setValues(page, 'A1', [['Region', 'Sales'], ['East', 10]])
      const found: Record<string, string[]> = {}
      found.main = await scan(page)

      const tools = page.getByRole('region', { name: 'Tools' })
      await tools.getByRole('button', { name: 'Show more tools' }).tap()
      await expect(tools).toHaveAttribute('data-snap', 'half')
      for (const group of ['Edit', 'Data', 'Insert', 'View']) {
        await tools.getByRole('tab', { name: group }).tap()
        found[`tools ${group}`] = await scan(page)
      }
      await page.keyboard.press('Escape')

      await page.getByRole('button', { name: 'More', exact: true }).tap()
      await page.getByRole('menuitem', { name: 'Export' }).tap()
      found.menu = await scan(page)
      await page.keyboard.press('Escape')

      await tapCell(page, 'B2')
      await page.locator('[data-phone-shell]').getByRole('button', { name: 'Edit' }).tap()
      await expect(page.getByRole('dialog', { name: /Edit B2/ })).toBeVisible()
      found.editor = await scan(page)
      await page.getByRole('dialog', { name: /Edit B2/ }).getByRole('button', { name: 'Cancel' }).tap()

      await page.getByRole('navigation', { name: 'Sheets' }).getByRole('button', { name: 'All sheets' }).tap()
      await expect(page.getByRole('dialog', { name: 'Sheets' })).toBeVisible()
      found.sheets = await scan(page)
      await page.keyboard.press('Escape')

      await page.getByRole('button', { name: 'More', exact: true }).tap()
      await page.getByRole('menuitem', { name: 'Settings', exact: true }).tap()
      await expect(page.getByRole('dialog', { name: 'Settings', exact: true })).toBeVisible()
      found.customise = await scan(page)
      expect(found).toEqual(Object.fromEntries(Object.keys(found).map((key) => [key, []])))
    })
  })
}

// The Home page (src/app/home), which replaced the desktop welcome sheet, is scanned in every
// theme in home.spec.ts.

// Help › Spreads Help and Help › Open-Source Licences…: static pages of the desktop shell
// (electron/help/), loaded as files as Electron loads them, in the light and dark schemes.
for (const scheme of ['light', 'dark'] as const) {
  test(`axe: desktop help and licence pages (${scheme})`, async ({ page }) => {
    await page.emulateMedia({ colorScheme: scheme })
    const found: string[] = []
    for (const file of ['help.html', 'licenses.html']) {
      const outside: string[] = []
      page.on('request', (r) => { if (!r.url().startsWith('file:')) outside.push(r.url()) })
      await page.goto(pathToFileURL(fileURLToPath(new URL(`../../../electron/help/${file}`, import.meta.url))).href)
      await expect(page.locator('h1')).toBeVisible()
      const results = await new AxeBuilder({ page }).withTags(['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa']).analyze()
      found.push(...results.violations.map((v) => `${file}: ${v.id}: ${v.nodes.slice(0, 5).map((n) => n.target.join(' ')).join(' | ')}`))
      expect(outside).toEqual([])
    }
    expect(found).toEqual([])
  })
}
