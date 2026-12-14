import type { Page } from '@playwright/test'
import { dialog, expect, expectCell, ribbon, test, typeInCell } from '../fixtures'

/**
 * Backups to a folder (src/backup). Playwright's Chromium can't show a real folder picker, so the
 * dev build's `window.__backup.useFakeFolder()` hands the app a folder in the origin-private file
 * system (navigator.storage.getDirectory(): a real FileSystemDirectoryHandle, private to this
 * test's browser context). Nothing is written to the user's own folders.
 */

interface BackupHooks {
  useFakeFolder(): Promise<string>
  listFake(dir: string): Promise<string[]>
  readFake(dir: string, file: string): Promise<string>
  status(): { state: string }
}

const hooks = (page: Page) => ({
  useFakeFolder: () => page.evaluate(() => (window as unknown as { __backup: BackupHooks }).__backup.useFakeFolder()),
  list: (dir: string) => page.evaluate((d) => (window as unknown as { __backup: BackupHooks }).__backup.listFake(d), dir),
  read: (dir: string, file: string) => page.evaluate(([d, f]) => (window as unknown as { __backup: BackupHooks }).__backup.readFake(d, f), [dir, file] as const),
  state: () => page.evaluate(() => (window as unknown as { __backup: BackupHooks }).__backup.status().state),
})

interface Index { name: string; docKey: string; versions: Array<{ file: string; kind: string; size: number; sha256: string }> }

test('Backup: choose a folder, Save and autosave write files with an index, Restore opens the earlier version', async ({ app: page }) => {
  const backup = hooks(page)
  // The fixtures remove the browser's pickers, so the page says it can't write to folders until a folder is handed over.
  await expect.poll(backup.state).toBe('unsupported')
  expect(await backup.useFakeFolder()).toBe('fake-backup-folder')
  expect(await backup.state()).toBe('ready')
  // Version History is empty: the first backup writes only the manifest and README.
  expect(await backup.list('')).toEqual(['README.txt', 'manifest.json'])

  // Help → Backup shows the folder and the last backup.
  await ribbon(page, 'Help', 'backup.open')
  const box = dialog(page, 'Backup')
  await expect(box).toHaveAttribute('aria-modal', 'true')
  await expect(box.getByTestId('backup-folder')).toHaveText('fake-backup-folder')
  await expect(box.getByTestId('backup-status')).toHaveText(/Last backup: just now · 0 workbooks · 0 KB/)
  await expect(box.getByRole('checkbox', { name: 'Back up automatically' })).toBeChecked()
  await expect(box.getByRole('spinbutton', { name: 'Keep at most' })).toHaveValue('50')
  await page.keyboard.press('Escape')
  await expect(box).toHaveCount(0)

  // Type, Save (downloads without the browser's file pickers): a "save" version is backed up after the quiet period.
  await typeInCell(page, 'A1', 'first value')
  await expectCell(page, 'A1', 'first value')
  const download = page.waitForEvent('download')
  await page.getByRole('button', { name: 'Save', exact: true }).click()
  await download
  const folders = () => backup.list('').then((names) => names.filter((n) => n.startsWith('Untitled--')))
  await expect.poll(folders, { timeout: 20_000 }).toHaveLength(1)
  const [folder] = await folders()
  await expect.poll(() => backup.list(folder)).toEqual([expect.stringMatching(/^\d{4}-\d{2}-\d{2}T\d{2}-\d{2}-\d{2}\.\d{3}Z--save\.sheet$/), 'index.json'])
  let index = JSON.parse(await backup.read(folder, 'index.json')) as Index
  expect(index).toMatchObject({ name: 'Untitled', docKey: 'doc:Untitled' })
  expect(index.versions).toHaveLength(1)
  expect(index.versions[0]).toMatchObject({ kind: 'save', sha256: expect.stringMatching(/^[0-9a-f]{64}$/) })
  const saved = await backup.read(folder, index.versions[0].file)
  expect(saved.length).toBe(index.versions[0].size)
  expect(JSON.parse(saved)).toMatchObject({ app: 'spreadsheet-app', formatVersion: 1 })
  expect(saved).toContain('first value')
  const manifest = JSON.parse(await backup.read('', 'manifest.json')) as { format: string; workbooks: Array<{ name: string; versions: number }> }
  expect(manifest.format).toBe('spreadsheet-app-backup')
  expect(manifest.workbooks).toEqual([expect.objectContaining({ name: 'Untitled', versions: 1 })])

  // Change it; an autosave adds a second file.
  await typeInCell(page, 'A1', 'second value')
  await expectCell(page, 'A1', 'second value')
  await page.evaluate(() => (window as unknown as { __workbook: { versions: { autosave(): Promise<boolean> } } }).__workbook.versions.autosave())
  await expect.poll(async () => (await backup.list(folder)).filter((n) => n.endsWith('--autosave.sheet')), { timeout: 20_000 }).toHaveLength(1)
  index = JSON.parse(await backup.read(folder, 'index.json')) as Index
  expect(index.versions.map((v) => v.kind)).toEqual(['save', 'autosave'])
  expect(await backup.read(folder, index.versions[1].file)).toContain('second value')

  // Restore: the backup folder lists both versions; open the saved (earlier) one as a new workbook.
  await ribbon(page, 'Help', 'backup.open')
  await box.getByRole('tab', { name: 'Restore' }).click()
  await box.getByRole('button', { name: 'Use backup folder' }).click()
  await expect(box.getByRole('list', { name: 'Backed-up workbooks' })).toContainText('Untitled')
  const table = box.getByRole('table', { name: 'Versions of Untitled' })
  await expect(table.getByRole('row')).toHaveCount(3)
  await expect(table.getByRole('row').nth(1)).toContainText('Autosave')
  await expect(table.getByRole('row').nth(2)).toContainText('Saved')
  await table.getByRole('row').nth(2).getByRole('button', { name: /^Preview/ }).click()
  await expect(box.getByLabel('Version details')).toContainText('1 sheet: Sheet1')
  // The open workbook has unsaved changes: the app asks first.
  page.once('dialog', (d) => void d.accept())
  await table.getByRole('row').nth(2).getByRole('button', { name: /^Open the version/ }).click()
  await expect(box).toHaveCount(0)
  await expectCell(page, 'A1', 'first value')
  await expect(page.locator('.app-bar__name')).toHaveText(/^Untitled \(backup /)
})

test('Backup: import all into Version History skips versions already there', async ({ app: page }) => {
  const backup = hooks(page)
  await backup.useFakeFolder()
  await typeInCell(page, 'A1', 'kept')
  await page.evaluate(() => (window as unknown as { __workbook: { versions: { autosave(): Promise<boolean> } } }).__workbook.versions.autosave())
  await expect.poll(async () => (await backup.list('')).filter((n) => n.startsWith('Untitled--')), { timeout: 20_000 }).toHaveLength(1)
  await page.evaluate(() => (window as unknown as { __backup: { flush(): Promise<void> } }).__backup.flush())

  await ribbon(page, 'Help', 'backup.open')
  const box = dialog(page, 'Backup')
  await box.getByRole('tab', { name: 'Restore' }).click()
  await box.getByRole('button', { name: 'Use backup folder' }).click()
  await box.getByRole('button', { name: 'Import all into Version History' }).click()
  await expect(box.getByRole('status')).toHaveText('Imported 0 versions into Version History; 1 already there.')
})
