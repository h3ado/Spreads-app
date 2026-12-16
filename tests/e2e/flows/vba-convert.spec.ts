import { cellValues, expect, ribbonMenu, test } from '../fixtures'
import { openFixture } from './model-helpers'

/**
 * VBA macros as converted scripts (src/scripts/vba/convert.ts): an .xlsm with a VBA project
 * (tests/fixtures/models/macros.xlsm) → Developer › Macros › Convert VBA Macros… shows the source
 * read-only, the dangerous Cleanup macro flagged and not converted, and the JavaScript draft;
 * "Add as draft script" runs nothing; the user opens it in Scripts and runs it through the normal
 * runner (sandbox worker), which fills the sheet.
 */
test('convert VBA macros into a draft script, see nothing run, then run the draft and check the cells', async ({ app: page }) => {
  await openFixture(page, 'macros.xlsm')
  await ribbonMenu(page, 'Developer', 'scripts.menu.macros', 'Convert VBA Macros…')
  const dialog = page.getByRole('dialog', { name: 'Convert VBA Macros' })
  await expect(dialog).toBeVisible()

  // Read-only source, the module list and the dangerous lines.
  await expect(dialog.getByRole('button', { name: /Module1/ })).toHaveAttribute('aria-pressed', 'true')
  const source = dialog.getByLabel('VBA source of Module1')
  await expect(source).toContainText('Sub FillSquares()')
  await expect(source).toContainText('Shell "cmd /c del *.*"')
  expect(await source.evaluate((el) => (el as HTMLElement).isContentEditable || el.tagName === 'TEXTAREA')).toBe(false)
  const dangers = dialog.getByRole('region', { name: 'Potentially dangerous lines' })
  await expect(dangers).toContainText('Shell in Module1, line 19: starts another program')
  await expect(dangers).toContainText('Kill in Module1, line 20: deletes files')

  // The draft.
  await dialog.getByRole('tab', { name: 'Converted draft' }).click()
  const draft = dialog.getByLabel('Converted draft of Module1')
  await expect(draft).toContainText('async function FillSquares() {')
  await expect(draft).toContainText('// NOT CONVERTED (line 19): Shell "cmd /c del *.*"')
  await expect(dialog.getByRole('region', { name: 'Conversion notes for Module1' })).toContainText('Line 19: Starting programs is not possible in scripts.')

  // Adding the draft runs nothing.
  await dialog.getByRole('button', { name: 'Add 1 as draft script' }).click()
  await expect(dialog.getByRole('status')).toHaveText('Added as drafts, not run: VBA_Module1.')
  expect(await cellValues(page, 'A1:D5', 'Sheet1')).toEqual(Array.from({ length: 5 }, () => [null, null, null, null]))

  // The user opens it in Scripts and runs it with the normal runner.
  await dialog.getByRole('button', { name: 'Open in Scripts' }).click()
  await expect(dialog).toBeHidden()
  await expect(page.getByRole('button', { name: 'VBA_Module1' }).first()).toBeVisible({ timeout: 20_000 })
  await page.getByRole('button', { name: 'VBA_Module1' }).first().click()
  await page.locator('button.sc-primary').click()
  await expect.poll(() => cellValues(page, 'A1:B5', 'Sheet1'), { timeout: 30_000 }).toEqual([[1, 1], [2, 4], [3, 9], [4, 16], [5, 25]])
  await expect.poll(() => cellValues(page, 'C1:D2', 'Sheet1')).toEqual([['Total', 55], ['DONE', null]])
  await expect(page.getByRole('log')).toContainText('Filled 5 rows')
})
