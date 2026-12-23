import type { Page } from '@playwright/test'
import { dialog, expect, expectCell, redo, ribbon, setValues, sheetNames, test, typeInCell, undo } from '../fixtures'

/**
 * Workbook branches (Review › Branches): a branch "what-if" with an edit and a new sheet,
 * main edited meanwhile, Compare with main, a clean merge that keeps both edits as one undo
 * step, then a conflict on C1 resolved in favour of the branch.
 */

const chip = (page: Page) => page.locator('.app-bar__branch')

async function switchTo(page: Page, line: string): Promise<void> {
  await ribbon(page, 'Collaborate', 'branches.switch')
  const branches = dialog(page, 'Branches')
  await branches.getByRole('button', { name: `Switch to ${line}`, exact: true }).click()
  await expect(branches.getByRole('status')).toContainText(`Switched to ${line}`)
  await branches.getByRole('button', { name: 'Close', exact: true }).first().click()
  await expect(branches).toBeHidden()
}

test('branches: create, edit on both lines, compare, merge cleanly, then resolve a conflict', async ({ app: page }) => {
  await setValues(page, 'A1', [[1, 2, 3]])
  await expectCell(page, 'C1', 3)

  // New Branch "what-if": the grid stays, the chip shows the branch.
  await ribbon(page, 'Collaborate', 'branches.new')
  const create = dialog(page, 'New Branch')
  await create.getByLabel('Branch name').fill('what-if')
  await create.getByRole('button', { name: 'Create Branch' }).click()
  await expect(dialog(page, 'Branches').getByRole('status')).toContainText('Created branch "what-if"')
  await dialog(page, 'Branches').getByRole('button', { name: 'Close', exact: true }).first().click()
  await expect(chip(page)).toHaveText('Branch: what-if')

  // On the branch: A1 changes and a sheet is added.
  await typeInCell(page, 'A1', '100')
  await expectCell(page, 'A1', 100)
  await page.evaluate(() => (window.__sheet!.getActiveWorkbook() as unknown as { insertSheet(name: string): unknown }).insertSheet('Scenario'))
  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1', 'Scenario'])

  // Back on main: the branch's work is not there; B1 changes here.
  await switchTo(page, 'main')
  await expect(chip(page)).toBeHidden()
  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1'])
  await expectCell(page, 'A1', 1)
  await typeInCell(page, 'B1', '200')
  await expectCell(page, 'B1', 200)

  // Compare with main (from main: the only branch against the open workbook).
  await ribbon(page, 'Collaborate', 'branches.compare')
  const compare = dialog(page, 'Compare Workbooks')
  await expect(compare).toBeVisible()
  await expect.poll(async () => page.evaluate(async () => {
    const result = await (window as unknown as { __compare: { result(): Promise<{ differences: Array<{ kind: string; address?: string }> } | null> } }).__compare.result()
    return result?.differences.map((d) => `${d.kind}:${d.address ?? ''}`).sort() ?? []
  })).toEqual(expect.arrayContaining(['sheet-removed:', 'value:A1', 'value:B1']))
  await page.keyboard.press('Escape')
  await expect(compare).toBeHidden()

  // Merge into main: no conflicts; both edits and the new sheet are there, as one undo step.
  await ribbon(page, 'Collaborate', 'branches.merge')
  let merge = dialog(page, 'Merge what-if into main')
  await expect(merge.getByTestId('merge-summary')).toContainText('0 conflicts')
  await merge.getByRole('button', { name: 'Apply Merge' }).click()
  await expect(dialog(page, 'Branches').getByRole('status')).toContainText('Merged what-if into main')
  await dialog(page, 'Branches').getByRole('button', { name: 'Close', exact: true }).first().click()
  await expectCell(page, 'A1', 100)
  await expectCell(page, 'B1', 200)
  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1', 'Scenario'])
  const labels = await page.evaluate(async () => (await (window as unknown as { __undoHistory: { rows(): Promise<Array<{ label: string }>> } }).__undoHistory.rows()).map((r) => r.label))
  expect(labels).toContain('Merge what-if into main')
  await undo(page)
  await expectCell(page, 'A1', 1)
  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1'])
  await redo(page)
  await expectCell(page, 'A1', 100)
  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1', 'Scenario'])

  // A conflict: C1 changed on the branch and on main.
  await switchTo(page, 'what-if')
  await expect(chip(page)).toHaveText('Branch: what-if')
  await typeInCell(page, 'C1', 'branch')
  await expectCell(page, 'C1', 'branch')
  await switchTo(page, 'main')
  await typeInCell(page, 'C1', 'main')
  await expectCell(page, 'C1', 'main')

  await ribbon(page, 'Collaborate', 'branches.merge')
  merge = dialog(page, 'Merge what-if into main')
  await expect(merge.getByTestId('merge-summary')).toContainText('1 conflict (1 left to resolve)')
  const conflict = merge.getByRole('group', { name: 'Sheet1 › Cell C1' })
  await expect(conflict).toContainText('main')
  await expect(conflict).toContainText('branch')
  await expect(merge.getByRole('button', { name: 'Apply Merge' })).toBeDisabled()
  await conflict.getByLabel('Take what-if').check()
  await expect(merge.getByTestId('merge-summary')).toContainText('0 left to resolve')
  await merge.getByRole('button', { name: 'Apply Merge' }).click()
  await expect(dialog(page, 'Branches').getByRole('status')).toContainText('Merged what-if into main')
  await expectCell(page, 'C1', 'branch')
  await expectCell(page, 'B1', 200)
})
