import { readFileSync } from 'node:fs'
import type { Page } from '@playwright/test'
import { activeRange, dialog, expect, expectCell, ribbon, ribbonCommand, ribbonTab, select, setValues, test, typeInCell } from '../fixtures'
import { closeAll, expectSurface, surfaces } from './ribbon-excel'

/**
 * Review: every enabled button does its job.
 *
 * Button                                  → what is asserted
 * ------------------------------------------------------------------------------------------------
 * Spelling, Thesaurus, Hide Ink           → greyed, "Not available in Spreads yet" (ribbon-excel-parity.spec.ts)
 * Workbook Statistics                     → the dialog's counts for the sheet and the workbook (sheets, cells with
 *                                           data, formulas, tables, charts, comments, end of sheet)
 * Check Accessibility                     → the check runs and reports
 * New Comment                             → the comment editor at the cell
 * Delete                                  → greyed without a comment in the cell; deletes the cell's comment
 * Previous, Next                          → greyed without comments; go from comment to comment in reading order,
 *                                           wrapping round, and open the comment
 * Show/Hide Comment                       → greyed without a comment in the cell; shows the comment, then hides it
 * Show All Comments                       → the comments panel
 * Protect Sheet, Protect Workbook         → their dialogs
 * Always Open Read-Only                   → the flag is set (the button shows pressed) and saved in the file; opening
 *                                           the file asks; "Open Read-Only" refuses edits, "Edit Anyway" allows them
 */

const REVIEW = 'Review'
const comment = (page: Page, ref: string, text: string) => page.evaluate(async ([r, t]) => {
  const api = window.__sheet as any
  await api.getActiveWorkbook().getActiveSheet().getRange(r).addCommentAsync(api.newTheadComment().setContent(api.newRichText().insertText(t)))
}, [ref, text])
const commentCells = (page: Page) => page.evaluate(() => ((window as any).__xl.comments() as Array<{ row: number; column: number }>).map((c) => `${c.row}:${c.column}`))
const popup = (page: Page) => page.locator('[data-u-comp=rect-popup]').filter({ visible: true })

test('Proofing and Accessibility: Workbook Statistics, Check Accessibility', async ({ app: page }) => {
  await setValues(page, 'A1', [['Item', 'Amount'], ['Rent', 1200], ['Food', 450], ['Total', '=SUM(B2:B3)']])
  await page.evaluate(() => {
    const workbook = (window.__sheet as any).getActiveWorkbook()
    workbook.insertSheet('Second').getRange('C3').setValue('x')
    workbook.setActiveSheet(workbook.getSheets()[0])
  })
  await comment(page, 'B2', 'Check this')
  await ribbon(page, REVIEW, 'xl.workbook-statistics')
  const stats = dialog(page, 'Workbook Statistics')
  const value = async (label: string, nth = 0) => (await stats.locator('tr').filter({ has: page.getByRole('rowheader', { name: label, exact: true }) }).nth(nth).locator('td').innerText()).trim()
  await expect(stats.getByText('Current sheet: Sheet1')).toBeVisible()
  expect(await value('End of sheet')).toBe('B4')
  expect([await value('Cells with data'), await value('Formulas'), await value('Tables'), await value('Charts'), await value('Comments')]).toEqual(['8', '1', '0', '0', '1'])
  expect([await value('Sheets'), await value('Cells with data', 1), await value('Formulas', 1), await value('Comments', 1)]).toEqual(['2', '9', '1', '1'])
  await stats.getByRole('button', { name: 'Close' }).click()
  await expect(stats).toBeHidden()

  await ribbon(page, REVIEW, 'a11y.check-accessibility')
  await expect(page.getByText(/Accessibility check/).first()).toBeVisible({ timeout: 30_000 })
})

test('Comments: New Comment, Delete, Previous, Next, Show/Hide Comment, Show All Comments', async ({ app: page }) => {
  await setValues(page, 'A1', [['a', 'b', 'c', 'd'], ['e', 'f', 'g', 'h'], [null], ['i', 'j', 'k', 'l']])
  await ribbonTab(page, REVIEW)
  const [remove, previous, next, showHide] = ['xl.comment.delete', 'xl.comment.previous', 'xl.comment.next', 'xl.comment.show-hide'].map((id) => ribbonCommand(page, id))
  // No comments yet: the four are greyed, as in Excel.
  for (const button of [remove, previous, next, showHide]) await expect(button).toBeDisabled()

  await select(page, 'A1')
  await ribbon(page, REVIEW, 'workbook.review.sheet.operation.show-comment-modal')
  await expect(popup(page).filter({ hasText: 'Add Comment' })).toBeVisible()
  await page.keyboard.press('Escape')

  await comment(page, 'B2', 'first')
  await comment(page, 'D4', 'third')
  await comment(page, 'D2', 'second')
  await expect.poll(() => commentCells(page)).toEqual(['1:1', '1:3', '3:3'])
  await select(page, 'A1')
  await expect(next).toBeEnabled()
  await expect(previous).toBeEnabled()
  await expect(remove).toBeDisabled()
  await expect(showHide).toBeDisabled()

  // Next: B2, D2, D4, then round to B2. Previous goes back, wrapping from the first to the last.
  for (const ref of ['B2', 'D2', 'D4', 'B2']) {
    await next.click()
    await expect.poll(() => activeRange(page), { message: `Next → ${ref}` }).toBe(ref)
    await expect(popup(page).first()).toBeVisible()
    await page.keyboard.press('Escape')
  }
  await expect(remove).toBeEnabled()
  for (const ref of ['D4', 'D2']) {
    await previous.click()
    await expect.poll(() => activeRange(page), { message: `Previous → ${ref}` }).toBe(ref)
    await page.keyboard.press('Escape')
  }

  // Show/Hide Comment on the cell's comment.
  await select(page, 'D2')
  await expect(showHide).toBeEnabled()
  await showHide.click()
  await expect(popup(page).filter({ hasText: 'second' })).toBeVisible()
  await showHide.click()
  await expect(popup(page).filter({ hasText: 'second' })).toBeHidden()

  // Delete the comment of the selected cell.
  await select(page, 'D2')
  await remove.click()
  await expect.poll(() => commentCells(page)).toEqual(['1:1', '3:3'])
  await expect(remove).toBeDisabled()
  await expectCell(page, 'D2', 'h')

  await ribbon(page, REVIEW, 'workbook.review.sheet.operation.toggle-comment-panel')
  await expectSurface(page, /Comment Management/)
  await closeAll(page)
})

test('Protect Sheet, Protect Workbook; Always Open Read-Only is saved in the file and asked on opening', async ({ app: page }, testInfo) => {
  await setValues(page, 'A1', [['Kept']])
  await ribbon(page, REVIEW, 'workbook.protect-sheet')
  await expectSurface(page, /Protect Sheet/)
  await closeAll(page)
  await ribbon(page, REVIEW, 'workbook.protect-workbook')
  await expectSurface(page, /Protect Structure and Windows/)
  await closeAll(page)

  const readOnly = ribbonCommand(page, 'xl.read-only')
  await expect(readOnly).toHaveAttribute('aria-pressed', 'false')
  await readOnly.click()
  await expect(readOnly).toHaveAttribute('aria-pressed', 'true')
  await expect(page.getByText(/asks to be opened read-only/).first()).toBeVisible()
  // Off and on again (one undoable setting).
  await readOnly.click()
  await expect(readOnly).toHaveAttribute('aria-pressed', 'false')
  await readOnly.click()
  await expect(readOnly).toHaveAttribute('aria-pressed', 'true')

  const downloadPromise = page.waitForEvent('download')
  await page.getByRole('button', { name: 'Save As', exact: true }).click()
  const path = testInfo.outputPath('ReadOnly.sheet')
  await (await downloadPromise).saveAs(path)
  expect(readFileSync(path, 'utf8')).toContain('SHEET_XL_FLAGS_PLUGIN')

  const open = async () => {
    await page.getByRole('button', { name: 'New', exact: true }).click()
    await expectCell(page, 'A1', null)
    // A new workbook does not ask.
    expect((await surfaces(page)).join()).not.toMatch(/Read-Only/)
    const chooserPromise = page.waitForEvent('filechooser')
    await page.getByRole('button', { name: 'Open', exact: true }).click()
    await (await chooserPromise).setFiles(path)
    await expectCell(page, 'A1', 'Kept')
  }
  // Open Read-Only: edits are refused.
  await open()
  const ask = dialog(page, 'Open as Read-Only?')
  await expect(ask).toContainText('would like you to open')
  await ask.getByRole('button', { name: 'Open Read-Only' }).click()
  await expect(ask).toBeHidden()
  await typeInCell(page, 'A1', 'Changed').catch(() => {})
  await page.keyboard.press('Escape')
  await page.waitForTimeout(300)
  await expectCell(page, 'A1', 'Kept')
  await ribbonTab(page, REVIEW)
  await expect(ribbonCommand(page, 'xl.read-only')).toHaveAttribute('aria-pressed', 'true')

  // Edit Anyway: the workbook opens as usual.
  await open()
  await dialog(page, 'Open as Read-Only?').getByRole('button', { name: 'Edit Anyway' }).click()
  await typeInCell(page, 'A1', 'Changed')
  await expectCell(page, 'A1', 'Changed')
})
