import { readFileSync } from 'node:fs'
import { cellValue, expect, expectCell, openApp, ribbonMenu, test, typeInCell, undo } from '../fixtures'
import { addSections, budgetModel } from './planning-helpers'

/**
 * Budget collection (src/finance/budgets): set up a budget with two sections on a monthly
 * timeline, create both owners' templates (downloaded files), open Alice's in a second page as
 * Alice would, fill in an input cell (a locked cell refuses), save it, import it back with a
 * preview of the change, then approve and lock the section (its cells refuse edits).
 */

test('budget collection: two owner templates, one filled in another page, imported with a preview, approved and locked', async ({ app: page, context }, testInfo) => {
  await budgetModel(page)
  await addSections(page)
  await page.getByRole('dialog', { name: 'Budget: FY27 budget' }).getByRole('button', { name: 'Close' }).last().click()
  await expectCell(page, 'D6', 'Not sent', 'Budget Status')

  // Owner templates: create, then save each owner's file (downloads here: no file pickers in tests).
  await ribbonMenu(page, 'Finance', 'finance.budget.menu', 'Owner Templates…')
  const templates = page.getByRole('dialog', { name: 'Owner Templates' })
  await expect(templates.getByText(/not a security boundary/)).toBeVisible()
  await templates.getByRole('button', { name: 'Create templates' }).click()
  const paths: Record<string, string> = {}
  for (const owner of ['Alice', 'Bob']) {
    const download = page.waitForEvent('download')
    await templates.getByRole('button', { name: `Save .sheet… for ${owner}` }).click()
    const file = await download
    expect(file.suggestedFilename()).toBe(`FY27 budget - ${owner}.sheet`)
    paths[owner] = testInfo.outputPath(file.suggestedFilename())
    await file.saveAs(paths[owner])
  }
  await templates.getByRole('button', { name: 'Close' }).last().click()
  await expectCell(page, 'D6', 'Sent', 'Budget Status')
  // Bob's file holds only his section.
  expect(readFileSync(paths.Bob, 'utf8')).not.toContain('Product A')

  // Alice opens her template in another page, fills in January for Product A, saves it.
  const alice = await context.newPage()
  await openApp(alice)
  const chooser = alice.waitForEvent('filechooser')
  await alice.getByRole('button', { name: 'Open', exact: true }).click()
  await (await chooser).setFiles(paths.Alice)
  await expectCell(alice, 'A1', 'Budget: FY27 budget — Alice')
  await expectCell(alice, 'A16', 'Product A')
  await expectCell(alice, 'A15', 'Reference: Prior year revenue')
  await typeInCell(alice, 'B16', '1500')
  await expectCell(alice, 'B16', 1500)
  // Locked cells refuse (the label and the reference row).
  await typeInCell(alice, 'C15', '9')
  await expectCell(alice, 'C15', 282)
  const saved = alice.waitForEvent('download')
  await alice.getByRole('button', { name: 'Save As', exact: true }).click()
  const returned = testInfo.outputPath('returned-alice.sheet')
  await (await saved).saveAs(returned)
  await alice.close()

  // Back in the budget: import, preview, apply as one undo step.
  await ribbonMenu(page, 'Finance', 'finance.budget.menu', 'Import Submissions…')
  const importer = page.getByRole('dialog', { name: 'Import Submissions' })
  await importer.getByLabel('Returned files').setInputFiles(returned)
  const item = importer.getByRole('region', { name: 'Submission returned-alice.sheet' })
  await expect(item).toContainText('From Alice for Sales: 1 cell change.')
  await expect(item.getByRole('row', { name: 'Sales Product A 2027-01-31 101 1,500' })).toBeVisible()
  await item.getByRole('button', { name: "Apply Alice's submission" }).click()
  await expect(item).toContainText('Applied.')
  await importer.getByRole('button', { name: 'Close' }).last().click()
  await expectCell(page, 'B9', 1500, 'Sheet1')
  await expectCell(page, 'B11', 1701, 'Sheet1')
  await expectCell(page, 'D6', 'Submitted', 'Budget Status')
  await undo(page)
  await expectCell(page, 'B9', 101, 'Sheet1')
  await expectCell(page, 'D6', 'Sent', 'Budget Status')
  await page.keyboard.press('Control+y')
  await expectCell(page, 'B9', 1500, 'Sheet1')

  // Approve and lock: the status sheet counts it, its cells refuse edits.
  await ribbonMenu(page, 'Finance', 'finance.budget.menu', 'Review Sections…')
  const review = page.getByRole('dialog', { name: 'Review Sections: FY27 budget' })
  await expect(review).toContainText('0 of 2 approved.')
  await review.getByRole('button', { name: 'Approve Sales' }).click()
  await expect(review).toContainText('1 of 2 approved.')
  await review.getByRole('button', { name: 'Lock Sales' }).click()
  await expect(review.getByRole('row', { name: /^Sales Alice Locked/ })).toBeVisible()
  await expect(review.getByRole('row', { name: /^Sales/ })).toContainText('Locked by You')
  await review.getByRole('button', { name: 'Close' }).last().click()
  await expectCell(page, 'B2', '1 of 2 approved', 'Budget Status')
  await expectCell(page, 'D6', 'Locked', 'Budget Status')
  await page.evaluate(() => (window.__sheet!.getActiveWorkbook()!.getSheetByName('Sheet1') as unknown as { activate(): void }).activate())
  await typeInCell(page, 'C9', '7')
  await expect.poll(() => cellValue(page, 'C9', 'Sheet1')).toBe(102)
  // Outside the locked section the sheet stays editable.
  await typeInCell(page, 'C13', '55')
  await expectCell(page, 'C13', 55, 'Sheet1')
})
