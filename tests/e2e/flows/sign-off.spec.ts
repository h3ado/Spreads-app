import type { Page } from '@playwright/test'
import { dialog, expect, expectCell, ribbon, setValues, test, typeInCell } from '../fixtures'

/**
 * Audit trail for sign-off (Review › Sign Off…, Review › Audit Trail): a small model signed
 * off by the preparer, an input changed with a reason, a formula changed, signed off by the
 * reviewer; the change report lists the input change with its reason, the formula change and
 * the moved output; Verify shows the first sign-off superseded.
 */

async function signOff(page: Page, reviewer: string, role: 'Preparer' | 'Reviewer' | 'Approver'): Promise<void> {
  await ribbon(page, 'Collaborate', 'audit-trail.sign-off')
  const box = dialog(page, 'Sign Off')
  await expect(box.getByText('Recorded on this computer; not a legal e-signature.')).toBeVisible()
  await box.getByLabel('Reviewer name').fill(reviewer)
  await box.getByLabel('Role').selectOption({ label: role })
  await box.getByLabel('Note').fill(`${role} sign-off`)
  await box.getByRole('button', { name: 'Sign Off', exact: true }).click()
  await expect(box).toBeHidden()
}

const reportText = (page: Page) => page.evaluate(() => {
  const sheet = window.__sheet!.getActiveWorkbook()!.getSheetByName('Change Report')
  if (!sheet) return ''
  const values = (sheet.getRange(0, 0, 60, 7) as unknown as { getDisplayValues(): unknown[][] }).getDisplayValues()
  return values.map((row) => row.filter((v) => v !== null && v !== '').join(' | ')).filter(Boolean).join('\n')
})

test('sign-off: preparer, input change with reason, formula change, reviewer, change report, verify', async ({ app: page }) => {
  await setValues(page, 'A1', [['Growth', 0.05], ['Revenue', 100], ['Forecast', '=B2*(1+B1)'], ['Value', '=B3*8']])
  await page.evaluate(() => (window.__sheet!.getActiveWorkbook() as unknown as { insertDefinedName(name: string, ref: string): unknown }).insertDefinedName('DCF_ValuePerShare', 'Sheet1!$B$4'))
  await expectCell(page, 'B4', 840)

  await signOff(page, 'Ann', 'Preparer')
  await expect.poll(() => page.evaluate(() => Object.keys((window as unknown as { __auditTrail: { state(): { signoffs: object } } }).__auditTrail.state().signoffs).length)).toBe(1)

  // An input change (40 %: material) asks for a reason, without blocking the grid.
  await typeInCell(page, 'B1', '0.07')
  await expectCell(page, 'B1', 0.07)
  const bar = page.getByRole('region', { name: 'Reason for the input change' })
  await expect(bar).toContainText('Sheet1!B1: 0.05 → 0.07')
  await bar.getByLabel(/Why did this change/).fill('Board guidance')
  await bar.getByRole('button', { name: 'Save reason' }).click()
  await expect(bar).toBeHidden()

  // A formula change is counted, not logged as an input.
  await typeInCell(page, 'B4', '=B3*10')
  await expectCell(page, 'B4', 1070)

  await signOff(page, 'Bob', 'Reviewer')

  await ribbon(page, 'Collaborate', 'audit-trail.open')
  const panel = page.getByRole('complementary', { name: 'Audit Trail' })
  await expect(panel.getByText('Recorded on this computer; not a legal e-signature.').first()).toBeVisible()
  await expect(panel.getByTestId('at-signoff')).toHaveCount(2)
  const log = panel.getByTestId('at-log')
  await expect(log).toContainText('Sheet1!B1')
  await expect(log).toContainText('0.05 → 0.07')
  await expect(log).toContainText('Board guidance')
  await expect(log).not.toContainText('B4')

  // Change report from the preparer's sign-off to the reviewer's.
  await panel.getByLabel('Report from').selectOption({ index: 0 })
  await panel.getByLabel('Report to').selectOption({ index: 2 })
  await panel.getByRole('button', { name: 'Create Change Report' }).click()
  await expect(panel.getByRole('status')).toContainText('Wrote the "Change Report" sheet')
  const text = await reportText(page)
  expect(text).toContain('Inputs changed (1)')
  expect(text).toMatch(/Sheet1 \| B1 \| 0\.05 \| 0\.07 \| You \| .* \| Board guidance/)
  expect(text).toContain('Formulas changed (1)')
  expect(text).toContain('Sheet1 | B4 | =B3*8 | =B3*10')
  expect(text).toMatch(/DCF_ValuePerShare \| Sheet1!B4 \| 840 \| 1070 \| 230 \| \+27\.4%/)
  expect(text).toMatch(/Preparer \| Ann .* \| Superseded/)
  expect(text).toMatch(/Reviewer \| Bob .* \| Signed|Reviewer \| Bob .* \| Verified/)
  // Numbers are stored as numbers (no number-stored-as-text triangles), text as text.
  const kinds = await page.evaluate(() => {
    const sheet = window.__sheet!.getActiveWorkbook()!.getSheetByName('Change Report')!
    const values = sheet.getRange(0, 0, 60, 7).getValues() as unknown[][]
    const input = values.find((row) => row[0] === 'Sheet1' && row[1] === 'B1')!
    const output = values.find((row) => row[0] === 'DCF_ValuePerShare')!
    return { input: input.slice(2, 4).map((v) => typeof v), output: output.slice(2, 6).map((v) => typeof v), who: typeof input[4] }
  })
  expect(kinds).toEqual({ input: ['number', 'number'], output: ['number', 'number', 'number', 'number'], who: 'string' })
  // Creating the report sheet is not a structure change of the model.
  const structureCount = await page.evaluate(() => {
    const state = (window as unknown as { __auditTrail: { state(): { counts: Record<string, { sheets: Record<string, { structure: number }> }> } } }).__auditTrail.state()
    return Object.values(state.counts).reduce((n, c) => n + Object.values(c.sheets).reduce((m, s) => m + s.structure, 0), 0)
  })
  expect(structureCount).toBe(0)
  await expect(panel).not.toContainText(/[1-9]\d* structure change/)
  // One undo step for the report.
  const labels = await page.evaluate(async () => (await (window as unknown as { __undoHistory: { rows(): Promise<Array<{ label: string }>> } }).__undoHistory.rows()).map((r) => r.label))
  expect(labels).toContain('Change report')

  // Verify: the preparer's version is intact but superseded; the reviewer's still holds.
  const first = panel.getByTestId('at-signoff').filter({ hasText: 'Ann' })
  await first.getByRole('button', { name: /^Verify/ }).click()
  await expect(panel.getByRole('status')).toContainText('superseded')
  await expect(first).toHaveAttribute('data-status', 'superseded')
  const second = panel.getByTestId('at-signoff').filter({ hasText: 'Bob' })
  await second.getByRole('button', { name: /^Verify/ }).click()
  await expect(second).toHaveAttribute('data-status', 'verified')
})
