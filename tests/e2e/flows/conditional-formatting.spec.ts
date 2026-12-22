import { expect, ribbon, ribbonMenu, select, setValues, test } from '../fixtures'

const rules = (page: import('@playwright/test').Page) =>
  page.evaluate(() => {
    const sheet = window.__sheet!.getActiveWorkbook()!.getActiveSheet() as unknown as { getConditionalFormattingRules(): Array<{ ranges: unknown[]; rule: { type: string; subType?: string; value?: unknown } }> }
    return sheet.getConditionalFormattingRules().map((r) => ({ type: r.rule.type, subType: r.rule.subType, value: r.rule.value, ranges: r.ranges }))
  })

test('conditional formatting: a highlight rule from the panel and a data bar from the ribbon', async ({ app: page }) => {
  await setValues(page, 'A1', [['Region', 'Sales'], ['East', 120], ['West', 80], ['East', 95], ['North', 60]])

  await select(page, 'A2:A5')
  await ribbonMenu(page, 'Home', 'sheet.operation.open.conditional.formatting.panel', 'Highlight Cell')
  const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  await expect(panel.locator('header')).toContainText('Conditional Formatting')
  // Default rule: Text contains <value>.
  await panel.locator('[data-u-comp=input] input').first().fill('East')
  await panel.getByRole('button', { name: 'Submit' }).click()
  await expect.poll(() => rules(page)).toEqual([
    expect.objectContaining({ type: 'highlightCell', subType: 'text', value: 'East', ranges: [expect.objectContaining({ startRow: 1, endRow: 4, startColumn: 0, endColumn: 0 })] }),
  ])
  // The panel lists the new rule.
  await expect(panel).toContainText('A2:A5')
  await panel.locator('button[aria-label="Close sidebar"]').click()

  await select(page, 'B2:B5')
  await ribbon(page, 'Automate', 'sheet.command.add-data-bar-conditional-rule')
  await expect.poll(async () => (await rules(page)).map((r) => r.type).sort()).toEqual(['dataBar', 'highlightCell'])
})
