import type { Page } from '@playwright/test'
import { expect, ribbon, select, setValues, sheetNames, test, undo } from '../fixtures'

/**
 * Variance analysis (src/finance/variance) on a small P&L with Actual and Budget columns:
 * Finance › Variance Analysis… guesses the lines and sources from the selection, builds the
 * block on a new sheet (live formulas, ▲/▼ by line type), follows an edited actual, draws the
 * bridge waterfall whose bars add up to the actual total, and drafts commentary with the fake
 * AI (AI_FAKE=1, server/fake-variance.mjs) as a proposal that is applied only when approved.
 */

const PNL = [
  ['Line', 'Actual', 'Budget'],
  ['Revenue', 1200, 1000],
  ['Cost of goods sold', 500, 400],
  ['Gross profit', '=B2-B3', '=C2-C3'],
  ['Operating expenses', 300, 350],
  ['Marketing', 40, 0],
  ['EBITDA', '=B4-B5-B6', '=C4-C5-C6'],
  ['Depreciation', 50, 50],
  ['Net income', '=B7-B8', '=C7-C8'],
]

/** A line of the block: label → [actual, budget, var, var %, favourable, flag, commentary]. */
async function blockLine(page: Page, label: string): Promise<unknown[]> {
  return page.evaluate(async (label) => {
    const v = (window as unknown as { __variance: { blocks(): Promise<Array<{ sheetName: string; firstRow: number; lastRow: number; columns: Record<string, number> }>> } }).__variance
    const [block] = await v.blocks()
    if (!block) throw new Error('no variance block')
    const sheet = window.__sheet!.getActiveWorkbook()!.getSheetByName(block.sheetName)!
    for (let r = block.firstRow; r <= block.lastRow; r++) {
      if (sheet.getRange(r, block.columns.line).getValue() !== label) continue
      return [block.columns.actual, block.columns.budget, block.columns.var, block.columns.pct, block.columns.favourable, block.columns.favourable + 1, block.columns.commentary]
        .map((c) => sheet.getRange(r, c).getValue() ?? '')
    }
    throw new Error(`no line ${label}`)
  }, label)
}

/** The bridge chart's bars as drawn: [category, start, end, value] per bar. */
async function bridgeBars(page: Page): Promise<Array<[number, number, number, number]>> {
  return page.evaluate(() => {
    const charts = (window as unknown as { __charts?: { charts(unitId: string): Array<{ id: string; spec: { type: string } }>; renderedOption(id: string): unknown } }).__charts
    const unitId = window.__sheet!.getActiveWorkbook()!.getId()
    const chart = charts?.charts(unitId).find((c) => c.spec.type === 'waterfall')
    if (!chart) return []
    const option = charts!.renderedOption(chart.id) as { series?: Array<{ data?: Array<{ value: [number, number, number, number] }> }> } | null
    return (option?.series?.[0]?.data ?? []).map((d) => d.value)
  })
}

test('variance analysis: build from a P&L, favourable markers by type, live update, bridge chart that ties, AI commentary proposal', async ({ app: page }) => {
  await setValues(page, 'A1', PNL)
  await select(page, 'A1:C9')

  await ribbon(page, 'Finance', 'finance.variance.open')
  const dialog = page.getByRole('dialog', { name: 'Variance Analysis' })
  await expect(dialog).toBeVisible()
  await expect(dialog.getByLabel('Line-item labels')).toBeFocused()
  await expect(dialog.getByLabel('Line-item labels')).toHaveValue('Sheet1!A2:A9')
  await expect(dialog.getByLabel('Actual: values')).toHaveValue('Sheet1!B2:B9')
  await expect(dialog.getByLabel('Budget: values')).toHaveValue('Sheet1!C2:C9')
  await expect(dialog.locator('.msb-preview')).toContainText('8 lines, all matched')
  await expect(dialog.locator('.msb-preview')).toContainText('Bridge of Net income')
  // The review table shows the inferred types.
  await expect(dialog.getByLabel('Type of Cost of goods sold')).toHaveValue('cost')
  await expect(dialog.getByLabel('Type of Net income')).toHaveValue('profit')
  await dialog.getByRole('button', { name: 'Build' }).click()
  await expect(dialog).toBeHidden()
  await expect.poll(() => sheetNames(page)).toEqual(['Sheet1', 'Variance'])

  // Revenue up = favourable; cost of goods sold up = unfavourable; operating expenses down = favourable.
  await expect.poll(() => blockLine(page, 'Revenue')).toEqual([1200, 1000, 200, 0.2, '▲ Favourable', '◆ Review', ''])
  expect((await blockLine(page, 'Cost of goods sold')).slice(2, 5)).toEqual([100, 0.25, '▼ Unfavourable'])
  expect((await blockLine(page, 'Operating expenses')).slice(2, 5)).toEqual([-50, expect.closeTo(-1 / 7, 9), '▲ Favourable'])
  expect((await blockLine(page, 'Marketing')).slice(2, 5)).toEqual([40, 'n.m.', '▼ Unfavourable'])
  expect((await blockLine(page, 'Net income')).slice(0, 5)).toEqual([310, 200, 110, 0.55, '▲ Favourable'])

  // The bridge: Budget NI 200 → steps → Actual NI 310; the bars add up.
  await expect.poll(async () => (await bridgeBars(page)).length).toBe(8) // start, 5 drivers, Other, end
  const bars = await bridgeBars(page)
  expect(bars[0].slice(1)).toEqual([0, 200, 200])
  expect(bars[bars.length - 1].slice(1)).toEqual([0, 310, 310])
  expect(bars[bars.length - 2][2]).toBe(310) // the running total reaches the actual before the last bar
  expect(bars.slice(0, -1).reduce((s, b) => s + b[3], 0)).toBe(310)

  // The bridge chart has generated alt text, so the accessibility checker finds no alt-text error.
  const altIssues = await page.evaluate(async () => {
    const a11y = (window as unknown as { __a11y: { run(): Promise<{ issues: Array<{ rule: string; message: string }> } | null> } }).__a11y
    const result = await a11y.run()
    return result ? result.issues.filter((issue) => issue.rule === 'alt-text').map((issue) => issue.message) : null
  })
  expect(altIssues).toEqual([])
  const description = await page.evaluate(() => {
    const workbook = window.__sheet!.getActiveWorkbook() as unknown as {
      save(): { resources?: Array<{ name: string; data: string }> }
      getSheetByName(name: string): { getSheetId(): string }
    }
    const sheet = workbook.getSheetByName('Variance')
    const drawings = (workbook.save().resources ?? []).find((r) => r.name === 'SHEET_DRAWING_PLUGIN')
    const data = JSON.parse(drawings?.data || '{}')[sheet.getSheetId()]?.data ?? {}
    return Object.values(data as Record<string, { componentKey?: string; description?: string; data?: { altText?: string } }>)
      .filter((d) => d.componentKey === 'sheet-chart').map((d) => [d.description, d.data?.altText])
  })
  expect(description).toEqual([[expect.stringMatching(/^Variance bridge of Net income from Budget 200 to Actual 310 \(waterfall chart\)/), undefined]])

  // Change an actual on the P&L: the block and the bridge follow.
  await page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getSheetByName('Sheet1')!.getRange('B2').setValues([[900]]))
  await expect.poll(() => blockLine(page, 'Revenue')).toEqual([900, 1000, -100, -0.1, '▼ Unfavourable', '◆ Review', ''])
  await expect.poll(async () => (await blockLine(page, 'Net income')).slice(0, 3)).toEqual([10, 200, -190])
  await expect.poll(async () => (await bridgeBars(page)).at(-1)?.[3]).toBe(10)
  const after = await bridgeBars(page)
  expect(after.slice(0, -1).reduce((s, b) => s + b[3], 0)).toBe(10)

  // Draft commentary with AI: a proposal; nothing is written before approval.
  await ribbon(page, 'Finance', 'finance.variance.commentary')
  const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  await expect(panel.locator('.ai-msg--user', { hasText: 'Draft commentary for Actual vs Budget' })).toBeVisible({ timeout: 30_000 })
  const apply = panel.getByRole('button', { name: 'Apply all' })
  await expect(apply).toHaveCount(1, { timeout: 30_000 })
  expect((await blockLine(page, 'Revenue'))[6]).toBe('')
  await apply.click()
  await expect.poll(async () => (await blockLine(page, 'Revenue'))[6]).toBe('Revenue 100 (10%) below budget, unfavourable: confirm the driver.')
  await expect.poll(async () => (await blockLine(page, 'Cost of goods sold'))[6]).toBe('Cost of goods sold 100 (25%) above budget, unfavourable: confirm the driver.')
  await expect(panel.locator('.ai-msg--assistant').last()).toContainText('The commentary is in place', { timeout: 30_000 })
  // The approved proposal is one undo step.
  await undo(page)
  await expect.poll(async () => (await blockLine(page, 'Revenue'))[6]).toBe('')
  expect((await blockLine(page, 'Revenue'))[0]).toBe(900)
})
