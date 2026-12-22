import type { Page } from '@playwright/test'
import { cellPoint, expect, setValues, test } from '../fixtures'

/**
 * Formulas of conditional formats run at their own cell (src/functions/other-formula-trees.ts):
 * ROW() and COLUMN() are the sheet's, as in Excel, and a tall row highlight that compares with
 * an input near the top of the sheet is not reported as a circular reference.
 */

type Api = { getActiveWorkbook(): { getActiveSheet(): Sheet } }
type Sheet = {
  getRange(a1: string): { getRange(): unknown; setValue(v: unknown): void }
  newConditionalFormattingRule(): { whenFormulaSatisfied(f: string): { setBackground(c: string): { setRanges(r: unknown[]): { build(): unknown } } } }
  addConditionalFormattingRule(rule: unknown): void
}

async function highlight(page: Page, range: string, formula: string): Promise<void> {
  await page.evaluate(([range, formula]) => {
    const sheet = (window as unknown as { __sheet: Api }).__sheet.getActiveWorkbook().getActiveSheet()
    sheet.addConditionalFormattingRule(sheet.newConditionalFormattingRule().whenFormulaSatisfied(formula).setBackground('#C6EFCE').setRanges([sheet.getRange(range).getRange()]).build())
  }, [range, formula])
}

/** Whether the grid has drawn the highlight at a cell (sampled in its right half, clear of any number). */
async function filled(page: Page, ref: string): Promise<boolean> {
  const point = await cellPoint(page, ref, 'right')
  return page.evaluate(({ x, y }) => {
    const canvas = [...document.querySelectorAll('canvas')].find((c) => /^univer-sheet-main-canvas/.test(c.id))!
    const box = canvas.getBoundingClientRect()
    const scale = canvas.width / box.width
    const data = canvas.getContext('2d')!.getImageData(Math.round((x - 6 - box.left) * scale), Math.round((y - box.top) * scale), 1, 1).data
    // #C6EFCE; an unfilled cell is transparent on the canvas.
    return data[3] > 0 && data[0] === 0xc6 && data[1] === 0xef && data[2] === 0xce
  }, point)
}

const fills = (page: Page, refs: string[]) => Promise.all(refs.map((ref) => filled(page, ref)))

test('conditional formats: ROW() and COLUMN() are the cell\'s own, as in Excel', async ({ app: page }) => {
  // Excel's banding rule colours the even sheet rows, wherever the range starts.
  await highlight(page, 'B3:B14', '=MOD(ROW(),2)=0')
  await highlight(page, 'C3:C14', '=COLUMN()+ROW()=9')
  await expect.poll(() => fills(page, ['B3', 'B4', 'B5', 'B6', 'B13', 'B14'])).toEqual([false, true, false, true, false, true])
  // Column C is 3: only row 6 adds up to 9.
  await expect.poll(() => fills(page, ['C5', 'C6', 'C7', 'C9'])).toEqual([false, true, false, false])
})

test('conditional formats: a tall row highlight that reads an input near the top is not a circular reference', async ({ app: page }) => {
  // Years 1 to 40 in A17:A56, the chosen year in B7: the layout of the Compound interest template.
  await setValues(page, 'A17', Array.from({ length: 40 }, (_, i) => [i + 1]))
  await setValues(page, 'B7', [[8]])
  await highlight(page, 'A17:D56', '=$A17=$B$7')
  const circular = () => page.evaluate(() => (window as unknown as { __audit: { circularReferences(): Promise<unknown[]> } }).__audit.circularReferences())
  await expect.poll(() => fills(page, ['B23', 'B24', 'B25'])).toEqual([false, true, false])
  expect(await circular()).toEqual([])
  // The highlight follows the input, and the engine still sees no loop.
  await setValues(page, 'B7', [[12]])
  await expect.poll(() => fills(page, ['B24', 'B28'])).toEqual([false, true])
  expect(await circular()).toEqual([])
  await expect(page.getByText(/Circular References:/)).toHaveCount(0)
})
