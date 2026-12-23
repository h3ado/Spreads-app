import { readFileSync } from 'node:fs'
import type { Locator, Page } from '@playwright/test'
import { expect, ribbon, setValues, test, typeInCell } from '../fixtures'

/**
 * Notebook (View › Notebook, or the Notebook tab after the sheet tabs): a page that mixes
 * text with live values, a range and a chart; values follow the sheet; blocks reorder from
 * the keyboard; the HTML export holds the values and no script.
 */

const page$ = (page: Page) => page.getByRole('region', { name: /^Notebook/ })
const blockTypes = (page: Page) => page.locator('.nb-block').evaluateAll((blocks) => blocks.map((b) => (b as HTMLElement).dataset.blockType))

async function insertBlock(page: Page, type: string): Promise<Locator> {
  const inserters = page.getByRole('button', { name: /^Insert a block at position/ })
  await inserters.last().click()
  await page.getByRole('menuitem', { name: new RegExp(`^${type}`) }).click()
  return page.getByRole('group', { name: /^Editing/ })
}

test('notebook: live text, range and chart blocks follow the sheet, reorder by keyboard, export as HTML', async ({ app: page }, testInfo) => {
  await setValues(page, 'B1', [['Region', 'Sales'], ['East', 1200.5], ['West', 980], ['North', 1430]])
  await typeInCell(page, 'A1', '21')

  // The tab after the sheet tabs opens the notebook page in place of the grid.
  await page.locator('[data-notebook-tab]').click()
  await expect(page$(page)).toBeVisible()
  await page.getByRole('button', { name: 'New notebook' }).click()
  await expect(page.getByRole('textbox', { name: 'Notebook title' })).toHaveValue('Notebook 1')

  // Text with an inline live value: the starter block, edited with Enter, Esc saves.
  const text = page.locator('.nb-block[data-block-type="text"]').first()
  await text.focus()
  await page.keyboard.press('Enter')
  const markdown = page.getByRole('textbox', { name: 'Markdown' })
  await markdown.fill('## Results\n\nTwice A1 is {{=A1*2}}.')
  await page.keyboard.press('Escape')
  await expect(text.locator('.nb-ref')).toHaveText('42')

  // A range block (Done saves).
  let editor = await insertBlock(page, 'Range or table')
  await editor.getByRole('textbox', { name: 'Range, table or name' }).fill('B1:C4')
  await editor.getByRole('button', { name: 'Done' }).click()
  const range = page.locator('.nb-block[data-block-type="range"]')
  await expect(range.getByRole('cell', { name: 'West' })).toBeVisible()
  await expect(range.getByRole('columnheader', { name: 'Sales' })).toBeVisible()

  // A chart block: a new column chart of the same range.
  editor = await insertBlock(page, 'Chart')
  await editor.getByRole('textbox', { name: 'Range', exact: true }).fill('B1:C4')
  await editor.getByRole('button', { name: 'Done' }).click()
  const chart = page.locator('.nb-block[data-block-type="chart"]')
  await expect(chart.locator('.nb-chart canvas')).toBeVisible()
  expect(await blockTypes(page)).toEqual(['text', 'range', 'chart'])

  // Back on the sheet, a new value in A1 shows in the notebook.
  await page.getByRole('button', { name: 'Back to sheet' }).click()
  await expect(page$(page)).toBeHidden()
  await typeInCell(page, 'A1', '50')
  await page.locator('[data-notebook-tab]').click()
  await expect(text.locator('.nb-ref')).toHaveText('100')
  // The page stays live while it is open.
  await page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange('C3').setValues([[999]]))
  await expect(range.getByRole('cell', { name: '999' })).toBeVisible()

  // Reorder from the keyboard: the chart moves up twice and keeps the focus.
  await chart.focus()
  await page.keyboard.press('Alt+ArrowUp')
  await expect.poll(() => blockTypes(page)).toEqual(['text', 'chart', 'range'])
  await page.keyboard.press('Alt+ArrowUp')
  await expect.poll(() => blockTypes(page)).toEqual(['chart', 'text', 'range'])
  await expect(page.locator('.nb-block[data-block-type="chart"]')).toBeFocused()
  // Undo is one step per change.
  await page.keyboard.press('ControlOrMeta+z')
  await expect.poll(() => blockTypes(page)).toEqual(['text', 'chart', 'range'])

  // Read mode hides the editing tools.
  await page.getByRole('radio', { name: 'Read' }).click()
  await expect(page.getByRole('button', { name: /^Insert a block/ })).toHaveCount(0)
  await expect(page.getByRole('heading', { name: 'Notebook 1', level: 1 })).toBeVisible()

  // Export as a standalone web page: the values as they are now, and no script.
  const downloadPromise = page.waitForEvent('download')
  await page.getByRole('button', { name: /Export notebook/ }).click()
  await page.getByRole('menuitem', { name: /Web page/ }).click()
  const download = await downloadPromise
  expect(download.suggestedFilename()).toBe('Notebook 1.html')
  const path = testInfo.outputPath('notebook.html')
  await download.saveAs(path)
  const html = readFileSync(path, 'utf8')
  expect(html).toContain('Twice A1 is <span')
  expect(html).toContain('>100<')
  expect(html).toContain('>999<')
  expect(html).toContain('data:image/png;base64,')
  expect(html).not.toMatch(/<script/i)

  // Clicking a sheet tab goes back to the grid; the View tab's button opens the notebook again.
  await page.locator('[data-u-comp=slide-tab-item]').first().click()
  await expect(page$(page)).toBeHidden()
  await ribbon(page, 'Automate', 'notebook.toggle')
  await expect(page$(page)).toBeVisible()
})
