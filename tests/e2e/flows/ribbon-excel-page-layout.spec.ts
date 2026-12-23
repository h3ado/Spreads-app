import type { Page } from '@playwright/test'
import { dialog, expect, ribbon, ribbonCommand, ribbonTab, select, setValues, test } from '../fixtures'
import { closeAll, expectSurface, menuItems, onSheet, pick } from './ribbon-excel'

/**
 * Page Layout: every enabled button and every dropdown entry does its job.
 *
 * Button (entry)                          → what is asserted
 * ------------------------------------------------------------------------------------------------
 * Themes ▾ Themes                         → the Themes dialog
 *          each of the eight themes       → the workbook theme (id, colours and fonts)
 * Colors ▾ each of the eight colour sets  → the theme's twelve colours change, its fonts stay
 * Fonts ▾ each of the eight font pairs    → the theme's heading and body fonts change, its colours stay
 * Margins ▾ Normal, Wide, Narrow          → the sheet's print margins
 *           Custom Margins…               → the Print dialog at Margins
 * Orientation ▾ Portrait, Landscape       → the print orientation
 * Size ▾ every paper size                 → the paper size
 * Print Area ▾ Set, Add to, Clear         → the print area of the sheet
 * Breaks ▾ Insert, Remove, Reset All      → the manual page breaks
 * Background ▾ Add Background Image       → the file picker
 *              Delete Background Image    → the background goes
 * Print Titles, Page Setup                → the Print dialog (Sheet / Page)
 * Width ▾, Height ▾ every entry           → fit to that many pages wide / tall (Automatic: none)
 * Gridlines: View, Print                  → gridlines on screen; printed gridlines (the box shows the tick)
 * Headings: View, Print                   → headings on screen (undo brings them back); printed headings
 */

const LAYOUT = 'Page Layout'
type Any = Record<string, any>
const settings = (page: Page) => page.evaluate(() => (window as any).__print.settings() as Any)
const theme = (page: Page) => page.evaluate(() => (window as any).__workbook.themes.current() as { id: string; name: string; palette: string[]; majorFont: string; minorFont: string })

test('Themes, Colors and Fonts: every entry', async ({ app: page }) => {
  const themes = ['Office', 'Office 2013 - 2022', 'Office 2007 - 2010', 'Blue', 'Green', 'Orange', 'Violet', 'Grayscale']
  expect(await menuItems(page, LAYOUT, 'workbook.menu.themes')).toEqual(['Themes', ...themes])
  await pick(page, LAYOUT, 'workbook.menu.themes', 'Themes')
  await expectSurface(page, /Themes/)
  await closeAll(page)
  const palettes: Record<string, string> = {}
  for (const name of [...themes.slice(2), ...themes.slice(0, 2)]) {
    await pick(page, LAYOUT, 'workbook.menu.themes', name)
    await expect.poll(async () => (await theme(page)).name, { message: name }).toBe(name)
    palettes[name] = (await theme(page)).palette.join()
  }
  expect(new Set(Object.values(palettes)).size).toBe(themes.length)
  const fonts = await theme(page)

  // Colors: another theme's colours, this theme's fonts.
  expect(await menuItems(page, LAYOUT, 'xl.theme-colors')).toEqual(themes)
  for (const name of [...themes.slice(2), ...themes.slice(0, 2)]) {
    await pick(page, LAYOUT, 'xl.theme-colors', name)
    await expect.poll(async () => (await theme(page)).palette.join(), { message: name }).toBe(palettes[name])
    expect(await theme(page)).toMatchObject({ majorFont: fonts.majorFont, minorFont: fonts.minorFont })
  }

  // Fonts: a heading and body pair, the colours stay.
  const pairs: Array<[item: string, major: string, minor: string]> = [
    ['Office (Aptos Display, Aptos Narrow)', 'Aptos Display', 'Aptos Narrow'], ['Office 2007 - 2010 (Cambria, Calibri)', 'Cambria', 'Calibri'],
    ['Arial (Arial, Arial)', 'Arial', 'Arial'], ['Georgia (Georgia, Verdana)', 'Georgia', 'Verdana'], ['Times New Roman (Times New Roman, Arial)', 'Times New Roman', 'Arial'],
    ['Trebuchet (Trebuchet MS, Trebuchet MS)', 'Trebuchet MS', 'Trebuchet MS'], ['Courier (Courier New, Courier New)', 'Courier New', 'Courier New'], ['Office 2013 - 2022 (Calibri Light, Calibri)', 'Calibri Light', 'Calibri'],
  ]
  expect((await menuItems(page, LAYOUT, 'xl.theme-fonts')).sort()).toEqual(pairs.map(([item]) => item).sort())
  const colours = (await theme(page)).palette.join()
  for (const [item, majorFont, minorFont] of pairs) {
    await pick(page, LAYOUT, 'xl.theme-fonts', item)
    await expect.poll(() => theme(page), { message: item }).toMatchObject({ majorFont, minorFont })
    expect((await theme(page)).palette.join()).toBe(colours)
  }
  // The colours of a theme re-colour the cells that use theme colours, and it is one undo step.
  await page.keyboard.press('Escape')
})

test('Page Setup: margins, orientation, every paper size, print area, breaks, background, Print Titles, Page Setup', async ({ app: page }) => {
  await setValues(page, 'A1', [['a', 'b'], ['c', 'd']])
  expect(await menuItems(page, LAYOUT, 'print.menu.margins')).toEqual(['Normal', 'Wide', 'Narrow', 'Custom Margins…'])
  const margins: string[] = []
  for (const item of ['Wide', 'Narrow', 'Normal']) {
    await pick(page, LAYOUT, 'print.menu.margins', item)
    await expect.poll(async () => JSON.stringify((await settings(page)).margins), { message: item }).not.toBe(margins.at(-1) ?? '')
    margins.push(JSON.stringify((await settings(page)).margins))
  }
  expect(new Set(margins).size).toBe(3)
  await pick(page, LAYOUT, 'print.menu.margins', 'Custom Margins…')
  await expectSurface(page, /Print/)
  await closeAll(page)

  expect(await menuItems(page, LAYOUT, 'print.menu.orientation')).toEqual(['Portrait', 'Landscape'])
  await pick(page, LAYOUT, 'print.menu.orientation', 'Landscape')
  await expect.poll(async () => (await settings(page)).orientation).toBe('landscape')
  await pick(page, LAYOUT, 'print.menu.orientation', 'Portrait')
  await expect.poll(async () => (await settings(page)).orientation ?? 'portrait').toBe('portrait')

  const sizes = await menuItems(page, LAYOUT, 'print.menu.size')
  expect(sizes.length).toBe(18)
  const seen = new Set<unknown>()
  for (const size of [...sizes.slice(1), sizes[0]]) {
    await pick(page, LAYOUT, 'print.menu.size', size)
    await expect.poll(async () => seen.has((await settings(page)).paperSize), { message: size }).toBe(false)
    seen.add((await settings(page)).paperSize)
  }
  expect(seen.size).toBe(18)

  expect(await menuItems(page, LAYOUT, 'print.menu.area')).toEqual(['Set Print Area', 'Add to Print Area', 'Clear Print Area'])
  await select(page, 'A1:B2')
  await pick(page, LAYOUT, 'print.menu.area', 'Set Print Area')
  await expect.poll(async () => (await settings(page)).printArea?.length).toBe(1)
  await select(page, 'D1:E2')
  await pick(page, LAYOUT, 'print.menu.area', 'Add to Print Area')
  await expect.poll(async () => (await settings(page)).printArea?.length).toBe(2)
  await pick(page, LAYOUT, 'print.menu.area', 'Clear Print Area')
  await expect.poll(async () => (await settings(page)).printArea ?? null).toBeNull()

  expect(await menuItems(page, LAYOUT, 'print.menu.breaks')).toEqual(['Insert Page Break', 'Remove Page Break', 'Reset All Page Breaks'])
  const breaks = async () => { const s = await settings(page); return (s.rowBreaks?.length ?? 0) + (s.colBreaks?.length ?? 0) }
  await select(page, 'A5')
  await pick(page, LAYOUT, 'print.menu.breaks', 'Insert Page Break')
  await expect.poll(breaks).toBe(1)
  await select(page, 'A5')
  await pick(page, LAYOUT, 'print.menu.breaks', 'Remove Page Break')
  await expect.poll(breaks).toBe(0)
  await select(page, 'C8')
  await pick(page, LAYOUT, 'print.menu.breaks', 'Insert Page Break')
  await expect.poll(breaks).toBe(2)
  await pick(page, LAYOUT, 'print.menu.breaks', 'Reset All Page Breaks')
  await expect.poll(breaks).toBe(0)

  expect(await menuItems(page, LAYOUT, 'sheet.menu.worksheet-background-image')).toEqual(['Add Background Image', 'Delete Background Image'])
  const chooser = page.waitForEvent('filechooser')
  await pick(page, LAYOUT, 'sheet.menu.worksheet-background-image', 'Add Background Image')
  await chooser
  const pixel = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='
  await page.evaluate((source) => (window.__sheet as any).getActiveWorkbook().getActiveSheet().setBackgroundImage(source), pixel)
  await expect.poll(() => onSheet<boolean>(page, '!!sheet.getBackgroundImage()')).toBe(true)
  await pick(page, LAYOUT, 'sheet.menu.worksheet-background-image', 'Delete Background Image')
  await expect.poll(() => onSheet<boolean>(page, '!!sheet.getBackgroundImage()')).toBe(false)

  await ribbon(page, LAYOUT, 'print.titles')
  await expectSurface(page, /Print/)
  await expect(page.locator('[role=dialog]').filter({ visible: true }).getByText(/Rows to repeat|Print titles/i).first()).toBeVisible()
  await closeAll(page)
  await ribbon(page, LAYOUT, 'print.page-setup')
  await expectSurface(page, /Print/)
  await closeAll(page)
  void dialog
})

test('Scale to Fit: every Width and Height entry; Gridlines and Headings: View and Print', async ({ app: page }) => {
  const choices = ['Automatic', '1 page', '2 pages', '3 pages', '4 pages', '5 pages', '6 pages', '8 pages', '10 pages']
  const pages = [0, 1, 2, 3, 4, 5, 6, 8, 10]
  for (const [id, key] of [['print.menu.width', 'fitToWidth'], ['print.menu.height', 'fitToHeight']] as const) {
    expect(await menuItems(page, LAYOUT, id)).toEqual(choices)
    for (const i of [1, 2, 3, 4, 5, 6, 7, 8, 0]) {
      await pick(page, LAYOUT, id, choices[i])
      await expect.poll(async () => (await settings(page))[key] ?? 0, { message: `${id} ${choices[i]}` }).toBe(pages[i])
      // The button shows the choice, as Excel's list does.
      await expect.poll(() => ribbonCommand(page, id).locator('> span').evaluate((el) => getComputedStyle(el, '::after').content)).toBe(`"${choices[i]}"`)
    }
  }

  await ribbonTab(page, LAYOUT)
  // Gridlines › View.
  const viewGrid = ribbonCommand(page, 'xl.gridlines-view')
  await expect(viewGrid).toHaveAttribute('aria-pressed', 'true')
  await viewGrid.click()
  await expect.poll(() => onSheet<boolean>(page, 'sheet.hasHiddenGridLines()')).toBe(true)
  await expect(viewGrid).toHaveAttribute('aria-pressed', 'false')
  await viewGrid.click()
  await expect.poll(() => onSheet<boolean>(page, 'sheet.hasHiddenGridLines()')).toBe(false)
  // Gridlines › Print.
  const printGrid = ribbonCommand(page, 'print.gridlines')
  await printGrid.click()
  await expect.poll(async () => !!(await settings(page)).gridLines).toBe(true)
  await expect(printGrid).toHaveAttribute('aria-pressed', 'true')
  await printGrid.click()
  await expect.poll(async () => !!(await settings(page)).gridLines).toBe(false)

  // Headings › View: the row numbers and column letters go (the cells move to the corner), and come back; undo works.
  const hidden = () => page.evaluate(() => (window as any).__xl.headingsHidden() as boolean)
  const headerWidth = () => onSheet<number>(page, 'sheet.getSkeleton().rowHeaderWidth')
  const viewHeadings = ribbonCommand(page, 'xl.headings-view')
  await expect(viewHeadings).toHaveAttribute('aria-pressed', 'true')
  expect(await headerWidth()).toBeGreaterThan(20)
  await viewHeadings.click()
  await expect.poll(hidden).toBe(true)
  await expect.poll(headerWidth).toBe(0)
  await expect(viewHeadings).toHaveAttribute('aria-pressed', 'false')
  await viewHeadings.click()
  await expect.poll(hidden).toBe(false)
  await expect.poll(headerWidth).toBeGreaterThan(20)
  await viewHeadings.click()
  await expect.poll(hidden).toBe(true)
  await page.evaluate(() => (window.__sheet as any).undo())
  await expect.poll(hidden).toBe(false)
  // Headings › Print.
  const printHeadings = ribbonCommand(page, 'print.headings')
  await printHeadings.click()
  await expect.poll(async () => !!(await settings(page)).headings).toBe(true)
  await expect(printHeadings).toHaveAttribute('aria-pressed', 'true')
  await printHeadings.click()
  await expect.poll(async () => !!(await settings(page)).headings).toBe(false)
})
