import type { Locator, Page } from '@playwright/test'
import { cellPoint, clickCell, expect, openApp, ribbon, select, setValues, test } from '../fixtures'

/**
 * The Dark theme keeps the sheet white, as Excel's dark mode does (src/workbook/darkmode.ts):
 * dark headers over white cells; and switching back to Light puts the headers back.
 */
test('Dark theme: white cells and dark headers; Light again: light headers with their letters', async ({ app: page }) => {
  await page.setViewportSize({ width: 1200, height: 700 })
  const canvas = page.locator('canvas[id^="univer-sheet-main-canvas"]').first()
  const pixel = async (dx: number, dy: number) => {
    const box = (await canvas.boundingBox())!
    const shot = await page.screenshot({ clip: { x: box.x + dx, y: box.y + dy, width: 1, height: 1 } })
    return page.evaluate(async (b64) => {
      const img = new Image()
      img.src = `data:image/png;base64,${b64}`
      await img.decode()
      const c = document.createElement('canvas')
      c.width = c.height = 1
      const ctx = c.getContext('2d')!
      ctx.drawImage(img, 0, 0)
      const [r, g, b] = ctx.getImageData(0, 0, 1, 1).data
      return (r + g + b) / 3
    }, shot.toString('base64'))
  }
  const theme = async (name: string) => {
    await page.locator('header.app-bar').getByRole('button', { name: 'Settings' }).click()
    await page.getByRole('dialog', { name: 'Settings' }).getByRole('radio', { name, exact: true }).click()
    await page.keyboard.press('Escape')
    await page.waitForTimeout(1200)
  }
  // An empty cell well inside the grid, and a spot on the column header strip away from its letter.
  const cell = () => pixel(600, 300)
  const header = () => pixel(600 + 30, 4)

  await theme('Dark')
  await expect(page.locator('html')).toHaveAttribute('data-white-sheet', '')
  expect(await cell()).toBeGreaterThan(240)
  expect(await header()).toBeLessThan(90)
  // A workbook opened under the theme is drawn the same way.
  await page.locator('header.app-bar').getByRole('button', { name: 'New', exact: true }).click()
  await page.waitForTimeout(1200)
  expect(await cell()).toBeGreaterThan(240)
  expect(await header()).toBeLessThan(90)

  await theme('Light')
  await expect(page.locator('html')).not.toHaveAttribute('data-white-sheet', '')
  expect(await cell()).toBeGreaterThan(240)
  // Light headers again (they were left black, with no letters, by the reset).
  expect(await header()).toBeGreaterThan(200)

  await theme('Blackout')
  expect(await cell()).toBeLessThan(40)
})

/** Share of light and of dark pixels in a box of the page. */
async function shades(page: Page, target: Locator): Promise<{ light: number; dark: number }> {
  const shot = await target.screenshot()
  return page.evaluate(async (b64) => {
    const img = new Image()
    img.src = `data:image/png;base64,${b64}`
    await img.decode()
    const c = document.createElement('canvas')
    c.width = img.width
    c.height = img.height
    const ctx = c.getContext('2d')!
    ctx.drawImage(img, 0, 0)
    const { data } = ctx.getImageData(0, 0, c.width, c.height)
    let light = 0
    let dark = 0
    for (let i = 0; i < data.length; i += 4) {
      const v = (data[i] + data[i + 1] + data[i + 2]) / 3
      if (v > 200) light++
      else if (v < 70) dark++
    }
    return { light: light / (data.length / 4), dark: dark / (data.length / 4) }
  }, shot.toString('base64'))
}

test('Dark theme: the formula bar and the cell editor can be read, and charts follow the sheet they lie on', async ({ page, problems }) => {
  void problems
  // The theme is on from the start, so the charts' code first loads under it.
  await page.addInitScript(() => localStorage.setItem('spreadsheet.ui', JSON.stringify({ ...JSON.parse(localStorage.getItem('spreadsheet.ui') ?? '{}'), theme: 'dark' })))
  await openApp(page)
  await setValues(page, 'A1', [['Month', 'Sales'], ['January', 100000], ['February', '=B2*2']])
  await select(page, 'A1:B3')
  await ribbon(page, 'Insert', 'xl.chart.column')
  await page.getByRole('menuitem', { name: 'Clustered Column', exact: true }).click()
  await clickCell(page, 'B3')

  const chart = page.locator('.sc-chart').first()
  const bar = page.locator('[data-u-comp=formula-bar] [data-u-comp=formula-editor]').first()
  const editor = page.locator('div[data-u-comp=editor]:has(canvas)').first()
  const check = async (sheet: 'white' | 'dark') => {
    // Light text on the dark bar, whatever the sheet.
    await expect.poll(async () => (await shades(page, bar)).light, { message: 'formula bar text' }).toBeGreaterThan(0.0005)
    expect((await shades(page, bar)).dark).toBeGreaterThan(0.8)
    // The chart is drawn for its sheet.
    await expect.poll(async () => (await shades(page, chart))[sheet === 'white' ? 'light' : 'dark'], { message: `chart on a ${sheet} sheet` }).toBeGreaterThan(0.6)
    // So is the editor over the cell: text of the other shade on the cell's own.
    await clickCell(page, 'A5')
    await page.waitForTimeout(500) // or the two clicks count as a double click
    await clickCell(page, 'B3')
    await page.keyboard.press('F2')
    await expect(page.locator('.sa-status-mode')).toHaveText('Edit')
    await page.waitForTimeout(300)
    const cell = await shades(page, editor)
    expect(cell[sheet === 'white' ? 'light' : 'dark'], 'cell editor surface').toBeGreaterThan(0.6)
    expect(cell[sheet === 'white' ? 'dark' : 'light'], 'cell editor text').toBeGreaterThan(0.003)
    // The cross is red and the tick green (Univer has them the other way round in the dark).
    const [cross, tick] = await page.locator('[data-u-comp=formula-bar-actions] > span').evaluateAll((spans) => spans.slice(0, 2).map((span) => getComputedStyle(span).color.match(/\d+/g)!.map(Number)))
    expect(cross[0]).toBeGreaterThan(cross[1])
    expect(tick[1]).toBeGreaterThan(tick[0])
    await page.keyboard.press('Escape')
  }
  const darkSheet = async () => {
    await page.locator('header.app-bar').getByRole('button', { name: 'Settings' }).click()
    await page.getByRole('dialog', { name: 'Settings' }).getByText('Dark sheet in dark mode').click()
    await page.keyboard.press('Escape')
    await page.waitForTimeout(800)
  }
  await check('white')
  await darkSheet()
  await check('dark')
  await darkSheet()
  await check('white')
})

test('Blackout: a table header can be read (its fill stays, under the text the dark sheet turns black)', async ({ app: page }) => {
  await setValues(page, 'A1', [['Month', 'Sales'], ['Jan', 120], ['Feb', 150]])
  await select(page, 'A1:B3')
  await ribbon(page, 'Home', 'xl.format-as-table')
  await page.getByRole('button', { name: 'Confirm' }).click()
  await page.locator('header.app-bar').getByRole('button', { name: 'Settings' }).click()
  await page.getByRole('dialog', { name: 'Settings' }).getByRole('radio', { name: 'Blackout', exact: true }).click()
  await page.keyboard.press('Escape')
  await select(page, 'F9')
  const { x, y } = await cellPoint(page, 'B1')
  const fill = async () => {
    const shot = await page.screenshot({ clip: { x: x + 5, y: y - 8, width: 1, height: 1 } })
    return page.evaluate(async (b64) => {
      const img = new Image()
      img.src = `data:image/png;base64,${b64}`
      await img.decode()
      const ctx = document.createElement('canvas').getContext('2d')!
      ctx.drawImage(img, 0, 0)
      return [...ctx.getImageData(0, 0, 1, 1).data].slice(0, 3)
    }, shot.toString('base64'))
  }
  await expect.poll(fill).toEqual([0x62, 0x80, 0xf9])
  await page.screenshot({ path: test.info().outputPath('table.png') })
})
