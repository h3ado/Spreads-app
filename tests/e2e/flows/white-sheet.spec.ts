import { expect, test } from '../fixtures'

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

  await theme('Light')
  await expect(page.locator('html')).not.toHaveAttribute('data-white-sheet', '')
  expect(await cell()).toBeGreaterThan(240)
  // Light headers again (they were left black, with no letters, by the reset).
  expect(await header()).toBeGreaterThan(200)

  await theme('Blackout')
  expect(await cell()).toBeLessThan(40)
})
