import { expect, test } from '../fixtures'

type Api = { __sheet: { getActiveWorkbook(): { getActiveSheet(): { getZoom(): number; getMaxColumns(): number; getActiveRange(): { getA1Notation(): string }; getRange(a: string): { getA1Notation(): string } } } } }

/**
 * Zoom with Ctrl + wheel (src/univer/smooth-zoom.ts): the cell under the pointer stays under it,
 * a notch is about 10% however far in you are, and the zoom comes to rest on a whole percent.
 */
test('Ctrl + wheel zooms about the pointer and rests on a whole percent', async ({ app: page }) => {
  const canvas = page.locator('canvas[id^="univer-sheet-main-canvas"]').first()
  const box = (await canvas.boundingBox())!
  const point = { x: box.x + 620, y: box.y + 430 }
  const cellAtPoint = async () => {
    await page.mouse.click(point.x, point.y)
    // Let the click settle before the next gesture.
    await page.waitForTimeout(250)
    return page.evaluate(() => (window as unknown as Api).__sheet.getActiveWorkbook().getActiveSheet().getActiveRange().getA1Notation())
  }
  const zoom = () => page.evaluate(() => (window as unknown as Api).__sheet.getActiveWorkbook().getActiveSheet().getZoom())
  const before = await cellAtPoint()
  await page.mouse.move(point.x, point.y)
  await page.keyboard.down('Control')
  for (let i = 0; i < 4; i++) await page.mouse.wheel(0, -100)
  await page.keyboard.up('Control')
  // Four notches of 10%: 1.1^4 is about 1.49 (Univer's own step would have been 1.56, in jumps).
  const restedNear = (aim: number) => expect.poll(async () => {
    const z = await zoom()
    return Math.abs(z * 100 - Math.round(z * 100)) < 1e-6 && Math.abs(z - aim) < 0.03
  }, { timeout: 5000 }).toBe(true)
  await restedNear(1.49)
  expect(await cellAtPoint()).toBe(before)

  // Back out past the start: still the same cell under the pointer, and it clamps at 10%.
  await page.mouse.move(point.x, point.y)
  await page.keyboard.down('Control')
  for (let i = 0; i < 4; i++) await page.mouse.wheel(0, 100)
  await page.keyboard.up('Control')
  await expect.poll(zoom, { timeout: 5000 }).toBe(1)
  expect(await cellAtPoint()).toBe(before)

  // A pinch is many small events: the zoom follows them and ends on a whole percent.
  await page.mouse.move(point.x, point.y)
  await page.keyboard.down('Control')
  for (let i = 0; i < 30; i++) await page.mouse.wheel(0, -2)
  await page.keyboard.up('Control')
  await restedNear(1.82)
  expect(await cellAtPoint()).toBe(before)
})

test('a blank workbook runs past column Z', async ({ app: page }) => {
  const info = await page.evaluate(() => {
    const sheet = (window as unknown as Api).__sheet.getActiveWorkbook().getActiveSheet()
    return { columns: sheet.getMaxColumns(), last: sheet.getRange('ZZ1').getA1Notation() }
  })
  expect(info).toEqual({ columns: 702, last: 'ZZ1' })
})
