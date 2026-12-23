import { expect, test } from '../fixtures'

/** The title bar with every command pinned (the fixtures' profile) and a notice: nothing covers anything. */
test('title bar: the button names give way before a notice covers the commands or the workbook name', async ({ app: page, problems }) => {
  problems.allow(/made up/)
  const bar = page.locator('header.app-bar')
  const overlaps = () => bar.evaluate((el) => {
    const boxes = [...el.querySelectorAll('.app-bar__actions > *, .app-bar__name, .app-bar__problems, .app-bar__right > *')]
      .map((node) => ({ name: node.textContent || node.className, box: node.getBoundingClientRect() })).sort((a, b) => a.box.left - b.box.left)
    return [
      ...boxes.slice(1).filter((b, i) => b.box.left < boxes[i].box.right - 1).map((b) => b.name),
      ...boxes.filter((b) => b.box.right > innerWidth || b.box.left < 0).map((b) => `off screen: ${b.name}`),
    ]
  })
  // Icons only unless Customise › File bar labels says otherwise; a button keeps its name.
  const words = async () => (await bar.getByText('Version History').boundingBox())!.width
  await page.setViewportSize({ width: 1600, height: 700 })
  expect(await words()).toBeLessThanOrEqual(1)
  await expect(bar.getByRole('button', { name: 'Version History' })).toBeVisible()
  await page.getByRole('button', { name: /^(Customise|Settings)/ }).first().click()
  await page.getByRole('radio', { name: 'Icons and text' }).click()
  await expect.poll(words).toBeGreaterThan(60)
  await page.keyboard.press('Escape')
  // The browser's own notice about a resize put off to the next frame is not a problem to count.
  await page.evaluate(() => window.dispatchEvent(new ErrorEvent('error', { message: 'ResizeObserver loop completed with undelivered notifications.' })))
  await page.waitForTimeout(300)
  await expect(bar.getByRole('button', { name: /logged/ })).toHaveCount(0)
  await page.evaluate(() => window.dispatchEvent(new ErrorEvent('error', { message: 'made up', error: new Error('made up') })))
  await expect(bar.getByRole('button', { name: /problem logged/ })).toBeVisible()
  for (const width of [1600, 1300, 1200, 1000, 700]) {
    await page.setViewportSize({ width, height: 700 })
    await expect.poll(overlaps, { message: `at ${width}` }).toEqual([])
  }
  // With room again, the names are back.
  await page.setViewportSize({ width: 1600, height: 700 })
  await expect(bar.getByText('Version History')).toBeVisible()
  await expect.poll(words).toBeGreaterThan(60)
})
