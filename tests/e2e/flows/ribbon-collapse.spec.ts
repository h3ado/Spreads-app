import { expect, RIBBON_TOOLBAR, test } from '../fixtures'

/** Clicking the open ribbon tab again hides its buttons; any tab click shows them (src/univer/ribbon-collapse.ts). */
test('ribbon: click the open tab to hide the buttons, click a tab to bring them back', async ({ app: page }) => {
  const tabs = page.locator('[data-u-comp=ribbon-header-menu]')
  const toolbar = page.locator(RIBBON_TOOLBAR).first()
  const canvas = page.locator('canvas[id^="univer-sheet-main-canvas"]').first()
  const first = tabs.getByText(/^(Start|Home)$/).first()
  await expect(toolbar).toBeVisible()
  const before = (await canvas.boundingBox())!
  await first.click()
  await expect(toolbar).toBeHidden()
  // No tab is open now: the green underline goes.
  expect(await first.evaluate((el) => getComputedStyle(el).boxShadow)).toBe('none')
  // The grid moves up into the room.
  await expect.poll(async () => (await canvas.boundingBox())!.y).toBeLessThan(before.y - 40)
  await first.click()
  await expect(toolbar).toBeVisible()
  // Another tab opens its buttons; clicking that tab again hides them; a different tab shows them.
  await tabs.getByText('Insert', { exact: true }).click()
  await expect(toolbar).toBeVisible()
  await tabs.getByText('Insert', { exact: true }).click()
  await expect(toolbar).toBeHidden()
  await tabs.getByText('Data', { exact: true }).click()
  await expect(toolbar).toBeVisible()
})
