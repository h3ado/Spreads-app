import { expect, test } from '../fixtures'

/** Normal / Page Layout / Page Break Preview beside the zoom slider (src/print/status-views.ts). */
test('status bar page views: switch between the three', async ({ app: page }) => {
  const group = page.getByRole('group', { name: 'Page views' })
  const normal = group.getByRole('button', { name: 'Normal', exact: true })
  const preview = group.getByRole('button', { name: 'Page Break Preview' })
  await expect(normal).toHaveAttribute('aria-pressed', 'true')
  await preview.click()
  await expect(preview).toHaveAttribute('aria-pressed', 'true')
  await expect(normal).toHaveAttribute('aria-pressed', 'false')
  await normal.click()
  await expect(normal).toHaveAttribute('aria-pressed', 'true')
  const layout = group.getByRole('button', { name: 'Page Layout' })
  await expect(layout).toHaveAttribute('aria-pressed', 'false')
  await layout.click()
  await expect(layout).toHaveAttribute('aria-pressed', 'true')
  await expect(normal).toHaveAttribute('aria-pressed', 'false')
  await expect(page.getByRole('region', { name: 'Page Layout view' })).toBeVisible()
  await expect(page.getByRole('dialog')).toHaveCount(0)
  // One row: the group sits on the same line as the zoom slider.
  const g = await group.boundingBox()
  const zoom = await page.getByRole('button', { name: 'Zoom out' }).boundingBox()
  expect(Math.abs((g!.y + g!.height / 2) - (zoom!.y + zoom!.height / 2))).toBeLessThan(6)
})
