import { activeSheetName, cellValue, expect, expectCell, ribbon, test } from '../fixtures'

test('dashboard template: a slicer click filters the KPIs, dashboard mode shows only the dashboard', async ({ app: page }) => {
  await page.getByRole('button', { name: 'New from Template…' }).click()
  const gallery = page.getByRole('dialog', { name: 'New from Template' })
  await expect(gallery).toBeVisible()
  await gallery.getByRole('button', { name: /Sales dashboard/ }).click()
  await expect(gallery).toBeHidden()

  await expect.poll(() => activeSheetName(page)).toBe('Dashboard')
  await expect(page.locator('.app-bar__name')).toHaveText(/Sales dashboard/)
  // Revenue KPI for every region.
  await expectCell(page, 'A5', 99710)

  const region = page.locator('.dsl').filter({ hasText: 'Region' }).first()
  await expect(region).toBeVisible()
  await region.getByRole('option', { name: 'East', exact: true }).click()
  await expect(region.getByRole('option', { name: 'East', exact: true })).toHaveAttribute('aria-selected', 'true')
  await expectCell(page, 'A5', 24525)

  await region.getByRole('button', { name: 'Clear filter' }).click()
  await expectCell(page, 'A5', 99710)
  expect(await cellValue(page, 'A4')).toBe('Revenue')

  // Dashboard mode: no ribbon or grid headers; Esc leaves it.
  await ribbon(page, 'View', 'dashboard.toggle-mode')
  await expect(page.locator('[data-u-comp=ribbon-toolbar]')).toBeHidden()
  await expect(region).toBeVisible()
  await page.keyboard.press('Escape')
  await expect(page.locator('[data-u-comp=ribbon-toolbar]')).toBeVisible()
})
