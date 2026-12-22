import { expect, ribbon, select, setValues, test } from '../fixtures'

test('insert a column chart from a selection', async ({ app: page }) => {
  await setValues(page, 'A1', [['Month', 'Revenue', 'Cost'], ['Jan', 120, 80], ['Feb', 150, 90], ['Mar', 170, 95], ['Apr', 160, 100]])
  await select(page, 'A1:C5')
  await ribbon(page, 'Insert', 'xl.chart.column')
  await page.getByRole('menuitem', { name: 'Clustered Column', exact: true }).click()

  // The chart is a floating drawing whose data is the chart spec; ECharts draws it into a canvas.
  const specs = () =>
    page.evaluate(() => {
      const charts = (window as unknown as { __charts?: { charts(unitId: string): Array<{ spec: { type: string } }> } }).__charts
      const unitId = window.__sheet!.getActiveWorkbook()!.getId()
      return charts?.charts(unitId).map((c) => c.spec.type) ?? null
    })
  await expect.poll(specs).toEqual(['column'])
  const chart = page.locator('.sc-chart').first()
  await expect(chart).toBeVisible()
  await expect(chart.locator('.sc-chart__plot canvas, .sc-chart__plot svg').first()).toBeVisible()
  // The chart's toolbar opens the editor panel.
  await chart.hover()
  await chart.getByRole('button', { name: 'Edit chart' }).click()
  await expect(page.locator('section[data-u-comp=sidebar][aria-expanded=true] header')).toContainText(/chart/i)
})
