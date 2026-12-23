import { cellValues, expect, ribbon, select, setValues, test } from '../fixtures'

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

test('a chart across the freeze lines keeps its frozen part and scrolls the rest under the line', async ({ app: page }) => {
  await setValues(page, 'A1', [['Month', 'Revenue', 'Cost'], ['Jan', 120, 80], ['Feb', 150, 90], ['Mar', 170, 95], ['Apr', 160, 100]])
  await select(page, 'A1:C5')
  await ribbon(page, 'Insert', 'xl.chart.column')
  await page.getByRole('menuitem', { name: 'Clustered Column', exact: true }).click()
  const frame = page.locator('.sc-chart').first()
  const plot = frame.locator('.sc-chart__plot')
  const frozen = frame.locator('.sc-chart__frozen')
  await expect(plot.locator('canvas').first()).toBeVisible()
  const sheet = (run: string) => page.evaluate((code) => {
    const active = window.__sheet!.getActiveWorkbook()!.getActiveSheet()
    new Function('sheet', code)(active)
  }, run)
  // Rows 1 to 4 and columns A to F are frozen, at 150%: both lines run through the chart.
  await sheet('sheet.setFreeze({ startRow: 4, startColumn: 6, ySplit: 4, xSplit: 6 }); sheet.zoom(1.5)')
  await expect(frozen).toHaveCount(0)
  const whole = (await frame.boundingBox())!
  await expect.poll(async () => (await frame.boundingBox())!.width).toBeGreaterThan(600)
  await page.waitForTimeout(300)
  const start = { frame: (await frame.boundingBox())!, plot: (await plot.boundingBox())! }
  expect(start.frame.width).toBeGreaterThan(whole.width - 1)

  // Two rows down, one column right: the plot moved with the cells, the box kept its corner and got shorter by as much.
  await sheet('sheet.scrollToCell(6, 7)')
  await expect(frozen).toHaveCount(1)
  const cell = await page.evaluate(() => {
    const range = (window.__sheet!.getActiveWorkbook()!.getActiveSheet() as unknown as { getRange(a: string): { getCellRect(): DOMRect } }).getRange('G5').getCellRect()
    return { width: range.width * 1.5, height: range.height * 1.5 }
  })
  await expect.poll(async () => Math.round(start.plot.y - (await plot.boundingBox())!.y)).toBe(Math.round(cell.height * 2))
  const now = { frame: (await frame.boundingBox())!, plot: (await plot.boundingBox())! }
  expect(start.plot.x - now.plot.x).toBeCloseTo(cell.width, 0)
  expect([now.frame.x, now.frame.y]).toEqual([start.frame.x, start.frame.y])
  expect(start.frame.height - now.frame.height).toBeCloseTo(cell.height * 2, 0)
  // The copied part holds the chart's drawing (more than one colour).
  expect(await frozen.evaluate((canvas: HTMLCanvasElement) => new Set(new Uint32Array(canvas.getContext('2d')!.getImageData(0, 0, canvas.width, canvas.height).data.buffer)).size)).toBeGreaterThan(2)
  await page.screenshot({ path: test.info().outputPath('split.png') })

  // Back to the start: whole again.
  await sheet('sheet.scrollToCell(0, 0)')
  await expect(frozen).toHaveCount(0)
  await expect.poll(async () => (await frame.boundingBox())!.height).toBeCloseTo(start.frame.height, 0)
})

test('going to a cell lets go of the selected chart, so Delete clears the cell', async ({ app: page }) => {
  await setValues(page, 'A1', [['Month', 'Sales'], ['Jan', 120], ['Feb', 150]])
  await select(page, 'A1:B3')
  await ribbon(page, 'Insert', 'xl.chart.column')
  await page.getByRole('menuitem', { name: 'Clustered Column', exact: true }).click()
  const chart = page.locator('.sc-chart').first()
  await chart.click({ position: { x: 100, y: 200 } })
  await expect(chart).toHaveClass(/sc-chart--selected/)
  await select(page, 'B2')
  await expect(chart).not.toHaveClass(/sc-chart--selected/)
  await page.keyboard.press('Delete')
  await expect.poll(() => cellValues(page, 'B2:B3')).toEqual([[null], [150]])
  await expect(chart).toBeVisible()
  // Selected by hand, Delete still removes the chart.
  await chart.click({ position: { x: 100, y: 200 } })
  await page.keyboard.press('Delete')
  await expect(page.locator('.sc-chart')).toHaveCount(0)
})
