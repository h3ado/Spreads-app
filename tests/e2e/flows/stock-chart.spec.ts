import { expect, ribbon, select, setValues, test } from '../fixtures'

/**
 * A stock chart end to end: a Volume-Open-High-Low-Close candlestick inserted from prices in
 * Excel's order, generated alt text, the subtype changed in the editor (with Excel's message
 * while the columns do not fit, then a series hidden so they do), exported to .xlsx and opened
 * again with the same subtype.
 */
type Spec = { type: string; subtype: string; series: Record<string, { hidden?: boolean }> }

const specs = (page: import('@playwright/test').Page) => page.evaluate(() => {
  const charts = (window as unknown as { __charts?: { charts(unitId: string): Array<{ spec: Spec }> } }).__charts
  const unitId = window.__sheet!.getActiveWorkbook()!.getId()
  return charts?.charts(unitId).map((c) => ({ type: c.spec.type, subtype: c.spec.subtype, series: c.spec.series })) ?? null
})

test('insert a candlestick chart, change its subtype, export and re-import', async ({ app: page }, testInfo) => {
  const rows: Array<Array<string | number>> = [['Day', 'Volume', 'Open', 'High', 'Low', 'Close']]
  for (let d = 0; d < 8; d++) rows.push([`D${d + 1}`, 1000 + 250 * d, 100 + d, 106 + d, 97 + d, d % 2 ? 99 + d : 104 + d])
  await setValues(page, 'A1', rows)
  await select(page, 'A1:F9')
  await ribbon(page, 'Insert', 'sheet-chart.ribbon')
  await page.getByRole('menuitem', { name: 'Stock: Volume-Open-High-Low-Close', exact: true }).click()
  await expect.poll(() => specs(page)).toEqual([{ type: 'stock', subtype: 'vohlc', series: {} }])
  const chart = page.locator('.sc-chart').first()
  await expect(chart.locator('.sc-chart__plot canvas, .sc-chart__plot svg').first()).toBeVisible()
  // The inserted chart describes its prices as alt text.
  const descriptions = () => page.evaluate(() => {
    const snapshot = (window.__sheet!.getActiveWorkbook() as unknown as { save(): unknown }).save() as { resources?: Array<{ name: string; data: string }> }
    const raw = snapshot.resources?.find((r) => r.name === 'SHEET_DRAWING_PLUGIN')?.data ?? '{}'
    const sheets = JSON.parse(raw) as Record<string, { data: Record<string, { componentKey?: string; description?: string }> }>
    return Object.values(sheets).flatMap((s) => Object.values(s.data)).filter((d) => d.componentKey === 'sheet-chart').map((d) => d.description ?? '')
  })
  await expect.poll(descriptions).toEqual([expect.stringMatching(/^Stock chart: volume-open-high-low-close \(candlestick\) prices for 8 periods from D1 to D8; the close went from 104 to /)])

  // The editor's Type tab: Volume-High-Low-Close does not fit five columns, and says how to arrange them.
  await chart.hover()
  await chart.getByRole('button', { name: 'Edit chart' }).click()
  const panel = page.locator('section[data-u-comp=sidebar][aria-expanded=true]')
  await panel.getByRole('tab', { name: 'Type' }).click()
  await panel.getByRole('button', { name: 'Volume-high-low-close', exact: true }).click()
  await expect(panel.getByRole('alert')).toContainText('arrange the data on your sheet in this order: volume traded, high price, low price, closing price')
  // Hiding Open makes it fit.
  await panel.getByRole('tab', { name: 'Data' }).click()
  await panel.locator('.sc-series__item').filter({ has: page.getByLabel('Colour of Open') }).getByRole('checkbox', { name: 'Show' }).uncheck()
  await expect.poll(() => specs(page)).toEqual([{ type: 'stock', subtype: 'vhlc', series: { 1: { hidden: true } } }])
  await panel.getByRole('tab', { name: 'Type' }).click()
  await expect(panel.getByRole('alert')).toHaveCount(0)
  await panel.getByLabel('Volume axis').selectOption('panel')

  // Export to .xlsx and open the file: the same subtype comes back.
  await page.getByRole('button', { name: 'Export ▾' }).click()
  const downloadPromise = page.waitForEvent('download')
  await page.getByRole('menuitem', { name: 'Excel workbook (.xlsx)' }).click()
  const path = testInfo.outputPath('stock.xlsx')
  await (await downloadPromise).saveAs(path)
  page.once('dialog', (d) => void d.accept())
  const chooser = page.waitForEvent('filechooser')
  await page.getByRole('button', { name: 'Open', exact: true }).click()
  await (await chooser).setFiles(path)
  await expect(page.locator('.app-bar__name')).toHaveText(/stock/)
  await expect.poll(() => specs(page)).toEqual([{ type: 'stock', subtype: 'vhlc', series: { 1: { hidden: true } } }])
  await expect(page.locator('.sc-chart').first().locator('.sc-chart__plot canvas, .sc-chart__plot svg').first()).toBeVisible()
})
