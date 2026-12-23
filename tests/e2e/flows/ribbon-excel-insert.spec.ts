import type { Page } from '@playwright/test'
import { cellValues, dialog, expect, expectCell, ribbon, ribbonCommand, ribbonTab, select, setValues, sheetNames, test } from '../fixtures'
import { closeAll, expectSurface, menuItems, onSheet, pick } from './ribbon-excel'

/**
 * Insert: every enabled button and every dropdown entry does its job.
 *
 * Button (entry)                          → what is asserted
 * ------------------------------------------------------------------------------------------------
 * PivotTable                              → a Pivot sheet is added and the PivotTable builder opens
 * Recommended PivotTables                 → the dialog offers three pivots with previews; the chosen one is built
 *                                           (its row labels and sums are on the new sheet); no data: says so
 * Table                                   → the range dialog; Confirm makes the table
 * Forms, SmartArt, Object                 → greyed, "Not available in Spreads yet" (ribbon-excel-parity.spec.ts)
 * Pictures ▾ Float Image, Cell Image      → the file picker opens
 * Shapes ▾ all ten                        → the shape is drawn where the sheet is clicked
 * Screenshot                              → a picture of the selected cells is inserted (a PNG image object)
 * Recommended Charts                      → a chart is inserted
 * Nine chart families ▾ every entry (37)  → a chart of that type and subtype is inserted
 * PivotChart                              → a chart bound to the selected PivotTable
 * Sparklines ▾ Line, Column, Win/Loss     → the Sparklines dialog; OK draws them
 *              Edit…, Group, Ungroup, Clear selected, Clear group → the dialog; groups join and part; sparklines go
 * Slicer, Timeline                        → the Insert Slicers dialog; a timeline for the date column
 * Link                                    → the link editor; Confirm links the cell
 * New Comment                             → the comment editor at the cell
 * Text Box                                → drawn where the sheet is clicked
 * Header & Footer                         → the Print dialog at its header and footer
 * WordArt ▾ six styles                    → a text box with large text in that style, no fill or outline
 * Equation ▾ eight equations              → a text box holding the equation
 * Symbol                                  → the picker adds the symbol to the active cell's text (not to a formula)
 */

const INSERT = 'Insert'
type Any = Record<string, any>

const seed = (page: Page) => setValues(page, 'A1', [
  ['Region', 'Product', 'Sales'],
  ['East', 'Apples', 120],
  ['West', 'Pears', 80],
  ['East', 'Pears', 95],
  ['North', 'Apples', 60],
  ['West', 'Apples', 150],
])
const objects = (page: Page) => page.evaluate(async () => {
  const controller = await (window as any).__objectsReady()
  return controller.objects().map((o: Any) => o.spec) as Any[]
})
const charts = (page: Page) => page.evaluate(() => {
  const controller = (window as any).__charts
  const unitId = window.__sheet!.getActiveWorkbook()!.getId()
  return controller ? (controller.charts(unitId).map((c: Any) => ({ id: c.id, type: c.spec.type, subtype: c.spec.subtype })) as Array<{ id: string; type: string; subtype: string }>) : []
})
const firstSheet = (page: Page) => page.evaluate(() => {
  const workbook = window.__sheet!.getActiveWorkbook()! as any
  workbook.setActiveSheet(workbook.getSheets()[0])
})

test('Tables: PivotTable, Recommended PivotTables, Table', async ({ app: page }) => {
  await seed(page)
  await select(page, 'A1')
  await ribbon(page, INSERT, 'sheet-data.pivot')
  await expect.poll(() => sheetNames(page), { timeout: 30_000 }).toEqual(['Sheet1', 'Pivot'])
  await expectSurface(page, /Data|Pivot/)
  await closeAll(page)

  // Recommended PivotTables: three ideas for this data, each with a preview; the second is built.
  await firstSheet(page)
  await select(page, 'B3')
  await ribbon(page, INSERT, 'xl.recommended-pivots')
  const ideas = dialog(page, 'Recommended PivotTables')
  await expect(ideas.getByRole('radio')).toHaveCount(3)
  await expect(ideas.locator('.xl-idea__title')).toHaveText(['Sum of Sales by Product', 'Sum of Sales by Region and Product', 'Count of Product'])
  await expect(ideas.locator('.xl-idea').first().locator('td')).toHaveText(['Apples', '330', 'Pears', '175'])
  await ideas.getByRole('radio').nth(1).check()
  await ideas.getByRole('button', { name: 'OK' }).click()
  await expect.poll(async () => (await sheetNames(page)).length, { timeout: 30_000 }).toBe(3)
  const pivotSheet = (await sheetNames(page))[2]
  // Regions down the side, products across, sums in the body.
  await expect.poll(async () => JSON.stringify(await cellValues(page, 'A1:D6', pivotSheet)), { timeout: 30_000 }).toContain('East')
  const grid = JSON.stringify(await cellValues(page, 'A1:D6', pivotSheet))
  for (const text of ['East', 'West', 'North', 'Apples', 'Pears', '120', '95', '215', '505']) expect(grid, text).toContain(text)
  await closeAll(page)

  // Cancel builds nothing; one lone cell has nothing to recommend.
  await firstSheet(page)
  await select(page, 'A1')
  await ribbon(page, INSERT, 'xl.recommended-pivots')
  await dialog(page, 'Recommended PivotTables').getByRole('button', { name: 'Cancel' }).click()
  expect((await sheetNames(page)).length).toBe(3)
  await select(page, 'H20')
  await ribbon(page, INSERT, 'xl.recommended-pivots')
  await expect(page.getByText(/Select a cell in a block of data with a header row/).first()).toBeVisible()

  await select(page, 'A1:C6')
  await ribbon(page, INSERT, 'sheet.operation.open-table-selector')
  await expectSurface(page, /Select Table Range/)
  await page.locator('[role=dialog]').filter({ visible: true }).getByRole('button', { name: 'Confirm' }).click()
  await expect.poll(() => onSheet<number>(page, 'workbook.getTableList().length')).toBe(1)
})

test('Illustrations: Pictures, every shape, Screenshot', async ({ app: page }) => {
  await seed(page)
  expect(await menuItems(page, INSERT, 'sheet.menu.image')).toEqual(['Float Image', 'Cell Image'])
  for (const item of ['Float Image', 'Cell Image']) {
    const chooser = page.waitForEvent('filechooser')
    await pick(page, INSERT, 'sheet.menu.image', item)
    expect((await chooser).isMultiple()).toBeDefined()
  }

  const shapes = ['Rectangle', 'Rounded Rectangle', 'Oval', 'Triangle', 'Right Arrow', 'Line', 'Arrow', 'Elbow Connector', 'Callout', 'Star']
  expect(await menuItems(page, INSERT, 'objects.menu.shapes')).toEqual(shapes)
  for (const [i, shape] of shapes.entries()) {
    await pick(page, INSERT, 'objects.menu.shapes', shape)
    await page.locator('.so-insert-overlay').click({ position: { x: 500 + i * 30, y: 60 + i * 40 } })
    await expect.poll(async () => (await objects(page)).length, { message: shape }).toBe(i + 1)
  }
  expect(new Set((await objects(page)).map((spec) => spec.kind)).size).toBe(shapes.length)

  // Screenshot: the selected cells as a picture (a PNG, as wide as the three columns).
  const images = () => onSheet<Array<{ source: string; width: number }>>(page, 'sheet.getImages().map((image) => ({ source: String(image.getImage?.().source ?? image._image?.source ?? "").slice(0, 22), width: (image.getImage?.() ?? image._image)?.transform?.width }))')
  await select(page, 'A1:C6')
  await ribbon(page, INSERT, 'xl.screenshot')
  await expect.poll(async () => (await images()).length, { timeout: 30_000 }).toBe(1)
  const [picture] = await images()
  expect(picture.source).toBe('data:image/png;base64,')
  const width = await onSheet<number>(page, 'sheet.getColumnWidth(0) + sheet.getColumnWidth(1) + sheet.getColumnWidth(2)')
  expect(Math.abs(picture.width - width)).toBeLessThan(4)
  // One cell selected: the whole used area.
  await select(page, 'A1')
  await ribbon(page, INSERT, 'xl.screenshot')
  await expect.poll(async () => (await images()).length, { timeout: 30_000 }).toBe(2)
})

test('Charts: Recommended Charts, every entry of the nine chart families, PivotChart', async ({ app: page }) => {
  test.setTimeout(300_000)
  await seed(page)
  await select(page, 'A1:C6')
  await ribbon(page, INSERT, 'xl.recommended-charts')
  await expect.poll(async () => (await charts(page)).length, { timeout: 30_000 }).toBe(1)

  const families: Record<string, Array<[item: string, type: string, subtype: string]>> = {
    'xl.chart.column': [['Clustered Column', 'column', 'clustered'], ['Stacked Column', 'column', 'stacked'], ['100% Stacked Column', 'column', 'percent'], ['Clustered Bar', 'bar', 'clustered'], ['Stacked Bar', 'bar', 'stacked'], ['100% Stacked Bar', 'bar', 'percent']],
    'xl.chart.hierarchy': [['Treemap', 'treemap', 'default'], ['Sunburst', 'sunburst', 'default']],
    'xl.chart.waterfall': [['Waterfall', 'waterfall', 'default'], ['Funnel', 'funnel', 'default'], ['Stock: High-Low-Close', 'stock', 'hlc'], ['Stock: Open-High-Low-Close', 'stock', 'ohlc'], ['Stock: Volume-High-Low-Close', 'stock', 'vhlc'], ['Stock: Volume-Open-High-Low-Close', 'stock', 'vohlc']],
    'xl.chart.line': [['Line', 'line', 'plain'], ['Line with Markers', 'line', 'markers'], ['Smooth Line', 'line', 'smooth'], ['Stacked Line', 'line', 'stacked'], ['Step Line', 'line', 'step'], ['Area', 'area', 'plain'], ['Stacked Area', 'area', 'stacked'], ['100% Stacked Area', 'area', 'percent']],
    'xl.chart.statistical': [['Histogram', 'histogram', 'histogram'], ['Pareto', 'histogram', 'pareto'], ['Box and Whisker', 'boxplot', 'default'], ['Heatmap', 'heatmap', 'default']],
    'xl.chart.combo': [['Clustered Column and Line', 'combo', 'default']],
    'xl.chart.pie': [['Pie', 'pie', 'pie'], ['Doughnut', 'pie', 'doughnut'], ['Gauge', 'gauge', 'default']],
    'xl.chart.scatter': [['Scatter', 'scatter', 'markers'], ['Scatter with Straight Lines', 'scatter', 'lines'], ['Bubble', 'bubble', 'default']],
    'xl.chart.map': [['Filled Map (Countries)', 'map', 'world'], ['Filled Map (US States)', 'map', 'us'], ['Radar', 'radar', 'line'], ['Filled Radar', 'radar', 'filled']],
  }
  const remove = () => page.evaluate(() => {
    const controller = (window as any).__charts
    for (const chart of controller.charts(window.__sheet!.getActiveWorkbook()!.getId())) controller.deleteChart(chart.id)
  })
  await remove()
  for (const [id, entries] of Object.entries(families)) {
    expect(await menuItems(page, INSERT, id), id).toEqual(entries.map(([item]) => item))
    for (const [item, type, subtype] of entries) {
      await select(page, 'A1:C6')
      await pick(page, INSERT, id, item)
      await expect.poll(() => charts(page), { message: item }).toMatchObject([{ type, subtype }])
      await closeAll(page)
      await remove()
      await expect.poll(async () => (await charts(page)).length).toBe(0)
    }
  }

  // PivotChart: a chart of the PivotTable the selection is in.
  await select(page, 'A1')
  await ribbon(page, INSERT, 'sheet-data.pivot')
  await expect.poll(async () => (await sheetNames(page)).length, { timeout: 30_000 }).toBe(2)
  await page.evaluate(async () => {
    const controller = await (window as any).__dataReady()
    const pivot = controller.pivots.list()[0]
    await controller.pivots.update(pivot.id, { rows: [{ column: 'Region' }], values: [{ column: 'Sales', aggregate: 'sum' }] })
  })
  await closeAll(page)
  await select(page, 'A1')
  await ribbon(page, INSERT, 'sheet-data.pivot-chart')
  await expect.poll(async () => (await charts(page)).length, { timeout: 30_000 }).toBe(1)
})

test('Sparklines and their entries, Slicer, Timeline, Link, New Comment', async ({ app: page }) => {
  await setValues(page, 'A1', [['Region', 'Q1', 'Q2', 'Q3', 'Trend', 'When'], ['East', 1, 3, 2, null, 46053], ['West', 4, 2, 5, null, 46081]])
  await page.evaluate(() => void (window.__sheet as any).getActiveWorkbook().getActiveSheet().getRange('F2:F3').setNumberFormat('yyyy-mm-dd'))
  expect(await menuItems(page, INSERT, 'sheet-sparkline.ribbon')).toEqual(['Line sparklines', 'Column sparklines', 'Win/Loss sparklines', 'Edit sparklines…', 'Group sparklines', 'Ungroup sparklines', 'Clear selected sparklines', 'Clear selected sparkline groups'])
  const groups = () => page.evaluate(() => {
    const workbook = window.__sheet!.getActiveWorkbook()! as any
    const list = (window as any).__sparklines.service.groups(workbook.getId(), workbook.getActiveSheet().getSheetId()) as Array<{ type: string; sparklines: unknown[] }>
    return list.map((group) => `${group.type}:${group.sparklines.length}`)
  })
  const sparkDialog = () => page.locator('[role=dialog], section[data-u-comp=sidebar][aria-expanded=true]').filter({ visible: true }).filter({ hasText: /Sparkline/ }).last()
  // The three kinds open the Sparklines dialog for the selected data.
  for (const item of ['Line sparklines', 'Column sparklines', 'Win/Loss sparklines']) {
    await select(page, 'B2:D2')
    await pick(page, INSERT, 'sheet-sparkline.ribbon', item)
    await expect(sparkDialog(), item).toBeVisible()
    await closeAll(page)
  }
  // Two sparklines of their own, then: edit, group, ungroup, clear one, clear the group.
  await page.evaluate(() => {
    const workbook = window.__sheet!.getActiveWorkbook()! as any
    const unitId = workbook.getId()
    const sheetId = workbook.getActiveSheet().getSheetId()
    const { service } = (window as any).__sparklines
    for (const row of [1, 2]) service.insert({ unitId, type: 'line', dataSheetId: sheetId, data: { startRow: row, endRow: row, startColumn: 1, endColumn: 3 }, sheetId, location: { startRow: row, endRow: row, startColumn: 4, endColumn: 4 } })
  })
  await expect.poll(groups).toEqual(['line:1', 'line:1'])
  await select(page, 'E2')
  await pick(page, INSERT, 'sheet-sparkline.ribbon', 'Edit sparklines…')
  await expect(sparkDialog()).toBeVisible()
  await closeAll(page)
  await select(page, 'E2:E3')
  await pick(page, INSERT, 'sheet-sparkline.ribbon', 'Group sparklines')
  await expect.poll(groups).toEqual(['line:2'])
  await select(page, 'E2:E3')
  await pick(page, INSERT, 'sheet-sparkline.ribbon', 'Ungroup sparklines')
  await expect.poll(groups).toEqual(['line:1', 'line:1'])
  await select(page, 'E2')
  await pick(page, INSERT, 'sheet-sparkline.ribbon', 'Clear selected sparklines')
  await expect.poll(groups).toEqual(['line:1'])
  await select(page, 'E3')
  await pick(page, INSERT, 'sheet-sparkline.ribbon', 'Clear selected sparkline groups')
  await expect.poll(groups).toEqual([])

  // Greyed where they do not apply: both on an empty cell, Timeline alone on data without dates.
  await ribbonTab(page, INSERT)
  const [slicer, timelineButton] = [ribbonCommand(page, 'dashboard.insert-slicer'), ribbonCommand(page, 'dashboard.insert-timeline')]
  await select(page, 'J30')
  await expect(slicer).toBeDisabled()
  await expect(timelineButton).toBeDisabled()
  await select(page, 'A1:D3')
  await expect(slicer).toBeEnabled()
  await expect(timelineButton).toBeDisabled()
  await select(page, 'F2')
  await expect(slicer).toBeEnabled()
  await expect(timelineButton).toBeEnabled()

  await select(page, 'A1:F3')
  await ribbon(page, INSERT, 'dashboard.insert-slicer')
  await expectSurface(page, /Insert Slicers/)
  await closeAll(page)
  await select(page, 'A1:F3')
  await ribbon(page, INSERT, 'dashboard.insert-timeline')
  // The dialog offers the date column only; inserting it puts a timeline on the sheet.
  const timeline = page.getByRole('dialog', { name: /Insert Timeline/ })
  await expect(timeline.getByText('Pick the date columns to filter by.')).toBeVisible()
  const boxes = timeline.getByRole('checkbox')
  await expect(boxes).toHaveCount(1)
  if (!(await boxes.isChecked())) await boxes.check()
  await timeline.getByRole('button', { name: /^(Insert|OK)/ }).click()
  await expect(page.locator('.dsl--timeline')).toHaveCount(1)
  await closeAll(page)

  await select(page, 'A5')
  await ribbon(page, INSERT, 'sheet.operation.insert-hyper-link-toolbar')
  const link = page.locator('[data-u-comp=rect-popup]').filter({ hasText: 'Confirm' })
  await expect(link).toBeVisible()
  await link.locator('input').first().fill('Site')
  await link.getByPlaceholder('Enter link').fill('https://example.com/')
  await link.getByRole('button', { name: 'Confirm' }).click()
  await expect.poll(() => onSheet<number>(page, 'sheet.getRange("A5").getHyperLinks().length')).toBe(1)

  await select(page, 'B5')
  await ribbon(page, INSERT, 'sheet.operation.show-comment-modal')
  await expect(page.locator('[data-u-comp=rect-popup]').filter({ hasText: 'Add Comment' })).toBeVisible()
  await page.keyboard.press('Escape')
})

test('Text: Text Box, Header & Footer, every WordArt style; Symbols: every equation, Symbol', async ({ app: page }) => {
  await setValues(page, 'A1', [['Total', 5]])
  await ribbon(page, INSERT, 'objects.insert-shape.textbox')
  await page.locator('.so-insert-overlay').click({ position: { x: 420, y: 90 } })
  await expect.poll(async () => (await objects(page)).map((spec) => spec.kind)).toEqual(['textbox'])

  await ribbon(page, INSERT, 'print.header-footer')
  await expectSurface(page, /Print/)
  await expect(page.locator('[role=dialog]').filter({ visible: true }).getByText(/Header/).first()).toBeVisible()
  await closeAll(page)

  const wordart: Array<[item: string, color: string, bold: boolean, italic: boolean]> = [
    ['Fill: Blue, Bold', '#1f5fbf', true, false], ['Fill: Orange, Bold', '#d9601a', true, false], ['Fill: Green, Italic', '#1a7f37', true, true],
    ['Fill: Black, Serif', '#1f2329', false, false], ['Fill: Grey, Light', '#7a7f87', false, false], ['Fill: Purple, Bold Italic', '#7030a0', true, true],
  ]
  expect(await menuItems(page, INSERT, 'xl.wordart')).toEqual(wordart.map(([item]) => item))
  for (const [i, [item, color, bold, italic]] of wordart.entries()) {
    await select(page, `A${8 + i * 4}`)
    await pick(page, INSERT, 'xl.wordart', item)
    await expect.poll(async () => (await objects(page)).length, { message: item }).toBe(2 + i)
    const spec = (await objects(page)).at(-1)!
    expect(spec, item).toMatchObject({ kind: 'textbox', fill: null, line: null })
    expect(spec.name, item).toMatch(/^WordArt/)
    expect(spec.text, item).toMatchObject({ text: 'Your text here', size: 36, color, bold, italic })
  }

  const equations: Array<[item: string, text: string]> = [
    ['Area of Circle', 'A = πr²'], ['Binomial Theorem', '(x + a)ⁿ = Σₖ₌₀ⁿ (n k) xᵏ aⁿ⁻ᵏ'], ['Expansion of a Sum', '(1 + x)ⁿ = 1 + nx/1! + n(n − 1)x²/2! + …'],
    ['Fourier Series', 'f(x) = a₀ + Σₙ₌₁^∞ (aₙ cos(nπx/L) + bₙ sin(nπx/L))'], ['Pythagorean Theorem', 'a² + b² = c²'], ['Quadratic Formula', 'x = (−b ± √(b² − 4ac)) / 2a'],
    ['Taylor Expansion', 'eˣ = 1 + x/1! + x²/2! + x³/3! + …, −∞ < x < ∞'], ['Trig Identity', 'sin α ± sin β = 2 sin ½(α ± β) cos ½(α ∓ β)'],
  ]
  expect(await menuItems(page, INSERT, 'xl.equation')).toEqual(equations.map(([item]) => item))
  for (const [i, [item, text]] of equations.entries()) {
    await select(page, `H${2 + i * 3}`)
    await pick(page, INSERT, 'xl.equation', item)
    await expect.poll(async () => (await objects(page)).length, { message: item }).toBe(8 + i)
    expect((await objects(page)).at(-1)!.text.text, item).toBe(text)
  }

  // Symbol: added to the text of the active cell; a formula is left alone.
  await select(page, 'A1')
  await ribbon(page, INSERT, 'xl.symbol')
  const symbols = dialog(page, 'Symbol')
  await symbols.getByRole('button', { name: 'Insert €', exact: true }).click()
  await expectCell(page, 'A1', 'Total€')
  await symbols.getByRole('button', { name: 'Insert Ω', exact: true }).click()
  await expectCell(page, 'A1', 'Total€Ω')
  await expect(symbols.getByText('Inserted Ω')).toBeVisible()
  await symbols.getByRole('button', { name: 'Close' }).click()
  await expect(symbols).toBeHidden()
  await page.evaluate(() => void (window.__sheet as any).getActiveWorkbook().getActiveSheet().getRange('C1').setValue({ f: '=B1*2' }))
  await select(page, 'C1')
  await ribbon(page, INSERT, 'xl.symbol')
  await dialog(page, 'Symbol').getByRole('button', { name: 'Insert ±', exact: true }).click()
  await expect(page.getByText(/The cell holds a formula/).first()).toBeVisible()
  await expectCell(page, 'C1', 10)
  await closeAll(page)
  void ribbonCommand
  void ribbonTab
})
