import AxeBuilder from '@axe-core/playwright'
import { mkdirSync } from 'node:fs'
import { join } from 'node:path'
import type { Page } from '@playwright/test'
import { expect, ribbon, select, setValues, test, undo } from '../fixtures'

/** Screenshots for the report go here when CHART_STYLE_SHOTS is set. */
const SHOTS = process.env.CHART_STYLE_SHOTS
if (SHOTS) mkdirSync(SHOTS, { recursive: true })
const shot = async (locator: ReturnType<Page['locator']>, name: string) => {
  if (!SHOTS) return
  // Let the chart's entry animation finish.
  await locator.page().waitForTimeout(800)
  await locator.screenshot({ path: join(SHOTS, name) })
}

interface Spec { id: string; type: string; style?: { id: string; followApp: boolean; values: { palette: string[]; background: string } } }

async function specs(page: Page): Promise<Spec[]> {
  return page.evaluate(() => {
    const charts = (window as unknown as { __charts?: { charts(unitId: string): Array<{ spec: unknown }> } }).__charts
    if (!charts) return []
    return charts.charts(window.__sheet!.getActiveWorkbook()!.getId()).map((c) => c.spec) as never
  })
}

async function rendered(page: Page, id: string): Promise<{ backgroundColor?: string; series?: Array<{ itemStyle?: { color?: string } }> } | null> {
  return page.evaluate((chartId) => ((window as unknown as { __charts?: { renderedOption(id: string): unknown } }).__charts?.renderedOption(chartId) ?? null) as never, id)
}

async function insertChart(page: Page, count: number): Promise<string> {
  await select(page, 'A1:C5')
  await ribbon(page, 'Insert', 'xl.chart.column')
  await page.getByRole('menuitem', { name: 'Clustered Column', exact: true }).click()
  await expect.poll(async () => (await specs(page)).length).toBe(count)
  return (await specs(page))[count - 1].id
}

async function openStyleTab(page: Page) {
  await page.getByRole('tab', { name: 'Style' }).click()
  await expect(page.getByRole('group', { name: 'Built-in chart styles' })).toBeVisible()
}

const builtIn = (page: Page, name: string) => page.getByRole('group', { name: 'Built-in chart styles' }).getByRole('button', { name, exact: true })
const mine = (page: Page, name: string) => page.getByRole('group', { name: 'My chart styles' }).getByRole('button', { name, exact: true })

test.beforeEach(async ({ app: page }) => {
  await setValues(page, 'A1', [['Month', 'Revenue', 'Cost'], ['Jan', 120, 80], ['Feb', 150, 90], ['Mar', 170, 95], ['Apr', 160, 100]])
})

test('Terminal style turns the chart black', async ({ app: page }) => {
  const id = await insertChart(page, 1)
  await openStyleTab(page)
  await shot(page.locator('.sc-editor__section').first(), 'gallery.png')
  await builtIn(page, 'Terminal').click()
  await expect.poll(async () => (await specs(page))[0].style?.id).toBe('terminal')
  await expect.poll(async () => (await rendered(page, id))?.backgroundColor).toBe('#000000')
  await expect(builtIn(page, 'Terminal')).toHaveAttribute('aria-pressed', 'true')
  await page.mouse.move(5, 5)
  await shot(page.locator('.sc-chart').first(), 'chart-terminal.png')
})

test('make a style, edit a colour, apply it elsewhere, make it the default, export and import it', async ({ app: page }) => {
  const first = await insertChart(page, 1)
  await openStyleTab(page)
  await page.getByRole('button', { name: 'Save as style…' }).click()
  // An in-page name box (askText): the desktop app has no window.prompt.
  const ask = page.getByRole('dialog', { name: 'Save as style' })
  await ask.getByRole('textbox', { name: 'Style name' }).fill('Brand')
  await ask.getByRole('button', { name: 'Save' }).click()
  await expect(mine(page, 'Brand')).toBeVisible()
  await expect(mine(page, 'Brand')).toHaveAttribute('aria-pressed', 'true')

  // Edit a palette colour in the style editor.
  await page.getByRole('button', { name: 'Edit style…' }).click()
  const editor = page.getByRole('dialog', { name: 'Edit chart style' })
  await expect(editor).toBeVisible()
  await editor.getByLabel('Palette colour 1', { exact: true }).fill('#ff00aa')
  await editor.getByLabel('Background', { exact: true }).fill('#fff4e0')
  await page.waitForTimeout(500)
  await shot(editor, 'style-editor.png')
  await editor.getByRole('button', { name: 'Save style' }).click()
  await expect(editor).toBeHidden()
  await expect.poll(async () => (await specs(page))[0].style?.values.palette[0]).toBe('#ff00aa')

  // A second chart takes it from My styles.
  const second = await insertChart(page, 2)
  await openStyleTab(page)
  await mine(page, 'Brand').click()
  await expect.poll(async () => (await specs(page)).find((s) => s.id === second)?.style?.values.palette[0]).toBe('#ff00aa')
  await expect.poll(async () => (await rendered(page, second))?.series?.[0]?.itemStyle?.color).toBe('#ff00aa')
  await expect.poll(async () => (await rendered(page, second))?.backgroundColor).toBe('#fff4e0')
  await page.mouse.move(5, 5)
  await shot(page.locator('.sc-chart').nth(1), 'chart-custom.png')
  expect(first).not.toBe(second)

  // Default for new charts.
  await page.getByRole('button', { name: 'Use for new charts' }).click()
  await expect(page.getByRole('button', { name: 'Use for new charts' })).toHaveAttribute('aria-pressed', 'true')
  const third = await insertChart(page, 3)
  const brandId = (await specs(page)).find((s) => s.id === second)!.style!.id
  await expect.poll(async () => (await specs(page)).find((s) => s.id === third)?.style?.id).toBe(brandId)

  // Export, delete, import: the style is back.
  await openStyleTab(page)
  const download = page.waitForEvent('download')
  await page.getByRole('button', { name: 'Export my styles…' }).click()
  const file = await (await download).path()
  page.once('dialog', (d) => void d.accept())
  await page.getByRole('button', { name: 'Delete style' }).click()
  await expect(page.getByRole('group', { name: 'My chart styles' })).toHaveCount(0)
  await page.locator('.sc-editor input[type=file]').setInputFiles(file!)
  await expect(page.locator('.sc-editor').getByRole('status')).toContainText('Imported 1 style')
  await expect(mine(page, 'Brand')).toBeVisible()
  const imported = await page.evaluate(() => JSON.parse(localStorage.getItem('spreadsheet-app.chart-styles') ?? '{}').styles[0].values.palette[0])
  expect(imported).toBe('#ff00aa')
})

test('apply to all charts on the sheet is one undo step', async ({ app: page }) => {
  const a = await insertChart(page, 1)
  const b = await insertChart(page, 2)
  await openStyleTab(page)
  await builtIn(page, 'Ocean').click()
  await expect.poll(async () => (await specs(page)).find((s) => s.id === b)?.style?.id).toBe('ocean')
  await page.getByRole('button', { name: 'Apply to all charts on this sheet' }).click()
  await expect.poll(async () => (await specs(page)).map((s) => s.style?.id)).toEqual(['ocean', 'ocean'])
  await undo(page)
  // One undo takes back the whole "apply to all"; the chart styled by hand keeps Ocean.
  await expect.poll(async () => (await specs(page)).find((s) => s.id === a)?.style?.id).toBe('classic')
  expect((await specs(page)).find((s) => s.id === b)?.style?.id).toBe('ocean')
})

test('chart style submenu on the chart', async ({ app: page }) => {
  await insertChart(page, 1)
  const chart = page.locator('.sc-chart').first()
  await chart.hover()
  await chart.getByRole('button', { name: 'More chart actions' }).click()
  await page.getByRole('menuitem', { name: /Chart style/ }).click()
  await page.getByRole('menu', { name: 'Chart style' }).getByRole('menuitemradio', { name: 'Night' }).click()
  await expect.poll(async () => (await specs(page))[0].style?.id).toBe('night')
})

test('axe: style gallery and style editor', async ({ app: page }) => {
  await insertChart(page, 1)
  await openStyleTab(page)
  const scan = async (selector: string) => {
    const results = await new AxeBuilder({ page }).withTags(['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa']).include(selector).analyze()
    expect(results.violations.map((v) => `${v.id}: ${v.nodes.map((n) => n.target.join(' ')).join(', ')}`)).toEqual([])
  }
  await scan('.sc-editor')
  await page.getByRole('button', { name: 'New style…' }).click()
  await expect(page.getByRole('dialog', { name: 'New chart style' })).toBeVisible()
  await scan('.sc-style-dialog__panel')
  await page.keyboard.press('Escape')
  await expect(page.getByRole('dialog', { name: 'New chart style' })).toBeHidden()
})
