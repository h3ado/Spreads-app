import { readFileSync } from 'node:fs'
import type { Page } from '@playwright/test'
import JSZip from 'jszip'
import { PDFDocument } from 'pdf-lib'
import { expect, ribbonMenu, select, setValues, test } from '../fixtures'

/**
 * Presentation output (src/present): the Millions preset, Copy as › Table for
 * PowerPoint/Word (clipboard HTML with the formatted values), Export › PowerPoint and
 * Word of the selection (zip parts), and a notebook board pack PDF (cover + contents).
 */

const display = (page: Page, ref: string) => page.evaluate((r) => (window.__sheet!.getActiveWorkbook()!.getActiveSheet().getRange(r) as unknown as { getDisplayValue(): string }).getDisplayValue(), ref)

async function download(page: Page, start: () => Promise<void>, testInfo: { outputPath(name: string): string }, name: string): Promise<{ file: string; bytes: Buffer }> {
  const pending = page.waitForEvent('download')
  await start()
  const done = await pending
  const path = testInfo.outputPath(name)
  await done.saveAs(path)
  return { file: done.suggestedFilename(), bytes: readFileSync(path) }
}

test('present: Millions preset, copy as table for PowerPoint/Word, export selection to .pptx and .docx', async ({ app: page, context }, testInfo) => {
  await context.grantPermissions(['clipboard-read', 'clipboard-write'])
  await setValues(page, 'A1', [['Line', 'FY25'], ['Revenue', 1234567], ['<b>Costs</b>', -345678]])
  await select(page, 'B2:B3')
  await ribbonMenu(page, 'Finance', 'finance.menu.format-presets', /Millions \(1\.2M\)/)
  await expect.poll(() => display(page, 'B2')).toMatch(/^1\.2M\s*$/)
  expect((await display(page, 'B3')).trim()).toBe('(0.3M)')

  // Copy as › Table for PowerPoint/Word: HTML with the formatted values, plain text, a picture.
  await select(page, 'A1:B3')
  await ribbonMenu(page, 'Start', 'file-formats.ribbon.copy-as', 'Table for PowerPoint/Word')
  await expect(page.getByText(/Copied as a table for PowerPoint or Word/)).toBeVisible()
  const clip = await page.evaluate(async () => {
    const [item] = await navigator.clipboard.read()
    const get = async (type: string) => (item.types.includes(type) ? await (await item.getType(type)).text() : null)
    return { types: item.types, html: await get('text/html'), text: await get('text/plain') }
  })
  expect(clip.types).toEqual(expect.arrayContaining(['text/html', 'text/plain']))
  expect(clip.html).toContain('1.2M')
  expect(clip.html).toContain('(0.3M)')
  expect(clip.html).toContain('&lt;b&gt;Costs&lt;/b&gt;')
  expect(clip.html).not.toMatch(/<b>Costs/)
  expect(clip.text).toContain('Revenue\t1.2M')

  // Export › PowerPoint (.pptx)…: the selection as a native table.
  await page.getByRole('button', { name: /^Export/ }).click()
  // Label in name (WCAG 2.5.3): each item is named by its visible text; the description is extra.
  const pptxItem = page.getByRole('menuitem', { name: 'PowerPoint (.pptx)…', exact: true })
  await expect(pptxItem).toHaveAccessibleName('PowerPoint (.pptx)…')
  await expect(pptxItem).toHaveAccessibleDescription('The selection as a native table, a chart or a notebook as 16:9 slides')
  await expect(pptxItem).toHaveAttribute('aria-label', 'PowerPoint (.pptx)…')
  const items = await page.locator('.app-bar__popup [role=menuitem]').evaluateAll((els) => els.map((el) => ({ text: (el.textContent ?? '').trim(), label: el.getAttribute('aria-label') })))
  expect(items.length).toBeGreaterThan(8)
  for (const item of items) expect(item.label).toBe(item.text)
  await pptxItem.click()
  const pptxDialog = page.getByRole('dialog', { name: 'Export to PowerPoint (.pptx)' })
  await expect(pptxDialog.getByRole('radio', { name: /Selected cells \(.+!A1:B3\)/ })).toBeChecked()
  const pptx = await download(page, () => pptxDialog.getByRole('button', { name: 'Export' }).click(), testInfo, 'out.pptx')
  expect(pptx.file).toMatch(/\.pptx$/)
  const pz = await JSZip.loadAsync(pptx.bytes)
  for (const part of ['[Content_Types].xml', 'ppt/presentation.xml', 'ppt/slideMasters/slideMaster1.xml', 'ppt/slideLayouts/slideLayout1.xml', 'ppt/theme/theme1.xml', 'ppt/slides/slide1.xml']) expect(pz.file(part), part).toBeTruthy()
  const slide = await pz.file('ppt/slides/slide1.xml')!.async('string')
  expect(slide).toContain('<a:tbl>')
  expect(slide).toMatch(/<a:t>1\.2M\s*<\/a:t>/)
  expect(slide).toContain('&lt;b&gt;Costs&lt;/b&gt;')
  await expect(pptxDialog).toBeHidden()

  // Export › Word (.docx)….
  await page.getByRole('button', { name: /^Export/ }).click()
  await page.getByRole('menuitem', { name: 'Word (.docx)…' }).click()
  const docxDialog = page.getByRole('dialog', { name: 'Export to Word (.docx)' })
  const docx = await download(page, () => docxDialog.getByRole('button', { name: 'Export' }).click(), testInfo, 'out.docx')
  expect(docx.file).toMatch(/\.docx$/)
  const dz = await JSZip.loadAsync(docx.bytes)
  for (const part of ['[Content_Types].xml', 'word/document.xml', 'word/styles.xml', 'word/footer1.xml']) expect(dz.file(part), part).toBeTruthy()
  const document = await dz.file('word/document.xml')!.async('string')
  expect(document).toContain('<w:tbl>')
  expect(document).toContain('>(0.3M)</w:t>')
})

test('present: notebook board pack PDF has a cover, contents and the sections', async ({ app: page }, testInfo) => {
  await setValues(page, 'A1', [['Region', 'Sales'], ['East', 1200], ['West', 980]])
  await page.evaluate(() => {
    const nb = (window as unknown as { __notebook: { create(title: string, blocks: unknown[]): string; open(id: string): void } }).__notebook
    const id = nb.create('Quarterly pack', [
      { id: 'a', type: 'text', text: '# Results\n\nSales were good.' },
      { id: 'b', type: 'range', ref: 'A1:B3', title: 'Sales', maxRows: 25 },
      { id: 'c', type: 'text', text: '# Outlook\n\nSteady.' },
    ])
    nb.open(id)
  })
  await expect(page.getByRole('region', { name: /^Notebook/ })).toBeVisible()
  await page.getByRole('button', { name: 'Export notebook ▾' }).click()
  await page.getByRole('menuitem', { name: 'Board pack (PDF)…' }).click()
  const dialog = page.getByRole('dialog', { name: 'Board pack (PDF)' })
  await expect(dialog.getByLabel('Title', { exact: true })).toHaveValue('Quarterly pack')
  await dialog.getByLabel('Company name').fill('Acme Ltd')
  const pdf = await download(page, () => dialog.getByRole('button', { name: 'Export' }).click(), testInfo, 'pack.pdf')
  expect(pdf.file).toBe('Quarterly pack.pdf')
  const doc = await PDFDocument.load(pdf.bytes)
  // Cover, contents, Results, Outlook.
  expect(doc.getPageCount()).toBe(4)
  expect(doc.getTitle()).toBe('Quarterly pack')
})
