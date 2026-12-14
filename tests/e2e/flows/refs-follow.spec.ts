import type { Page } from '@playwright/test'
import { cellFormula, contextMenu, expect, expectCell, select, setValues, test, typeInCell, undo } from '../fixtures'

/**
 * References follow structure changes (src/refs): a notebook's range block and inline value
 * keep showing the same cells when a row is inserted above them and when the sheet is
 * renamed, and undo puts both back. Then table AutoExpand: typing below a table grows it,
 * its calculated column fills the new row, and "Undo table expansion" shrinks it back.
 */

type NotebookApi = {
  create(title: string, blocks: unknown[]): string
  open(id?: string): void
  close(): void
  notebooks(): Array<{ blocks: Array<{ type: string; ref?: string; text?: string }> }>
}

async function refs(page: Page): Promise<string[]> {
  return page.evaluate(() => (window as unknown as { __notebook: NotebookApi }).__notebook.notebooks()[0].blocks.map((b) => b.ref ?? b.text ?? ''))
}

async function openNotebook(page: Page): Promise<void> {
  await page.locator('[data-notebook-tab]').click()
  await expect(page.getByRole('region', { name: /^Notebook/ })).toBeVisible()
}

async function backToSheet(page: Page): Promise<void> {
  await page.getByRole('button', { name: 'Back to sheet' }).click()
  await expect(page.getByRole('region', { name: /^Notebook/ })).toBeHidden()
}

test('notebook references follow inserted rows and renamed sheets; undo restores both', async ({ app: page }) => {
  await setValues(page, 'A1', [['Region', 'Sales'], ['East', 1200], ['West', 980]])
  await page.evaluate(() => {
    ;(window as unknown as { __notebook: NotebookApi }).__notebook.create('Report', [
      { id: 'blk-range', type: 'range', ref: 'Sheet1!A1:B3', title: '', maxRows: 25 },
      { id: 'blk-text', type: 'text', text: 'East sold {{=Sheet1!B2}}.' },
    ])
  })
  await openNotebook(page)
  const range = page.locator('.nb-block[data-block-type="range"]')
  const text = page.locator('.nb-block[data-block-type="text"]')
  await expect(range.getByRole('cell', { name: 'West' })).toBeVisible()
  await expect(text.locator('.nb-ref')).toHaveText('1200')
  await backToSheet(page)

  // Insert one row above row 1 from the cell menu.
  await select(page, 'A1')
  await contextMenu(page, 'A1')
  await page.locator('button[aria-haspopup=menu]').filter({ hasText: /^Insert$/ }).hover()
  await page.getByText('rows above').locator('xpath=..').click({ position: { x: 12, y: 10 } })
  await expectCell(page, 'B3', 1200)
  await expect.poll(() => refs(page)).toEqual(['Sheet1!A2:B4', 'East sold {{=Sheet1!B3}}.'])
  await openNotebook(page)
  await expect(range.getByRole('cell', { name: 'West' })).toBeVisible()
  await expect(range.getByRole('columnheader', { name: 'Sales' })).toBeVisible()
  await expect(text.locator('.nb-ref')).toHaveText('1200')
  await backToSheet(page)

  // Rename the sheet: the sheet part follows.
  await page.evaluate(() => (window.__sheet!.getActiveWorkbook()!.getActiveSheet() as unknown as { setName(name: string): void }).setName('Sales Data'))
  await expect.poll(() => refs(page)).toEqual(["'Sales Data'!A2:B4", "East sold {{='Sales Data'!B3}}."])
  await openNotebook(page)
  await expect(text.locator('.nb-ref')).toHaveText('1200')
  await backToSheet(page)

  // Undo the rename, then the insert: the references come back with the sheet.
  await undo(page)
  await expect.poll(() => refs(page)).toEqual(['Sheet1!A2:B4', 'East sold {{=Sheet1!B3}}.'])
  await undo(page)
  await expect.poll(() => refs(page)).toEqual(['Sheet1!A1:B3', 'East sold {{=Sheet1!B2}}.'])
  await expectCell(page, 'B2', 1200)
  await openNotebook(page)
  await expect(text.locator('.nb-ref')).toHaveText('1200')
  await expect(range.getByRole('cell', { name: 'East' })).toBeVisible()
})

test('a notebook block on a deleted sheet shows #REF! with Pick range…', async ({ app: page }) => {
  type Book = { insertSheet(name: string): { getRange(a1: string): { setValues(v: unknown[][]): void } }; deleteSheet(sheet: unknown): void; getSheetByName(name: string): unknown }
  await page.evaluate(() => {
    const wb = window.__sheet!.getActiveWorkbook()! as unknown as Book
    const data = wb.insertSheet('Data')
    data.getRange('A1:B2').setValues([['k', 'v'], ['a', 1]])
    ;(window as unknown as { __notebook: NotebookApi }).__notebook.create('Report', [{ id: 'blk-range', type: 'range', ref: 'Data!A1:B2', title: '', maxRows: 25 }])
  })
  await page.evaluate(() => {
    const wb = window.__sheet!.getActiveWorkbook()! as unknown as Book
    wb.deleteSheet(wb.getSheetByName('Data'))
  })
  await expect.poll(() => refs(page)).toEqual(['#REF!'])
  await openNotebook(page)
  const lost = page.locator('[data-ref-lost]')
  await expect(lost).toContainText('#REF!')
  await expect(lost.getByRole('button', { name: 'Pick range…' })).toBeVisible()
  // Pick range…: the page steps aside; select cells on the sheet and use them.
  await setValues(page, 'A1', [['x']])
  await lost.getByRole('button', { name: 'Pick range…' }).click()
  await select(page, 'A1')
  await page.getByRole('button', { name: 'Use selection' }).click()
  await expect.poll(() => refs(page)).toEqual(['Sheet1!A1'])
  await expect(page.locator('[data-ref-lost]')).toHaveCount(0)
})

test('typing below a table grows it, fills the calculated column, and Undo table expansion shrinks it back', async ({ app: page }) => {
  await setValues(page, 'A1', [['Item', 'Qty', 'Price', 'Total'], ['Pens', 3, 1.5, null], ['Paper', 2, 4.25, null]])
  await page.evaluate(async () => {
    const api = window.__sheet as unknown as { executeCommand(id: string, params: unknown): Promise<boolean>; getActiveWorkbook(): { getId(): string; getActiveSheet(): { getSheetId(): string } } }
    const workbook = api.getActiveWorkbook()
    await api.executeCommand('sheet.command.add-table', { unitId: workbook.getId(), subUnitId: workbook.getActiveSheet().getSheetId(), range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 3 } })
  })
  const tableRange = () => page.evaluate(() => (window as unknown as { __tables: { layout(): { tables: Array<{ range: { endRow: number; endColumn: number } }> } } }).__tables.layout().tables[0]?.range ?? null)
  await expect.poll(tableRange).toMatchObject({ endRow: 2, endColumn: 3 })
  await typeInCell(page, 'D2', '=[@Qty]*[@Price]')
  await expectCell(page, 'D3', 8.5)

  // A new item typed right below the table: the table takes the row, Total fills in.
  await typeInCell(page, 'A4', 'Ink')
  await expect.poll(tableRange).toMatchObject({ endRow: 3 })
  await expect.poll(() => cellFormula(page, 'D4')).toBe('=[@Qty]*[@Price]')
  await typeInCell(page, 'B4', '2')
  await typeInCell(page, 'C4', '12')
  await expectCell(page, 'D4', 24)

  // The AutoCorrect button sits by the typed cell... after the next typed cell it is gone, so type again below.
  await typeInCell(page, 'A5', 'Tape')
  await expect.poll(tableRange).toMatchObject({ endRow: 4 })
  const button = page.getByRole('button', { name: 'AutoCorrect options' })
  await expect(button).toBeVisible()
  await button.click()
  await page.getByRole('menuitem', { name: 'Undo table expansion' }).click()
  await expect.poll(tableRange).toMatchObject({ endRow: 3 })
  await expectCell(page, 'A5', 'Tape')
  await expect.poll(() => cellFormula(page, 'D5')).toBe('')
  await expect(button).toBeHidden()

  // Ctrl+Z brings the expansion back (Undo table expansion was one undo step).
  await undo(page)
  await expect.poll(tableRange).toMatchObject({ endRow: 4 })
})
