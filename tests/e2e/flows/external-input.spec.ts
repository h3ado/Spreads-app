import type { Page } from '@playwright/test'
import { cellValue, expect, expectCell, focusGrid, select, setValues, test, undo } from '../fixtures'

/**
 * Text set into the cell editor from outside the page: macOS accessibility setting AXValue on the
 * grid's hidden editor, some dictation, text replacement. The DOM text changes, but there is an
 * `input` event without `data`, or no event at all, so Univer's typing path ignores it.
 * src/a11y/external-input.ts puts that text into the cell through Univer's own commands.
 */

const GRID_EDITOR = '__editor___INTERNAL_EDITOR__DOCS_NORMAL'
const BAR_EDITOR = '__editor___INTERNAL_EDITOR__DOCS_FORMULA_BAR'

/** Sets an editor's DOM text as an outside tool would, with an `input` event carrying no data, or no event. */
async function setFromOutside(page: Page, id: string, text: string, withEvent: boolean): Promise<void> {
  await page.evaluate(({ id, text, withEvent }) => {
    const el = document.getElementById(id)
    if (!el) throw new Error(`no editor ${id}`)
    el.textContent = text
    if (withEvent) el.dispatchEvent(new InputEvent('input', { inputType: 'insertReplacementText', data: null, bubbles: true }))
  }, { id, text, withEvent })
}

function editorVisible(page: Page): Promise<boolean> {
  return page.evaluate(() => {
    const wb = window.__sheet!.getActiveWorkbook() as unknown as { isCellEditing?: () => boolean }
    return wb.isCellEditing?.() ?? false
  })
}

/** The text of the open cell edit (the cell editor's document), via the dev handle `window.__externalInput`. */
function editText(page: Page): Promise<string> {
  return page.evaluate(() => (window as unknown as { __externalInput?: { editText(): string } }).__externalInput?.editText() ?? '')
}

async function commitAndUndo(page: Page, ref: string, expected: unknown, before: unknown = null): Promise<void> {
  await page.keyboard.press('Enter')
  await expectCell(page, ref, expected)
  await undo(page)
  await expectCell(page, ref, before)
}

test.describe('text set from outside the page', () => {
  test('(a) grid editor, not editing, input event without data', async ({ app: page }) => {
    await select(page, 'B2')
    await focusGrid(page)
    await setFromOutside(page, GRID_EDITOR, 'Rate', true)
    await expect.poll(() => editText(page)).toBe('Rate')
    expect(await editorVisible(page)).toBe(true)
    // Univer's model and the hidden DOM agree again.
    expect(await page.evaluate((id) => document.getElementById(id)!.textContent, GRID_EDITOR)).toBe('')
    await commitAndUndo(page, 'B2', 'Rate')
  })

  test('(b) grid editor, not editing, DOM change with no event', async ({ app: page }) => {
    await select(page, 'C3')
    await focusGrid(page)
    await setFromOutside(page, GRID_EDITOR, 'Rate', false)
    await expect.poll(() => editText(page)).toBe('Rate')
    await commitAndUndo(page, 'C3', 'Rate')
  })

  test('(b2) a number set from outside is a number', async ({ app: page }) => {
    await select(page, 'C4')
    await focusGrid(page)
    await setFromOutside(page, GRID_EDITOR, '42', false)
    await expect.poll(() => editText(page)).toBe('42')
    await commitAndUndo(page, 'C4', 42)
  })

  test('(c) grid editor while a cell edit is already open', async ({ app: page }) => {
    await setValues(page, 'D4', [['Old']])
    await select(page, 'D4')
    await focusGrid(page)
    await page.keyboard.type('Ra')
    await expect.poll(() => editText(page)).toBe('Ra')
    // The tool writes the field's whole new value: it replaces the edit.
    await setFromOutside(page, GRID_EDITOR, 'Rate', true)
    await expect.poll(() => editText(page)).toBe('Rate')
    await page.keyboard.press('Enter')
    await expectCell(page, 'D4', 'Rate')
    await undo(page)
    await expectCell(page, 'D4', 'Old')
  })

  test('(c2) open edit, DOM change with no event', async ({ app: page }) => {
    await select(page, 'D6')
    await focusGrid(page)
    await page.keyboard.press('F2')
    await expect.poll(() => editorVisible(page)).toBe(true)
    await setFromOutside(page, GRID_EDITOR, 'Rate', false)
    await expect.poll(() => editText(page)).toBe('Rate')
    await commitAndUndo(page, 'D6', 'Rate')
  })

  test('(d) formula bar editor', async ({ app: page }) => {
    await select(page, 'E5')
    await page.locator('[data-u-comp="formula-bar"] canvas').first().click()
    await expect.poll(() => page.evaluate(() => document.activeElement?.id)).toBe(BAR_EDITOR)
    await setFromOutside(page, BAR_EDITOR, 'Rate', true)
    await expect.poll(() => editText(page)).toBe('Rate')
    await commitAndUndo(page, 'E5', 'Rate')
  })

  test('(d2) formula bar editor, DOM change with no event', async ({ app: page }) => {
    await select(page, 'E6')
    await page.locator('[data-u-comp="formula-bar"] canvas').first().click()
    await expect.poll(() => page.evaluate(() => document.activeElement?.id)).toBe(BAR_EDITOR)
    await setFromOutside(page, BAR_EDITOR, '=1+2', false)
    await expect.poll(() => editText(page)).toBe('=1+2')
    await commitAndUndo(page, 'E6', 3)
  })
})

test.describe('left alone', () => {
  test('normal typing, Tab and Enter', async ({ app: page }) => {
    await select(page, 'A1')
    await focusGrid(page)
    await page.keyboard.type('Month')
    await page.keyboard.press('Tab')
    await page.keyboard.type('12')
    await page.keyboard.press('Enter')
    await expectCell(page, 'A1', 'Month')
    await expectCell(page, 'B1', 12)
  })

  test('insertText with data (dictation that sends data) is typed once', async ({ app: page }) => {
    await select(page, 'A3')
    await focusGrid(page)
    await page.keyboard.insertText('Hello')
    await page.waitForTimeout(150)
    await page.keyboard.press('Enter')
    await expectCell(page, 'A3', 'Hello')
  })

  test('IME composition is typed once', async ({ app: page }) => {
    await select(page, 'A5')
    await focusGrid(page)
    const cdp = await page.context().newCDPSession(page)
    await cdp.send('Input.imeSetComposition', { text: 'ni', selectionStart: 2, selectionEnd: 2 })
    await cdp.send('Input.imeSetComposition', { text: 'nihao', selectionStart: 5, selectionEnd: 5 })
    await cdp.send('Input.insertText', { text: '你好' })
    await page.waitForTimeout(200)
    await page.keyboard.press('Enter')
    await expectCell(page, 'A5', '你好')
    await page.waitForTimeout(200)
    expect(await cellValue(page, 'A6')).toBe(null)
  })
})
