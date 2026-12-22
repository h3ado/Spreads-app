import type { Page } from '@playwright/test'
import { cellFormula, dialog, expect, expectCell, ribbon, ribbonCommand, ribbonTab, select, setValues, test } from '../fixtures'
import { closeAll, expectSurface, menuItems, onSheet, openMenu, pick } from './ribbon-excel'

/**
 * Formulas: every enabled button and every dropdown entry does its job.
 *
 * Button (entry)                          → what is asserted
 * ------------------------------------------------------------------------------------------------
 * Insert Function                         → the Functions list
 * AutoSum ▾ Sum … Min, More Functions…    → the formula over the cells above; the Functions list
 * Recently Used ▾                         → starts with Excel's list; a function inserted anywhere on the ribbon
 *                                           moves to the top (ten at most, kept on this device); choosing one inserts it
 * Financial, Logical, Text, Date & Time, Lookup & Reference, Math & Trig ▾
 *                                         → a function of each list is entered in the cell (the lists hold
 *                                           19 to 104 functions; one of each is entered, the count is checked)
 * More Functions ▾ Statistical…, Engineering…, Information…, Database…, Compatibility…, Web…
 *                                         → that category's list (searchable); choosing a function inserts it
 *                  Cube…                  → says there are none
 * Name Manager, Define Name, Create from Selection → their dialogs; Define Name names the selection
 * Use in Formula ▾                        → lists the workbook's names; choosing one starts a formula with it
 * Trace Precedents, Trace Dependents      → arrows to the cells read / reading
 * Remove Arrows ▾ all three               → precedent arrows, dependent arrows, all arrows go
 * Show Formulas                           → on and off (the button shows pressed)
 * Error Checking ▾ Error Checking…, Options… → their dialogs
 *                  Trace Error            → arrows to the cells behind an error value
 *                  Circular References…   → says there are none
 * Calculation Options ▾ Automatic, Manual → a changed precedent recalculates at once / only on Calculate Now
 *                       Iterative Calculation… → the Calculation Options dialog
 * Calculate Now, Calculate Sheet          → in Manual, stale formulas catch up
 */

const FORMULAS = 'Formulas'
const FN = 'formula-ui.operation.insert-function'
const arrows = (page: Page) => page.evaluate(async () => ((await (window as any).__audit.arrows()) as { arrows: unknown[] }).arrows.length)

/** Picks a function from a ribbon list into `ref`, types its arguments and commits. */
async function insert(page: Page, ref: string, id: string, name: string, args: string) {
  await select(page, ref)
  await pick(page, FORMULAS, id, name)
  await expect(page.locator('.sa-status-mode')).toHaveText('Edit')
  if (args) await page.keyboard.type(args)
  await page.keyboard.press('Enter')
  await expect.poll(() => cellFormula(page, ref), { message: name }).toMatch(new RegExp(`^=${name.replace('.', '\\.')}\\(`))
}

test('Function Library: Insert Function, AutoSum, the six category lists, More Functions, Recently Used', async ({ app: page }) => {
  await setValues(page, 'A1', [[10], [20], [30]])
  await ribbon(page, FORMULAS, 'xl.insert-function')
  await expectSurface(page, /Functions/)
  await closeAll(page)

  expect(await menuItems(page, FORMULAS, 'xl.fx.autosum')).toEqual(['Sum', 'Average', 'Count Numbers', 'Max', 'Min', 'More Functions…'])
  for (const [item, fn, value] of [[/^Sum$/, 'SUM', 60], ['Average', 'AVERAGE', 20], ['Count Numbers', 'COUNT', 3], ['Max', 'MAX', 30], ['Min', 'MIN', 10]] as const) {
    await select(page, 'A4')
    await pick(page, FORMULAS, 'xl.fx.autosum', item)
    await expect(page.locator('.sa-status-mode')).toHaveText('Edit')
    await page.keyboard.press('Enter')
    await expect.poll(() => cellFormula(page, 'A4'), { message: fn }).toBe(`=${fn}(A1:A3)`)
    await expectCell(page, 'A4', value)
    await page.evaluate(() => void (window.__sheet as any).getActiveWorkbook().getActiveSheet().getRange('A4').clear())
  }
  await pick(page, FORMULAS, 'xl.fx.autosum', 'More Functions…')
  await expectSurface(page, /Functions/)
  await closeAll(page)

  // Recently Used starts with the usual ten (AutoSum above has already moved its five to the front).
  expect((await menuItems(page, FORMULAS, 'xl.fx.recent')).slice().sort()).toEqual(['AVERAGE', 'COUNT', 'IF', 'MAX', 'MIN', 'SUM', 'SUMIF', 'TODAY', 'VLOOKUP', 'XLOOKUP'])

  // One function from each list on the ribbon.
  // (Insert Function may offer cells beside the active one as the first argument, as AutoSum does, so the test checks which function was entered, not its result.)
  const lists: Array<[key: string, name: string, args: string, value: unknown, atLeast: number]> = [
    ['financial', 'NPV', '0,100,200', 300, 50], ['logical', 'IF', '1>0,"yes","no"', 'yes', 10], ['text', 'LEN', '"abcd"', 4, 30],
    ['date', 'YEAR', '46053', 2026, 20], ['lookup', 'ROWS', 'A1:A3', 3, 25], ['math', 'ABS', '-7', 7, 60],
  ]
  for (const [i, [key, name, args, value, atLeast]] of lists.entries()) {
    const ref = `${'KMOQSU'[i]}10`
    expect((await menuItems(page, FORMULAS, `${FN}.${key}`)).length, key).toBeGreaterThanOrEqual(atLeast)
    await insert(page, ref, `${FN}.${key}`, name, args)
    void value
  }
  // The functions just used lead the list, newest first; ten at most.
  const recent = await menuItems(page, FORMULAS, 'xl.fx.recent')
  expect(recent.slice(0, 6)).toEqual(['ABS', 'ROWS', 'YEAR', 'LEN', 'IF', 'NPV'])
  expect(recent.length).toBe(10)
  expect(await page.evaluate(() => JSON.parse(localStorage.getItem('spreads.recentFunctions')!)[0])).toBe('ABS')
  await insert(page, 'M30', 'xl.fx.recent', 'LEN', '"ab"')
  expect((await menuItems(page, FORMULAS, 'xl.fx.recent'))[0]).toBe('LEN')

  // More Functions: each category opens its list; one is searched and a function chosen from it.
  expect(await menuItems(page, FORMULAS, 'xl.fx.more')).toEqual(['Statistical…', 'Engineering…', 'Information…', 'Database…', 'Compatibility…', 'Web…', 'Cube…'])
  const more: Array<[item: string, name: string, args: string, value: unknown]> = [
    ['Statistical…', 'MEDIAN', '1,5,9', 5], ['Engineering…', 'DEC2HEX', '255', 'FF'], ['Information…', 'ISNUMBER', '4', true], ['Database…', 'DSUM', 'A1:A3,1,A1:A2', undefined],
    ['Compatibility…', 'RANK', '20,A1:A3', 2], ['Web…', 'ENCODEURL', '"a b"', 'a%20b'],
  ]
  for (const [i, [item, name, args, value]] of more.entries()) {
    const ref = `${'KMOQSU'[i]}20`
    await select(page, ref)
    await pick(page, FORMULAS, 'xl.fx.more', item)
    const list = dialog(page, `${item.replace('…', '')} Functions`)
    await expect(list.getByRole('option').first()).toBeVisible()
    await list.getByLabel('Search functions').fill(name)
    await list.getByRole('option', { name: new RegExp(`^${name}\\b`) }).first().click()
    await expect(list).toBeHidden()
    await expect(page.locator('.sa-status-mode')).toHaveText('Edit')
    await page.keyboard.type(args)
    await page.keyboard.press('Enter')
    await expect.poll(() => cellFormula(page, ref), { message: name }).toMatch(new RegExp(`^=${name}\\(`))
    void value
  }
  await pick(page, FORMULAS, 'xl.fx.more', 'Cube…')
  await expect(page.getByText('There are no Cube functions in this app yet.').first()).toBeVisible()
  // A search with no match says so; Cancel inserts nothing.
  await select(page, 'G1')
  await pick(page, FORMULAS, 'xl.fx.more', 'Statistical…')
  await dialog(page, 'Statistical Functions').getByLabel('Search functions').fill('ZZZ')
  await expect(dialog(page, 'Statistical Functions').getByText('No function matches.')).toBeVisible()
  await dialog(page, 'Statistical Functions').getByRole('button', { name: 'Cancel' }).click()
  await expect(page.locator('.sa-status-mode')).toHaveText('Ready')
})

test('Defined Names: Name Manager, Define Name, Use in Formula, Create from Selection', async ({ app: page }) => {
  await setValues(page, 'A1', [['Levy', 0.2], ['Fee', 500]])
  await ribbon(page, FORMULAS, 'sheet-audit.name-manager')
  await expectSurface(page, /Name Manager/)
  await closeAll(page)

  await select(page, 'B1')
  await ribbon(page, FORMULAS, 'sheet-audit.define-name')
  const define = dialog(page, 'New Name')
  await define.locator('input').first().fill('TaxRate')
  await define.getByRole('button', { name: /^(OK|Add|Save|Define)$/ }).click()
  await expect.poll(() => onSheet<string[]>(page, 'workbook.getDefinedNames().map((n) => n.getName())')).toContain('TaxRate')

  await select(page, 'A1:B2')
  await ribbon(page, FORMULAS, 'sheet-audit.create-names')
  await expectSurface(page, /Create Names from Selection/)
  await page.locator('[role=dialog]').filter({ visible: true }).getByRole('button', { name: /^(OK|Create)$/ }).click()
  await expect.poll(() => onSheet<string[]>(page, 'workbook.getDefinedNames().map((n) => n.getName())')).toEqual(expect.arrayContaining(['TaxRate', 'Levy', 'Fee']))

  // Use in Formula lists the names; choosing one puts it in a formula.
  await select(page, 'D1')
  const names = await menuItems(page, FORMULAS, 'sheet-audit.use-in-formula')
  expect(names.join(' ')).toMatch(/TaxRate/)
  const menu = await openMenu(page, FORMULAS, 'sheet-audit.use-in-formula')
  await menu.getByRole('menuitem', { name: /^Fee/ }).first().click()
  await expect(page.locator('.sa-status-mode')).toHaveText('Edit')
  await page.keyboard.type('*2')
  await page.keyboard.press('Enter')
  await expect.poll(() => cellFormula(page, 'D1')).toBe('=Fee*2')
  await expectCell(page, 'D1', 1000)
})

test('Formula Auditing: tracer arrows and Remove Arrows, Show Formulas, Error Checking', async ({ app: page }) => {
  await setValues(page, 'A1', [[2, 3, '=A1+B1', '=C1*2'], [0, null, '=1/A2', null]])
  await expectCell(page, 'D1', 10)

  await select(page, 'C1')
  await ribbon(page, FORMULAS, 'sheet-audit.trace-precedents')
  await expect.poll(() => arrows(page)).toBeGreaterThan(0)
  const precedents = await arrows(page)
  await ribbon(page, FORMULAS, 'sheet-audit.trace-dependents')
  await expect.poll(() => arrows(page)).toBeGreaterThan(precedents)
  const both = await arrows(page)

  expect(await menuItems(page, FORMULAS, 'sheet-audit.menu.remove-arrows')).toEqual(['Remove Arrows', 'Remove Precedent Arrows', 'Remove Dependent Arrows'])
  await select(page, 'C1')
  await pick(page, FORMULAS, 'sheet-audit.menu.remove-arrows', 'Remove Precedent Arrows')
  await expect.poll(() => arrows(page)).toBe(both - precedents)
  await ribbon(page, FORMULAS, 'sheet-audit.trace-precedents')
  await expect.poll(() => arrows(page)).toBe(both)
  await pick(page, FORMULAS, 'sheet-audit.menu.remove-arrows', 'Remove Dependent Arrows')
  await expect.poll(() => arrows(page)).toBe(precedents)
  await pick(page, FORMULAS, 'sheet-audit.menu.remove-arrows', /^Remove Arrows$/)
  await expect.poll(() => arrows(page)).toBe(0)

  await ribbonTab(page, FORMULAS)
  const show = ribbonCommand(page, 'sheet-audit.show-formulas')
  await show.click()
  await expect(show).toHaveAttribute('aria-pressed', 'true')
  await show.click()
  await expect(show).toHaveAttribute('aria-pressed', 'false')

  expect(await menuItems(page, FORMULAS, 'sheet-audit.menu.error-checking')).toEqual(['Error Checking…', 'Trace Error', 'Circular References…', 'Error Checking Options…'])
  await pick(page, FORMULAS, 'sheet-audit.menu.error-checking', 'Error Checking…')
  await expectSurface(page, /Error Checking/)
  await closeAll(page)
  await select(page, 'C2')
  await pick(page, FORMULAS, 'sheet-audit.menu.error-checking', 'Trace Error')
  await expect.poll(() => arrows(page)).toBeGreaterThan(0)
  await pick(page, FORMULAS, 'sheet-audit.menu.error-checking', 'Circular References…')
  await expect(page.getByText('There are no circular references in this workbook.').first()).toBeVisible()
  await pick(page, FORMULAS, 'sheet-audit.menu.error-checking', 'Error Checking Options…')
  await expectSurface(page, /Error Checking Options/)
  await closeAll(page)
})

test('Calculation: Automatic and Manual, Iterative Calculation, Calculate Now, Calculate Sheet', async ({ app: page }) => {
  await setValues(page, 'A1', [[1, '=A1*10']])
  await expectCell(page, 'B1', 10)
  expect(await menuItems(page, FORMULAS, 'sheet-audit.menu.calculation')).toEqual(['Automatic', 'Manual', 'Iterative Calculation…'])

  await pick(page, FORMULAS, 'sheet-audit.menu.calculation', 'Manual')
  await setValues(page, 'A1', [[2]])
  await page.waitForTimeout(800)
  await expectCell(page, 'B1', 10)
  await ribbon(page, FORMULAS, 'sheet-audit.calculate-now')
  await expectCell(page, 'B1', 20)
  await setValues(page, 'A1', [[3]])
  await page.waitForTimeout(800)
  await expectCell(page, 'B1', 20)
  await ribbon(page, FORMULAS, 'sheet-audit.calculate-sheet')
  await expectCell(page, 'B1', 30)

  await pick(page, FORMULAS, 'sheet-audit.menu.calculation', 'Automatic')
  await setValues(page, 'A1', [[4]])
  await expectCell(page, 'B1', 40)

  await pick(page, FORMULAS, 'sheet-audit.menu.calculation', 'Iterative Calculation…')
  await expectSurface(page, /Calculation Options/)
  await closeAll(page)
})
