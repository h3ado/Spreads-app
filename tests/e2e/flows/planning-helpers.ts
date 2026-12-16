import type { Page } from '@playwright/test'
import { expect, ribbonMenu, setValues } from '../fixtures'

/** Shared set-ups for the planning specs (budgets, rolling forecast) and their axe scans. */

const MONTHS = 'BCDEFGHIJKLM'.split('')

export async function budgetModel(page: Page): Promise<void> {
  await page.evaluate(() => (window as unknown as { __timeline: { insert(input: object): Promise<unknown> } }).__timeline.insert({
    name: 'Plan', sheetId: (window.__sheet!.getActiveWorkbook()!.getActiveSheet() as unknown as { getSheetId(): string }).getSheetId(), anchor: { row: 0, column: 0 },
    firstPeriodStart: '2027-01-01', periodicity: 'month', count: 12, fiscalYearEndMonth: 12,
  }))
  const row = (label: string, value: (i: number) => string | number) => [label, ...MONTHS.map((_, i) => value(i))]
  await setValues(page, 'A9', [
    row('Product A', (i) => 101 + i),
    row('Product B', (i) => 201 + i),
    row('Total revenue', (i) => `=SUM(${MONTHS[i]}9:${MONTHS[i]}10)`),
    [null],
    row('Marketing', () => 50),
    row('Travel', () => 20),
    row('Total opex', (i) => `=SUM(${MONTHS[i]}13:${MONTHS[i]}14)`),
    [null],
    row('Prior year revenue', (i) => 281 + i),
  ])
}

export async function addSections(page: Page): Promise<void> {
  await ribbonMenu(page, 'Finance', 'finance.budget.menu', 'Set Up Budget…')
  const setup = page.getByRole('dialog', { name: 'Set Up Budget' })
  await setup.getByLabel('Budget name').fill('FY27 budget')
  await setup.getByRole('button', { name: 'Set up budget' }).click()
  const dialog = page.getByRole('dialog', { name: 'Budget: FY27 budget' })
  for (const s of [{ name: 'Sales', owner: 'Alice', range: 'B9:M10', reference: '17' }, { name: 'Opex', owner: 'Bob', range: 'B13:M14', due: '2027-01-15' }]) {
    await dialog.getByLabel('Section', { exact: true }).fill(s.name)
    await dialog.getByLabel('Owner').fill(s.owner)
    await dialog.getByLabel('Input cells').fill(s.range)
    if (s.reference) await dialog.getByLabel('Reference rows (optional)').fill(s.reference)
    if (s.due) await dialog.getByLabel('Due (optional)').fill(s.due)
    await dialog.getByRole('button', { name: 'Add section' }).click()
    await expect(dialog.getByRole('row', { name: new RegExp(`^${s.name} ${s.owner}`) })).toBeVisible()
  }
}

const COLS = 'BCDEFGHIJKLM'.split('')

export async function rollingModel(page: Page): Promise<void> {
  await page.evaluate(() => (window as unknown as { __timeline: { insert(input: object): Promise<unknown> } }).__timeline.insert({
    name: 'Main', sheetId: (window.__sheet!.getActiveWorkbook()!.getActiveSheet() as unknown as { getSheetId(): string }).getSheetId(), anchor: { row: 0, column: 0 },
    firstPeriodStart: '2027-01-01', periodicity: 'month', count: 12, fiscalYearEndMonth: 12, actualsThrough: '2027-03-31',
  }))
  const actual: Record<string, number[]> = { Revenue: [1000, 1020, 1050], COGS: [400, 410, 420], Opex: [300, 300, 305] }
  const line = (label: string, forecast: (c: string, prev: string) => string) => [label, ...COLS.map((c, i) => (i < 3 ? actual[label][i] : forecast(c, i ? COLS[i - 1] : 'A')))]
  await setValues(page, 'A9', [
    ['Revenue growth', ...COLS.map(() => 0.02)],
    line('Revenue', (c, p) => `=${p}10*(1+${c}9)`),
    line('COGS', (c) => `=${c}10*0.4`),
    ['Gross profit', ...COLS.map((c) => `=${c}10-${c}11`)],
    line('Opex', (_c, p) => `=${p}13`),
  ])
}

