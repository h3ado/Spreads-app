import type { Page } from '@playwright/test'
import { expect, ribbonMenu, sheetNames, test } from '../fixtures'

/** A line's values by its label in a column (default D, the workings' labels), columns E:K. */
async function line(page: Page, sheet: string, label: RegExp, labelColumn = 'D', from = 'E', to = 'K'): Promise<unknown[]> {
  return page.evaluate(({ sheet, source, labelColumn, from, to }) => {
    const s = window.__sheet!.getActiveWorkbook()!.getSheetByName(sheet)!
    const rows = Math.min(900, (s as unknown as { getMaxRows(): number }).getMaxRows())
    const labels = s.getRange(`${labelColumn}1:${labelColumn}${rows}`).getValues().map((r) => String(r[0] ?? ''))
    const index = labels.findIndex((text) => new RegExp(source).test(text))
    if (index < 0) throw new Error(`no line ${source} on ${sheet}`)
    return s.getRange(`${from}${index + 1}:${to}${index + 1}`).getValues()[0]
  }, { sheet, source: label.source, labelColumn, from, to })
}

const modelChecks = async (page: Page, suffix = '') => [
  ...(await line(page, `BS${suffix}`, /^Balance check/, 'A', 'B', 'H')),
  ...(await line(page, `BS${suffix}`, /^Cash check/, 'A', 'B', 'H')).slice(1),
]

async function buildModel(page: Page) {
  await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Three-Statement Model…')
  const model = page.getByRole('dialog', { name: 'Three-Statement Model' })
  await model.getByRole('button', { name: 'Build' }).click()
  await expect(model).toBeHidden()
}

/** Finance › Build Model › Schedules ▸ item. */
async function schedule(page: Page, item: string) {
  await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Schedules ▸')
  const menu = page.getByRole('menu', { name: 'Schedules' })
  await expect(menu.getByRole('menuitem').first()).toBeFocused()
  await menu.getByRole('menuitem', { name: item, exact: true }).click()
}

test('consolidation of two models (one in EUR, 80% owned) balances; the four schedules build, one linked into a model', async ({ app: page }) => {
  await buildModel(page)
  await buildModel(page)
  await expect.poll(() => sheetNames(page)).toContain('BS 2')

  // Consolidation: the two models, the second in EUR and 80% owned.
  await ribbonMenu(page, 'Finance', 'finance.menu.build', 'Consolidation…')
  const cons = page.getByRole('dialog', { name: 'Consolidation' })
  await expect(cons).toBeVisible()
  const second = cons.getByRole('group', { name: 'Entity 2' })
  await expect(second.getByLabel('Figures from')).toHaveValue('model:1')
  await second.getByLabel('Functional currency').fill('EUR')
  await second.getByLabel('Group ownership (%)').fill('80')
  await second.getByLabel(/^Closing rate/).fill('1.1')
  await second.getByLabel('Average rate').fill('1.08')
  await second.getByLabel('Historical rate (equity)').fill('1.2')
  // The mapping is reviewable: Revenue is mapped to Revenue.
  await second.getByText(/^Mapping: \d+ of \d+ lines mapped$/).click()
  await expect(second.getByLabel('Entity 2 Revenue: group account').or(second.getByLabel(/Revenue: group account$/)).first()).toHaveValue('revenue')
  await expect(cons.locator('.msb-preview')).toContainText('New sheets Consolidation and Cons workings')
  await cons.getByRole('button', { name: 'Build' }).click()
  await expect(cons).toBeHidden()
  await expect.poll(() => sheetNames(page)).toEqual(expect.arrayContaining(['Cons workings', 'Consolidation']))
  await expect.poll(async () => (await line(page, 'Cons workings', /^Group balance check/)).every((v) => v === 0)).toBe(true)
  await expect.poll(async () => (await line(page, 'Cons workings', /^Check: balance-sheet eliminations/)).every((v) => v === 0)).toBe(true)
  // The summary: columns per entity, Eliminations, Group; the balance check is 0 in each.
  await expect.poll(async () => (await line(page, 'Consolidation', /^Balance check/, 'A', 'B', 'E'))).toEqual([0, 0, 0, 0])
  const head = await page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getSheetByName('Consolidation')!.getRange('A1:E12').getValues().flat().map(String).join('|'))
  expect(head).toMatch(/Eliminations\|Group/)
  expect(head).toMatch(/Subsidiary 1 \(EUR→USD\)/)
  // One undo step for the whole build.
  const labels = await page.evaluate(async () => (await (window as unknown as { __undoHistory: { rows(): Promise<Array<{ label: string }>> } }).__undoHistory.rows()).map((r) => r.label))
  expect(labels).toContain('Build consolidation')

  // Depreciation linked into the first model: it still balances.
  await schedule(page, 'Depreciation…')
  const dep = page.getByRole('dialog', { name: 'Depreciation Schedule' })
  await expect(dep).toBeVisible()
  await dep.getByLabel('Link into').selectOption({ index: 1 })
  await expect(dep.locator('.msb-preview')).toContainText('rewrites')
  await dep.getByRole('button', { name: 'Build' }).click()
  await expect(dep).toBeHidden()
  await expect.poll(() => sheetNames(page)).toContain('Depreciation')
  await expect.poll(() => modelChecks(page)).toEqual(Array(13).fill(0))
  await expect.poll(async () => (await line(page, 'Depreciation', /^Check: closing/, 'A', 'B', 'H')).every((v) => v === 0)).toBe(true)

  // Leases, deferred revenue and the cap table with their examples.
  await schedule(page, 'Leases…')
  const lease = page.getByRole('dialog', { name: 'Lease Schedule' })
  await lease.getByLabel('Standard').selectOption('asc842-operating')
  await lease.getByRole('button', { name: 'Build' }).click()
  await expect(lease).toBeHidden()
  await expect.poll(async () => (await line(page, 'Leases', /^Check: liability and ROU/, 'A', 'B', 'U')).every((v) => v === 0)).toBe(true)

  await schedule(page, 'Deferred Revenue…')
  const rev = page.getByRole('dialog', { name: 'Deferred Revenue Schedule' })
  await rev.getByRole('button', { name: 'Build' }).click()
  await expect(rev).toBeHidden()
  await expect.poll(async () => (await line(page, 'Deferred revenue', /^Check: closing/, 'A', 'B', 'M')).every((v) => v === 0)).toBe(true)

  await schedule(page, 'Cap Table…')
  const cap = page.getByRole('dialog', { name: 'Cap Table' })
  await cap.getByRole('button', { name: 'Add round' }).click()
  await cap.getByLabel('Round 3 pre-money').fill('150000000')
  await cap.getByRole('button', { name: 'Build' }).click()
  await expect(cap).toBeHidden()
  await expect.poll(async () => (await line(page, 'Cap Table', /^Check: ownership adds up/, 'A', 'B', 'E'))).toEqual([0, 0, 0, 0])
  await expect.poll(async () => (await line(page, 'Cap Table', /^Check: payouts/, 'A', 'B', 'B'))).toEqual([0])
})
