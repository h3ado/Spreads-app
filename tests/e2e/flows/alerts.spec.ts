import type { Page } from '@playwright/test'
import { expect, ribbon, test, typeInCell } from '../fixtures'

type AlertsHook = { entries(): Array<{ ruleName: string; before: string; after: string }>; service: { evaluations: number } }
type ScheduleRow = { key: string; nextRun: number | null; lastRun: number | null; lastResult: string | null; schedule: { mode: string; minutes?: number } }
type SchedulesHook = { rows(): ScheduleRow[]; advance(ms: number): Promise<ScheduleRow[]>; now(): number }

const alertEntries = (page: Page) => page.evaluate(() => (window as unknown as { __alerts: AlertsHook }).__alerts.entries().map((e) => `${e.before}→${e.after}`))
/** Waits until alerts have been evaluated after the last edit (debounced), however it came out. */
async function settled(page: Page) {
  const before = await page.evaluate(() => (window as unknown as { __alerts: AlertsHook }).__alerts.service.evaluations)
  await expect.poll(() => page.evaluate(() => (window as unknown as { __alerts: AlertsHook }).__alerts.service.evaluations)).toBeGreaterThan(before)
}

test('an alert fires once when A1 goes above 100, and again only after it dropped', async ({ app: page }) => {
  await ribbon(page, 'Automate', 'alerts.open')
  const dialog = page.getByRole('dialog', { name: 'Alerts' })
  await expect(dialog).toBeVisible()
  await dialog.getByLabel('Cell or name').fill('A1')
  await expect(dialog.getByLabel('Condition')).toHaveValue('above')
  await dialog.getByLabel('Number').fill('100')
  await dialog.getByLabel('Name (optional)').fill('Big order')
  await dialog.getByLabel('Message (optional)').fill('Call the warehouse')
  await dialog.getByRole('button', { name: 'Add alert' }).click()
  await expect(dialog.getByRole('table', { name: 'Alert rules' })).toContainText('Sheet1!A1 goes above 100')
  await dialog.getByRole('button', { name: 'Close', exact: true }).last().click()
  await expect(dialog).toBeHidden()

  // 150: fires (toast, log entry, file-bar indicator).
  await typeInCell(page, 'A1', '150')
  await expect.poll(() => alertEntries(page)).toEqual(['(blank)→150'])
  await expect(page.locator('[data-sonner-toast]').filter({ hasText: 'Big order' }).first()).toContainText('Call the warehouse')
  const indicator = page.locator('.app-bar__alerts')
  await expect(indicator).toHaveText('1 alert')

  // 160: still above, no second alert.
  await typeInCell(page, 'A1', '160')
  await settled(page)
  expect(await alertEntries(page)).toEqual(['(blank)→150'])

  // 50 then 120: fires again.
  await typeInCell(page, 'A1', '50')
  await settled(page)
  await typeInCell(page, 'A1', '120')
  await expect.poll(() => alertEntries(page)).toEqual(['50→120', '(blank)→150'])
  await expect(indicator).toHaveText('2 alerts')

  // The indicator opens the log; looking at it clears the indicator.
  await indicator.click()
  await expect(dialog).toBeVisible()
  await expect(dialog.getByRole('tab', { name: /Log/ })).toHaveAttribute('aria-selected', 'true')
  const log = dialog.getByRole('table', { name: 'Alerts fired' })
  await expect(log.getByRole('row')).toHaveCount(3)
  await expect(log.getByRole('row').nth(1)).toContainText('Big order')
  await expect(log.getByRole('row').nth(1)).toContainText('120')
  await expect(indicator).toBeHidden()
  await page.keyboard.press('Escape')
  await expect(dialog).toBeHidden()
})

test('the Schedules dialog lists a connection refreshing every 5 minutes, with pause and resume', async ({ app: page, problems }) => {
  // The scheduled run below asks the local server for a loopback address, which it refuses (4xx).
  problems.allow(/Failed to load resource: the server responded with a status of 4\d\d/)
  // A connection to an address the server refuses (loopback): it is never fetched in this test,
  // the schedule is read from the scheduler's own plan instead of waiting five real minutes.
  const id = await page.evaluate(() => {
    const connections = (window as unknown as { __connections: { draft(kind: string): Record<string, unknown> & { id: string }; save(c: unknown): string | null } }).__connections
    const draft = connections.draft('url-csv')
    const problem = connections.save({ ...draft, name: 'Prices', settings: { url: 'http://127.0.0.1:9/prices.csv', csv: { header: true } }, refresh: { mode: 'interval', minutes: 5 } })
    if (problem) throw new Error(problem)
    return draft.id
  })
  const key = `connection:${id}`
  const plan = () => page.evaluate((k) => {
    const row = (window as unknown as { __schedules: SchedulesHook }).__schedules.rows().find((r) => r.key === k)
    return row ? { mode: row.schedule.mode, minutes: row.schedule.minutes, inMs: row.nextRun === null ? null : row.nextRun - Date.now() } : null
  }, key)
  const planned = await plan()
  expect(planned).toMatchObject({ mode: 'interval', minutes: 5 })
  expect(planned!.inMs).toBeGreaterThan(4 * 60_000)
  expect(planned!.inMs).toBeLessThanOrEqual(5 * 60_000)

  // Five minutes later (the dev hook moves the scheduler's clock instead of waiting): it runs once.
  // The server refuses the address, so the run fails and the next one backs off to 10 minutes.
  const after = await page.evaluate(async (k) => {
    const hook = (window as unknown as { __schedules: SchedulesHook }).__schedules
    const row = (await hook.advance(5 * 60_000 + 1000)).find((r) => r.key === k)!
    return { lastResult: row.lastResult, ran: row.lastRun !== null, inMs: row.nextRun! - hook.now() }
  }, key)
  expect(after).toMatchObject({ lastResult: 'error', ran: true })
  expect(after.inMs).toBeGreaterThan(9 * 60_000)
  expect(after.inMs).toBeLessThanOrEqual(10 * 60_000)

  await ribbon(page, 'Automate', 'schedules.open')
  const dialog = page.getByRole('dialog', { name: 'Schedules' })
  await expect(dialog).toBeVisible()
  const row = dialog.locator(`tr[data-schedule="${key}"]`)
  await expect(row).toContainText('Prices')
  await expect(row).toContainText('Connection')
  await expect(row).toContainText('Every 5 minutes')
  await expect(row).toContainText('Failed')

  await row.getByRole('button', { name: 'Pause' }).click()
  await expect(row).toContainText('(paused)')
  await expect(row).toContainText('Paused')
  expect((await plan())!.inMs).toBeNull()
  await row.getByRole('button', { name: 'Resume' }).click()
  await expect(row).not.toContainText('(paused)')
  expect((await plan())!.inMs).toBeGreaterThan(0)

  // Edit it to weekdays at 07:30 through the form.
  await row.getByRole('button', { name: 'Edit' }).click()
  await dialog.getByLabel('Refresh').selectOption('weekdays')
  await dialog.getByLabel('Time').fill('07:30')
  await dialog.getByRole('button', { name: 'Save' }).click()
  await expect(row).toContainText('Weekdays at 07:30')
  await page.keyboard.press('Escape')
  await expect(dialog).toBeHidden()
})
