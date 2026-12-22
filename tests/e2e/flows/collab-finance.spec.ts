import type { Page } from '@playwright/test'
import { cellValue, expect, openUser, ribbon, ribbonCommand, ribbonTab, setValues, test, typeInCell, undo } from '../fixtures'

/**
 * Finance features in a shared workbook (src/collab): two users on the same document, Ann on
 * localhost and Bob on 127.0.0.1 (different origins, so different cookies and identities),
 * through the collaboration server on loopback.
 *
 *   a) live scenarios: Ann switches the scenario and Bob's outputs move; Bob edits a scenario
 *      value and Ann's do;
 *   b) sign-off audit trail: Ann signs off, Bob sees it; Bob changes an input with a reason,
 *      Ann's input log shows Bob's entry with his name; both show the sign-off Superseded;
 *   c) integrity (Check Model) and Model Check agree on both after concurrent edits;
 *   d) Undo on one client never undoes the other's edit;
 *   e) a timeline change on Ann regenerates the header (and PERIOD.* results) on Bob.
 *
 * Every test also asserts that neither client had to resynchronise from the server (a resync
 * hides replicas that drifted apart) and that the two replicas end with the same content.
 */

type Win = Record<string, any> // eslint-disable-line @typescript-eslint/no-explicit-any

interface Peer {
  page: Page
  close(): Promise<void>
}

/** Ann (the `app` page) shares her workbook; Bob opens an edit link from the other origin and signs in. */
async function shareWithBob(ann: Page, browser: import('@playwright/test').Browser, name = 'Finance model'): Promise<Peer> {
  await countResyncs(ann)
  const url = await ann.evaluate(async (name) => {
    const collab = (window as unknown as Win).__collab
    await collab.signIn('guest', 'Ann', '')
    await collab.share(name)
    return (await collab.createLink('edit', null)).url as string
  }, name)
  await expect(ann.getByTestId('collab-status')).toHaveText(/Connected/)
  const other = url.replace('//localhost:', '//127.0.0.1:')
  const bob = await openUser(browser, new URL(other).origin, new URL(other).pathname + new URL(other).hash)
  const signIn = bob.page.getByRole('dialog', { name: 'Sign in to collaborate' })
  await expect(signIn).toBeVisible()
  await signIn.getByLabel('Name').fill('Bob')
  await signIn.getByRole('button', { name: 'Continue' }).click()
  await expect(signIn).toBeHidden()
  await expect(bob.page.getByTestId('collab-status')).toHaveText(/Connected/)
  await countResyncs(bob.page)
  return {
    page: bob.page,
    close: async () => {
      bob.problems.assertClean('Bob')
      await bob.context.close()
    },
  }
}

/** Counts the times the client had to reload the server's state (`window.__resyncs`). */
async function countResyncs(page: Page): Promise<void> {
  await page.evaluate(() => {
    const w = window as unknown as Win
    if (w.__resyncs !== undefined) return
    w.__resyncs = 0
    let was = false
    w.__collab.subscribe(() => {
      const now = !!w.__collab.state.status?.resyncing
      if (now && !was) w.__resyncs++
      was = now
    })
  })
}

const syncState = (page: Page) => page.evaluate(() => {
  const s = (window as unknown as Win).__collab.state.status
  return s ? { connection: s.connection as string, waiting: s.waiting as number, rev: s.rev as number } : null
})

/** Both clients connected, nothing unsent, at the same revision; then their shared content is equal. */
async function settled(a: Page, b: Page): Promise<void> {
  await expect.poll(async () => {
    const [x, y] = [await syncState(a), await syncState(b)]
    return !!x && !!y && x.connection === 'connected' && y.connection === 'connected' && x.waiting === 0 && y.waiting === 0 && x.rev === y.rev
  }, { timeout: 30_000 }).toBe(true)
  const hash = (page: Page) => page.evaluate(() => (window as unknown as Win).__collab.debug().replica.hash() as string)
  await expect.poll(async () => (await hash(a)) === (await hash(b)), { timeout: 15_000 }).toBe(true)
}

const resyncs = (page: Page) => page.evaluate(() => (window as unknown as Win).__resyncs as number)

async function noResyncs(ann: Page, bob: Page): Promise<void> {
  expect(await resyncs(ann), 'Ann reloaded the server state').toBe(0)
  expect(await resyncs(bob), 'Bob reloaded the server state').toBe(0)
}

/** A feature resource as the workbook would save it (`SHEET_…_PLUGIN`). */
const resource = (page: Page, plugin: string) => page.evaluate((plugin) => {
  const data = (window as unknown as Win).__sheet.getActiveWorkbook().save()
  const found = (data.resources ?? []).find((r: { name: string }) => r.name === plugin)
  return found?.data ? JSON.parse(found.data) : null
}, plugin)

const npv = (growth: number, discount: number) => {
  let total = 0
  for (let t = 1; t <= 5; t++) total += (100 * (1 + growth) ** (t - 1)) / (1 + discount) ** t
  return total
}

test('collaboration + scenarios: Ann switches, Bob sees the outputs move; Bob edits a scenario value, Ann sees it', async ({ app: ann, browser }) => {
  test.setTimeout(150_000)
  const bob = await shareWithBob(ann, browser)
  try {
    await setValues(ann, 'A1', [['Growth rate', 0.05], ['Discount rate', 0.1], ['Cash flow', 100]])
    await setValues(ann, 'A5', [1, 2, 3, 4, 5].map((t) => [`Year ${t}`, `=$B$3*(1+$B$1)^${t - 1}`]))
    await setValues(ann, 'A10', [['NPV', '=NPV(B2,B5:B9)']])
    await ann.evaluate(async () => {
      const s = (window as unknown as Win).__scenarios
      await s.createSet(['B1', 'B2'])
      await s.setValues({ Growth_rate: { Bull: 0.08, Bear: 0.02 }, Discount_rate: { Bull: 0.09, Bear: 0.12 } })
      await s.insertBlock()
      await s.linkInputs()
    })
    await expect.poll(() => cellValue(bob.page, 'B10', 'Sheet1')).toBeCloseTo(npv(0.05, 0.1), 6)
    await expect.poll(() => bob.page.evaluate(() => (window as unknown as Win).__scenarios.active())).toBe('Base')
    await settled(ann, bob.page)

    // Ann switches to Bull: Bob's NPV, his scenario state and his Finance tab drop-down follow.
    await ann.evaluate(() => (window as unknown as Win).__scenarios.switchTo('Bull'))
    await expect.poll(() => cellValue(bob.page, 'B10', 'Sheet1')).toBeCloseTo(npv(0.08, 0.09), 6)
    await expect.poll(() => bob.page.evaluate(() => (window as unknown as Win).__scenarios.active())).toBe('Bull')
    await ribbonTab(bob.page, 'Finance')
    await expect(ribbonCommand(bob.page, 'finance.scenarios.select')).toContainText('Bull')

    // Bob changes Bull's growth: Ann's live value and NPV move.
    await bob.page.evaluate(() => (window as unknown as Win).__scenarios.setValues({ Growth_rate: { Bull: 0.1 } }))
    await expect.poll(() => cellValue(ann, 'B10', 'Sheet1')).toBeCloseTo(npv(0.1, 0.09), 6)
    await expect.poll(() => ann.evaluate(async () => {
      const set = await (window as unknown as Win).__scenarios.current()
      const bull = set.scenarios.find((s: { name: string }) => s.name === 'Bull')
      return set.values.Growth_rate[bull.id]
    })).toBe(0.1)

    // Bob types a Bear value straight into the block (its cells are the truth); Ann switches to Bear.
    await bob.page.evaluate(() => {
      const sheet = (window as unknown as Win).__sheet.getActiveWorkbook().getSheetByName('Scenario Inputs')
      sheet.getRange('D5').setValue(0.15)
    })
    await settled(ann, bob.page)
    await ann.evaluate(() => (window as unknown as Win).__scenarios.switchTo('Bear'))
    await expect.poll(() => cellValue(bob.page, 'B10', 'Sheet1')).toBeCloseTo(npv(0.02, 0.15), 6)
    await expect.poll(() => cellValue(ann, 'B10', 'Sheet1')).toBeCloseTo(npv(0.02, 0.15), 6)
    await settled(ann, bob.page)
    expect(await resource(bob.page, 'SHEET_FIN_SCENARIOS_PLUGIN')).toEqual(await resource(ann, 'SHEET_FIN_SCENARIOS_PLUGIN'))
    await noResyncs(ann, bob.page)
  } finally {
    await bob.close()
  }
})

const auditState = (page: Page) => page.evaluate(() => (window as unknown as Win).__auditTrail.state()) as Promise<{ signoffs: Record<string, Win>; edits: Record<string, Win> }>

test('collaboration + sign-off: Bob sees Ann’s sign-off; Bob’s input change with a reason shows in Ann’s log under his name; Superseded on both', async ({ app: ann, browser }) => {
  test.setTimeout(150_000)
  const bob = await shareWithBob(ann, browser)
  try {
    await setValues(ann, 'A1', [['Growth', 0.05], ['Revenue', 100], ['Forecast', '=B2*(1+B1)'], ['Value', '=B3*8']])
    await expect.poll(() => cellValue(bob.page, 'B4', 'Sheet1')).toBe(840)
    await settled(ann, bob.page)

    await ann.evaluate(() => (window as unknown as Win).__auditTrail.signOff({ reviewer: 'Ann', role: 'preparer', note: 'Ready for review' }))
    await expect.poll(async () => Object.keys((await auditState(bob.page)).signoffs).length).toBe(1)
    await settled(ann, bob.page)
    // The same content on both sides: Bob's copy still matches what Ann signed.
    await expect.poll(async () => (await bob.page.evaluate(() => (window as unknown as Win).__auditTrail.statuses())).map((s: { status: string }) => s.status)).toEqual(['signed'])

    // Bob's panel lists the sign-off.
    await ribbon(bob.page, 'Collaborate', 'audit-trail.open')
    const bobPanel = bob.page.getByRole('complementary', { name: 'Audit Trail' })
    await expect(bobPanel.getByTestId('at-signoff')).toHaveCount(1)
    await expect(bobPanel.getByTestId('at-signoff')).toContainText('Ann')
    await expect(bobPanel.getByTestId('at-signoff')).toHaveAttribute('data-status', 'signed')

    // Bob changes the growth input (a material change asks him why).
    await typeInCell(bob.page, 'B1', '0.07')
    const bar = bob.page.getByRole('region', { name: 'Reason for the input change' })
    await expect(bar).toContainText('Sheet1!B1: 0.05 → 0.07')
    await bar.getByLabel(/Why did this change/).fill('Bob: board guidance')
    await bar.getByRole('button', { name: 'Save reason' }).click()
    await expect(bar).toBeHidden()

    // Ann's log: one entry, by Bob, with his reason; Ann never logged it again herself.
    await expect.poll(async () => Object.values((await auditState(ann)).edits).map((e: Win) => [e.who?.name, e.cells?.[0]?.a1, e.reason ?? null])).toEqual([['Bob', 'B1', 'Bob: board guidance']])
    await ribbon(ann, 'Collaborate', 'audit-trail.open')
    const annPanel = ann.getByRole('complementary', { name: 'Audit Trail' })
    const log = annPanel.getByTestId('at-log')
    await expect(log).toContainText('Sheet1!B1')
    await expect(log).toContainText('0.05 → 0.07')
    await expect(log).toContainText('Bob')
    await expect(log).toContainText('Bob: board guidance')

    // At the same moment both change an input: each entry carries its author.
    await Promise.all([
      ann.evaluate(() => (window as unknown as Win).__sheet.getActiveWorkbook().getSheetByName('Sheet1').getRange('B2').setValue(110)),
      bob.page.evaluate(() => (window as unknown as Win).__sheet.getActiveWorkbook().getSheetByName('Sheet1').getRange('B1').setValue(0.06)),
    ])
    await settled(ann, bob.page)
    const authors = async (page: Page) => Object.values((await auditState(page)).edits).map((e: Win) => `${e.who?.name} ${e.cells?.[0]?.a1} ${e.cells?.[0]?.old}→${e.cells?.[0]?.new}`).sort()
    const expected = ['Ann B2 100→110', 'Bob B1 0.05→0.07', 'Bob B1 0.07→0.06']
    await expect.poll(() => authors(ann)).toEqual(expected)
    await expect.poll(() => authors(bob.page)).toEqual(expected)

    // Superseded on both.
    for (const [page, panel] of [[ann, annPanel], [bob.page, bobPanel]] as const) {
      await expect.poll(async () => (await page.evaluate(() => (window as unknown as Win).__auditTrail.statuses())).map((s: { status: string }) => s.status)).toEqual(['superseded'])
      await expect(panel.getByTestId('at-signoff')).toHaveAttribute('data-status', 'superseded')
    }
    await settled(ann, bob.page)
    expect(await auditState(bob.page)).toEqual(await auditState(ann))
    await noResyncs(ann, bob.page)
  } finally {
    await bob.close()
  }
})

interface IntegrityResult { counts: Record<string, number>; findings: Array<{ id: string; rule: string; label: string }> }
const integrity = (page: Page) => page.evaluate(async () => {
  const r = await (window as unknown as Win).__finance.integrity()
  return { counts: r.counts, findings: r.findings.map((f: Win) => ({ id: f.id, rule: f.rule, label: f.label })).sort((a: Win, b: Win) => a.id.localeCompare(b.id)) }
}) as Promise<IntegrityResult>
const modelCheck = (page: Page) => page.evaluate(async () => {
  const r = await (window as unknown as Win).__finance.modelCheck()
  return r ? r.findings.map((f: Win) => `${f.rule}|${f.label}`).sort() : null
})

test('collaboration + integrity: Check Model and Model Check agree on both clients after concurrent edits', async ({ app: ann, browser }) => {
  test.setTimeout(180_000)
  const bob = await shareWithBob(ann, browser)
  try {
    const model = await ann.evaluate(() => (window as unknown as Win).__finance.buildThreeStatement({ companyName: 'Shared Co' })) as { sheets: Record<string, { name: string }>; rows: Record<string, Record<string, number>>; timeline: { forecastColumns: number[] } }
    await expect.poll(() => bob.page.evaluate(() => (window as unknown as Win).__sheet.getActiveWorkbook().getSheets().length)).toBe(6)
    await settled(ann, bob.page)
    const clean = await integrity(ann)
    expect(clean.findings).toEqual([])
    expect(await integrity(bob.page)).toEqual(clean)

    // At the same moment: Ann raises revenue growth, Bob types a number over a forecast formula (a hard-code).
    const letter = (c: number) => String.fromCharCode(65 + c)
    const growth = `${letter(model.timeline.forecastColumns[0])}${model.rows.assumptions.revenueGrowth + 1}`
    const hardcode = `${letter(model.timeline.forecastColumns[1])}${model.rows.is.cogs + 1}`
    await Promise.all([
      ann.evaluate(({ sheet, at }) => (window as unknown as Win).__sheet.getActiveWorkbook().getSheetByName(sheet).getRange(at).setValue(0.2), { sheet: model.sheets.assumptions.name, at: growth }),
      bob.page.evaluate(({ sheet, at }) => (window as unknown as Win).__sheet.getActiveWorkbook().getSheetByName(sheet).getRange(at).setValue(-500), { sheet: model.sheets.is.name, at: hardcode }),
    ])
    await settled(ann, bob.page)
    await expect.poll(async () => (await integrity(ann)).findings.length).toBeGreaterThan(0)
    const a = await integrity(ann)
    expect(a.findings.map((f) => f.rule)).toContain('forecast-hardcode')
    await expect.poll(() => integrity(bob.page)).toEqual(a)
    // The automatic check (the Check Model chip) settles on the same counts on both.
    const status = (page: Page) => page.evaluate(() => (window as unknown as Win).__finance.integrityStatus())
    for (const page of [ann, bob.page]) await expect.poll(async () => { const s = await status(page); return s && !s.running && !s.stale ? s.counts : null }, { timeout: 20_000 }).toEqual(a.counts)
    const checkA = await modelCheck(ann)
    expect(checkA).not.toBeNull()
    await expect.poll(() => modelCheck(bob.page)).toEqual(checkA)
    // The values both calculate are the same too.
    const values = (page: Page) => page.evaluate(({ sheet, row }) => (window as unknown as Win).__sheet.getActiveWorkbook().getSheetByName(sheet).getRange(row, 0, 1, 12).getValues()[0], { sheet: model.sheets.is.name, row: model.rows.is.netIncome })
    await expect.poll(() => values(bob.page)).toEqual(await values(ann))
    await noResyncs(ann, bob.page)
  } finally {
    await bob.close()
  }
})

test('collaboration + undo: each client’s Undo reverts only its own edits, finance ones included', async ({ app: ann, browser }) => {
  test.setTimeout(150_000)
  const bob = await shareWithBob(ann, browser)
  try {
    await typeInCell(ann, 'A1', 'Ann')
    await typeInCell(bob.page, 'B1', 'Bob')
    await expect.poll(() => cellValue(ann, 'B1')).toBe('Bob')
    await expect.poll(() => cellValue(bob.page, 'A1')).toBe('Ann')
    await settled(ann, bob.page)
    await undo(ann)
    await expect.poll(() => cellValue(bob.page, 'A1')).toBeNull()
    expect(await cellValue(ann, 'B1')).toBe('Bob')
    expect(await cellValue(bob.page, 'B1')).toBe('Bob')

    // A timeline inserted by Ann, a cell typed by Bob: Ann's Undo removes the timeline only.
    await ann.evaluate(() => (window as unknown as Win).__timeline.insert({ name: 'Plan', sheetId: (window as unknown as Win).__sheet.getActiveWorkbook().getActiveSheet().getSheetId(), anchor: { row: 3, column: 0 }, firstPeriodStart: '2026-01-01', periodicity: 'quarter', count: 4, fiscalYearEndMonth: 12 }))
    await expect.poll(() => cellValue(bob.page, 'A4')).toBe('Period #')
    await typeInCell(bob.page, 'A20', 'kept')
    await expect.poll(() => cellValue(ann, 'A20')).toBe('kept')
    await settled(ann, bob.page)
    await undo(ann)
    await expect.poll(() => cellValue(bob.page, 'A4')).toBeNull()
    await expect.poll(() => bob.page.evaluate(() => (window as unknown as Win).__timeline.list().length)).toBe(0)
    expect(await cellValue(bob.page, 'A20')).toBe('kept')
    expect(await cellValue(ann, 'A20')).toBe('kept')

    // Bob's Undo takes back his own cell, not Ann's work.
    await undo(bob.page)
    await expect.poll(() => cellValue(ann, 'A20')).toBeNull()
    expect(await cellValue(ann, 'B1')).toBe('Bob')
    await settled(ann, bob.page)
    await noResyncs(ann, bob.page)
  } finally {
    await bob.close()
  }
})

test('collaboration + timeline: Ann changes the periodicity and start date; Bob’s header and PERIOD results regenerate', async ({ app: ann, browser }) => {
  test.setTimeout(150_000)
  const bob = await shareWithBob(ann, browser)
  try {
    await ann.evaluate(() => (window as unknown as Win).__timeline.insert({ name: 'Main', sheetId: (window as unknown as Win).__sheet.getActiveWorkbook().getActiveSheet().getSheetId(), anchor: { row: 0, column: 0 }, firstPeriodStart: '2026-01-01', periodicity: 'month', count: 6, fiscalYearEndMonth: 12 }))
    // Bob writes PERIOD formulas under Ann's header.
    await expect.poll(() => cellValue(bob.page, 'A1')).toBe('Period #')
    await setValues(bob.page, 'B10', [['=PERIOD.DAYS()', '=PERIOD.DAYS()', '=PERIOD.DAYS()']])
    await expect.poll(async () => [await cellValue(bob.page, 'B10'), await cellValue(bob.page, 'C10'), await cellValue(bob.page, 'D10')]).toEqual([31, 28, 31])
    await expect.poll(() => cellValue(ann, 'C10')).toBe(28)
    await settled(ann, bob.page)

    // Quarterly from July: Bob's header rows and his formulas' results follow.
    await ann.evaluate(() => (window as unknown as Win).__timeline.update('Main', { periodicity: 'quarter', firstPeriodStart: '2026-07-01', count: 6 }))
    const header = (page: Page) => page.evaluate(() => (window as unknown as Win).__sheet.getActiveWorkbook().getActiveSheet().getRange('B4:D4').getValues()[0])
    await expect.poll(() => header(bob.page)).toEqual([92, 92, 90])
    await expect.poll(async () => [await cellValue(bob.page, 'B10'), await cellValue(bob.page, 'C10'), await cellValue(bob.page, 'D10')]).toEqual([92, 92, 90])
    expect(await bob.page.evaluate(() => (window as unknown as Win).__timeline.get('Main').timeline.periodicity)).toBe('quarter')
    await settled(ann, bob.page)
    expect(await header(ann)).toEqual(await header(bob.page))
    expect(await resource(bob.page, 'SHEET_TIMELINE_PLUGIN')).toEqual(await resource(ann, 'SHEET_TIMELINE_PLUGIN'))
    await noResyncs(ann, bob.page)

    // Bob reloads: the server's state (snapshot + log, replayed, then reloaded as one snapshot)
    // gives him the same timeline, names and results.
    await bob.page.reload()
    await expect(bob.page.getByTestId('collab-status')).toHaveText(/Connected/)
    await expect.poll(() => bob.page.evaluate(() => (window as unknown as Win).__collab.debug().replica?.refreshPending ?? true)).toBe(false)
    await expect.poll(() => bob.page.evaluate(() => (window as unknown as Win).__timeline.get('Main')?.timeline.periodicity ?? null)).toBe('quarter')
    await expect.poll(async () => [await cellValue(bob.page, 'B10'), await cellValue(bob.page, 'C10'), await cellValue(bob.page, 'D10')]).toEqual([92, 92, 90])
    expect(await resource(bob.page, 'SHEET_TIMELINE_PLUGIN')).toEqual(await resource(ann, 'SHEET_TIMELINE_PLUGIN'))
  } finally {
    await bob.close()
  }
})
