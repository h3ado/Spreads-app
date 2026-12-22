import { mkdirSync } from 'node:fs'
import { join } from 'node:path'
import { expect, test } from '../fixtures'
import { expectTemplateClean } from './template-helpers'

/**
 * The later Personal templates (src/workbook/templates/personal.ts) open from the gallery with
 * every formula computed, nothing for the background error checks to flag, no sample value
 * outside its own dropdown and no circular reference: see expectTemplateClean. On top of that:
 * no text that Univer marks as a number stored as text, the results the sample data should give,
 * and the same cleanliness once every yellow cell is emptied.
 */
const GROUPS: Record<string, string[]> = {
  'budget, subscriptions and trip': ['Annual budget', 'Subscription tracker', 'Trip planner'],
  'split, workout and meals': ['Split expenses', 'Workout log', 'Meal planner and grocery list'],
  'fuel, job search and event': ['Fuel log', 'Job search tracker', 'Event planner'],
}

type Workbook = { getSheetByName(name: string): { getRange(a1: string): { getValues(): unknown[][] } } }
/** The values of a range on a sheet of the open workbook, row by row. */
const read = (page: import('@playwright/test').Page, sheet: string, range: string): Promise<unknown[]> =>
  page.evaluate(([s, r]) => (window as unknown as { __sheet: { getActiveWorkbook(): Workbook } }).__sheet.getActiveWorkbook().getSheetByName(s).getRange(r).getValues().flat(), [sheet, range])

/** What each template should show when it opens, from the sample data. */
const RESULTS: Record<string, Array<[sheet: string, range: string, expected: unknown[]]>> = {
  'Annual budget': [
    // Income, expenses and left over in January and August, the year's totals, and the balance at the end.
    ['Budget', 'B5:B7', [4150, 3295, 855]],
    ['Budget', 'I5:I7', [4050, 5115, -1065]],
    ['Budget', 'N5:N7', [52600, 45455, 7145]],
    ['Budget', 'M9', [7145]],
  ],
  'Subscription tracker': [
    // Per month, per year, how many, and the yearly cost of the two marked No (96 + 83.99).
    ['Subscriptions', 'B4:B7', [208.469, 2501.63, 10, 179.99]],
    // Weekly 16.50 is 71.50 a month; Software is cloud storage plus a twelfth of the password manager.
    ['Subscriptions', 'E19', [71.5]],
    ['Subscriptions', 'M12', [5.99]],
    ['Subscriptions', 'M19:O19', [208.469, 2501.63, 1]],
  ],
  'Trip planner': [
    ['Budget', 'B27:D27', [2810, 1741.9, 1068.1]],
    // Per person (of 2), per night (of 7) and the share of the plan spent.
    ['Budget', 'B11:B14', [1405, 401.429, 1741.9, 0.62]],
    ['Itinerary', 'A12:A13', [8, '']],
    ['Packing', 'B4', ['11 of 22']],
  ],
  'Split expenses': [
    ['Split', 'B5:D8', [120.6, 187.35, -66.75, 152, 232.35, -80.35, 498.4, 200.85, 297.55, 83.4, 233.85, -150.45]],
    ['Split', 'F5:F7', ['Owes 66.75', 'Owes 80.35', 'Gets back 297.55']],
    ['Split', 'F13:I13', ['Alex', 'Sam', 'Jo', 'Kim']],
    ['Split', 'B10', [854.4]],
    ['Split', 'A11', ['✓ Every expense has a payer and someone to share it.']],
  ],
  'Workout log': [
    ['Log', 'B4', [6]],
    ['Log', 'F8:G8', [900, 70]],
    // Squat: four sessions, best 67.5, best estimated 1RM 78.8 (67.5 × 7/6 = 78.75), volume 3,825.
    ['Log', 'J8:M8', [4, 67.5, 78.8, 3825]],
  ],
  'Meal planner and grocery list': [
    ['Meal plan', 'B5', ['28 of 28']],
    ['Meal plan', 'B14:B16', ['6 of 14 items', 56.5, 18.5]],
    ['Groceries', 'B5:B8', [56.5, 18.5, 26.2, '8 of 14']],
    ['Groceries', 'I15', [9.3]],
  ],
  'Fuel log': [
    ['Fuel log', 'F10:F11', ['', 632]],
    // 367.03 L over 5,696 km (the first fill has no distance), and what those fills cost per km.
    ['Fuel log', 'C4:C7', [6.444, 0.108, 684.15, 5696]],
    ['Fuel log', 'G11:H11', [6.4, 0.106]],
  ],
  'Job search tracker': [
    ['Applications', 'B4:B5', [9, 3]],
    ['Applications', 'E5:E11', [1, 3, 1, 2, 1, 1, 1]],
    ['Applications', 'B6', [0.556]],
    ['Applications', 'F14:F23', [30, 2, 12, 21, 5, 14, 24, 9, 4, 1]],
    ['Applications', 'G14:G23', ['', '', 'Follow up', '', '', 'Follow up', 'Follow up', '', '', '']],
  ],
  'Event planner': [
    ['Overview', 'B9:B12', [31, 23, 3, 5]],
    ['Overview', 'B6', [60]],
    // Estimated, paid or agreed so far, what is still to pay (the unpaid lines), and the estimate over 23 confirmed guests.
    ['Overview', 'B15:B18', [3335, 1449.3, 2265, 145]],
    ['Overview', 'B21:B22', ['3 of 13', 1]],
    ['Guests', 'J5:J8', [18, 4, 0, 1]],
    ['Guests', 'J14:K17', [10, 10, 12, 8, 4, 2, 5, 3]],
    ['Budget', 'J5:K6', [950, 935, 1340, 135]],
    // Over on the cake and the invitations, under on the marquee and the lights: 5.70 under in all.
    ['Budget', 'F26:G26', [5.7, 2265]],
    ['Tasks', 'H5:H7', ['3 of 13', 1, 1]],
  ],
}

/**
 * Cells that show Univer's own green corner for a number stored as text: text (a formula's result
 * too) that Univer can read as a number or a date, such as "Mon 5 Jan". The app's error checks
 * leave formula results alone, so expectTemplateClean does not see these.
 */
const textReadAsNumbers = (page: import('@playwright/test').Page): Promise<string[]> =>
  page.evaluate(() => {
    type Sheet = { getSheetName(): string; getSheet(): { getCell(row: number, column: number): { v?: unknown; markers?: { tl?: unknown } } | null } }
    const found: string[] = []
    const a1 = (r: number, c: number) => `${c >= 26 ? String.fromCharCode(64 + Math.floor(c / 26)) : ''}${String.fromCharCode(65 + (c % 26))}${r + 1}`
    for (const sheet of (window as unknown as { __sheet: { getActiveWorkbook(): { getSheets(): Sheet[] } } }).__sheet.getActiveWorkbook().getSheets()) {
      for (let r = 0; r < 80; r++) {
        for (let c = 0; c < 40; c++) {
          const cell = sheet.getSheet().getCell(r, c)
          if (cell?.markers?.tl) found.push(`${sheet.getSheetName()} ${a1(r, c)} "${String(cell.v)}"`)
        }
      }
    }
    return found
  })

/**
 * The next billing date after `today` for a subscription that started on `start` (day serial
 * numbers), worked out the slow way: whole cycles from the start until one lands after today.
 */
function nextRenewal(start: number, billing: string, today: number): number {
  if (start > today) return start
  if (billing === 'Weekly') {
    let day = start
    while (day <= today) day += 7
    return day
  }
  const step = billing === 'Quarterly' ? 3 : billing === 'Yearly' ? 12 : 1
  const first = new Date((start - 25569) * 86_400_000)
  for (let cycles = 1; ; cycles++) {
    const next = Date.UTC(first.getUTCFullYear(), first.getUTCMonth() + cycles * step, first.getUTCDate()) / 86_400_000 + 25569
    if (next > today) return next
  }
}

for (const [group, titles] of Object.entries(GROUPS)) {
  test(`personal templates open clean: ${group}`, async ({ app: page }) => {
    test.setTimeout(180_000)
    page.on('dialog', (dialog) => void dialog.accept())
    for (const title of titles) {
      await expectTemplateClean(page, title)
      expect(await textReadAsNumbers(page), `${title}: text that Univer marks as a number stored as text`).toEqual([])
      for (const [sheet, range, expected] of RESULTS[title]) {
        const values = (await read(page, sheet, range)).map((v) => (typeof v === 'number' ? Math.round(v * 1000) / 1000 : v))
        expect(values, `${title}: ${sheet}!${range}`).toEqual(expected)
      }
      if (title !== 'Subscription tracker') continue
      // Renewal dates follow today's date, so they are checked against the cycles counted here.
      const [billing, started, renewal, daysLeft] = await Promise.all(['D11:D20', 'G11:G20', 'H11:H20', 'I11:I20'].map((range) => read(page, 'Subscriptions', range)))
      const today = (renewal[0] as number) - (daysLeft[0] as number)
      expect(daysLeft.map((days, i) => (renewal[i] as number) - (days as number)), 'days left count from the same day').toEqual(daysLeft.map(() => today))
      expect(renewal, 'next renewal of each sample subscription').toEqual(started.map((start, i) => nextRenewal(start as number, String(billing[i]), today)))
      // The monthly samples start on days spread through the month, so one always renews within a week (and shows the warning colour).
      expect(Math.min(...(daysLeft as number[]))).toBeLessThanOrEqual(7)
      expect(Math.min(...(daysLeft as number[]))).toBeGreaterThanOrEqual(1)
    }
  })
}

/**
 * What is left when someone clears the samples to type their own: every yellow cell emptied.
 * No formula may then show an error (a division by an empty total, a lookup in an empty list),
 * and the error checks must still find nothing.
 */
test('personal templates stay clean with every input cleared', async ({ app: page }) => {
  test.setTimeout(240_000)
  page.on('dialog', (dialog) => void dialog.accept())
  for (const title of Object.values(GROUPS).flat()) {
    await expectTemplateClean(page, title)
    const cleared = await page.evaluate(() => {
      type Style = { bg?: { rgb?: string } } | null | undefined
      type Sheet = { getMaxRows(): number; getMaxColumns(): number; getRange(row: number, column: number): { clearContent(): unknown }; getSheet(): { getCellRaw(row: number, column: number): unknown } }
      type Book = { getSheets(): Sheet[]; getWorkbook(): { getStyles(): { getStyleByCell(cell: unknown): Style } } }
      const book = (window as unknown as { __sheet: { getActiveWorkbook(): Book } }).__sheet.getActiveWorkbook()
      const styles = book.getWorkbook().getStyles()
      let count = 0
      for (const sheet of book.getSheets()) {
        for (let r = 0; r < Math.min(80, sheet.getMaxRows()); r++) {
          for (let c = 0; c < Math.min(40, sheet.getMaxColumns()); c++) {
            // The cell's own fill: a conditional format may be painting over it.
            if (styles.getStyleByCell(sheet.getSheet().getCellRaw(r, c))?.bg?.rgb !== '#FFF2CC') continue
            sheet.getRange(r, c).clearContent()
            count++
          }
        }
      }
      return count
    })
    expect(cleared, `${title}: yellow cells`).toBeGreaterThan(10)
    let problems: string[] = ['not checked']
    for (let tries = 0; tries < 20 && problems.length; tries++) {
      await page.waitForTimeout(500)
      problems = await page.evaluate(async () => {
        type Sheet = { getSheetName(): string; getSheetId(): string; getMaxRows(): number; getMaxColumns(): number; getRange(r: number, c: number, h: number, w: number): { getCellDatas(): Array<Array<{ f?: string; v?: unknown } | null>> } }
        const w = window as unknown as { __sheet: { getActiveWorkbook(): { getSheets(): Sheet[] } }; __audit: { issues(id: string): Promise<Array<{ cell: string; rule: string }>> } }
        const found: string[] = []
        const a1 = (r: number, c: number) => `${c >= 26 ? String.fromCharCode(64 + Math.floor(c / 26)) : ''}${String.fromCharCode(65 + (c % 26))}${r + 1}`
        for (const sheet of w.__sheet.getActiveWorkbook().getSheets()) {
          sheet.getRange(0, 0, Math.min(80, sheet.getMaxRows()), Math.min(40, sheet.getMaxColumns())).getCellDatas().forEach((row, r) => row.forEach((cell, c) => {
            if (!cell?.f) return
            const v = cell.v
            if (v === undefined || v === null || (typeof v === 'string' && v.startsWith('#'))) found.push(`${sheet.getSheetName()} ${a1(r, c)} ${cell.f} → ${String(v)}`)
          }))
          for (const issue of await w.__audit.issues(sheet.getSheetId())) found.push(`${sheet.getSheetName()} ${issue.cell} ${issue.rule}`)
        }
        return found
      }).catch((error: Error) => [`check failed: ${error.message}`])
    }
    expect(problems, `${title}, emptied: a formula errored or the error checks flagged a cell`).toEqual([])
    expect(await textReadAsNumbers(page), `${title}, emptied: text that Univer marks as a number stored as text`).toEqual([])

    // With TEMPLATE_SHOTS=<folder>, a picture of every emptied sheet too (in <folder>/emptied).
    const shots = process.env.TEMPLATE_SHOTS
    if (!shots) continue
    mkdirSync(join(shots, 'emptied'), { recursive: true })
    const names = await page.evaluate(() => (window as unknown as { __sheet: { getActiveWorkbook(): { getSheets(): Array<{ getSheetName(): string }> } } }).__sheet.getActiveWorkbook().getSheets().map((sheet) => sheet.getSheetName()))
    for (const name of names) {
      await page.evaluate((n) => (window as unknown as { __sheet: { getActiveWorkbook(): { getSheetByName(n: string): { activate(): void } } } }).__sheet.getActiveWorkbook().getSheetByName(n).activate(), name)
      await page.waitForTimeout(700)
      await page.screenshot({ path: join(shots, 'emptied', `${title}--${name}`.replace(/[^\w-]+/g, '-') + '.png') })
    }
  }
})
