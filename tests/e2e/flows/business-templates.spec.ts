import type { ICellData } from '@univerjs/presets'
import type { Page } from '@playwright/test'
import { MORE_BUSINESS_TEMPLATES } from '../../../src/workbook/templates/business'
import { cellValue, expect, sheetNames, test } from '../fixtures'
import { expectTemplateClean } from './template-helpers'

/**
 * The Business group's later templates (src/workbook/templates/business.ts).
 *
 * Each opens from the gallery with every formula computed, nothing for the background error
 * checks to flag, no sample value outside its own dropdown and no circular reference (see
 * expectTemplateClean). No cell carries Univer's own "number stored as text" mark, the sample
 * data comes to the results worked out by hand below, the accessibility checker finds no
 * error or warning, and with every yellow input emptied no formula is left showing an error.
 */
const GROUPS: Record<string, string[]> = {
  'money and people': ['Cash flow forecast', 'Profit and loss', 'Quote', 'Staff rota'],
  'tracking': ['Leave tracker', 'OKR tracker', 'Risk register', 'Issue tracker'],
  'pricing and reporting': ['Billable hours', 'Price list', 'KPI scorecard', 'Asset register'],
}

/** What the sample data comes to: a cell, its value, and its sheet when that is not the first. None depends on today's date. */
const RESULTS: Record<string, Array<[cell: string, value: string | number, sheet?: string]>> = {
  // 12,000 to start with; the balance is lowest in April, when tax is due, and never below zero.
  'Cash flow forecast': [['B7', 'Jan \'26'], ['F4', 10900], ['F5', 'Apr \'26'], ['J4', 0], ['J5', 29600], ['N13', 285800], ['N21', 268200], ['N22', 17600]],
  // 20% tax on an operating profit of 75,160; August is the thinnest month.
  'Profit and loss': [['F4', 723000], ['F5', 60128], ['J4', 377400 / 723000], ['J5', 60128 / 723000], ['N28', 75160], ['N31', 15032], ['I32', 1248], ['S29', 11784]],
  // 6 × 780 less 10% is 4,212; discounts of 468 + 380 + 216.
  Quote: [['F16', 4212], ['A24', 'Includes discounts of 1,064.00'], ['F24', 15866], ['F26', 3173.2], ['F27', 19039.2], ['F29', 5711.76], ['F30', 13327.44]],
  // Four people on the Sunday, which is the minimum, so no day is short.
  'Staff rota': [['C7', 'Mon 5'], ['I7', 'Sun 11'], ['J10', 42], ['L12', 577.5], ['I19', 4], ['G4', 280], ['G5', 0], ['K4', 4800]],
  // 6 to 17 April is ten weekdays less the holiday on the 6th; 21 to 31 December is nine less the 25th.
  'Leave tracker': [['E7', 9, 'Requests'], ['E16', 8, 'Requests'], ['B4', 44], ['B5', 3], ['B6', 0], ['E11', 3], ['E14', 0], ['D14', 3], ['F16', 3]],
  // From 5.0% to 3.4% against a target of 3.0% is 80% of the way.
  'OKR tracker': [['F11', 0.8], ['F8', 0.75], ['F14', 0.645], ['G15', 'Done'], ['G16', 'Off track'], ['B5', (0.75 + 0.645 + (0.6471 + 0.84 + 0.8333) / 3) / 3], ['C5', 'On track']],
  // Eight of the ten risks are open; the square for likelihood 4, impact 4 holds one of them.
  'Risk register': [['F11', 16], ['G11', 'Critical'], ['G15', 'Low'], ['M10', 3], ['M12', 8], ['C4', 8], ['C5', 4], ['P17', 1], ['Q18', 1], ['M16', '']],
  // Closed in 1, 8, 11, 3 and 3 days: 5.2 on average. One open issue is past its target.
  'Issue tracker': [['H9', 8], ['I9', 5], ['J9', 'Late'], ['J13', 'Late'], ['J17', 'OK'], ['C4', 1], ['C5', 5.2], ['M15', 4], ['M16', 2], ['M17', 1], ['M18', 5]],
  // 3.5 hours at 85; 9.5 unbilled hours at 95 for the third client.
  'Billable hours': [['E9', 85], ['F9', 297.5], ['K11', 13.5], ['M11', 902.5], ['B4', 56.5], ['B5', 5207.5], ['B6', 2432.5]],
  // A 40% margin on a cost of 12 is a price of 20, which is a markup of two thirds.
  'Price list': [['D10', 4.81], ['E14', 2.8 / 16.8], ['H8', 672], ['B4', 3568.5], ['B5', 3568.5 / 6001], ['K10', 20], ['K11', 2 / 3], ['K18', 1]],
  // Lower is better for the fourth KPI: 2.5% over 2.1%. One KPI of the eight is off target.
  'KPI scorecard': [['G9', 1.0496], ['G11', 0.9167], ['G12', 1.1905], ['H14', 'Off target'], ['J9', '▲ 9%'], ['J11', '▲ 6%'], ['J12', '▼ 19%'], ['J15', '►'], ['E4', 3], ['E5', 4], ['E6', 1], ['B5', 7.7943 / 8]],
  // (28,000 − 4,000) ÷ 6 years; the chairs and the laptops are past their lives, so the year's charge leaves them out.
  'Asset register': [['I8', 4000], ['I11', 3600 / 7], ['K12', 2400], ['L13', 600], ['M12', 'Fully depreciated'], ['M8', 'In use'], ['F4', 95800], ['J4', 10890 + 3600 / 7], ['P8', 32200]],
}

type Run = [row: number, column: number, width: number]
type Book = { getSheets(): Array<{ getSheetName(): string; getMaxRows(): number; getMaxColumns(): number; getRange(r: number, c: number, h: number, w: number): { getCellDatas(): Array<Array<{ f?: string; v?: unknown } | null>>; clearContent(): void } }> }
type Checker = { run(): Promise<{ issues: Array<{ rule: string; severity: string; target: string; message: string }> } | null> }

/** The yellow input cells of each sheet of a template, as runs along the rows. */
function inputRuns(title: string): Array<{ name: string; runs: Run[] }> {
  const data = MORE_BUSINESS_TEMPLATES.find((t) => t.title === title)!.build()
  return data.sheetOrder!.map((id) => {
    const sheet = data.sheets![id]!
    const runs: Run[] = []
    for (const [row, cells] of Object.entries(sheet.cellData as Record<number, Record<number, ICellData>>)) {
      const columns = Object.entries(cells).filter(([, cell]) => (cell.s as { bg?: { rgb?: string } } | undefined)?.bg?.rgb === '#FFF2CC').map(([column]) => Number(column)).sort((a, b) => a - b)
      for (const column of columns) {
        const last = runs[runs.length - 1]
        if (last && last[0] === Number(row) && last[1] + last[2] === column) last[2] += 1
        else runs.push([Number(row), column, 1])
      }
    }
    return { name: sheet.name!, runs }
  })
}

/**
 * The cells Univer itself marks as a number stored as text (a green corner, and a "convert to
 * number" prompt when the cell is selected): text it could read as a number or a date, such as
 * a month written "Jan 26". The background error checks leave formula results alone, so they
 * do not report these.
 */
function textNumberMarks(page: Page): Promise<string[]> {
  return page.evaluate(() => {
    type Marked = { v?: unknown; markers?: { tl?: unknown } } | null
    type Sheet = { getSheetName(): string; getMaxRows(): number; getMaxColumns(): number; getSheet(): { getCell(row: number, column: number): Marked } }
    const wb = (window as unknown as { __sheet: { getActiveWorkbook(): { getSheets(): Sheet[] } } }).__sheet.getActiveWorkbook()
    const out: string[] = []
    const a1 = (r: number, c: number) => `${c >= 26 ? String.fromCharCode(64 + Math.floor(c / 26)) : ''}${String.fromCharCode(65 + (c % 26))}${r + 1}`
    for (const sheet of wb.getSheets()) {
      const model = sheet.getSheet()
      for (let r = 0; r < Math.min(80, sheet.getMaxRows()); r++) {
        for (let c = 0; c < Math.min(40, sheet.getMaxColumns()); c++) {
          const cell = model.getCell(r, c)
          if (cell?.markers?.tl) out.push(`${sheet.getSheetName()}!${a1(r, c)} "${String(cell.v)}"`)
        }
      }
    }
    return out
  })
}

/** Every formula's value, sheet by sheet, as `Sheet!A1=value`. */
function formulaValues(page: Page): Promise<string[]> {
  return page.evaluate(() => {
    const wb = (window as unknown as { __sheet: { getActiveWorkbook(): Book } }).__sheet.getActiveWorkbook()
    const out: string[] = []
    const a1 = (r: number, c: number) => `${c >= 26 ? String.fromCharCode(64 + Math.floor(c / 26)) : ''}${String.fromCharCode(65 + (c % 26))}${r + 1}`
    for (const sheet of wb.getSheets()) {
      sheet.getRange(0, 0, Math.min(80, sheet.getMaxRows()), Math.min(40, sheet.getMaxColumns())).getCellDatas().forEach((row, r) => row.forEach((cell, c) => {
        if (cell?.f) out.push(`${sheet.getSheetName()}!${a1(r, c)}=${String(cell.v ?? '')}`)
      }))
    }
    return out
  })
}

/** Empties every yellow cell, waits for the recalculation, and returns the formulas' values. */
async function clearInputs(page: Page, title: string): Promise<string[]> {
  const before = (await formulaValues(page)).join('\n')
  await page.evaluate((sheets) => {
    const wb = (window as unknown as { __sheet: { getActiveWorkbook(): Book } }).__sheet.getActiveWorkbook()
    for (const { name, runs } of sheets) {
      const sheet = wb.getSheets().find((s) => s.getSheetName() === name)!
      for (const [row, column, width] of runs) sheet.getRange(row, column, 1, width).clearContent()
    }
  }, inputRuns(title))
  // Recalculated: the values have changed and three reads in a row agree.
  let last: string[] = []
  let agreed = 0
  await expect.poll(async () => {
    const now = await formulaValues(page)
    agreed = now.join('\n') === last.join('\n') ? agreed + 1 : 0
    last = now
    return agreed >= 2 && now.join('\n') !== before
  }, { message: `${title}: recalculated after its inputs were emptied`, intervals: [300] }).toBe(true)
  return last
}

for (const [group, titles] of Object.entries(GROUPS)) {
  test(`business templates open clean: ${group}`, async ({ app: page }) => {
    test.setTimeout(180_000)
    page.on('dialog', (dialog) => void dialog.accept())
    for (const title of titles) {
      await expectTemplateClean(page, title)
      expect(await textNumberMarks(page), `${title}: text that Univer marks as a number`).toEqual([])

      const first = (await sheetNames(page))[0]
      for (const [cell, value, sheet = first] of RESULTS[title]) {
        const found = await cellValue(page, cell, sheet)
        if (typeof value === 'number') expect(found, `${title}: ${sheet}!${cell}`).toBeCloseTo(value, 6)
        else expect(found ?? '', `${title}: ${sheet}!${cell}`).toBe(value)
      }

      // Alt text on the charts and readable colours; tips (yellow input cells) do not count.
      const serious = await page.evaluate(async () => {
        const result = await (window as unknown as { __a11y: Checker }).__a11y.run()
        return result ? result.issues.filter((issue) => issue.severity !== 'tip').map((issue) => `${issue.rule} ${issue.target}: ${issue.message}`) : ['the checker did not run']
      })
      expect(serious, `${title}: accessibility errors and warnings`).toEqual([])

      const emptied = await clearInputs(page, title)
      expect(emptied.filter((value) => /=#/.test(value)), `${title}: formulas in error once the inputs are emptied`).toEqual([])
    }
  })
}
