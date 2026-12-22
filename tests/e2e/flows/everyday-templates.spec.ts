import { expect, test } from '../fixtures'

/**
 * The Personal and Business templates open from the gallery, every formula computes, and the
 * background error checks (window.__audit.issues) find nothing: no "omits adjacent cells" or
 * "inconsistent formula" flags on a fresh template.
 */
const TITLES = ['Expense report', 'Weekly timesheet', 'Net worth', 'Savings goals', 'Debt payoff planner', 'Habit tracker', 'Inventory', 'Sales pipeline', 'Grade book', 'Break-even analysis', 'Functions', 'Tutorial: functions and shortcuts']

test('every Personal and Business template computes with no error flags', async ({ app: page }) => {
  test.setTimeout(180_000)
  page.on('dialog', (dialog) => void dialog.accept())
  for (const title of TITLES) {
    await page.getByRole('button', { name: 'New from Template…' }).click()
    const gallery = page.getByRole('dialog', { name: 'New from Template' })
    await gallery.locator('.wb-card').filter({ has: page.locator('strong', { hasText: new RegExp(`^${title}$`) }) }).click()
    await expect(page).toHaveTitle(new RegExp(`^${title} – Spreads`))
    let problems: string[] = ['not checked']
    for (let tries = 0; tries < 30 && problems.length; tries++) {
      if (tries) await page.waitForTimeout(500)
      problems = await page.evaluate(async () => {
        type Sheet = { getSheetName(): string; getSheetId(): string; getMaxRows(): number; getMaxColumns(): number; getRange(r: number, c: number, h: number, w: number): { getCellDatas(): Array<Array<{ f?: string; v?: unknown } | null>> } }
        const w = window as unknown as { __sheet: { getActiveWorkbook(): { getSheets(): Sheet[] } }; __audit: { issues(id: string): Promise<Array<{ cell: string; rule: string }>> } }
        const found: string[] = []
        for (const sheet of w.__sheet.getActiveWorkbook().getSheets()) {
          sheet.getRange(0, 0, Math.min(60, sheet.getMaxRows()), Math.min(36, sheet.getMaxColumns())).getCellDatas().forEach((row, r) => row.forEach((cell, c) => {
            if (!cell?.f) return
            const v = cell.v
            if (v === undefined || v === null || (typeof v === 'string' && v.startsWith('#'))) found.push(`${sheet.getSheetName()} ${r + 1}:${c + 1} ${cell.f} → ${String(v)}`)
          }))
          for (const issue of await w.__audit.issues(sheet.getSheetId())) found.push(`${sheet.getSheetName()} ${issue.cell} ${issue.rule}`)
        }
        return found
      }).catch((error: Error) => [`check failed: ${error.message}`])
    }
    expect(problems, `${title}: a formula errored or the error checks flagged a cell`).toEqual([])
  }
})
