import { expect, test } from '../fixtures'

/** New from Template… › Functions: every formula on every sheet computes, and the spills fill. */
test('Functions template: opens from the gallery and every result computes', async ({ app: page }) => {
  await page.getByRole('button', { name: 'New from Template…' }).click()
  const gallery = page.getByRole('dialog', { name: 'New from Template' })
  await gallery.getByText(/^A tour of the most useful functions, each with/).click()
  await expect(page).toHaveTitle(/^Functions – Spreads/)
  const report = await page.waitForFunction(() => {
    const wb = (window as unknown as { __sheet: { getActiveWorkbook(): { getSheets(): Array<{ getSheetName(): string; getRange(r: number, c: number, h: number, w: number): { getCellDatas(): Array<Array<{ f?: string; v?: unknown } | null>> } }> } } }).__sheet.getActiveWorkbook()
    const out: Record<string, { formulas: number; bad: string[] }> = {}
    for (const sheet of wb.getSheets()) {
      const bad: string[] = []
      let formulas = 0
      sheet.getRange(0, 0, 70, 14).getCellDatas().forEach((row, r) => row.forEach((cell, c) => {
        if (!cell?.f) return
        formulas++
        const v = cell.v
        if (v === undefined || v === null || v === '' || (typeof v === 'string' && v.startsWith('#'))) bad.push(`${r + 1}:${c + 1} ${cell.f} → ${String(v)}`)
      }))
      out[sheet.getSheetName()] = { formulas, bad }
    }
    return Object.values(out).every((s) => s.bad.length === 0) && out['Finance']?.formulas > 10 ? out : null
  }, null, { timeout: 30_000 }).then((h) => h.jsonValue()).catch(() => null)
  expect(report, 'a formula in the Functions template returned an error or nothing').not.toBeNull()
  // Spills and a few known answers.
  const values = await page.evaluate(() => {
    const wb = (window as unknown as { __sheet: { getActiveWorkbook(): { getSheetByName(n: string): { getRange(a: string): { getValues(): unknown[][] } } } } }).__sheet.getActiveWorkbook()
    const get = (sheet: string, a: string) => wb.getSheetByName(sheet).getRange(a).getValues().flat()
    return { regions: get('Arrays', 'D10:D13'), north: get('Arrays', 'D19:D22'), southRevenue: get('Math & Stats', 'D13')[0], payment: get('Finance', 'D22')[0] }
  })
  expect(values.regions).toEqual(['North', 'South', 'East', 'West'])
  expect(values.north).toEqual(['Maya', 'Maya', 'Liam', 'Maya'])
  expect(values.southRevenue).toBe(1457.5)
  expect(values.payment as number).toBeCloseTo(1498.88, 2)
})
