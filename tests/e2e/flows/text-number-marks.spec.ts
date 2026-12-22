import { expect, test } from '../fixtures'

/**
 * One "number stored as text" mark, and only where Excel has one. Univer's own green corner
 * (and its pop-up) also fired on formula results that merely look like a number or a date,
 * such as "Jan 2024" from TEXT(); it is switched off (src/univer/setup.ts) and the app's
 * Error Checking marks typed numbers stored as text, as before.
 */
test('a formula result that looks like a date gets no mark; a typed number stored as text is still flagged', async ({ app: page }) => {
  type Cell = { markers?: { tl?: unknown } } | null
  const state = () => page.evaluate(async () => {
    const w = window as unknown as {
      __sheet: { getActiveWorkbook(): { getActiveSheet(): { getSheetId(): string; getSheet(): { getCell(r: number, c: number): Cell }; getRange(a: string): { getValue(): unknown } } } }
      __audit: { issues(id: string): Promise<Array<{ cell: string; rule: string }>> }
    }
    const sheet = w.__sheet.getActiveWorkbook().getActiveSheet()
    const marked = (r: number, c: number) => !!sheet.getSheet().getCell(r, c)?.markers?.tl
    return {
      values: ['A1', 'A2', 'A3'].map((a) => sheet.getRange(a).getValue()),
      univerMarks: { A1: marked(0, 0), A2: marked(1, 0), A3: marked(2, 0) },
      issues: (await w.__audit.issues(sheet.getSheetId())).map((i) => `${i.cell} ${i.rule}`).sort(),
    }
  })
  await page.evaluate(() => {
    const sheet = (window as unknown as { __sheet: { getActiveWorkbook(): { getActiveSheet(): { getRange(a: string): { setValue(v: unknown): void } } } } }).__sheet.getActiveWorkbook().getActiveSheet()
    sheet.getRange('A1').setValue({ f: '=TEXT(DATE(2024,1,5),"mmm yyyy")' })
    sheet.getRange('A2').setValue({ f: '=TEXT(12,"0")' })
    // A number typed with a leading apostrophe: text (type 4), as Univer stores '123.
    sheet.getRange('A3').setValue({ v: '123', t: 4 })
  })
  await expect.poll(state, { timeout: 20_000 }).toEqual({
    values: ['Jan 2024', '12', '123'],
    univerMarks: { A1: false, A2: false, A3: false },
    issues: ['A3 numberAsText'],
  })
})
