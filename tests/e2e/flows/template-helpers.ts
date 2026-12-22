import { mkdirSync } from 'node:fs'
import { join } from 'node:path'
import type { Page } from '@playwright/test'
import { expect } from '../fixtures'

/**
 * Opens a template from New from Template… by its title and requires a clean workbook:
 * every formula computes, the background error checks (window.__audit.issues) flag nothing,
 * no sample value breaks its own dropdown or number rule, and no circular reference is reported.
 *
 * With TEMPLATE_SHOTS=<folder> in the environment it also saves a picture of every sheet there
 * (`<title>--<sheet>.png`), for looking the templates over.
 *
 * The page should accept dialogs (`page.on('dialog', (d) => void d.accept())`): opening a
 * template over an edited workbook asks first.
 */
export async function expectTemplateClean(page: Page, title: string): Promise<void> {
  await page.getByRole('button', { name: 'New from Template…' }).click()
  const gallery = page.getByRole('dialog', { name: 'New from Template' })
  const escaped = title.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
  await gallery.locator('.wb-card').filter({ has: page.locator('strong', { hasText: new RegExp(`^${escaped}$`) }) }).click()
  await expect(page).toHaveTitle(new RegExp(`^${escaped} – Spreads`))
  let problems: string[] = ['not checked']
  for (let tries = 0; tries < 30 && problems.length; tries++) {
    if (tries) await page.waitForTimeout(500)
    problems = await page.evaluate(async () => {
      type Range = { getCellDatas(): Array<Array<{ f?: string; v?: unknown } | null>>; getValidatorStatus?(): Promise<Array<Array<string | null | undefined>>> }
      type Sheet = { getSheetName(): string; getSheetId(): string; getMaxRows(): number; getMaxColumns(): number; getRange(r: number, c: number, h: number, w: number): Range }
      const w = window as unknown as { __sheet: { getActiveWorkbook(): { getSheets(): Sheet[] } }; __audit: { issues(id: string): Promise<Array<{ cell: string; rule: string }>>; circularReferences(): Promise<Array<{ cell: string }>> } }
      const found: string[] = []
      const a1 = (r: number, c: number) => `${c >= 26 ? String.fromCharCode(64 + Math.floor(c / 26)) : ''}${String.fromCharCode(65 + (c % 26))}${r + 1}`
      for (const sheet of w.__sheet.getActiveWorkbook().getSheets()) {
        const range = sheet.getRange(0, 0, Math.min(80, sheet.getMaxRows()), Math.min(40, sheet.getMaxColumns()))
        range.getCellDatas().forEach((row, r) => row.forEach((cell, c) => {
          if (!cell?.f) return
          const v = cell.v
          if (v === undefined || v === null || (typeof v === 'string' && v.startsWith('#'))) found.push(`${sheet.getSheetName()} ${a1(r, c)} ${cell.f} → ${String(v)}`)
        }))
        for (const issue of await w.__audit.issues(sheet.getSheetId())) found.push(`${sheet.getSheetName()} ${issue.cell} ${issue.rule}`)
        const statuses = (await range.getValidatorStatus?.()) ?? []
        statuses.forEach((row, r) => row.forEach((status, c) => {
          if (status === 'invalid') found.push(`${sheet.getSheetName()} ${a1(r, c)} breaks its dropdown or number rule`)
        }))
      }
      // A conditional format must not be read as a loop (src/functions/other-formula-trees.ts).
      for (const loop of await w.__audit.circularReferences()) found.push(`circular reference reported at ${loop.cell}`)
      return found
    }).catch((error: Error) => [`check failed: ${error.message}`])
  }
  expect(problems, `${title}: a formula errored, the error checks flagged a cell, or a value breaks its validation`).toEqual([])

  const shots = process.env.TEMPLATE_SHOTS
  if (!shots) return
  mkdirSync(shots, { recursive: true })
  const names = await page.evaluate(() => (window as unknown as { __sheet: { getActiveWorkbook(): { getSheets(): Array<{ getSheetName(): string }> } } }).__sheet.getActiveWorkbook().getSheets().map((s) => s.getSheetName()))
  for (const name of names) {
    await page.evaluate((n) => (window as unknown as { __sheet: { getActiveWorkbook(): { getSheetByName(n: string): { activate(): void } } } }).__sheet.getActiveWorkbook().getSheetByName(n).activate(), name)
    await page.waitForTimeout(700)
    await page.screenshot({ path: join(shots, `${title}--${name}`.replace(/[^\w-]+/g, '-') + '.png') })
  }
}
