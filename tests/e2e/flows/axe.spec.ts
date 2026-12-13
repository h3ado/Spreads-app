import AxeBuilder from '@axe-core/playwright'
import type { Page } from '@playwright/test'
import { expect, openApp, ribbonTab, test } from '../fixtures'

/**
 * axe-core (WCAG 2.1 A/AA rules) over the app's own UI: the file bar, ribbon, formula
 * bar, sheet tabs, status bar and the panels opened below. The grid itself is a canvas
 * Univer draws; axe sees only its hidden editor, which src/a11y names.
 */
async function scan(page: Page): Promise<string[]> {
  const results = await new AxeBuilder({ page }).withTags(['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa']).analyze()
  return results.violations.map((v) => `${v.id} (${v.impact}): ${v.help} — ${v.nodes.slice(0, 5).map((n) => n.target.join(' ')).join(' | ')}${v.nodes.length > 5 ? ` …+${v.nodes.length - 5}` : ''}`)
}

test('axe: main screen has no WCAG A/AA violations', async ({ page }) => {
  await openApp(page)
  expect(await scan(page)).toEqual([])
})

test('axe: every ribbon tab has no WCAG A/AA violations', async ({ page }) => {
  await openApp(page)
  const found: string[] = []
  for (const tab of ['Start', 'Insert', 'Page Layout', 'Formulas', 'Data', 'View', 'Finance', 'Review', 'Developer', 'Help']) {
    await ribbonTab(page, tab)
    found.push(...(await scan(page)).map((v) => `${tab}: ${v}`))
  }
  expect([...new Set(found)]).toEqual([])
})

test('axe: Customise panel and Check Accessibility panel', async ({ page }) => {
  await openApp(page)
  await page.getByRole('button', { name: 'Customise' }).click()
  await expect(page.getByRole('dialog', { name: /Customise/ })).toBeVisible()
  const customise = await scan(page)
  await page.keyboard.press('Escape')
  await ribbonTab(page, 'Review')
  await page.getByRole('button', { name: /Check Accessibility/ }).first().click()
  await expect(page.getByText(/Good to go|Investigate|issues?/).first()).toBeVisible()
  const checker = await scan(page)
  expect({ customise, checker }).toEqual({ customise: [], checker: [] })
})
