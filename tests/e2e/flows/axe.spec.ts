import AxeBuilder from '@axe-core/playwright'
import type { Page } from '@playwright/test'
import { expect, ribbonTab, test } from '../fixtures'

/**
 * axe-core (WCAG 2.1 A/AA rules) over the app's own UI: the file bar, ribbon, formula
 * bar, sheet tabs, status bar and the panels opened below, in the light and dark schemes.
 * The grid itself is a canvas Univer draws; axe sees only its hidden editor, which src/a11y
 * names. Univer's own markup that breaks a rule is repaired in src/a11y/labels.ts.
 */
async function scan(page: Page): Promise<string[]> {
  // Univer fades ribbon controls in when a tab opens; a half-faded label would be measured
  // as low contrast. Wait for finite animations to end (spinners and carets loop forever).
  await page.waitForFunction(() =>
    document.getAnimations().every((a) => a.playState !== 'running' || a.effect?.getComputedTiming().iterations === Infinity),
  )
  const results = await new AxeBuilder({ page }).withTags(['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa']).analyze()
  // One known exception: Univer renders some Radix menu triggers (font, font size, number format,
  // borders, all sheets) as a plain div or link (usually wrapping a real button), with
  // aria-expanded/aria-haspopup on it. Radix owns those attributes; moving them to the button stopped menus from closing.
  // Only that rule, on only role-less div/a/span triggers carrying those attributes, is skipped.
  const radixWrapper = (html: string) => /^<(div|a|span)\b[^>]*\baria-(expanded|haspopup)=/.test(html) && !/^<[^>]*\brole=/.test(html)
  for (const v of results.violations) if (v.id === 'aria-allowed-attr') v.nodes = v.nodes.filter((n) => !radixWrapper(n.html))
  results.violations = results.violations.filter((v) => v.nodes.length > 0)
  return results.violations.map((v) => `${v.id} (${v.impact}): ${v.help} — ${v.nodes.slice(0, 5).map((n) => n.target.join(' ')).join(' | ')}${v.nodes.length > 5 ? ` …+${v.nodes.length - 5}` : ''}`)
}

for (const theme of ['light', 'dark'] as const) {
  test.describe(`${theme} scheme`, () => {
    test.use({ appTheme: theme })

    test('axe: main screen has no WCAG A/AA violations', async ({ app: page }) => {
      expect(await scan(page)).toEqual([])
    })

    test('axe: every ribbon tab has no WCAG A/AA violations', async ({ app: page }) => {
      const found: string[] = []
      for (const tab of ['Start', 'Insert', 'Page Layout', 'Formulas', 'Data', 'View', 'Finance', 'Review', 'Developer', 'Help']) {
        await ribbonTab(page, tab)
        found.push(...(await scan(page)).map((v) => `${tab}: ${v}`))
      }
      expect([...new Set(found)]).toEqual([])
    })

    test('axe: Customise panel and Check Accessibility panel', async ({ app: page }) => {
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
  })
}
