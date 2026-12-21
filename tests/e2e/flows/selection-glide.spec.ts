import type { Page } from '@playwright/test'
import { expect, focusGrid, select, test } from '../fixtures'

/**
 * Smoother movement (CLAUDE.md): the selection rectangle glides to its new cells
 * (src/univer/selection-glide.ts); with Animations off it is on the target at once.
 */

interface Box { startX: number; startY: number; endX: number; endY: number }
interface Sample { drawn: Box; target: Box; gliding: boolean }

/** Records where the selection rectangle is drawn on every frame while `act` runs, for `ms`. */
async function sampleSelection(page: Page, act: () => Promise<void>, ms = 450): Promise<Sample[]> {
  await page.evaluate((ms) => {
    const w = window as unknown as { __samples: Sample[]; __glide: { box(): Sample | null } }
    w.__samples = []
    const end = performance.now() + ms
    const step = () => {
      const box = w.__glide.box()
      if (box) w.__samples.push(box)
      if (performance.now() < end) requestAnimationFrame(step)
    }
    requestAnimationFrame(step)
  }, ms)
  await act()
  await page.waitForTimeout(ms + 100)
  return page.evaluate(() => (window as unknown as { __samples: Sample[] }).__samples)
}

async function setAnimations(page: Page, on: boolean) {
  await page.getByRole('button', { name: 'Settings', exact: true }).click()
  const panel = page.getByRole('dialog', { name: 'Settings', exact: true })
  const toggle = panel.getByRole('switch', { name: 'Animations' })
  if ((await toggle.isChecked()) !== on) await toggle.click()
  await page.keyboard.press('Escape')
  await expect(panel).toBeHidden()
  if (on) await expect(page.locator('html')).not.toHaveAttribute('data-reduce-motion')
  else await expect(page.locator('html')).toHaveAttribute('data-reduce-motion', '')
}

test('the selection glides to the next cell and lands exactly on it', async ({ app: page }) => {
  await select(page, 'B2')
  await focusGrid(page)
  await page.waitForTimeout(300)
  const start = await page.evaluate(() => (window as unknown as { __glide: { box(): Sample } }).__glide.box())
  expect(start.gliding).toBe(false)

  const samples = await sampleSelection(page, () => page.keyboard.press('ArrowDown'))
  const end = samples.at(-1)!
  // It ends exactly on B3, one row down.
  expect(end.gliding).toBe(false)
  expect(end.drawn).toEqual(end.target)
  expect(end.target.startY).toBeGreaterThan(start.target.startY)
  expect(end.target.startX).toBe(start.target.startX)
  // On the way it was drawn between B2 and B3.
  const between = samples.filter((s) => s.gliding && s.drawn.startY > start.target.startY + 0.5 && s.drawn.startY < end.target.startY - 0.5)
  expect(between.length, JSON.stringify(samples.map((s) => s.drawn.startY))).toBeGreaterThan(0)
  // The selection itself moved at once: only the drawing glides.
  expect(await page.evaluate(() => window.__sheet!.getActiveWorkbook()!.getActiveSheet().getActiveRange()!.getA1Notation())).toBe('B3')
})

test('a jump of more than 25 rows does not glide', async ({ app: page }) => {
  await select(page, 'B2')
  await focusGrid(page)
  await page.waitForTimeout(300)
  const samples = await sampleSelection(page, () => select(page, 'B60'))
  expect(samples.some((s) => s.gliding)).toBe(false)
})

test('with Animations off the selection is on the target at once', async ({ app: page }) => {
  await setAnimations(page, false)
  await select(page, 'C3')
  await focusGrid(page)
  await page.waitForTimeout(200)
  const samples = await sampleSelection(page, () => page.keyboard.press('Tab'))
  expect(samples.length).toBeGreaterThan(0)
  expect(samples.some((s) => s.gliding)).toBe(false)
  for (const s of samples.slice(-3)) expect(s.drawn).toEqual(s.target)
})

