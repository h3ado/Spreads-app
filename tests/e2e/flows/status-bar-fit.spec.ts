import { expect, test } from '../fixtures'

/**
 * The status bar in a narrow window (app.css, "The status bar in a narrow window"): the sheet
 * tabs stay, nothing is drawn over anything else, and the other items give way by width.
 */
test('status bar: nothing overlaps and the sheet tab stays, from phone width to wide', async ({ app: page }) => {
  const boxes = () => page.evaluate(() => {
    const footer = document.querySelector('[data-u-comp=slide-tab-bar]')!.closest('footer')!
    const box = (el: Element | null) => {
      if (!el) return null
      const b = el.getBoundingClientRect()
      return b.width > 0 && getComputedStyle(el).display !== 'none' ? { left: Math.round(b.left), right: Math.round(b.right) } : null
    }
    return {
      tab: box(footer.querySelector('[data-u-comp=slide-tab-item]')),
      notebook: box(footer.querySelector('.nb-sheet-tab')),
      status: box(footer.querySelector('.a11y-status')),
      statusText: getComputedStyle(footer.querySelector('.a11y-status')!).fontSize,
      views: box(footer.querySelector('.sa-status-views')),
      zoom: box(footer.querySelector('[aria-label="Zoom out"]')),
      width: window.innerWidth,
    }
  })
  for (const width of [501, 581, 720, 860, 1200]) {
    await page.setViewportSize({ width, height: 700 })
    // The Accessibility button and the view buttons re-attach on a timer.
    await page.waitForTimeout(2300)
    const b = await boxes()
    expect(b.tab, `sheet tab at ${width}`).not.toBeNull()
    expect(b.tab!.right - b.tab!.left, `sheet tab width at ${width}`).toBeGreaterThan(40)
    // Left to right, each visible item ends before the next begins, and all of it is inside the window.
    const order = [b.tab, b.notebook, b.status, b.views, b.zoom].filter((x): x is { left: number; right: number } => x !== null)
    for (let i = 1; i < order.length; i++) expect(order[i].left, `item ${i} at ${width}`).toBeGreaterThanOrEqual(order[i - 1].right - 1)
    expect(order[order.length - 1].right).toBeLessThanOrEqual(width)
    // Wide: the words. Under 900px: a mark. Under 700px: gone, with the page-view buttons back from 800px.
    expect(b.status === null, `status hidden at ${width}`).toBe(width < 700)
    if (b.status) expect(b.statusText === '0px', `status is a mark at ${width}`).toBe(width < 900)
    expect(b.views === null, `views hidden at ${width}`).toBe(width < 800)
  }
})
