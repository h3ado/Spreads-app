import { EXCEL_RIBBON, groupCells } from '../../../src/univer/ribbon-layout'
import { cellPoint, clickCell, contextMenu, expect, RIBBON_TOOLBAR, ribbonTab, test } from '../fixtures'

/**
 * The icon kit (src/icons/art-tabs-b.ts) draws every button of the View, Finance, Review,
 * Developer and Help tabs, and the icons of the right-click menus: each shows a kit
 * `<svg class="sa-ico">`, not a line drawing.
 */

/** Buttons whose icon key belongs to another tab's drawings (art-tabs-a.ts: Insert, Page Layout). */
const DRAWN_ELSEWHERE = new Set([
  'objects.menu.controls.developer', // objects-controls-icon, Insert › Controls
  'print.view.break-preview', // print-breakview-icon, Page Layout › Print
  'sheet.menu.worksheet-background-image', // AddImageIcon, Insert › Pictures
])

const TABS: Array<[string, string]> = [['View', 'ribbon.view'], ['Finance', 'ribbon.finance'], ['Review', 'ribbon.review'], ['Developer', 'ribbon.developer'], ['Help', 'ribbon.help']]

for (const [name, key] of TABS) {
  test(`${name} tab: every button shows a kit icon`, async ({ app: page }) => {
    await ribbonTab(page, name)
    const ids = [...new Set(EXCEL_RIBBON.find((t) => t.key === key)!.groups.flatMap((g) => groupCells(g).map((c) => c.id)))].filter((id) => !DRAWN_ELSEWHERE.has(id))
    const report = await page.evaluate(({ ids, toolbar }) => ids.map((id) => {
      // Univer's View tab ids sometimes carry a suffix (print.view.break-preview.view-tab): match the prefix.
      const el = document.querySelector(`${toolbar} [data-u-command="${id}"]`) ?? document.querySelector(`${toolbar} [data-u-command^="${id}"]`)
      return { id, drawn: !!el, kit: !!el?.querySelector('svg.sa-ico'), other: !!el?.querySelector('svg:not(.sa-ico)') }
    }), { ids, toolbar: RIBBON_TOOLBAR })
    const drawn = report.filter((r) => r.drawn)
    expect(drawn.length).toBeGreaterThan(0)
    expect(drawn.filter((r) => !r.kit).map((r) => r.id), 'buttons without a kit icon').toEqual([])
  })
}

/** Context-menu entries whose icon is another tab's drawing (Insert: link, chart, pivot, picture; Data: linked types). */
const MENU_ELSEWHERE = /^(Link|Insert Link|Chart|Insert Chart|Sparklines?|PivotTable|Data Type|Linked Data|Paste Linked Picture)/i

test('cell, row and column context menus: every icon is the kit\'s', async ({ app: page }) => {
  const menuIcons = async (menu: import('@playwright/test').Locator) => menu.evaluate((root, skip) => {
    const rows = [...root.querySelectorAll('li, [role=menuitem], button')].filter((el) => el.querySelector(':scope > svg, :scope > span svg, :scope > div svg'))
    const out: { label: string; kit: boolean }[] = []
    for (const row of rows) {
      const label = (row.textContent ?? '').trim()
      if (!label || new RegExp(skip, 'i').test(label)) continue
      // The item's icon leads the row; submenu arrows and check marks sit after the label.
      const svg = [...row.querySelectorAll('svg')].find((s) => s.getBoundingClientRect().left < row.getBoundingClientRect().left + 40)
      if (!svg) continue
      out.push({ label, kit: svg.classList.contains('sa-ico') })
    }
    return out
  }, MENU_ELSEWHERE.source)

  const cell = await contextMenu(page, 'B3')
  const cellIcons = await menuIcons(cell)
  expect(cellIcons.filter((i) => i.kit).length).toBeGreaterThan(5)
  expect(cellIcons.filter((i) => !i.kit).map((i) => i.label), 'cell menu items without a kit icon').toEqual([])
  await page.keyboard.press('Escape')

  for (const header of ['row', 'column'] as const) {
    // The row header left of A4, the column header above C1.
    const at = header === 'row' ? await cellPoint(page, 'A4') : await cellPoint(page, 'C1')
    const point = header === 'row' ? { x: at.x - 66, y: at.y } : { x: at.x, y: at.y - 22 }
    await clickCell(page, 'C4')
    await page.mouse.click(point.x, point.y, { button: 'right' })
    const menu = page.locator('section[dir=ltr]').filter({ hasText: header === 'row' ? /Selected Row/i : /Selected Col/i }).last()
    await expect(menu).toBeVisible()
    const icons = await menuIcons(menu)
    expect(icons.filter((i) => i.kit).length, header).toBeGreaterThan(5)
    expect(icons.filter((i) => !i.kit).map((i) => i.label), `${header} menu items without a kit icon`).toEqual([])
    await page.keyboard.press('Escape')
  }
})
