import { describe, expect, it } from 'vitest'
import type { PrintSettings } from '../../src/print/model'
import { paginate } from '../../src/print/paginate'
import { hfKey, withSection } from '../../src/print/pagelayout/headerfooter'
import {
  bandOf, buildGrid, cellAt, columnX, draggedMargin, extentOf, fillRange, GAP, pageIndexAt, pagesInView, pageStart, rangeOnPage, rowY, rulerTicks,
  type ViewMetrics, wholeMerges, zoomedPlace,
} from '../../src/print/pagelayout/model'
import { type FakeSheet, fakeSheet, filled } from './helpers'

const metrics = (sheet: ReturnType<typeof fakeSheet>): ViewMetrics => {
  const total = (size: (i: number) => number) => (index: number) => {
    let sum = 0
    for (let i = 0; i < index; i++) sum += size(i)
    return sum
  }
  return { ...sheet, rowTop: total((r) => sheet.rowHeight(r)), columnLeft: total((c) => sheet.columnWidth(c)) }
}
const reach = { row: 0, column: 0, extraDown: 1, extraAcross: 1 }
// Letter, normal margins: 7.1 x 9.5 inches of body = 511.2 x 684 pt: 10 columns of 48 pt, 45 rows of 15 pt.
const grid = (spec: FakeSheet, settings: PrintSettings = {}, more = {}) => buildGrid(fakeSheet(spec), settings, { ...reach, ...more })

describe('which pages there are', () => {
  it('a blank sheet: the page of A1, and one more across and down, none printed', () => {
    const g = grid({})
    expect(g.columns).toEqual([{ start: 0, end: 9 }, { start: 10, end: 19 }])
    expect(g.rows).toEqual([{ start: 0, end: 44 }, { start: 45, end: 89 }])
    expect(g.page(0, 0).printed).toBe(false)
  })

  it('has the printed pages where printing has them, with their numbers, then blank ones', () => {
    const sheet = filled(100, 14)
    const printed = paginate(sheet, {})
    const g = buildGrid(sheet, {}, reach)
    expect(printed.pages).toHaveLength(6)
    expect([g.rows.length, g.columns.length]).toEqual([4, 3])
    for (const page of printed.pages) {
      const down = bandOf(g.rows, page.rows.start)
      const across = bandOf(g.columns, page.columns.start)
      const view = g.page(down, across)
      expect(view.printed).toBe(true)
      expect(view.page.number).toBe(page.number)
      expect(view.page.content.x).toBe(page.content.x)
      expect(view.page.content.y).toBe(page.content.y)
    }
    expect(g.page(3, 0).printed).toBe(false)
    expect(g.page(0, 2).printed).toBe(false)
  })

  it('goes as far as the active cell', () => {
    const g = grid({}, {}, { row: 123, column: 16 })
    expect(g.rows.at(-2)!.end).toBeGreaterThanOrEqual(123)
    expect(g.rows.at(-2)!.start).toBeLessThanOrEqual(123)
    expect(g.columns).toHaveLength(3)
  })

  it('stops at the end of the sheet', () => {
    const g = grid({ rows: 50, columns: 12 }, {}, { row: 49, column: 11, extraDown: 5, extraAcross: 5 })
    expect(g.rows.at(-1)).toEqual({ start: 45, end: 49 })
    expect(g.columns.at(-1)).toEqual({ start: 10, end: 11 })
  })

  it('keeps manual breaks, past the printed area too, and ignores them when fitting to pages', () => {
    expect(grid({ cells: { A1: 1 } }, { rowBreaks: [5, 60] }, { extraDown: 3 }).rows.map((r) => r.start)).toEqual([0, 5, 50, 60])
    expect(grid({ cells: { A1: 1 } }, { rowBreaks: [5], fitToPage: true }).rows[0]).toEqual({ start: 0, end: 44 })
  })

  it('a print area has pages of its own; the cells outside it are on pages that do not print', () => {
    const g = buildGrid(filled(60, 20), { printArea: ['C5:F20'] }, reach)
    expect(g.columns.slice(0, 2)).toEqual([{ start: 0, end: 1 }, { start: 2, end: 5 }])
    expect(g.rows.slice(0, 2)).toEqual([{ start: 0, end: 3 }, { start: 4, end: 19 }])
    expect(g.page(1, 1).printed).toBe(true)
    expect([g.page(0, 0), g.page(1, 0), g.page(0, 1), g.page(1, 2)].some((p) => p.printed)).toBe(false)
  })

  it('a centred page holds only the printed columns, so they are where they print', () => {
    const sheet = filled(10, 2)
    const g = buildGrid(sheet, { horizontalCentered: true }, reach)
    expect(g.columns[0]).toEqual({ start: 0, end: 2 })
    expect(g.page(0, 0).page.content.x).toBe(paginate(sheet, { horizontalCentered: true }).pages[0].content.x)
  })

  it('leaves out hidden rows', () => {
    const g = grid({ hiddenRows: Array.from({ length: 10 }, (_, i) => i + 5) })
    expect(g.rows[0]).toEqual({ start: 0, end: 54 })
  })
})

describe('cells and points', () => {
  const sheet = metrics(filled(100, 14, { hiddenRows: [3], hiddenColumns: [2] }))
  const settings: PrintSettings = { printTitles: { rows: '1:2' }, headings: true, scale: 80 }
  const g = buildGrid(sheet, settings, reach)

  it('the middle of every cell of a page is that cell', () => {
    for (const [down, across] of [[0, 0], [1, 1]]) {
      const { page } = g.page(down, across)
      for (let row = page.rows.start; row <= page.rows.end; row += 7) {
        for (let column = page.columns.start; column <= page.columns.end; column++) {
          if (!sheet.rowHeight(row) || !sheet.columnWidth(column)) continue
          const part = rangeOnPage(sheet, page, { startRow: row, endRow: row, startColumn: column, endColumn: column })!
          expect(cellAt(sheet, page, part.x + part.width / 2, part.y + part.height / 2)).toEqual({ row, column })
        }
      }
    }
  })

  it('repeated titles and margins are no cell; a drag there takes the nearest one', () => {
    const { page } = g.page(1, 0)
    expect(page.titleRows).toEqual({ start: 0, end: 1 })
    const y = page.content.y + (page.headings.height + 5) * page.scale
    expect(cellAt(sheet, page, columnX(sheet, page, 0) + 5, y)).toBeNull()
    expect(cellAt(sheet, page, 2, 2)).toBeNull()
    expect(cellAt(sheet, page, 2, 2, true)).toEqual({ row: page.rows.start, column: 0 })
    expect(cellAt(sheet, page, 9999, 9999, true)).toEqual({ row: page.rows.end, column: page.columns.end })
  })

  it('rows start below the headings and the titles, scaled', () => {
    const { page } = g.page(1, 0)
    expect(rowY(sheet, page, page.rows.start)).toBeCloseTo(page.content.y + (page.headings.height + 30) * 0.8)
  })

  it('a range over two pages is open where it goes on', () => {
    const { page } = g.page(0, 0)
    const part = rangeOnPage(sheet, page, { startRow: 0, endRow: 90, startColumn: 0, endColumn: 1 })!
    expect(part.open).toEqual({ top: false, bottom: true, left: false, right: false })
    expect(rangeOnPage(sheet, page, { startRow: 90, endRow: 91, startColumn: 0, endColumn: 1 })).toBeNull()
  })
})

describe('pages on the screen', () => {
  it('finds the page at a place', () => {
    expect(pageStart(0, 800)).toBe(GAP)
    expect(extentOf(2, 800)).toBe(GAP + 2 * (800 + GAP))
    for (const i of [0, 1, 5]) expect(pageIndexAt(pageStart(i, 800) + 10, 800, 9)).toBe(i)
    expect(pageIndexAt(-50, 800, 9)).toBe(0)
    expect(pageIndexAt(1e6, 800, 9)).toBe(8)
    expect(pagesInView(0, 1500, 800, 9)).toEqual([0, 1])
  })

  it('a zoom keeps the spot on its page; the gaps keep their size', () => {
    const at = pageStart(3, 800) + 200
    expect(zoomedPlace(at, 800, 1600)).toBe(pageStart(3, 1600) + 400)
    expect(zoomedPlace(zoomedPlace(at, 800, 320), 320, 800)).toBeCloseTo(at)
    const gap = pageStart(3, 800) + 806
    expect(zoomedPlace(gap, 800, 400)).toBe(pageStart(3, 400) + 406)
  })
})

describe('rulers', () => {
  it('counts inches from the margin, in eighths, both ways', () => {
    const ticks = rulerTicks(816, 67.2, 96)
    const labels = ticks.filter((t) => t.label)
    expect(labels.map((t) => t.label)).toEqual(['1', '2', '3', '4', '5', '6', '7'])
    expect(labels[0].at).toBeCloseTo(163.2)
    expect(ticks[1].at - ticks[0].at).toBeCloseTo(12)
    expect(ticks[0].at).toBeGreaterThanOrEqual(0)
    expect(ticks.find((t) => Math.abs(t.at - 67.2) < 0.01)).toMatchObject({ size: 'whole' })
  })

  it('thins its marks when zoomed out', () => {
    const ticks = rulerTicks(82, 7, 9.6)
    expect(ticks[1].at - ticks[0].at).toBeGreaterThanOrEqual(5)
    expect(ticks.filter((t) => t.label).map((t) => t.label)).toEqual(['5'])
  })

  it('a dragged margin is hundredths of an inch, never negative, and leaves some page', () => {
    const letter = { width: 612, height: 792 }
    expect(draggedMargin('left', 100, letter, 0.7)).toBe(1.39)
    expect(draggedMargin('right', 612 - 72, letter, 0.7)).toBe(1)
    expect(draggedMargin('top', -40, letter, 0.75)).toBe(0)
    expect(draggedMargin('left', 600, letter, 0.7)).toBe(7.3)
    expect(draggedMargin('bottom', 700, letter, 0.75)).toBe(1.28)
  })
})

describe('ranges', () => {
  const at = (startRow: number, startColumn: number, endRow = startRow, endColumn = startColumn) => ({ startRow, startColumn, endRow, endColumn })
  it('grows to whole merged cells, one leading to the next', () => {
    expect(wholeMerges(at(0, 0, 1, 1), [at(1, 1, 2, 2), at(3, 3, 4, 4)])).toEqual(at(0, 0, 2, 2))
    expect(wholeMerges(at(0, 0, 2, 1), [at(2, 1, 2, 4), at(0, 4, 0, 6)])).toEqual(at(0, 0, 2, 6))
  })

  it('fills one way: the longer drag', () => {
    expect(fillRange(at(2, 2, 3, 3), { row: 9, column: 4 })).toEqual(at(2, 2, 9, 3))
    expect(fillRange(at(2, 2), { row: 2, column: 0 })).toEqual(at(2, 0, 2, 2))
    expect(fillRange(at(2, 2, 5, 5), { row: 3, column: 4 })).toBeNull()
  })
})

describe('header and footer sections', () => {
  it('edits the header the page shows', () => {
    expect(hfKey({}, 'header', 0, 1)).toBe('oddHeader')
    expect(hfKey({ headerFooter: { differentFirst: true } }, 'footer', 0, 1)).toBe('firstFooter')
    expect(hfKey({ headerFooter: { differentOddEven: true } }, 'header', 1, 2)).toBe('evenHeader')
  })

  it('changes one section and keeps the others, codes and all', () => {
    const settings: PrintSettings = { scale: 80, headerFooter: { oddHeader: '&LLeft&R&P of &N' } }
    expect(withSection(settings, 'oddHeader', 'center', '&BTitle')).toEqual({ scale: 80, headerFooter: { oddHeader: '&LLeft&C&BTitle&R&P of &N' } })
    expect(withSection({ headerFooter: { oddFooter: '&CPage' } }, 'oddFooter', 'center', '').headerFooter?.oddFooter).toBeUndefined()
  })
})
