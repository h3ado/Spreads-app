import { describe, expect, it } from 'vitest'
import { breaksOf, paginate, segmentAxis } from '../../src/print/paginate'
import { filled, fakeSheet } from './helpers'

// Letter, Excel's Normal margins: body 511.2 x 684 pt. Rows 15 pt (45 a page), columns 48 pt (10 a page).
const spans = (pages: ReturnType<typeof paginate>['pages']) => pages.map((p) => [p.rows.start, p.rows.end, p.columns.start, p.columns.end])

describe('paginate', () => {
  it('cuts the used range into pages of whole rows and columns, down then over', () => {
    const result = paginate(filled(100, 11), {})
    expect(result.paper).toEqual({ width: 612, height: 792 })
    expect(result.percent).toBe(100)
    expect(spans(result.pages)).toEqual([
      [0, 44, 0, 9], [45, 89, 0, 9], [90, 99, 0, 9],
      [0, 44, 10, 11], [45, 89, 10, 11], [90, 99, 10, 11],
    ])
    expect(result.pages.map((p) => p.number)).toEqual([1, 2, 3, 4, 5, 6])
  })

  it('numbers over then down when asked', () => {
    const result = paginate(filled(100, 11), { pageOrder: 'overThenDown' })
    expect(spans(result.pages).slice(0, 3)).toEqual([[0, 44, 0, 9], [0, 44, 10, 11], [45, 89, 0, 9]])
  })

  it('never splits a row: a row that does not fit moves to the next page', () => {
    // 44 rows of 15pt = 660; the 45th row is 30pt and would end at 690 > 684.
    const sheet = filled(60, 0, { rowHeight: (row) => (row === 44 ? 30 : 15) })
    const result = paginate(sheet, {})
    expect(result.pages[0].rows).toEqual({ start: 0, end: 43 })
    expect(result.pages[1].rows.start).toBe(44)
  })

  it('gives a row taller than the page a page of its own', () => {
    const sheet = filled(3, 0, { rowHeight: (row) => (row === 1 ? 900 : 15) })
    expect(paginate(sheet, {}).pages.map((p) => p.rows)).toEqual([{ start: 0, end: 0 }, { start: 1, end: 1 }, { start: 2, end: 2 }])
  })

  it('starts a page at each manual break', () => {
    const result = paginate(filled(100, 0), { rowBreaks: [20] })
    expect(result.pages.map((p) => p.rows)).toEqual([{ start: 0, end: 19 }, { start: 20, end: 64 }, { start: 65, end: 99 }])
    expect(breaksOf(result, 'rows')).toEqual([{ index: 20, manual: true, area: 0 }, { index: 65, manual: false, area: 0 }])
    const columns = paginate(filled(5, 5), { colBreaks: [3] })
    expect(columns.pages.map((p) => p.columns)).toEqual([{ start: 0, end: 2 }, { start: 3, end: 5 }])
  })

  it('repeats print titles on pages after them and makes room for them', () => {
    const result = paginate(filled(100, 0), { printTitles: { rows: '1:2' } })
    expect(result.pages[0].titleRows).toBeNull()
    // 684 - 2 * 15 leaves room for 43 rows.
    expect(result.pages[1].titleRows).toEqual({ start: 0, end: 1 })
    expect(result.pages[1].rows).toEqual({ start: 45, end: 87 })
    expect(result.pages[2].rows).toEqual({ start: 88, end: 99 })
    const columns = paginate(filled(5, 25), { printTitles: { columns: 'A:A' } })
    expect(columns.pages[1].titleColumns).toEqual({ start: 0, end: 0 })
    // 511.2 - 48 leaves room for 9 columns.
    expect(columns.pages[1].columns).toEqual({ start: 10, end: 18 })
  })

  it('repeats titles on every page when they are outside the print area', () => {
    const result = paginate(filled(100, 0), { printArea: ['A10:A100'], printTitles: { rows: '1:1' } })
    expect(result.pages.every((p) => p.titleRows?.start === 0)).toBe(true)
    expect(result.pages[0].rows).toEqual({ start: 9, end: 52 })
  })

  it('gives hidden rows and columns no space', () => {
    const sheet = filled(100, 11, { hiddenRows: [10, 11, 12, 13, 14, 15, 16, 17, 18, 19], hiddenColumns: [2] })
    const result = paginate(sheet, {})
    expect(result.pages[0].rows).toEqual({ start: 0, end: 54 })
    expect(result.pages[0].columns).toEqual({ start: 0, end: 10 })
  })

  it('skips pages whose rows are all hidden', () => {
    const hidden = Array.from({ length: 60 }, (_, i) => 40 + i)
    const result = paginate(filled(100, 0), { rowBreaks: [50] })
    expect(result.pages.map((p) => p.rows.start)).toEqual([0, 45, 50, 95])
    const all = paginate(filled(100, 0, { hiddenRows: hidden }), { rowBreaks: [50] })
    expect(all.pages.map((p) => p.rows.start)).toEqual([0])
  })

  it('fits to a number of pages with the largest whole percentage, at most 100%', () => {
    // 12 columns x 48 = 576pt across 511.2pt: 88%.
    const wide = paginate(filled(100, 11), { fitToPage: true, fitToWidth: 1, fitToHeight: 0 })
    expect(wide.percent).toBe(88)
    expect(new Set(wide.pages.map((p) => p.columns.end))).toEqual(new Set([11]))
    expect(wide.pages.map((p) => p.rows)).toEqual([{ start: 0, end: 50 }, { start: 51, end: 99 }])
    // 100 rows x 15 = 1500pt into 684pt: 45%.
    const one = paginate(filled(100, 11), { fitToPage: true, fitToWidth: 1, fitToHeight: 1 })
    expect(one.percent).toBe(45)
    expect(one.pages).toHaveLength(1)
    // Content that already fits stays at 100%.
    expect(paginate(filled(10, 3), { fitToPage: true, fitToWidth: 1, fitToHeight: 1 }).percent).toBe(100)
  })

  it('stops fitting at 10%', () => {
    const result = paginate(filled(2000, 0), { fitToPage: true, fitToWidth: 1, fitToHeight: 1 })
    expect(result.percent).toBe(10)
    expect(result.pages.length).toBeGreaterThan(1)
  })

  it('ignores manual breaks under "Fit to", as Excel does', () => {
    const result = paginate(filled(30, 0), { fitToPage: true, fitToWidth: 1, fitToHeight: 1, rowBreaks: [10] })
    expect(result.pages).toHaveLength(1)
  })

  it('uses the scale setting', () => {
    const result = paginate(filled(100, 0), { scale: 50 })
    expect(result.scale).toBe(0.5)
    // 684 / 0.5 / 15 = 91.2 rows.
    expect(result.pages[0].rows).toEqual({ start: 0, end: 90 })
    expect(result.pages[0].content.height).toBeCloseTo(91 * 15 * 0.5)
  })

  it('prints each print area on its own pages', () => {
    const result = paginate(filled(50, 5), { printArea: ['A1:B5', 'D10:E20'] })
    expect(result.pages.map((p) => [p.area, p.rows.start, p.rows.end, p.columns.start, p.columns.end])).toEqual([[0, 0, 4, 0, 1], [1, 9, 19, 3, 4]])
  })

  it('prints the selection instead of the print area when asked', () => {
    const result = paginate(filled(50, 5), { printArea: ['A1:B5'] }, { selection: [{ startRow: 2, endRow: 3, startColumn: 2, endColumn: 4 }] })
    expect(spans(result.pages)).toEqual([[2, 3, 2, 4]])
  })

  it('prints from A1 to the last used cell and nothing for a blank sheet', () => {
    expect(spans(paginate(fakeSheet({ cells: { C5: 'x' } }), {}).pages)).toEqual([[0, 4, 0, 2]])
    expect(paginate(fakeSheet(), {}).pages).toEqual([])
  })

  it('turns the paper for landscape, uses the paper size and margins, and centres content', () => {
    const landscape = paginate(filled(100, 0), { orientation: 'landscape', paperSize: 9 })
    expect(landscape.paper.width).toBeCloseTo(841.89, 1)
    expect(landscape.paper.height).toBeCloseTo(595.28, 1)
    const margins = paginate(filled(5, 0), { margins: { left: 1, right: 1, top: 2, bottom: 1, header: 0.3, footer: 0.3 } })
    expect(margins.body).toEqual({ x: 72, y: 144, width: 612 - 144, height: 792 - 216 })
    const centred = paginate(filled(5, 1), { horizontalCentered: true, verticalCentered: true })
    expect(centred.pages[0].content.x).toBeCloseTo(50.4 + (511.2 - 96) / 2)
    expect(centred.pages[0].content.y).toBeCloseTo(54 + (684 - 75) / 2)
  })

  it('makes room for printed headings', () => {
    const result = paginate(filled(100, 0), { headings: true })
    // Heading row 15pt: 669 / 15 = 44 rows.
    expect(result.pages[0].rows).toEqual({ start: 0, end: 43 })
    expect(result.pages[0].headings.height).toBe(15)
  })

  it('starts numbering at the first page number', () => {
    expect(paginate(filled(100, 0), { firstPageNumber: 7 }).pages.map((p) => p.number)).toEqual([7, 8, 9])
    expect(paginate(filled(100, 0), {}, { firstPageNumber: 4 }).pages[0].number).toBe(4)
  })
})

describe('segmentAxis', () => {
  it('folds a trailing run of hidden rows into the last page', () => {
    const sizes = [10, 10, 10, 0, 0]
    expect(segmentAxis(0, 4, (i) => sizes[i], () => 20, new Set([3]))).toEqual([{ start: 0, end: 1, manual: false }, { start: 2, end: 4, manual: false }])
  })
})
