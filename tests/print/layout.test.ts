import { describe, expect, it } from 'vitest'
import { printDocumentHtml, renderPageHtml } from '../../src/print/html'
import { type Item, layoutPage, type PageLayout } from '../../src/print/layout'
import type { PrintSettings } from '../../src/print/model'
import { paginate } from '../../src/print/paginate'
import { fakeSheet, filled, plainStyle } from './helpers'
import type { SheetSource } from '../../src/print/layout'

const ctx = (page: number, pages: number) => ({ hf: { page, pages, date: new Date(2026, 0, 2), file: 'Book', sheet: 'Sheet1' }, pageOfSheet: page - 1 })

function layAll(source: SheetSource, settings: PrintSettings): PageLayout[] {
  const { pages } = paginate(source, settings)
  return pages.map((page, i) => layoutPage(source, settings, page, ctx(i + 1, pages.length)))
}

const texts = (layout: PageLayout) => layout.items.filter((item): item is Extract<Item, { t: 'text' }> => item.t === 'text')

describe('page layout', () => {
  it('places cell text at its row and column, inside the margins', () => {
    const [page] = layAll(fakeSheet({ cells: { A1: 'first', B2: 42 } }), {})
    const [a1, b2] = texts(page)
    expect(a1.text).toBe('first')
    expect(a1.box).toEqual({ x: 50.4, y: 54, width: 48, height: 15 })
    expect(a1.hAlign).toBe('left')
    expect(b2.box.x).toBeCloseTo(98.4)
    expect(b2.box.y).toBe(69)
    // Numbers are right-aligned under General.
    expect(b2.hAlign).toBe('right')
  })

  it('lets text run on into empty cells but not over filled ones', () => {
    const [page] = layAll(fakeSheet({ cells: { A1: 'a long heading', D1: 'x', A2: 'blocked', B2: 'y' } }), {})
    const [a1, , a2] = texts(page)
    expect(a1.clip.width).toBeCloseTo(144)
    expect(a2.clip.width).toBeCloseTo(48)
  })

  it('repeats title rows on later pages', () => {
    const layouts = layAll(filled(100, 0), { printTitles: { rows: '1:1' } })
    expect(texts(layouts[1])[0]).toMatchObject({ text: '0,0', box: { y: 54 } })
    expect(texts(layouts[1])[1]).toMatchObject({ text: '45,0', box: { y: 69 } })
  })

  it('draws a merged cell straddling a page break on both pages, clipped', () => {
    const source = filled(100, 0, {
      merges: [{ startRow: 43, endRow: 46, startColumn: 0, endColumn: 0 }],
      cells: { A44: { text: 'merged', kind: 'text', style: plainStyle({ fill: '#ffff00', vAlign: 'middle' }) } },
    })
    const [first, second] = layAll(source, {})
    const on = (layout: PageLayout) => texts(layout).find((item) => item.text === 'merged')!
    // Page 1 ends after row 45 (index 44): the merge spans rows 44-47 and is cut there.
    expect(on(first).box).toEqual({ x: 50.4, y: 54 + 43 * 15, width: 48, height: 60 })
    expect(on(first).clip.height).toBe(30)
    expect(on(second).box.y).toBe(54 - 30)
    expect(on(second).clip).toMatchObject({ x: 50.4, y: 54, height: 30 })
    expect(on(second).clip.width).toBeCloseTo(48)
    // Its fill covers the merged block, clipped the same way.
    const fill = second.items.find((item) => item.t === 'rect' && item.fill === '#ffff00')
    expect(fill).toMatchObject({ y: 24, h: 60, clip: { y: 54, height: 30 } })
    // The rows hidden under the merge print nothing of their own.
    expect(texts(second).filter((item) => item.text === '45,0')).toEqual([])
  })

  it('draws gridlines and headings when asked', () => {
    const [page] = layAll(filled(2, 1), { gridLines: true, headings: true })
    expect(page.items.filter((item) => item.t === 'line' && item.color === '#a6a6a6').length).toBeGreaterThanOrEqual(8)
    expect(texts(page).map((item) => item.text)).toEqual(expect.arrayContaining(['A', 'B', '1', '2']))
  })

  it('draws borders, fills, data bars and scales with the page', () => {
    const style = plainStyle({ fill: '#00ff00', borders: { bottom: { style: 8, color: '#ff0000' } } })
    const source = fakeSheet({ cells: { A1: { text: '5', kind: 'number', style, dataBar: { color: '#638ec6', startPoint: 0, value: 50, gradient: false } } } })
    const [page] = layAll(source, { scale: 50 })
    expect(page.items.find((item) => item.t === 'rect' && item.fill === '#00ff00')).toMatchObject({ w: 24, h: 7.5 })
    expect(page.items.find((item) => item.t === 'line' && item.color === '#ff0000')).toMatchObject({ y1: 54 + 7.5, width: 0.75 })
    const bar = page.items.find((item) => item.t === 'rect' && item.fill === '#638ec6')
    expect(bar).toMatchObject({ x: 50.4 + 1, w: 11 })
    expect(texts(page)[0].font.size).toBe(5.5)
  })

  it('draws sparklines in their (otherwise empty) cells', () => {
    const source = fakeSheet({ cells: { A1: 'x' }, used: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 } })
    source.sparkline = (row, column, width, height) => (row === 1 && column === 1
      ? { lines: [[[0, height], [width / 2, 0], [width, height / 2]]], lineColor: '#376092', lineWidth: 1, bars: [], markers: [{ x: width, y: height / 2, color: '#d00000' }], markerRadius: 2, axisY: null, axisColor: '#000' }
      : null)
    const [page] = layAll(source, {})
    expect(page.items.find((item) => item.t === 'poly')).toMatchObject({ color: '#376092', points: [[98.4, 84], [122.4, 69], [146.4, 76.5]] })
    expect(page.items.find((item) => item.t === 'dot')).toMatchObject({ x: 146.4, y: 76.5, color: '#d00000' })
  })

  it('lays out the header and footer with fields filled in', () => {
    const [page] = layAll(filled(5, 0), { headerFooter: { oddHeader: '&C&BReport', oddFooter: '&RPage &P of &N' } })
    const hf = page.items.filter((item) => item.t === 'hf')
    expect(hf).toEqual([
      expect.objectContaining({ align: 'center', anchor: 'top', y: 0.3 * 72, runs: [{ text: 'Report', bold: true }] }),
      expect.objectContaining({ align: 'right', anchor: 'bottom', y: 792 - 0.3 * 72, runs: [{ text: 'Page 1 of 1' }] }),
    ])
  })

  it('renders pages to HTML for preview and the print dialog', () => {
    const layouts = layAll(fakeSheet({ cells: { A1: 'Total <&>' } }), { headerFooter: { oddFooter: 'Page &P' } })
    const html = renderPageHtml(layouts[0])
    expect(html).toContain('Total &lt;&amp;&gt;')
    expect(html).toContain('width:612pt;height:792pt')
    expect(html).toContain('Page 1')
    const doc = printDocumentHtml(layouts, 'Book')
    expect(doc).toContain('@page{size:612pt 792pt;margin:0}')
    expect(doc).toContain('<title>Book</title>')
  })
})
