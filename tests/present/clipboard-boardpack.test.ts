import { describe, expect, it } from 'vitest'
import { boardPackPages, sectionLevelOf } from '../../src/present/boardpack'
import { officeTableHtml, tableTsv } from '../../src/present/clipboard'
import { writePdf } from '../../src/print/pdf'
import { renderPageHtml } from '../../src/print/html'
import { sampleNotebook, sampleTable } from './fixtures'

describe('Copy for PowerPoint/Word (clipboard HTML)', () => {
  it('escapes hostile text and keeps only safe colours', () => {
    const html = officeTableHtml(sampleTable())
    expect(html).not.toMatch(/<img/i)
    expect(html).toContain('&lt;img src=x onerror=alert(1)&gt; &amp; &quot;quotes&quot;')
    expect(html).not.toContain('url(x)')
    expect(html).not.toMatch(/<script|<style|class=/i)
    // The hostile colour falls back to black; the safe red stays.
    expect(html).toContain('color:#FF0000')
  })

  it('writes displayed text, borders and merged cells', () => {
    const html = officeTableHtml(sampleTable())
    expect(html).toContain('>1.2M</td>')
    expect(html).toContain('>(0.3M)</td>')
    expect(html).toContain('colspan="2" rowspan="2"')
    expect(html).toContain('border-bottom:2.25pt double #000')
    expect(html).toContain('background:#D9E1F2')
    expect(html).toContain('<col style="width:120pt">')
    // Covered merge cells are not written: each row adds up to three grid columns.
    const rows = html.split('<tr>').slice(1)
    expect(rows[2].match(/<td/g)!.length).toBe(2)
    expect(rows[3].match(/<td/g)!.length).toBe(1)
  })

  it('has a tab-separated plain-text flavour', () => {
    const tsv = tableTsv(sampleTable())
    expect(tsv.split('\n')[0]).toBe('Line\tFY24\tFY25')
    expect(tsv.split('\n')[3]).toBe('\t\t7')
  })
})

describe('board pack', () => {
  it('has a cover, contents with the right page numbers, and Page X of Y footers', () => {
    const snapshot = sampleNotebook(3)
    expect(sectionLevelOf(snapshot)).toBe(1)
    const pack = boardPackPages(snapshot, { title: 'Board Pack', subtitle: 'Q3', company: 'Acme', date: new Date(Date.UTC(2026, 11, 15)), confidential: true })
    expect(pack.toc.map((e) => e.title)).toEqual(['Board Notebook', 'Section 1', 'Section 2', 'Section 3'])
    // Cover (1), contents (2), then the opening section on 3 and one page per section.
    expect(pack.toc.map((e) => e.page)).toEqual([3, 4, 5, 6])
    expect(pack.pages.length).toBe(6)
    const html = pack.pages.map((page) => renderPageHtml(page))
    expect(html[0]).toContain('Board Pack')
    expect(html[0]).not.toContain('Page 1 of')
    expect(html[1]).toContain('Contents')
    expect(html[1]).toContain('Page 2 of 6')
    for (const [i, entry] of pack.toc.entries()) {
      expect(html[1]).toContain(`>${entry.page}<`)
      expect(html[entry.page - 1], `section ${i}`).toContain(i === 0 ? 'Opening remarks' : entry.title)
    }
    expect(html[5]).toContain('Page 6 of 6')
    expect(html[3]).toContain('CONFIDENTIAL')
  })

  it('page numbers follow long sections', () => {
    const pack = boardPackPages(sampleNotebook(2, 120), { title: 'Pack', date: new Date(0) })
    const [, s1, s2] = pack.toc
    expect(s2.page - s1.page).toBeGreaterThan(1)
    const html = renderPageHtml(pack.pages[s2.page - 1])
    expect(html).toContain('Section 2')
    expect(html).toContain(`Page ${s2.page} of ${pack.pages.length}`)
  })

  it('writes a PDF with one page per laid-out page', async () => {
    const pack = boardPackPages(sampleNotebook(2), { title: 'Pack', date: new Date(0) })
    const bytes = await writePdf(pack.pages, { title: 'Pack', date: new Date(0) })
    const { PDFDocument } = await import('pdf-lib')
    expect((await PDFDocument.load(bytes)).getPageCount()).toBe(pack.pages.length)
  })
})
