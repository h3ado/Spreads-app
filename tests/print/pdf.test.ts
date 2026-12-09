import { decodePDFRawStream, PDFDocument, PDFRawStream } from 'pdf-lib'
import { describe, expect, it } from 'vitest'
import { layoutPage, type PageLayout, type SheetSource } from '../../src/print/layout'
import type { PrintSettings } from '../../src/print/model'
import { paginate } from '../../src/print/paginate'
import { breakLines, isWinAnsi, parseColor, standardFontName, writePdf } from '../../src/print/pdf'
import { fakeSheet, filled, plainStyle } from './helpers'

function layAll(source: SheetSource, settings: PrintSettings): PageLayout[] {
  const { pages } = paginate(source, settings)
  return pages.map((page, i) => layoutPage(source, settings, page, { hf: { page: page.number, pages: pages.length, date: new Date(2026, 0, 2), file: 'Book', sheet: source.name }, pageOfSheet: i }))
}

/** Every object of a PDF as text, streams decoded (content streams, fonts, images). */
async function contentStreams(bytes: Uint8Array): Promise<string> {
  const doc = await PDFDocument.load(bytes)
  const out: string[] = []
  for (const [, object] of doc.context.enumerateIndirectObjects()) {
    if (object instanceof PDFRawStream) {
      out.push(object.dict.toString())
      try {
        out.push(Buffer.from(decodePDFRawStream(object).decode()).toString('latin1'))
      } catch {
        // Image data and the like.
      }
    } else out.push(object.toString())
  }
  return out.join('\n')
}

const hex = (text: string) => Buffer.from(text, 'latin1').toString('hex').toUpperCase()

describe('PDF export', () => {
  it('writes one PDF page per printed page, with the page size and the cell text as real text', async () => {
    const source = filled(100, 11, { cells: { A1: 'Quarterly Revenue' } })
    const layouts = layAll(source, { orientation: 'landscape', headerFooter: { oddFooter: '&CPage &P of &N' } })
    const bytes = await writePdf(layouts, { title: 'Book', date: new Date(2026, 0, 2) })
    const doc = await PDFDocument.load(bytes)
    expect(doc.getPageCount()).toBe(layouts.length)
    expect(doc.getPage(0).getSize()).toEqual({ width: 792, height: 612 })
    expect(doc.getTitle()).toBe('Book')
    const streams = await contentStreams(bytes)
    expect(streams).toContain(`<${hex('Quarterly Revenue')}> Tj`)
    expect(streams).toContain(`<${hex(`Page 1 of ${layouts.length}`)}> Tj`)
    // Standard fonts only: nothing embedded.
    expect(streams).toContain('/BaseFont /Helvetica')
    expect(streams).not.toContain('/FontFile')
  })

  it('maps fonts to the standard 14 and draws fills and borders as paths', async () => {
    const style = plainStyle({ font: { family: 'Times New Roman', size: 12, bold: true, italic: true, underline: false, strike: false }, fill: '#ff0000', borders: { top: { style: 1, color: '#0000ff' } } })
    const layouts = layAll(fakeSheet({ cells: { B2: { text: 'Serif', kind: 'text', style } } }), {})
    const bytes = await writePdf(layouts)
    const streams = await contentStreams(bytes)
    expect(streams).toContain('/BaseFont /Times-BoldItalic')
    expect(streams).toMatch(/1 0 0 rg/)
    expect(streams).toMatch(/0 0 1 RG/)
    expect(streams).toContain(`<${hex('Serif')}> Tj`)
  })

  it('embeds pictures', async () => {
    const png = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg=='
    const source = { ...fakeSheet({ cells: { A1: 'x' } }), drawings: [{ id: 'p', kind: 'image' as const, x: 10, y: 10, width: 50, height: 40, src: png }] }
    const bytes = await writePdf(layAll(source, {}))
    expect(await contentStreams(bytes)).toContain('/Subtype /Image')
  })

  it('prints text outside Windows-1252 through the rasteriser, or as "?" without one', async () => {
    const layouts = layAll(fakeSheet({ cells: { A1: '東京 total' } }), {})
    const requests: string[] = []
    const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==', 'base64')
    const viaRaster = await writePdf(layouts, { rasterize: async (request) => { requests.push(request.text); expect(request.resolution).toBe(3); return new Uint8Array(png) } })
    expect(requests).toEqual(['東京 total'])
    expect(await contentStreams(viaRaster)).toContain('/Subtype /Image')
    const plain = await writePdf(layouts)
    expect(await contentStreams(plain)).toContain(`<${hex('?? total')}> Tj`)
  })

  it('wraps text to the cell width', () => {
    const measure = (text: string) => text.length * 5
    expect(breakLines('one two three four', 40, true, measure)).toEqual(['one two', 'three', 'four'])
    expect(breakLines('abcdefghijkl', 30, true, measure)).toEqual(['abcdef', 'ghijkl'])
    expect(breakLines('a\nb', 100, false, measure)).toEqual(['a', 'b'])
  })

  it('knows which text the standard fonts can encode', () => {
    expect(isWinAnsi('Café – 5 € “ok”')).toBe(true)
    expect(isWinAnsi('Ωmega')).toBe(false)
    expect(standardFontName('Courier New', false, true)).toBe('Courier-Oblique')
    expect(standardFontName('Calibri', true, false)).toBe('Helvetica-Bold')
    expect(parseColor('rgb(255, 0, 0)')).toEqual({ r: 1, g: 0, b: 0, a: 1 })
    expect(parseColor('#00ff0080').a).toBeCloseTo(0.5, 1)
  })
})
