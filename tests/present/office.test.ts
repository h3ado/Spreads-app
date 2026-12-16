import { describe, expect, it } from 'vitest'
import { buildDocx, docxParts } from '../../src/present/docx'
import { dataUrlBytes, hexColor, notebookDocument, pngSize, tableFromCells } from '../../src/present/model'
import { xmlAttr, xmlText } from '../../src/present/ooxml'
import { buildPptx, planSlides, pptxParts, SLIDE } from '../../src/present/pptx'
import { checkPackage, HOSTILE, parseXml, PNG_1PX, sampleDocument, sampleNotebook, sampleTable, unzip } from './fixtures'

const png = dataUrlBytes(PNG_1PX)!

describe('model helpers', () => {
  it('reads colours as OOXML hex and refuses anything else', () => {
    expect(hexColor('#ff0000')).toBe('FF0000')
    expect(hexColor('#0f0')).toBe('00FF00')
    expect(hexColor('rgb(1, 2, 255)')).toBe('0102FF')
    expect(hexColor('red')).toBe('FF0000')
    expect(hexColor('transparent')).toBeNull()
    expect(hexColor('red; background:url(x)')).toBeNull()
    expect(hexColor('expression(alert(1))')).toBeNull()
  })

  it('decodes PNG data URLs only', () => {
    expect(pngSize(png)).toEqual({ width: 1, height: 1 })
    expect(dataUrlBytes('data:image/svg+xml;base64,PHN2Zz4=')).toBeNull()
    expect(dataUrlBytes('https://example.com/a.png')).toBeNull()
  })

  it('escapes text and drops characters XML cannot hold', () => {
    expect(xmlText('<a> & b\u0001￿')).toBe('&lt;a&gt; &amp; b')
    expect(xmlAttr('"x"\n')).toBe('&quot;x&quot;&#10;')
  })

  it('turns grid cells into a table with header detection and merges', () => {
    const style = { font: { family: 'Arial', size: 10, bold: true, italic: false, underline: false, strike: false }, color: '#000000', fill: '#ddeeff', hAlign: null, vAlign: 'bottom' as const, wrap: false, indent: 0, borders: { bottom: { style: 1, color: 'url(x)' } } }
    const table = tableFromCells([
      [{ text: 'Name', kind: 'text', style, colSpan: 2 }, { text: '', kind: 'text', covered: true }],
      [{ text: '1.2M', kind: 'number', style }, null],
    ], [100, 50])
    expect(table.header).toBe(true)
    expect(table.rows[0][0]).toMatchObject({ text: 'Name', bold: true, fill: '#ddeeff', colSpan: 2, font: 'Arial', size: 10 })
    expect(table.rows[0][0].borders?.bottom?.color).toBe('#000000')
    expect(table.rows[0][1].covered).toBe(true)
    expect(table.rows[1][1]).toEqual({ text: '', kind: 'empty' })
  })

  it('splits a notebook into sections at its top headings', () => {
    const doc = notebookDocument(sampleNotebook(3))
    expect(doc.sections.map((s) => s.title)).toEqual(['Board Notebook', 'Section 1', 'Section 2', 'Section 3'])
    expect(doc.sections[1].blocks[0]).toMatchObject({ type: 'paragraph' })
    const runs = (doc.sections[1].blocks[0] as { runs: Array<{ text: string }> }).runs
    expect(runs.map((r) => r.text).join('')).toBe('Text of section 1 with 100.')
    expect(doc.sections[1].blocks[1]).toMatchObject({ type: 'table', caption: 'Table 1' })
    expect(doc.sections[3].blocks.at(-1)).toMatchObject({ type: 'image', alt: 'Chart: Revenue' })
  })
})

describe('.pptx', () => {
  it('has every required part, resolvable relationships and content types', async () => {
    const parts = await unzip(await buildPptx(sampleDocument(png), { cover: true }))
    for (const name of ['[Content_Types].xml', '_rels/.rels', 'docProps/core.xml', 'docProps/app.xml', 'ppt/presentation.xml', 'ppt/_rels/presentation.xml.rels',
      'ppt/slideMasters/slideMaster1.xml', 'ppt/slideLayouts/slideLayout1.xml', 'ppt/slideLayouts/slideLayout2.xml', 'ppt/theme/theme1.xml',
      'ppt/presProps.xml', 'ppt/viewProps.xml', 'ppt/tableStyles.xml', 'ppt/slides/slide1.xml', 'ppt/media/image1.png']) expect(parts.has(name), name).toBe(true)
    checkPackage(parts)
    const presentation = parseXml('presentation', parts.get('ppt/presentation.xml') as string)
    const size = presentation.getElementsByTagName('p:sldSz')[0]
    expect(Number(size.getAttribute('cx')) / Number(size.getAttribute('cy'))).toBeCloseTo(16 / 9, 3)
    const slides = [...parts.keys()].filter((n) => /^ppt\/slides\/slide\d+\.xml$/.test(n))
    expect(presentation.getElementsByTagName('p:sldId').length).toBe(slides.length)
  })

  it('writes a native table with the displayed text, escaped, merges and borders', async () => {
    const parts = await unzip(await buildPptx(sampleDocument(png), { cover: true }))
    const xml = [...parts].filter(([n]) => /slides\/slide\d+\.xml$/.test(n)).map(([, v]) => v as string).join('')
    expect(xml).toContain('<a:tbl>')
    expect(xml).toContain('<a:t>1.2M</a:t>')
    expect(xml).toContain('<a:t>(0.3M)</a:t>')
    expect(xml).toContain('&lt;img src=x onerror=alert(1)&gt; &amp; "quotes" ')
    expect(xml).not.toContain('<img')
    expect(xml).toMatch(/<a:tc gridSpan="2" rowSpan="2">/)
    expect(xml).toMatch(/<a:tc hMerge="1">/)
    expect(xml).toMatch(/<a:tc vMerge="1">/)
    expect(xml).toMatch(/<a:tc hMerge="1" vMerge="1">/)
    expect(xml).toContain('cmpd="dbl"')
    expect(xml).toContain('<a:srgbClr val="D9E1F2"/>')
    // The hostile colour is dropped, not written.
    expect(xml).not.toContain('url(x)')
  })

  it('splits long tables over slides and repeats the header', () => {
    const table = sampleTable()
    const body = Array.from({ length: 60 }, (_v, i) => [{ text: `Row ${i}`, kind: 'text' as const }, { text: String(i), kind: 'number' as const }, { text: '', kind: 'empty' as const }])
    const slides = planSlides({ title: 'T', date: new Date(0), sections: [{ title: 'Big', blocks: [{ type: 'table', table: { ...table, rows: [table.rows[0], ...body] } }] }] })
    expect(slides.length).toBeGreaterThan(1)
    expect(slides[1].title).toBe('Big (cont.)')
    for (const slide of slides) {
      const shape = slide.shapes.find((s) => s.kind === 'table')!
      expect(shape.kind === 'table' && shape.table.rows[0][0].text).toBe('Line')
      expect(shape.y + shape.h).toBeLessThanOrEqual(SLIDE.height)
    }
    const rows = slides.flatMap((s) => s.shapes.flatMap((shape) => (shape.kind === 'table' ? shape.table.rows.slice(1) : [])))
    expect(rows.length).toBe(60)
  })

  it('makes one slide per notebook section, with a cover', () => {
    const slides = planSlides(notebookDocument(sampleNotebook(3)), { cover: true })
    expect(slides[0].layout).toBe('title')
    expect(slides.slice(1).map((s) => s.title)).toEqual(['Board Notebook', 'Section 1', 'Section 2', 'Section 3'])
    expect(slides.at(-1)!.shapes.some((s) => s.kind === 'image')).toBe(true)
    const parts = pptxParts(slides, 'x', new Date(0))
    checkPackage(parts)
  })
})

describe('.docx', () => {
  it('has the required parts, resolvable relationships and content types', async () => {
    const parts = await unzip(await buildDocx(sampleDocument(png), { boardPack: true, confidential: true }))
    for (const name of ['[Content_Types].xml', '_rels/.rels', 'word/document.xml', 'word/_rels/document.xml.rels', 'word/styles.xml', 'word/settings.xml', 'word/footer1.xml', 'word/header1.xml', 'word/media/image1.png', 'docProps/core.xml']) expect(parts.has(name), name).toBe(true)
    checkPackage(parts)
  })

  it('writes headings, a bordered table of displayed text with merges, an inline picture and page numbers', () => {
    const parts = docxParts(sampleDocument(png))
    const doc = parts.get('word/document.xml') as string
    parseXml('document', doc)
    expect(doc).toContain('<w:pStyle w:val="Heading2"/>')
    expect(doc).toContain('<w:tbl>')
    expect(doc).toContain('>1.2M</w:t>')
    expect(doc).toContain('&lt;img src=x onerror=alert(1)&gt;')
    expect(doc).not.toContain('<img')
    expect(doc).toContain('<w:gridSpan w:val="2"/><w:vMerge w:val="restart"/>')
    expect(doc).toContain('<w:vMerge/>')
    expect(doc).toContain('<w:bottom w:val="double"')
    expect(doc).toContain('w:fill="D9E1F2"')
    expect(doc).toContain('<wp:inline')
    expect(doc).toContain('descr="Chart: Revenue"')
    expect(doc).not.toContain('url(x)')
    const footer = parts.get('word/footer1.xml') as string
    expect(footer).toContain(' PAGE ')
    expect(footer).toContain(' NUMPAGES ')
    expect(footer).toContain('Acme &amp; Co &lt;Ltd&gt;')
    // Each table row has as many grid columns as the grid (spans counted).
    const xml = parseXml('document', doc)
    for (const tr of [...xml.getElementsByTagName('w:tr')]) {
      const spans = [...tr.getElementsByTagName('w:tc')].reduce((sum, tc) => sum + Number(tc.getElementsByTagName('w:gridSpan')[0]?.getAttribute('w:val') ?? 1), 0)
      expect(spans).toBe(3)
    }
  })

  it('board pack: cover, contents field, a page per section, confidential header', () => {
    const parts = docxParts(sampleDocument(png), { boardPack: true, confidential: true })
    const doc = parts.get('word/document.xml') as string
    expect(doc).toContain('<w:pStyle w:val="Title"/>')
    expect(doc).toContain('TOC \\o')
    expect(doc.match(/<w:pageBreakBefore\/>/g)!.length).toBe(1 + 2)
    expect(doc).toContain('<w:titlePg/>')
    expect(parts.get('word/header1.xml')).toContain('CONFIDENTIAL')
  })

  it('escapes hostile titles everywhere', () => {
    const doc = { ...sampleDocument(png), title: HOSTILE }
    const parts = docxParts(doc, { boardPack: true })
    for (const [name, content] of parts) if (typeof content === 'string') parseXml(name, content)
    expect(parts.get('docProps/core.xml')).toContain('&lt;img')
  })
})
