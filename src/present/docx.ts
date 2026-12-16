/**
 * Word (.docx) writer: a presentation document (src/present/model.ts) as a Word
 * document with headings, paragraphs, tables (`w:tbl` with borders, fills, merges
 * and the displayed number text), pictures (`w:drawing` inline PNG) and "Page X of
 * Y" in the footer. Parts:
 *
 *   [Content_Types].xml, _rels/.rels, docProps/core.xml, docProps/app.xml,
 *   word/document.xml (+ rels), word/styles.xml, word/settings.xml,
 *   word/footer1.xml, word/header1.xml (only with "Confidential"), word/media/imageN.png
 *
 * Board packs add a cover page (title, subtitle, company, date; no header or
 * footer on it), a table-of-contents field listing the sections (Word fills in the
 * page numbers when the field is updated: F9 or References › Update Table) and
 * each section starting on a new page. Pure: no DOM.
 */
import { type PBlock, type PBorder, type PCell, type PDocument, type PRun, type PTable, hexColor } from './model'
import { appXml, contentTypesXml, coreXml, CT, emu, fontName, NS, REL, type Relationship, relsXml, twips, XML_HEAD, xmlAttr, xmlText, zipParts } from './ooxml'

/** A4 portrait, 0.75 in margins: the text column in points. */
const PAGE = { width: 595.3, height: 841.9, margin: 54 }
export const TEXT_WIDTH = PAGE.width - PAGE.margin * 2

export interface DocxOptions {
  /** Cover page, table of contents and a page per section (board pack). */
  boardPack?: boolean
  /** "Confidential" in the page header. */
  confidential?: boolean
}

const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml'

function runXml(run: PRun, extra: { size?: number; bold?: boolean; color?: string | null; font?: string; underline?: boolean; strike?: boolean } = {}): string {
  const color = hexColor(run.color ?? extra.color)
  const font = run.code ? 'Consolas' : extra.font
  const props = [
    font ? `<w:rFonts w:ascii="${xmlAttr(font)}" w:hAnsi="${xmlAttr(font)}" w:cs="${xmlAttr(font)}"/>` : '',
    run.bold || extra.bold ? '<w:b/>' : '',
    run.italic ? '<w:i/>' : '',
    extra.strike ? '<w:strike/>' : '',
    color ? `<w:color w:val="${color}"/>` : '',
    extra.size ? `<w:sz w:val="${Math.round(extra.size * 2)}"/><w:szCs w:val="${Math.round(extra.size * 2)}"/>` : '',
    extra.underline ? '<w:u w:val="single"/>' : '',
  ].join('')
  const text = run.text.replace(/\t/g, ' ').split('\n').map((part) => `<w:t xml:space="preserve">${xmlText(part)}</w:t>`).join('<w:br/>')
  return `<w:r>${props ? `<w:rPr>${props}</w:rPr>` : ''}${text}</w:r>`
}

function paragraph(runs: PRun[], options: { style?: string; align?: 'left' | 'center' | 'right'; pageBreakBefore?: boolean; shade?: string | null; spacing?: boolean; size?: number; color?: string | null } = {}): string {
  const shade = hexColor(options.shade)
  const pPr = [
    options.style ? `<w:pStyle w:val="${options.style}"/>` : '',
    options.pageBreakBefore ? '<w:pageBreakBefore/>' : '',
    shade ? `<w:shd w:val="clear" w:color="auto" w:fill="${shade}"/>` : '',
    options.spacing === false ? '<w:spacing w:before="0" w:after="0"/>' : '',
    options.align && options.align !== 'left' ? `<w:jc w:val="${options.align === 'center' ? 'center' : 'right'}"/>` : '',
  ].join('')
  return `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${runs.filter((r) => r.text).map((r) => runXml(r, { size: options.size, color: options.color })).join('')}</w:p>`
}

function borderXml(tag: 'top' | 'left' | 'bottom' | 'right', line: PBorder | undefined): string {
  if (!line) return ''
  const s = line.style
  const val = s === 7 ? 'double' : s === 3 ? 'dotted' : s === 4 || s === 9 ? 'dashed' : s === 5 || s === 10 || s === 12 ? 'dotDash' : s === 6 || s === 11 ? 'dotDotDash' : 'single'
  const size = s === 2 ? 2 : s === 13 ? 18 : s >= 8 && s <= 11 ? 12 : 4
  return `<w:${tag} w:val="${val}" w:sz="${size}" w:space="0" w:color="${hexColor(line.color) ?? '000000'}"/>`
}

const align = (cell: PCell) => cell.align ?? (cell.kind === 'number' ? 'right' : cell.kind === 'boolean' || cell.kind === 'error' ? 'center' : 'left')

export function tableXml(table: PTable): string {
  const total = table.widths.reduce((a, b) => a + b, 0) || 1
  const scale = Math.min(1, TEXT_WIDTH / total)
  const widths = table.widths.map((w) => twips(w * scale))
  const columns = widths.length
  const size = Math.max(7, Math.min(11, Math.round(11 * Math.max(scale, 0.65) * 2) / 2))
  // Cells covered by a vertical merge from above (they stay in the row as continuations).
  const vCovered = new Map<string, number>()
  const hCovered = new Set<string>()
  table.rows.forEach((row, r) => row.forEach((cell, c) => {
    const cs = Math.min(cell.colSpan ?? 1, columns - c)
    const rs = Math.min(cell.rowSpan ?? 1, table.rows.length - r)
    for (let i = 0; i < rs; i++) for (let j = 0; j < cs; j++) {
      if (i > 0 && j === 0) vCovered.set(`${r + i}:${c}`, cs)
      else if (i > 0 || j > 0) hCovered.add(`${r + i}:${c + j}`)
    }
  }))
  const rows = table.rows.map((row, r) => {
    const cells: string[] = []
    for (let c = 0; c < columns; c++) {
      if (hCovered.has(`${r}:${c}`)) continue
      const continued = vCovered.get(`${r}:${c}`)
      const cell = row[c] ?? { text: '', kind: 'empty' as const }
      const span = continued ?? Math.min(cell.colSpan ?? 1, columns - c)
      const width = widths.slice(c, c + span).reduce((a, b) => a + b, 0)
      const b = continued ? {} : cell.borders ?? {}
      const fill = continued ? null : hexColor(cell.fill)
      const borders = `${borderXml('top', b.top)}${borderXml('left', b.left)}${borderXml('bottom', b.bottom)}${borderXml('right', b.right)}`
      const tcPr = `<w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${span > 1 ? `<w:gridSpan w:val="${span}"/>` : ''}${continued ? '<w:vMerge/>' : (cell.rowSpan ?? 1) > 1 ? '<w:vMerge w:val="restart"/>' : ''}${borders ? `<w:tcBorders>${borders}</w:tcBorders>` : ''}${fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>` : ''}<w:vAlign w:val="center"/></w:tcPr>`
      const text = continued ? '' : cell.text
      const a = align(cell)
      const run = text ? runXml({ text, bold: cell.bold || (table.header && r === 0) || undefined, italic: cell.italic }, { size: cell.size ? Math.min(size, cell.size) : size, color: cell.color, font: fontName(cell.font, 'Calibri'), underline: cell.underline, strike: cell.strike }) : ''
      cells.push(`<w:tc>${tcPr}<w:p><w:pPr><w:spacing w:before="0" w:after="0"/>${a !== 'left' ? `<w:jc w:val="${a === 'center' ? 'center' : 'right'}"/>` : ''}</w:pPr>${run}</w:p></w:tc>`)
      c += span - 1
    }
    return `<w:tr>${table.header && r === 0 ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}${cells.join('')}</w:tr>`
  })
  return `<w:tbl><w:tblPr><w:tblW w:w="${widths.reduce((a, b) => a + b, 0)}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="72" w:type="dxa"/><w:right w:w="72" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${rows.join('')}</w:tbl>`
}

function imageXml(image: Extract<PBlock, { type: 'image' }>, rel: string, id: number): string {
  const scale = Math.min(1, TEXT_WIDTH / image.width, (PAGE.height - PAGE.margin * 2 - 40) / image.height)
  const cx = emu(image.width * scale)
  const cy = emu(image.height * scale)
  return `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${id}" name="Picture ${id}" descr="${xmlAttr(image.alt)}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="image${id}.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rel}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
}

const stylesXml = () => {
  const heading = (id: string, name: string, size: number, level: number, color = '1F3864') => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="${level}"/></w:pPr><w:rPr><w:rFonts w:ascii="Calibri Light" w:hAnsi="Calibri Light"/><w:b/><w:color w:val="${color}"/><w:sz w:val="${size * 2}"/><w:szCs w:val="${size * 2}"/></w:rPr></w:style>`
  return `${XML_HEAD}<w:styles xmlns:w="${NS.w}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Calibri" w:cs="Calibri"/><w:sz w:val="21"/><w:szCs w:val="21"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>`
    + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
    + '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:spacing w:before="2400" w:after="240"/></w:pPr><w:rPr><w:rFonts w:ascii="Calibri Light" w:hAnsi="Calibri Light"/><w:color w:val="1F3864"/><w:sz w:val="64"/><w:szCs w:val="64"/></w:rPr></w:style>'
    + '<w:style w:type="paragraph" w:styleId="Subtitle"><w:name w:val="Subtitle"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:rPr><w:color w:val="595959"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>'
    + heading('Heading1', 'heading 1', 18, 0) + heading('Heading2', 'heading 2', 14, 1) + heading('Heading3', 'heading 3', 12, 2, '404040')
    + '<w:style w:type="paragraph" w:styleId="Caption"><w:name w:val="caption"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:spacing w:before="120" w:after="60"/></w:pPr><w:rPr><w:b/><w:sz w:val="20"/></w:rPr></w:style>'
    + '<w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/><w:basedOn w:val="Heading1"/><w:next w:val="Normal"/><w:qFormat/></w:style>'
    + '<w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:tabs><w:tab w:val="right" w:leader="dot" w:pos="9746"/></w:tabs><w:spacing w:after="80"/></w:pPr></w:style>'
    + '<w:style w:type="paragraph" w:styleId="Footer"><w:name w:val="footer"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="0"/></w:pPr><w:rPr><w:color w:val="595959"/><w:sz w:val="18"/></w:rPr></w:style>'
    + '</w:styles>'
}

const field = (instr: string, shown: string) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${instr} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>${xmlText(shown)}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`

/** Body XML for the blocks of one section. */
function blocksXml(blocks: PBlock[], image: (block: Extract<PBlock, { type: 'image' }>) => string): string {
  return blocks.map((block) => {
    switch (block.type) {
      case 'heading': return paragraph([{ text: block.text }], { style: block.level <= 2 ? 'Heading2' : 'Heading3' })
      case 'paragraph': return paragraph(block.runs, { shade: block.tone === 'warning' ? '#FFF6E5' : block.tone === 'info' ? '#EEF3FF' : null })
      case 'list': return block.items.map((runs, i) => paragraph([{ text: block.ordered ? `${i + 1}.\t` : '•\t' }, ...runs])).join('')
      case 'metric': return paragraph([{ text: block.label.toUpperCase() }], { spacing: false, size: 8.5, color: '#646A73' }) + paragraph([{ text: block.value, bold: true }], { size: 20, color: block.error ? '#C02A2A' : null })
      case 'divider': return '<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="D0D4DA"/></w:pBdr></w:pPr></w:p>'
      case 'table': return `${block.caption ? paragraph([{ text: block.caption }], { style: 'Caption' }) : ''}${tableXml(block.table)}${block.note ? paragraph([{ text: block.note, italic: true }], { size: 8.5, color: '#646A73' }) : '<w:p/>'}`
      case 'image': return image(block)
    }
  }).join('')
}

/** The package's parts by path (tests read them back). */
export function docxParts(doc: PDocument, options: DocxOptions = {}): Map<string, string | Uint8Array> {
  const parts = new Map<string, string | Uint8Array>()
  const rels: Relationship[] = [
    { id: 'rId1', type: REL.styles, target: 'styles.xml' },
    { id: 'rId2', type: REL.settings, target: 'settings.xml' },
    { id: 'rId3', type: REL.footer, target: 'footer1.xml' },
  ]
  if (options.confidential) rels.push({ id: 'rId4', type: REL.header, target: 'header1.xml' })
  let media = 0
  const image = (block: Extract<PBlock, { type: 'image' }>) => {
    media++
    parts.set(`word/media/image${media}.png`, block.png)
    const id = `rIdImg${media}`
    rels.push({ id, type: REL.image, target: `media/image${media}.png` })
    return imageXml(block, id, media)
  }
  const body: string[] = []
  const date = doc.date.toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric', timeZone: 'UTC' })
  if (options.boardPack) {
    body.push(paragraph([{ text: doc.title }], { style: 'Title' }))
    if (doc.subtitle) body.push(paragraph([{ text: doc.subtitle }], { style: 'Subtitle' }))
    if (doc.company) body.push(paragraph([{ text: doc.company }], { size: 14 }))
    body.push(paragraph([{ text: date }], { size: 12, color: '#595959' }))
    // Contents: a TOC field over the section headings, shown with their titles until Word updates it.
    body.push(paragraph([{ text: 'Contents' }], { style: 'TOCHeading', pageBreakBefore: true }))
    const entries = doc.sections.map((section, i) => `<w:p><w:pPr><w:pStyle w:val="TOC1"/></w:pPr>${i === 0 ? `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-1" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>` : ''}<w:r><w:t xml:space="preserve">${xmlText(section.title)}</w:t></w:r>${i === doc.sections.length - 1 ? '<w:r><w:fldChar w:fldCharType="end"/></w:r>' : ''}</w:p>`)
    body.push(...entries)
    body.push(paragraph([{ text: 'Page numbers appear when the table is updated (select it and press F9).', italic: true }], { size: 8.5, color: '#646A73' }))
  } else {
    body.push(paragraph([{ text: doc.title }], { style: 'Heading1' }))
    if (doc.subtitle || doc.company) body.push(paragraph([{ text: [doc.subtitle, doc.company, date].filter(Boolean).join(' · ') }], { size: 9, color: '#646A73' }))
  }
  doc.sections.forEach((section, i) => {
    const showTitle = options.boardPack || doc.sections.length > 1 || section.title !== doc.title
    if (showTitle) body.push(paragraph([{ text: section.title }], { style: options.boardPack ? 'Heading1' : 'Heading2', pageBreakBefore: options.boardPack || undefined }))
    else if (options.boardPack && i === 0) body.push('<w:p><w:r><w:br w:type="page"/></w:r></w:p>')
    body.push(blocksXml(section.blocks, image))
  })
  const sectPr = `<w:sectPr>${options.confidential ? '<w:headerReference w:type="default" r:id="rId4"/>' : ''}<w:footerReference w:type="default" r:id="rId3"/><w:pgSz w:w="${twips(PAGE.width)}" w:h="${twips(PAGE.height)}"/><w:pgMar w:top="${twips(PAGE.margin)}" w:right="${twips(PAGE.margin)}" w:bottom="${twips(PAGE.margin)}" w:left="${twips(PAGE.margin)}" w:header="567" w:footer="567" w:gutter="0"/>${options.boardPack ? '<w:titlePg/>' : ''}</w:sectPr>`
  parts.set('word/document.xml', `${XML_HEAD}<w:document xmlns:w="${NS.w}" xmlns:r="${NS.r}" xmlns:wp="${NS.wp}" xmlns:a="${NS.a}" xmlns:pic="${NS.pic}"><w:body>${body.join('')}${sectPr}</w:body></w:document>`)
  parts.set('word/footer1.xml', `${XML_HEAD}<w:ftr xmlns:w="${NS.w}" xmlns:r="${NS.r}"><w:p><w:pPr><w:pStyle w:val="Footer"/><w:tabs><w:tab w:val="right" w:pos="${twips(TEXT_WIDTH)}"/></w:tabs></w:pPr><w:r><w:t xml:space="preserve">${xmlText(doc.company || doc.title)}</w:t></w:r><w:r><w:tab/><w:t xml:space="preserve">Page </w:t></w:r>${field('PAGE', '1')}<w:r><w:t xml:space="preserve"> of </w:t></w:r>${field('NUMPAGES', '1')}</w:p></w:ftr>`)
  if (options.confidential) parts.set('word/header1.xml', `${XML_HEAD}<w:hdr xmlns:w="${NS.w}" xmlns:r="${NS.r}"><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/><w:color w:val="C00000"/><w:sz w:val="18"/></w:rPr><w:t>CONFIDENTIAL</w:t></w:r></w:p></w:hdr>`)
  parts.set('word/styles.xml', stylesXml())
  parts.set('word/settings.xml', `${XML_HEAD}<w:settings xmlns:w="${NS.w}"><w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`)
  parts.set('word/_rels/document.xml.rels', relsXml(rels))
  const overrides: Array<[string, string]> = [
    ['/word/document.xml', `${WML}.document.main+xml`],
    ['/word/styles.xml', `${WML}.styles+xml`],
    ['/word/settings.xml', `${WML}.settings+xml`],
    ['/word/footer1.xml', `${WML}.footer+xml`],
    ['/docProps/core.xml', CT.core],
    ['/docProps/app.xml', CT.app],
  ]
  if (options.confidential) overrides.push(['/word/header1.xml', `${WML}.header+xml`])
  parts.set('[Content_Types].xml', contentTypesXml(overrides))
  parts.set('_rels/.rels', relsXml([
    { id: 'rId1', type: REL.officeDocument, target: 'word/document.xml' },
    { id: 'rId2', type: REL.core, target: 'docProps/core.xml' },
    { id: 'rId3', type: REL.app, target: 'docProps/app.xml' },
  ]))
  parts.set('docProps/core.xml', coreXml(doc.title, doc.date))
  parts.set('docProps/app.xml', appXml())
  return parts
}

export async function buildDocx(doc: PDocument, options: DocxOptions = {}): Promise<Uint8Array> {
  return zipParts(docxParts(doc, options))
}
