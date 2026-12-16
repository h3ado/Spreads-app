/**
 * PowerPoint (.pptx) writer: a presentation document (src/present/model.ts) as
 * 16:9 slides with a minimal but complete package PowerPoint opens without repair:
 *
 *   [Content_Types].xml, _rels/.rels, docProps/core.xml, docProps/app.xml,
 *   ppt/presentation.xml (+ rels), ppt/presProps.xml, ppt/viewProps.xml,
 *   ppt/tableStyles.xml, ppt/theme/theme1.xml,
 *   ppt/slideMasters/slideMaster1.xml (+ rels),
 *   ppt/slideLayouts/slideLayout1.xml "Title Slide", slideLayout2.xml "Title Only" (+ rels),
 *   ppt/slides/slideN.xml (+ rels), ppt/media/imageN.png
 *
 * Tables are native PowerPoint tables (`a:tbl`) carrying the displayed text,
 * fonts, fills, borders and merges, not pictures; charts and pictures are PNGs.
 * Layout is a simple top-to-bottom flow: a block that does not fit continues on a
 * new slide titled "… (cont.)"; long tables split by rows and repeat the header.
 * Pure (no DOM): `planSlides` is the layout, `buildPptx` the package.
 */
import { type PBlock, type PBorder, type PCell, type PDocument, type PRun, type PTable, hexColor, runsText, textWidth } from './model'
import { appXml, contentTypesXml, coreXml, CT, emu, fontName, NS, REL, type Relationship, relsXml, themeXml, XML_HEAD, xmlAttr, xmlText, zipParts } from './ooxml'

/** Slide size in points (13.333 × 7.5 in). */
export const SLIDE = { width: 960, height: 540 } as const
const MARGIN = 36
const TITLE = { x: MARGIN, y: 20, w: SLIDE.width - MARGIN * 2, h: 58 }
const TOP = 88
const BOTTOM = SLIDE.height - 28
const WIDTH = SLIDE.width - MARGIN * 2
const GAP = 10

export interface PPara {
  runs: PRun[]
  size: number
  bold?: boolean
  bullet?: string
  color?: string | null
  align?: 'l' | 'ctr' | 'r'
}

export type SlideShape =
  | { kind: 'text'; x: number; y: number; w: number; h: number; paragraphs: PPara[]; fill?: string | null }
  | { kind: 'table'; x: number; y: number; w: number; h: number; table: PTable; size: number; rowHeight: number }
  | { kind: 'image'; x: number; y: number; w: number; h: number; png: Uint8Array; alt: string }

export interface SlidePlan {
  layout: 'title' | 'titleOnly'
  title: string
  subtitle?: string
  shapes: SlideShape[]
}

const lineCount = (text: string, width: number, size: number) =>
  String(text).split('\n').reduce((sum, line) => sum + Math.max(1, Math.ceil(textWidth(line, size) / Math.max(10, width - 14))), 0)

const paraHeight = (paras: PPara[], width: number) => paras.reduce((sum, p) => sum + lineCount(`${p.bullet ?? ''}${runsText(p.runs)}`, width, p.size) * p.size * 1.2 + p.size * 0.3, 0) + 10

export interface SlideOptions {
  /** A title slide first (notebooks and board packs). */
  cover?: boolean
}

/** Lays the document out on slides. */
export function planSlides(doc: PDocument, options: SlideOptions = {}): SlidePlan[] {
  const slides: SlidePlan[] = []
  if (options.cover) {
    const date = doc.date.toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric', timeZone: 'UTC' })
    slides.push({ layout: 'title', title: doc.title, subtitle: [doc.subtitle, doc.company, date].filter(Boolean).join('\n'), shapes: [] })
  }
  for (const section of doc.sections) {
    let slide: SlidePlan = { layout: 'titleOnly', title: section.title, shapes: [] }
    slides.push(slide)
    let y = TOP
    const next = () => {
      slide = { layout: 'titleOnly', title: `${section.title} (cont.)`, shapes: [] }
      slides.push(slide)
      y = TOP
    }
    const room = () => BOTTOM - y
    const addText = (paras: PPara[], fill?: string | null) => {
      const h = paraHeight(paras, WIDTH)
      if (h > room() && slide.shapes.length) next()
      slide.shapes.push({ kind: 'text', x: MARGIN, y, w: WIDTH, h: Math.min(h, BOTTOM - y), paragraphs: paras, ...(fill ? { fill } : {}) })
      y += h + GAP
    }
    for (const block of section.blocks) placeBlock(block)

    function placeBlock(block: PBlock): void {
      switch (block.type) {
        case 'heading': addText([{ runs: [{ text: block.text }], size: 20, bold: true }]); break
        case 'paragraph': addText([{ runs: block.runs, size: 16 }], block.tone === 'warning' ? '#FFF6E5' : block.tone === 'info' ? '#EEF3FF' : null); break
        case 'list': addText(block.items.map((runs, i) => ({ runs, size: 16, bullet: block.ordered ? `${i + 1}. ` : '• ' }))); break
        case 'metric': addText([
          { runs: [{ text: block.label.toUpperCase() }], size: 11, color: '#646A73' },
          { runs: [{ text: block.value, bold: true }], size: 28, color: block.error ? '#C02A2A' : null },
        ]); break
        case 'divider': y += GAP; break
        case 'image': {
          if (room() < 140 && slide.shapes.length) next()
          const scale = Math.min(1, WIDTH / block.width, room() / block.height)
          const w = block.width * scale
          const h = block.height * scale
          slide.shapes.push({ kind: 'image', x: MARGIN + (WIDTH - w) / 2, y, w, h, png: block.png, alt: block.alt })
          y += h + GAP
          break
        }
        case 'table': {
          if (block.caption) addText([{ runs: [{ text: block.caption, bold: true }], size: 14 }])
          const total = block.table.widths.reduce((a, b) => a + b, 0) || 1
          const scale = Math.min(1, WIDTH / total)
          const widths = block.table.widths.map((w) => w * scale)
          const base = Math.max(...block.table.rows.flat().map((c) => c.size ?? 11), 11)
          const size = Math.max(7, Math.min(14, Math.round(base * Math.max(scale, 0.6) * 2) / 2))
          const rowHeight = size * 1.45 + 6
          const rows = block.table.rows
          const header = block.table.header ? rows.slice(0, 1) : []
          let at = header.length
          let first = true
          while (at < rows.length || first) {
            if (room() < rowHeight * (header.length + 2) && slide.shapes.length) next()
            const fit = Math.max(1, Math.floor(room() / rowHeight) - header.length)
            // Never split a vertical merge: extend the chunk to the end of any merge it cuts.
            let end = Math.min(rows.length, at + fit)
            for (let r = at; r < end; r++) for (const cell of rows[r]) if (cell.rowSpan && r + cell.rowSpan > end) end = Math.min(rows.length, r + cell.rowSpan)
            const chunk = [...header, ...rows.slice(at, end)]
            const h = chunk.length * rowHeight
            slide.shapes.push({ kind: 'table', x: MARGIN, y, w: widths.reduce((a, b) => a + b, 0), h, table: { rows: chunk, widths, header: block.table.header }, size, rowHeight })
            y += h + GAP
            at = end
            first = false
            if (at < rows.length) next()
          }
          if (block.note) addText([{ runs: [{ text: block.note, italic: true }], size: 10, color: '#646A73' }])
          break
        }
      }
    }
  }
  return slides
}

// ------------------------------------------------------------------ XML

const xfrm = (x: number, y: number, w: number, h: number, tag = 'a:xfrm') => `<${tag}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></${tag}>`

function runXml(run: PRun, size: number, extra: { bold?: boolean; color?: string | null; font?: string } = {}): string {
  const color = hexColor(run.color ?? extra.color)
  const attrs = [`lang="en-US"`, `sz="${Math.round(size * 100)}"`, run.bold || extra.bold ? 'b="1"' : '', run.italic ? 'i="1"' : '', 'dirty="0"'].filter(Boolean).join(' ')
  const font = run.code ? 'Consolas' : extra.font
  return `<a:r><a:rPr ${attrs}>${color ? `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>` : ''}${font ? `<a:latin typeface="${xmlAttr(font)}"/>` : ''}</a:rPr><a:t>${xmlText(run.text)}</a:t></a:r>`
}

function paraXml(p: PPara): string {
  const runs = [...(p.bullet ? [{ text: p.bullet }] : []), ...p.runs].filter((run) => run.text !== '')
  // A line break inside a run becomes <a:br/>.
  const body = runs.map((run) => run.text.split('\n').map((part) => runXml({ ...run, text: part }, p.size, { bold: p.bold, color: p.color })).join(`<a:br><a:rPr lang="en-US" sz="${Math.round(p.size * 100)}"/></a:br>`)).join('')
  return `<a:p>${p.align ? `<a:pPr algn="${p.align}"/>` : ''}${body}<a:endParaRPr lang="en-US" sz="${Math.round(p.size * 100)}" dirty="0"/></a:p>`
}

function borderXml(tag: 'lnL' | 'lnR' | 'lnT' | 'lnB', line: PBorder | undefined): string {
  if (!line) return ''
  const s = line.style
  const width = s === 2 ? 6350 : s === 7 || s === 13 ? 38100 : s >= 8 && s <= 11 ? 25400 : 12700
  const dash = s === 3 ? 'sysDot' : s === 4 || s === 9 ? 'dash' : s === 5 || s === 10 || s === 12 ? 'dashDot' : s === 6 || s === 11 ? 'sysDashDotDot' : 'solid'
  return `<a:${tag} w="${width}" cap="flat" cmpd="${s === 7 ? 'dbl' : 'sng'}" algn="ctr"><a:solidFill><a:srgbClr val="${hexColor(line.color) ?? '000000'}"/></a:solidFill><a:prstDash val="${dash}"/></a:${tag}>`
}

/** Which merge covers each covered cell: horizontal (same row as its origin) and/or vertical. */
function coverage(rows: PCell[][]): Map<string, { h: boolean; v: boolean }> {
  const out = new Map<string, { h: boolean; v: boolean }>()
  rows.forEach((row, r) => row.forEach((cell, c) => {
    const cs = cell.colSpan ?? 1
    const rs = Math.min(cell.rowSpan ?? 1, rows.length - r)
    if (cs <= 1 && rs <= 1) return
    for (let i = 0; i < rs; i++) for (let j = 0; j < cs; j++) if (i || j) out.set(`${r + i}:${c + j}`, { h: j > 0, v: i > 0 })
  }))
  return out
}

const align = (cell: PCell) => cell.align ?? (cell.kind === 'number' ? 'right' : cell.kind === 'boolean' || cell.kind === 'error' ? 'center' : 'left')

export function tableXml(shape: Extract<SlideShape, { kind: 'table' }>, id: number): string {
  const { table, size } = shape
  const covered = coverage(table.rows)
  const columns = table.widths.length
  const rows = table.rows.map((row, r) => {
    const cells = Array.from({ length: columns }, (_v, c) => {
      const cell = row[c] ?? { text: '', kind: 'empty' as const }
      const cover = covered.get(`${r}:${c}`)
      const spans = cover ? `${cover.h ? ' hMerge="1"' : ''}${cover.v ? ' vMerge="1"' : ''}` : `${(cell.colSpan ?? 1) > 1 ? ` gridSpan="${Math.min(cell.colSpan!, columns - c)}"` : ''}${(cell.rowSpan ?? 1) > 1 ? ` rowSpan="${Math.min(cell.rowSpan!, table.rows.length - r)}"` : ''}`
      const cellSize = Math.min(size, cell.size ? cell.size * (size / Math.max(size, 11)) : size)
      const text = cover ? '' : cell.text
      const algn = align(cell) === 'right' ? 'r' : align(cell) === 'center' ? 'ctr' : 'l'
      const run: PRun = { text, bold: cell.bold || (table.header && r === 0) || undefined, italic: cell.italic }
      const rPrExtra = { color: cell.color, font: fontName(cell.font, 'Calibri') }
      const paras = text.split('\n').map((line) => `<a:p><a:pPr algn="${algn}"/>${line ? runXml({ ...run, text: line }, cellSize, rPrExtra).replace('dirty="0"', `dirty="0"${cell.underline ? ' u="sng"' : ''}${cell.strike ? ' strike="sngStrike"' : ''}`) : ''}<a:endParaRPr lang="en-US" sz="${Math.round(cellSize * 100)}" dirty="0"/></a:p>`).join('')
      const b = cell.borders ?? {}
      const fill = hexColor(cell.fill)
      const tcPr = `<a:tcPr marL="45720" marR="45720" marT="22860" marB="22860" anchor="ctr">${borderXml('lnL', b.left)}${borderXml('lnR', b.right)}${borderXml('lnT', b.top)}${borderXml('lnB', b.bottom)}${fill ? `<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>` : '<a:noFill/>'}</a:tcPr>`
      return `<a:tc${spans}><a:txBody><a:bodyPr/><a:lstStyle/>${paras}</a:txBody>${tcPr}</a:tc>`
    })
    return `<a:tr h="${emu(shape.rowHeight)}">${cells.join('')}</a:tr>`
  })
  return `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="Table ${id - 1}"/><p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>${xfrm(shape.x, shape.y, shape.w, shape.h, 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="${table.header ? 1 : 0}" bandRow="0"><a:tableStyleId>{2D5ABB26-0587-4C30-8999-92F81FD0307C}</a:tableStyleId></a:tblPr><a:tblGrid>${table.widths.map((w) => `<a:gridCol w="${emu(w)}"/>`).join('')}</a:tblGrid>${rows.join('')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
}

const GROUP = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
const ROOT = `xmlns:a="${NS.a}" xmlns:r="${NS.r}" xmlns:p="${NS.p}"`

function placeholder(id: number, name: string, ph: string, text: string, size?: number, box?: { x: number; y: number; w: number; h: number }): string {
  const paras = (text || '').split('\n').map((line) => `<a:p>${line ? `<a:r><a:rPr lang="en-US"${size ? ` sz="${size * 100}"` : ''} dirty="0"/><a:t>${xmlText(line)}</a:t></a:r>` : ''}<a:endParaRPr lang="en-US" dirty="0"/></a:p>`).join('')
  return `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${xmlAttr(name)}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr>${box ? `${xfrm(box.x, box.y, box.w, box.h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>` : ''}</p:spPr><p:txBody><a:bodyPr${box ? ' anchor="ctr"' : ''}>${box ? '<a:normAutofit/>' : ''}</a:bodyPr><a:lstStyle/>${paras}</p:txBody></p:sp>`
}

export function slideXml(slide: SlidePlan, imageRel: (index: number) => string): string {
  const shapes: string[] = []
  let id = 2
  if (slide.layout === 'title') {
    shapes.push(placeholder(id++, 'Title 1', '<p:ph type="ctrTitle"/>', slide.title))
    shapes.push(placeholder(id++, 'Subtitle 2', '<p:ph type="subTitle" idx="1"/>', slide.subtitle ?? ''))
  } else {
    shapes.push(placeholder(id++, 'Title 1', '<p:ph type="title"/>', slide.title))
  }
  let image = 0
  for (const shape of slide.shapes) {
    const n = id++
    if (shape.kind === 'text') {
      const fill = hexColor(shape.fill)
      shapes.push(`<p:sp><p:nvSpPr><p:cNvPr id="${n}" name="TextBox ${n - 1}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(shape.x, shape.y, shape.w, shape.h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill ? `<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>` : '<a:noFill/>'}</p:spPr><p:txBody><a:bodyPr wrap="square" lIns="45720" tIns="22860" rIns="45720" bIns="22860" rtlCol="0"><a:normAutofit/></a:bodyPr><a:lstStyle/>${shape.paragraphs.map(paraXml).join('')}</p:txBody></p:sp>`)
    } else if (shape.kind === 'table') {
      shapes.push(tableXml(shape, n))
    } else {
      shapes.push(`<p:pic><p:nvPicPr><p:cNvPr id="${n}" name="Picture ${n - 1}" descr="${xmlAttr(shape.alt)}"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="${imageRel(image++)}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(shape.x, shape.y, shape.w, shape.h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`)
    }
  }
  return `${XML_HEAD}<p:sld ${ROOT}><p:cSld><p:spTree>${GROUP}${shapes.join('')}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`
}

const CLR_MAP = 'bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"'

const level = (size: number, font: string) => `<a:lvl1pPr marL="0" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/><a:defRPr sz="${size * 100}" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="${font}"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr>`

function masterXml(): string {
  const title = placeholder(2, 'Title Placeholder 1', '<p:ph type="title"/>', 'Click to edit Master title style', undefined, TITLE)
  const body = placeholder(3, 'Text Placeholder 2', '<p:ph type="body" idx="1"/>', 'Click to edit Master text styles', undefined, { x: MARGIN, y: TOP, w: WIDTH, h: BOTTOM - TOP })
  return `${XML_HEAD}<p:sldMaster ${ROOT}><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>${GROUP}${title}${body}</p:spTree></p:cSld><p:clrMap ${CLR_MAP}/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/><p:sldLayoutId id="2147483650" r:id="rId2"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle>${level(32, '+mj-lt')}</p:titleStyle><p:bodyStyle>${level(18, '+mn-lt')}</p:bodyStyle><p:otherStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr>${level(18, '+mn-lt')}</p:otherStyle></p:txStyles></p:sldMaster>`
}

function layoutXml(kind: 'title' | 'titleOnly'): string {
  const shapes = kind === 'title'
    ? placeholder(2, 'Title 1', '<p:ph type="ctrTitle"/>', 'Click to edit Master title style', 44, { x: 120, y: 150, w: 720, h: 130 })
      + placeholder(3, 'Subtitle 2', '<p:ph type="subTitle" idx="1"/>', 'Click to edit Master subtitle style', 20, { x: 120, y: 290, w: 720, h: 110 })
    : placeholder(2, 'Title 1', '<p:ph type="title"/>', 'Click to edit Master title style')
  return `${XML_HEAD}<p:sldLayout ${ROOT} type="${kind}" preserve="1"><p:cSld name="${kind === 'title' ? 'Title Slide' : 'Title Only'}"><p:spTree>${GROUP}${shapes}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`
}

const PML = 'application/vnd.openxmlformats-officedocument.presentationml'

/** The .pptx package for a document. */
export async function buildPptx(doc: PDocument, options: SlideOptions = {}): Promise<Uint8Array> {
  return zipParts(pptxParts(planSlides(doc, options), doc.title, doc.date))
}

/** The package's parts by path (tests read them back). */
export function pptxParts(slides: SlidePlan[], title: string, date: Date): Map<string, string | Uint8Array> {
  const parts = new Map<string, string | Uint8Array>()
  if (!slides.length) slides = [{ layout: 'titleOnly', title, shapes: [] }]
  const overrides: Array<[string, string]> = [
    ['/ppt/presentation.xml', `${PML}.presentation.main+xml`],
    ['/ppt/slideMasters/slideMaster1.xml', `${PML}.slideMaster+xml`],
    ['/ppt/slideLayouts/slideLayout1.xml', `${PML}.slideLayout+xml`],
    ['/ppt/slideLayouts/slideLayout2.xml', `${PML}.slideLayout+xml`],
    ['/ppt/theme/theme1.xml', CT.theme],
    ['/ppt/presProps.xml', `${PML}.presProps+xml`],
    ['/ppt/viewProps.xml', `${PML}.viewProps+xml`],
    ['/ppt/tableStyles.xml', `${PML}.tableStyles+xml`],
    ['/docProps/core.xml', CT.core],
    ['/docProps/app.xml', CT.app],
  ]
  let media = 0
  slides.forEach((slide, i) => {
    const n = i + 1
    overrides.push([`/ppt/slides/slide${n}.xml`, `${PML}.slide+xml`])
    const rels: Relationship[] = [{ id: 'rId1', type: REL.slideLayout, target: `../slideLayouts/slideLayout${slide.layout === 'title' ? 1 : 2}.xml` }]
    for (const shape of slide.shapes) {
      if (shape.kind !== 'image') continue
      media++
      parts.set(`ppt/media/image${media}.png`, shape.png)
      rels.push({ id: `rId${rels.length + 1}`, type: REL.image, target: `../media/image${media}.png` })
    }
    parts.set(`ppt/slides/slide${n}.xml`, slideXml(slide, (index) => `rId${index + 2}`))
    parts.set(`ppt/slides/_rels/slide${n}.xml.rels`, relsXml(rels))
  })
  parts.set('[Content_Types].xml', contentTypesXml(overrides))
  parts.set('_rels/.rels', relsXml([
    { id: 'rId1', type: REL.officeDocument, target: 'ppt/presentation.xml' },
    { id: 'rId2', type: REL.core, target: 'docProps/core.xml' },
    { id: 'rId3', type: REL.app, target: 'docProps/app.xml' },
  ]))
  parts.set('docProps/core.xml', coreXml(title, date))
  parts.set('docProps/app.xml', appXml(`<PresentationFormat>Widescreen</PresentationFormat><Slides>${slides.length}</Slides>`))
  const slideRels = slides.map((_s, i) => ({ id: `rId${i + 2}`, type: REL.slide, target: `slides/slide${i + 1}.xml` }))
  const after = slides.length + 2
  parts.set('ppt/_rels/presentation.xml.rels', relsXml([
    { id: 'rId1', type: REL.slideMaster, target: 'slideMasters/slideMaster1.xml' },
    ...slideRels,
    { id: `rId${after}`, type: REL.presProps, target: 'presProps.xml' },
    { id: `rId${after + 1}`, type: REL.viewProps, target: 'viewProps.xml' },
    { id: `rId${after + 2}`, type: REL.theme, target: 'theme/theme1.xml' },
    { id: `rId${after + 3}`, type: REL.tableStyles, target: 'tableStyles.xml' },
  ]))
  parts.set('ppt/presentation.xml', `${XML_HEAD}<p:presentation ${ROOT} saveSubsetFonts="1"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${slideRels.map((rel, i) => `<p:sldId id="${256 + i}" r:id="${rel.id}"/>`).join('')}</p:sldIdLst><p:sldSz cx="${emu(SLIDE.width)}" cy="${emu(SLIDE.height)}"/><p:notesSz cx="6858000" cy="9144000"/><p:defaultTextStyle><a:defPPr><a:defRPr lang="en-US"/></a:defPPr></p:defaultTextStyle></p:presentation>`)
  parts.set('ppt/presProps.xml', `${XML_HEAD}<p:presentationPr ${ROOT}/>`)
  parts.set('ppt/viewProps.xml', `${XML_HEAD}<p:viewPr ${ROOT}><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:gridSpacing cx="76200" cy="76200"/></p:viewPr>`)
  parts.set('ppt/tableStyles.xml', `${XML_HEAD}<a:tblStyleLst xmlns:a="${NS.a}" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`)
  parts.set('ppt/theme/theme1.xml', themeXml())
  parts.set('ppt/slideMasters/slideMaster1.xml', masterXml())
  parts.set('ppt/slideMasters/_rels/slideMaster1.xml.rels', relsXml([
    { id: 'rId1', type: REL.slideLayout, target: '../slideLayouts/slideLayout1.xml' },
    { id: 'rId2', type: REL.slideLayout, target: '../slideLayouts/slideLayout2.xml' },
    { id: 'rId3', type: REL.theme, target: '../theme/theme1.xml' },
  ]))
  for (const [n, kind] of [[1, 'title'], [2, 'titleOnly']] as const) {
    parts.set(`ppt/slideLayouts/slideLayout${n}.xml`, layoutXml(kind))
    parts.set(`ppt/slideLayouts/_rels/slideLayout${n}.xml.rels`, relsXml([{ id: 'rId1', type: REL.slideMaster, target: '../slideMasters/slideMaster1.xml' }]))
  }
  return parts
}
