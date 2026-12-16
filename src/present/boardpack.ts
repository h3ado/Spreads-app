/**
 * Board pack (Notebook › Export › Board pack (PDF)…): a notebook laid out for a
 * board meeting on A4 pages for the PDF writer (src/print/pdf.ts `writePdf`):
 *
 *   1. a cover page: title, subtitle, company name, date;
 *   2. contents: each section with the page it starts on (dotted leaders);
 *   3. the notebook's sections, each starting on a new page (sections are the
 *      top-level headings, as in `notebookDocument`);
 *
 * with "Page X of Y" in every footer but the cover's, and an optional
 * "CONFIDENTIAL" header. Built on `notebookPages` (src/notebook/export.ts), so a
 * board pack shows exactly what the notebook's own PDF shows. Pure: no DOM.
 */
import type { Item, PageLayout, PrintFont } from '../print/layout'
import { parseNotebookMarkdown } from '../notebook/markdown'
import { notebookPages, type NotebookSnapshot } from '../notebook/export'

export interface BoardPackOptions {
  title: string
  subtitle?: string
  company?: string
  date: Date
  confidential?: boolean
}

export interface BoardPack {
  pages: PageLayout[]
  /** Contents entries with their printed page numbers (1 = cover). */
  toc: Array<{ title: string; page: number }>
}

const W = 595.28
const H = 841.89
const M = 54
const font = (size: number, bold = false, italic = false): PrintFont => ({ family: 'Helvetica', size, bold, italic, underline: false, strike: false })
const TOC_PER_PAGE = 30

function textItem(text: string, x: number, y: number, width: number, size: number, opts: { bold?: boolean; italic?: boolean; color?: string; align?: 'left' | 'center' | 'right' } = {}): Item {
  const height = size * 1.4
  return {
    t: 'text', box: { x, y, width, height }, clip: { x, y: y - 1, width, height: height + 2 }, text, font: font(size, opts.bold, opts.italic),
    color: opts.color ?? '#1f2329', hAlign: opts.align ?? 'left', vAlign: 'top', wrap: false, padding: 0, indent: 0,
  }
}

/** The smallest heading level used in the notebook's text blocks (its section level), or null. */
export function sectionLevelOf(snapshot: NotebookSnapshot): number | null {
  let level: number | null = null
  for (const { block } of snapshot.blocks) {
    if (block.type !== 'text' && block.type !== 'callout') continue
    for (const md of parseNotebookMarkdown(block.text).blocks) if (md.type === 'heading') level = level === null ? md.level : Math.min(level, md.level)
  }
  return level
}

export function boardPackPages(snapshot: NotebookSnapshot, options: BoardPackOptions): BoardPack {
  const level = sectionLevelOf(snapshot)
  const starts: Array<{ title: string; index: number }> = []
  const body = notebookPages(snapshot, {
    width: W, height: H, margin: M, noHeader: true, sectionLevel: level,
    onHeading: (text, headingLevel, index) => {
      if (headingLevel === level) starts.push({ title: text || 'Untitled section', index })
    },
  })
  // Content before the first section heading is an opening section named after the notebook.
  // (A section heading after other content always starts a later page.)
  const lead = !starts.length || starts[0].index > 0
  const entries = [...(lead ? [{ title: snapshot.title, index: 0 }] : []), ...starts]
  const tocPages = Math.max(1, Math.ceil(entries.length / TOC_PER_PAGE))
  const offset = 1 + tocPages
  const toc = entries.map((entry) => ({ title: entry.title, page: offset + entry.index + 1 }))
  const total = offset + body.length

  // Cover.
  const dateText = options.date.toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric', timeZone: 'UTC' })
  const cover: Item[] = [
    { t: 'rect', x: 0, y: 0, w: W, h: 12, fill: '#1f3864' },
    textItem(options.title, M, 250, W - M * 2, 30, { bold: true, color: '#1f3864' }),
  ]
  if (options.subtitle) cover.push(textItem(options.subtitle, M, 300, W - M * 2, 16, { color: '#404040' }))
  cover.push({ t: 'line', x1: M, y1: 335, x2: W - M, y2: 335, color: '#1f3864', width: 1 })
  if (options.company) cover.push(textItem(options.company, M, 350, W - M * 2, 14, { bold: true }))
  cover.push(textItem(dateText, M, 372, W - M * 2, 12, { color: '#595959' }))
  if (options.confidential) cover.push(textItem('CONFIDENTIAL', M, H - M - 20, W - M * 2, 11, { bold: true, color: '#c00000' }))
  const pages: PageLayout[] = [{ width: W, height: H, items: cover, sheet: options.title, number: 1 }]

  // Contents.
  for (let p = 0; p < tocPages; p++) {
    const items: Item[] = [textItem(p === 0 ? 'Contents' : 'Contents (continued)', M, M, W - M * 2, 20, { bold: true, color: '#1f3864' })]
    toc.slice(p * TOC_PER_PAGE, (p + 1) * TOC_PER_PAGE).forEach((entry, i) => {
      const y = M + 44 + i * 21
      items.push(textItem(entry.title, M, y, W - M * 2 - 60, 11))
      items.push({ t: 'line', x1: M + Math.min(W - M * 2 - 100, entry.title.length * 5.8 + 8), y1: y + 12, x2: W - M - 40, y2: y + 12, color: '#a0a4aa', width: 0.5, dash: [1, 2] })
      items.push(textItem(String(entry.page), W - M - 36, y, 36, 11, { align: 'right' }))
    })
    pages.push({ width: W, height: H, items, sheet: options.title, number: pages.length + 1 })
  }
  for (const page of body) pages.push({ ...page, items: [...page.items], number: pages.length + 1 })

  // Header and footer on every page but the cover.
  for (const page of pages.slice(1)) {
    page.items.push(textItem(`Page ${page.number} of ${total}`, M, H - 32, W - M * 2, 8.5, { color: '#646a73', align: 'right' }))
    page.items.push(textItem(options.company || options.title, M, H - 32, (W - M * 2) / 2, 8.5, { color: '#646a73' }))
    if (options.confidential) page.items.push(textItem('CONFIDENTIAL', M, 22, W - M * 2, 8.5, { bold: true, color: '#c00000', align: 'center' }))
  }
  return { pages, toc }
}
