/**
 * A notebook as a static document: standalone HTML, Markdown, and pages for
 * the PDF writer (src/print/pdf.ts). Each is a snapshot of the values shown
 * when it was made. Pure string and layout building: no DOM, no engine.
 *
 * HTML: every piece of text (notebook text, cell text, titles) goes through
 * `escapeHtml`, every attribute through `attr` (src/print/html.ts), colours
 * through `safeCssColor`; styles are inline only, there are no scripts and no
 * event attributes; links are http(s)/mailto (the Markdown reader drops the
 * rest) with rel="noopener noreferrer"; pictures are embedded data only (a
 * standalone file cannot rely on the app's origin), charts are PNG data URLs.
 */
import type { Item, PageLayout, PrintFont } from '../print/layout'
import { attr, escapeHtml } from '../print/html'
import { safeCssColor } from '../security/css-color'
import type { BlockResult } from './live'
import { type Block as MdBlock, type Inline, inlineText, parseNotebookMarkdown } from './markdown'
import type { Block } from './model'
import type { CellView, TableView } from './resolve'
import type { ShownValue } from './values'

export interface ExportBlock {
  block: Block
  result: BlockResult | undefined
  /** Charts: a PNG data URL of the chart as drawn. */
  image?: string | null
}

export interface NotebookSnapshot {
  title: string
  /** Name of the workbook, for the footer line. */
  workbook: string
  blocks: ExportBlock[]
  date: Date
}

const DATA_PNG = /^data:image\/(?:png|jpe?g|gif|webp);base64,[A-Za-z0-9+/=]+$/

/** A picture an exported file may embed: base64 data of a raster image only. */
export function embeddableImage(src: string | null | undefined): string | null {
  const text = String(src ?? '').trim()
  return DATA_PNG.test(text) ? text : null
}

function refValue(result: BlockResult | undefined, index: number): ShownValue {
  return result?.kind === 'text' ? result.values[index] ?? { text: '', kind: 'empty' } : { text: '', kind: 'empty' }
}

const titleOf = (block: Block): string => ('title' in block ? block.title : '')

// ------------------------------------------------------------------ HTML

const STYLE = {
  body: 'margin:0;padding:32px 16px;background:#ffffff;color:#1f2329;font:15px/1.6 -apple-system,BlinkMacSystemFont,"Segoe UI",Roboto,Helvetica,Arial,sans-serif',
  page: 'max-width:820px;margin:0 auto',
  h1: 'font-size:28px;line-height:1.25;margin:0 0 4px',
  meta: 'color:#646a73;font-size:12px;margin:0 0 24px',
  block: 'margin:0 0 18px',
  table: 'border-collapse:collapse;font-size:13px;width:auto;max-width:100%',
  th: 'border:1px solid #d0d4da;padding:4px 8px;background:#f3f4f6;text-align:left;font-weight:600',
  td: 'border:1px solid #d0d4da;padding:4px 8px;vertical-align:top',
  caption: 'caption-side:top;text-align:left;font-weight:600;padding:0 0 6px',
  value: 'font-size:32px;font-weight:600;line-height:1.2',
  label: 'color:#646a73;font-size:13px;text-transform:uppercase;letter-spacing:.04em',
  code: 'font-family:ui-monospace,Menlo,Consolas,monospace;background:#f3f4f6;padding:1px 4px;border-radius:3px;font-size:.92em',
  pre: 'font-family:ui-monospace,Menlo,Consolas,monospace;background:#f3f4f6;padding:10px 12px;border-radius:4px;overflow:auto;font-size:13px',
  hr: 'border:0;border-top:1px solid #d0d4da;margin:24px 0',
  info: 'border-left:4px solid #3370ff;background:#eef3ff;padding:10px 14px;border-radius:4px',
  warning: 'border-left:4px solid #b7791f;background:#fff6e5;padding:10px 14px;border-radius:4px',
  error: 'color:#c02a2a;font-size:13px',
  ref: 'font-weight:600',
  note: 'color:#646a73;font-size:12px;margin:4px 0 0',
}

function inlineHtml(nodes: Inline[], result: BlockResult | undefined): string {
  return nodes.map((node) => {
    switch (node.type) {
      case 'text': return escapeHtml(node.text)
      case 'code': return `<code style="${STYLE.code}">${escapeHtml(node.text)}</code>`
      case 'strong': return `<strong>${inlineHtml(node.children, result)}</strong>`
      case 'em': return `<em>${inlineHtml(node.children, result)}</em>`
      case 'link': return `<a href="${attr(node.href)}" rel="noopener noreferrer">${inlineHtml(node.children, result)}</a>`
      case 'ref': {
        const value = refValue(result, node.index)
        return `<span style="${value.kind === 'error' ? STYLE.error : STYLE.ref}">${escapeHtml(value.text)}</span>`
      }
      case 'image': {
        const src = embeddableImage(node.src)
        return src ? `<img src="${attr(src)}" alt="${attr(node.alt)}" style="max-width:100%">` : escapeHtml(node.alt ? `[${node.alt}]` : '')
      }
    }
  }).join('')
}

function markdownHtml(text: string, result: BlockResult | undefined): string {
  return parseNotebookMarkdown(text).blocks.map((block: MdBlock) => {
    switch (block.type) {
      case 'paragraph': return `<p style="margin:0 0 10px;white-space:pre-wrap">${inlineHtml(block.children, result)}</p>`
      case 'heading': {
        const level = Math.min(4, Math.max(1, block.level)) + 1
        return `<h${level} style="margin:18px 0 8px;line-height:1.3">${inlineHtml(block.children, result)}</h${level}>`
      }
      case 'code': return `<pre style="${STYLE.pre}"><code>${escapeHtml(block.text)}</code></pre>`
      case 'list': {
        const tag = block.ordered ? 'ol' : 'ul'
        return `<${tag} style="margin:0 0 10px;padding-left:24px">${block.items.map((item) => `<li>${inlineHtml(item, result)}</li>`).join('')}</${tag}>`
      }
      case 'table': return `<table style="${STYLE.table};margin:0 0 10px"><thead><tr>${block.header.map((cell) => `<th style="${STYLE.th}">${inlineHtml(cell, result)}</th>`).join('')}</tr></thead><tbody>${block.rows.map((row) => `<tr>${row.map((cell) => `<td style="${STYLE.td}">${inlineHtml(cell, result)}</td>`).join('')}</tr>`).join('')}</tbody></table>`
    }
  }).join('')
}

function cellStyle(cell: CellView, base: string): string {
  const parts = [base]
  const fill = safeCssColor(cell.fill, null)
  const color = safeCssColor(cell.color, null)
  if (fill) parts.push(`background:${fill}`)
  if (color) parts.push(`color:${color}`)
  if (cell.bold) parts.push('font-weight:700')
  if (cell.italic) parts.push('font-style:italic')
  const align = cell.align ?? (cell.kind === 'number' ? 'right' : cell.kind === 'boolean' || cell.kind === 'error' ? 'center' : null)
  if (align) parts.push(`text-align:${align}`)
  return attr(parts.join(';'))
}

function tableHtml(table: TableView, title: string): string {
  const [head, ...body] = table.header ? table.rows : [null, ...table.rows]
  const caption = `<caption style="${STYLE.caption}">${escapeHtml(title || table.source)}</caption>`
  const thead = head ? `<thead><tr>${head.map((cell) => `<th style="${cellStyle(cell, STYLE.th)}">${escapeHtml(cell.text)}</th>`).join('')}</tr></thead>` : ''
  const rows = body.map((row) => `<tr>${(row ?? []).map((cell) => `<td style="${cellStyle(cell, STYLE.td)}">${escapeHtml(cell.text)}</td>`).join('')}</tr>`).join('')
  const shown = table.rows.length
  const more = table.totalRows > shown ? `<p style="${STYLE.note}">${escapeHtml(`Showing ${shown} of ${table.totalRows} rows.`)}</p>` : ''
  return `<table style="${STYLE.table}">${caption}${thead}<tbody>${rows}</tbody></table>${more}`
}

function blockHtml({ block, result, image }: ExportBlock): string {
  const error = result?.kind === 'error' ? `<p style="${STYLE.error}">${escapeHtml(result.message)}</p>` : ''
  switch (block.type) {
    case 'text': return markdownHtml(block.text, result)
    case 'callout': return `<div style="${block.tone === 'warning' ? STYLE.warning : STYLE.info}" role="note">${markdownHtml(block.text, result)}</div>`
    case 'divider': return `<hr style="${STYLE.hr}">`
    case 'formula': {
      const value = result?.kind === 'value' ? result.value : { text: '', kind: 'empty' as const }
      return `<div><div style="${STYLE.label}">${escapeHtml(block.label || block.formula)}</div><div style="${value.kind === 'error' ? STYLE.error : STYLE.value}">${escapeHtml(value.text)}</div></div>`
    }
    case 'range':
    case 'pivot':
    case 'query':
      return result?.kind === 'table' ? tableHtml(result.table, titleOf(block)) : error
    case 'chart': {
      const src = embeddableImage(image)
      const title = block.title || (result?.kind === 'chart' ? result.spec.title ?? '' : '')
      if (!src) return error || `<p style="${STYLE.note}">${escapeHtml(title ? `Chart: ${title}` : 'Chart')}</p>`
      return `<figure style="margin:0"><img src="${attr(src)}" alt="${attr(title ? `Chart: ${title}` : 'Chart')}" style="max-width:100%;height:auto;border:1px solid #e3e5e8;border-radius:4px">${title ? `<figcaption style="${STYLE.note}">${escapeHtml(title)}</figcaption>` : ''}</figure>`
    }
  }
}

/** A complete, self-contained web page: inline styles, no scripts, nothing loaded from anywhere. */
export function notebookHtml(snapshot: NotebookSnapshot): string {
  const blocks = snapshot.blocks.map((item) => `<section style="${STYLE.block}">${blockHtml(item)}</section>`).join('\n')
  const meta = `${snapshot.workbook ? `${snapshot.workbook} · ` : ''}Values as of ${snapshot.date.toISOString().replace('T', ' ').slice(0, 16)} UTC`
  return `<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; img-src data:; style-src 'unsafe-inline'">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>${escapeHtml(snapshot.title)}</title></head>
<body style="${STYLE.body}"><main style="${STYLE.page}">
<h1 style="${STYLE.h1}">${escapeHtml(snapshot.title)}</h1>
<p style="${STYLE.meta}">${escapeHtml(meta)}</p>
${blocks}
</main></body></html>
`
}

// ------------------------------------------------------------------ Markdown

/** Text placed in Markdown: characters that would start formatting or markup are escaped. */
export function escapeMarkdown(text: string): string {
  return String(text ?? '')
    .replace(/[\\`*_[\]<>|]/g, (ch) => `\\${ch}`)
    .replace(/!(?=\\\[)/g, '\\!')
    .replace(/^(\s*)([#>+-]|\d+[.)])(?=\s|$)/, '$1\\$2')
    .replace(/\r?\n/g, ' ')
}

function inlineMd(nodes: Inline[], result: BlockResult | undefined): string {
  return nodes.map((node) => {
    switch (node.type) {
      case 'text': return escapeMarkdown(node.text)
      case 'code': return `\`${node.text.replace(/`/g, "'")}\``
      case 'strong': return `**${inlineMd(node.children, result)}**`
      case 'em': return `*${inlineMd(node.children, result)}*`
      case 'link': return `[${inlineMd(node.children, result)}](${node.href.replace(/[()\s]/g, encodeURIComponent)})`
      case 'ref': return escapeMarkdown(refValue(result, node.index).text)
      case 'image': return escapeMarkdown(node.alt)
    }
  }).join('')
}

function markdownMd(text: string, result: BlockResult | undefined): string {
  return parseNotebookMarkdown(text).blocks.map((block) => {
    switch (block.type) {
      case 'paragraph': return inlineMd(block.children, result)
      case 'heading': return `${'#'.repeat(Math.min(6, block.level + 1))} ${inlineMd(block.children, result)}`
      case 'code': return `\`\`\`\n${block.text.replace(/```/g, "'''")}\n\`\`\``
      case 'list': return block.items.map((item, i) => `${block.ordered ? `${i + 1}.` : '-'} ${inlineMd(item, result)}`).join('\n')
      case 'table': return mdTable(block.header.map((cell) => inlineMd(cell, result)), block.rows.map((row) => row.map((cell) => inlineMd(cell, result))))
    }
  }).join('\n\n')
}

function mdTable(header: string[], rows: string[][]): string {
  const width = Math.max(header.length, ...rows.map((r) => r.length), 1)
  const pad = (row: string[]) => Array.from({ length: width }, (_v, i) => row[i] ?? '')
  const line = (row: string[]) => `| ${pad(row).join(' | ')} |`
  return [line(header), `|${Array.from({ length: width }, () => ' --- ').join('|')}|`, ...rows.map(line)].join('\n')
}

function tableMd(table: TableView, title: string): string {
  const text = (cell: CellView) => escapeMarkdown(cell.text)
  const [head, ...body] = table.header ? table.rows : [table.rows[0]?.map(() => ({ text: '', kind: 'empty' } as CellView)) ?? [], ...table.rows]
  const out = [`**${escapeMarkdown(title || table.source)}**`, '', mdTable(head.map(text), body.map((row) => row.map(text)))]
  if (table.totalRows > table.rows.length) out.push('', `*Showing ${table.rows.length} of ${table.totalRows} rows.*`)
  return out.join('\n')
}

/** The notebook as GitHub-flavoured Markdown, values filled in. */
export function notebookMarkdown(snapshot: NotebookSnapshot): string {
  const parts = [`# ${escapeMarkdown(snapshot.title)}`]
  for (const { block, result } of snapshot.blocks) {
    switch (block.type) {
      case 'text': parts.push(markdownMd(block.text, result)); break
      case 'callout': parts.push(markdownMd(block.text, result).split('\n').map((line) => `> ${line}`).join('\n')); break
      case 'divider': parts.push('---'); break
      case 'formula': {
        const value = result?.kind === 'value' ? result.value.text : ''
        parts.push(`**${escapeMarkdown(block.label || block.formula)}:** ${escapeMarkdown(value)}`)
        break
      }
      case 'range':
      case 'pivot':
      case 'query':
        if (result?.kind === 'table') parts.push(tableMd(result.table, titleOf(block)))
        else if (result?.kind === 'error') parts.push(`*${escapeMarkdown(result.message)}*`)
        break
      case 'chart': {
        const title = block.title || (result?.kind === 'chart' ? result.spec.title ?? '' : '')
        parts.push(`*Chart${title ? `: ${escapeMarkdown(title)}` : ''} (charts are not included in Markdown).*`)
        break
      }
    }
  }
  return `${parts.filter((p) => p !== '').join('\n\n')}\n`
}

// ------------------------------------------------------------------ PDF pages

export interface PageOptions {
  width?: number
  height?: number
  margin?: number
  /** Leave out the title and "Values as of" lines (board packs draw their own cover). */
  noHeader?: boolean
  /** Headings of this level start a new page (board pack sections). */
  sectionLevel?: number | null
  /** Called for every heading with the index of the page it is drawn on. */
  onHeading?: (text: string, level: number, pageIndex: number) => void
}

const FONT = (size: number, bold = false, italic = false): PrintFont => ({ family: 'Helvetica', size, bold, italic, underline: false, strike: false })
/** Rough Helvetica advance (share of the font size per character) for line counting; the PDF writer wraps exactly. */
const ADVANCE = 0.52
const LINE = 1.2

function linesOf(text: string, width: number, size: number): number {
  const perLine = Math.max(1, Math.floor(width / (size * ADVANCE)))
  return text.split('\n').reduce((sum, line) => sum + Math.max(1, Math.ceil(line.length / perLine)), 0)
}

/** Lays the notebook out on pages (A4 by default) as drawing items the PDF writer draws. */
export function notebookPages(snapshot: NotebookSnapshot, options: PageOptions = {}): PageLayout[] {
  const W = options.width ?? 595.28
  const H = options.height ?? 841.89
  const M = options.margin ?? 54
  const inner = W - M * 2
  const pages: PageLayout[] = []
  let items: Item[] = []
  let y = M
  const newPage = () => {
    pages.push({ width: W, height: H, items, sheet: snapshot.title, number: pages.length + 1 })
    items = []
    y = M
  }
  const room = (height: number) => {
    if (y + height > H - M && y > M) newPage()
  }
  const text = (value: string, size: number, opts: { bold?: boolean; italic?: boolean; color?: string; x?: number; width?: number; gap?: number } = {}) => {
    const x = opts.x ?? M
    const width = opts.width ?? inner
    const lines = linesOf(value, width, size)
    const lineHeight = size * LINE
    // Long text flows over pages a chunk of lines at a time.
    const all = value.split('\n')
    let chunk: string[] = []
    let chunkLines = 0
    const flush = () => {
      if (!chunk.length) return
      const height = chunkLines * lineHeight + 2
      room(height)
      items.push({
        t: 'text', box: { x, y, width, height }, clip: { x, y, width, height: height + 2 }, text: chunk.join('\n'),
        font: FONT(size, opts.bold, opts.italic), color: opts.color ?? '#1f2329', hAlign: 'left', vAlign: 'top', wrap: true, padding: 0, indent: 0,
      })
      y += height
      chunk = []
      chunkLines = 0
    }
    const pageLines = Math.max(1, Math.floor((H - M * 2) / lineHeight) - 1)
    for (const line of lines > pageLines ? all : [value]) {
      const n = linesOf(line, width, size)
      if (chunkLines + n > pageLines) flush()
      chunk.push(line)
      chunkLines += n
    }
    flush()
    y += opts.gap ?? 6
  }
  const table = (rows: CellView[][], header: boolean, caption: string) => {
    if (caption) text(caption, 10, { bold: true, gap: 3 })
    const columns = Math.max(1, ...rows.map((r) => r.length))
    const size = columns > 8 ? 7 : 8.5
    const width = inner / columns
    const lineHeight = size * LINE
    const drawRow = (row: CellView[], isHeader: boolean) => {
      const height = Math.max(...row.map((cell) => linesOf(cell.text, width - 6, size)), 1) * lineHeight + 4
      room(height)
      row.forEach((cell, c) => {
        const x = M + c * width
        const fill = safeCssColor(cell.fill, null) ?? (isHeader ? '#f3f4f6' : null)
        if (fill) items.push({ t: 'rect', x, y, w: width, h: height, fill })
        const align = cell.align ?? (cell.kind === 'number' ? 'right' : cell.kind === 'boolean' || cell.kind === 'error' ? 'center' : 'left')
        items.push({
          t: 'text', box: { x, y: y + 2, width, height: height - 2 }, clip: { x, y, width, height }, text: cell.text,
          font: FONT(size, isHeader || !!cell.bold, !!cell.italic), color: safeCssColor(cell.color, '#1f2329'), hAlign: align, vAlign: 'top', wrap: true, padding: 3, indent: 0,
        })
      })
      items.push({ t: 'line', x1: M, y1: y + height, x2: M + columns * width, y2: y + height, color: '#d0d4da', width: 0.5 })
      y += height
    }
    rows.forEach((row, i) => drawRow(row, header && i === 0))
    y += 8
  }
  const markdown = (source: string, result: BlockResult | undefined, color?: string) => {
    const value = (index: number) => refValue(result, index).text
    for (const block of parseNotebookMarkdown(source).blocks) {
      switch (block.type) {
        case 'paragraph': text(inlineText(block.children, value), 10.5, { color }); break
        case 'heading': {
          const heading = inlineText(block.children, value)
          if (options.sectionLevel != null && block.level === options.sectionLevel && (y > M || items.length)) newPage()
          text(heading, [18, 15, 13, 11.5][Math.min(3, block.level - 1)], { bold: true, color, gap: 4 })
          options.onHeading?.(heading, block.level, pages.length)
          break
        }
        case 'code': text(block.text, 9, { color }); break
        case 'list': text(block.items.map((item, i) => `${block.ordered ? `${i + 1}.` : '•'} ${inlineText(item, value)}`).join('\n'), 10.5, { color }); break
        case 'table': table([
          block.header.map((cell) => ({ text: inlineText(cell, value), kind: 'text' as const })),
          ...block.rows.map((row) => row.map((cell) => ({ text: inlineText(cell, value), kind: 'text' as const }))),
        ], true, ''); break
      }
    }
  }

  if (!options.noHeader) text(snapshot.title, 22, { bold: true, gap: 2 })
  if (!options.noHeader) text(`${snapshot.workbook ? `${snapshot.workbook} · ` : ''}Values as of ${snapshot.date.toISOString().replace('T', ' ').slice(0, 16)} UTC`, 8.5, { color: '#646a73', gap: 14 })
  for (const { block, result, image } of snapshot.blocks) {
    switch (block.type) {
      case 'text': markdown(block.text, result); break
      case 'callout': {
        const start = y
        const page = pages.length
        markdown(block.text, result)
        if (pages.length === page) items.splice(0, 0, { t: 'rect', x: M - 8, y: start - 4, w: 3, h: y - start, fill: block.tone === 'warning' ? '#b7791f' : '#3370ff' })
        break
      }
      case 'divider':
        room(14)
        items.push({ t: 'line', x1: M, y1: y + 6, x2: W - M, y2: y + 6, color: '#d0d4da', width: 0.75 })
        y += 16
        break
      case 'formula': {
        const value = result?.kind === 'value' ? result.value : null
        text((block.label || block.formula).toUpperCase(), 8.5, { color: '#646a73', gap: 1 })
        text(value?.text ?? '', 20, { bold: true, color: value?.kind === 'error' ? '#c02a2a' : undefined, gap: 10 })
        break
      }
      case 'range':
      case 'pivot':
      case 'query':
        if (result?.kind === 'table') {
          table(result.table.rows, result.table.header, titleOf(block) || result.table.source)
          if (result.table.totalRows > result.table.rows.length) text(`Showing ${result.table.rows.length} of ${result.table.totalRows} rows.`, 8, { color: '#646a73' })
        } else if (result?.kind === 'error') text(result.message, 9, { color: '#c02a2a' })
        break
      case 'chart': {
        const src = embeddableImage(image)
        if (!src) {
          if (result?.kind === 'error') text(result.message, 9, { color: '#c02a2a' })
          break
        }
        const height = Math.min(H - M * 2, inner * (block.height / 760))
        room(height)
        items.push({ t: 'image', x: M, y, w: inner, h: height, src })
        y += height + 10
        break
      }
    }
  }
  if (items.length || !pages.length) newPage()
  return pages
}
