/**
 * Presentation output (PowerPoint, Word, the clipboard, board packs) works on one
 * neutral content model: a document of sections, each a title and blocks
 * (headings, paragraphs, lists, tables of displayed text, pictures). The sources
 * are a selection of cells (read with the print renderer's cell reader, so the
 * text is what the grid shows after number formats), a chart (a PNG) and a
 * notebook (one section per top-level heading).
 *
 * Everything here is pure: no DOM, no engine. Colours are kept only when they are
 * plain colour syntax (`safeCssColor`); writers escape every piece of text.
 */
import type { TableCell } from '../io/tables'
import type { BorderLine, PrintCellStyle } from '../print/layout'
import { safeCssColor } from '../security/css-color'
import type { ExportBlock, NotebookSnapshot } from '../notebook/export'
import { embeddableImage } from '../notebook/export'
import { type Inline, parseNotebookMarkdown } from '../notebook/markdown'
import type { CellView, TableView } from '../notebook/resolve'

export interface PBorder {
  /** Univer's border style number (1 thin, 7 double, 8 medium, 13 thick…). */
  style: number
  color: string
}

export interface PCell {
  text: string
  kind: 'number' | 'text' | 'boolean' | 'error' | 'empty'
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  /** Plain colour syntax only. */
  color?: string | null
  fill?: string | null
  font?: string
  /** Points. */
  size?: number
  align?: 'left' | 'center' | 'right'
  borders?: { top?: PBorder; bottom?: PBorder; left?: PBorder; right?: PBorder }
  colSpan?: number
  rowSpan?: number
  /** Covered by a merge that starts above or to the left. */
  covered?: boolean
}

export interface PTable {
  rows: PCell[][]
  /** Column widths in points. */
  widths: number[]
  /** The first row is a header (repeated when a table continues on another slide or page). */
  header: boolean
}

export interface PRun {
  text: string
  bold?: boolean
  italic?: boolean
  code?: boolean
  color?: string | null
}

export type PBlock =
  | { type: 'heading'; text: string; level: number }
  | { type: 'paragraph'; runs: PRun[]; tone?: 'info' | 'warning' }
  | { type: 'list'; ordered: boolean; items: PRun[][] }
  | { type: 'table'; table: PTable; caption?: string; note?: string }
  | { type: 'image'; png: Uint8Array; width: number; height: number; alt: string }
  | { type: 'metric'; label: string; value: string; error?: boolean }
  | { type: 'divider' }

export interface PSection {
  title: string
  blocks: PBlock[]
}

export interface PDocument {
  title: string
  subtitle?: string
  /** Company or workbook name, for covers and footers. */
  company?: string
  date: Date
  sections: PSection[]
}

// ------------------------------------------------------------------ small helpers

/** Plain colour syntax, else null. */
export const safeColor = (value: unknown): string | null => safeCssColor(value, null)

/** "#rgb", "#rrggbb", "rgb(…)" or a few names as "RRGGBB" for OOXML; null when it cannot be read or is transparent. */
export function hexColor(value: unknown): string | null {
  const text = safeColor(value)?.trim().toLowerCase()
  if (!text || text === 'transparent') return null
  let m = /^#([0-9a-f]{6})(?:[0-9a-f]{2})?$/.exec(text)
  if (m) return m[1].toUpperCase()
  m = /^#([0-9a-f])([0-9a-f])([0-9a-f])[0-9a-f]?$/.exec(text)
  if (m) return `${m[1]}${m[1]}${m[2]}${m[2]}${m[3]}${m[3]}`.toUpperCase()
  m = /^rgba?\(([^)]+)\)$/.exec(text)
  if (m) {
    const parts = m[1].split(/[,\s/]+/).filter(Boolean).slice(0, 4)
    if (parts.length >= 4 && Number.parseFloat(parts[3]) === 0) return null
    const channel = (p: string) => Math.max(0, Math.min(255, Math.round(p.endsWith('%') ? Number.parseFloat(p) * 2.55 : Number.parseFloat(p))))
    const [r, g, b] = parts.slice(0, 3).map(channel)
    if ([r, g, b].some((v) => !Number.isFinite(v))) return null
    return [r, g, b].map((v) => v.toString(16).padStart(2, '0')).join('').toUpperCase()
  }
  return NAMED_HEX[text] ?? null
}

const NAMED_HEX: Record<string, string> = {
  black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF', yellow: 'FFFF00', gray: '808080', grey: '808080',
  silver: 'C0C0C0', maroon: '800000', navy: '000080', orange: 'FFA500', purple: '800080', teal: '008080', olive: '808000',
  lime: '00FF00', aqua: '00FFFF', fuchsia: 'FF00FF', darkred: '8B0000', darkgreen: '006400', darkblue: '00008B', lightgray: 'D3D3D3', lightgrey: 'D3D3D3',
}

/** Bytes of a base64 PNG/JPEG data URL (charts, pictures); null for anything else. */
export function dataUrlBytes(src: string | null | undefined): Uint8Array | null {
  const ok = embeddableImage(src)
  if (!ok || !/^data:image\/png;base64,/i.test(ok)) return null
  const base64 = ok.slice(ok.indexOf(',') + 1)
  const binary = atob(base64)
  const bytes = new Uint8Array(binary.length)
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i)
  return bytes
}

/** Width and height of a PNG from its header (pixels); null when the bytes are not a PNG. */
export function pngSize(bytes: Uint8Array): { width: number; height: number } | null {
  if (bytes.length < 24 || bytes[0] !== 0x89 || bytes[1] !== 0x50 || bytes[2] !== 0x4e || bytes[3] !== 0x47) return null
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  return { width: view.getUint32(16), height: view.getUint32(20) }
}

// ------------------------------------------------------------------ from the grid

function border(line: BorderLine | undefined): PBorder | undefined {
  if (!line || !line.style) return undefined
  return { style: line.style, color: safeColor(line.color) ?? '#000000' }
}

function cellFromStyle(text: string, kind: PCell['kind'], style: PrintCellStyle | null | undefined): PCell {
  const out: PCell = { text, kind }
  if (!style) return out
  out.font = style.font.family
  out.size = style.font.size
  if (style.font.bold) out.bold = true
  if (style.font.italic) out.italic = true
  if (style.font.underline) out.underline = true
  if (style.font.strike) out.strike = true
  const color = safeColor(style.color)
  if (color && color.toLowerCase() !== '#000000') out.color = color
  const fill = safeColor(style.fill)
  if (fill) out.fill = fill
  if (style.hAlign) out.align = style.hAlign
  const borders = { top: border(style.borders.top), bottom: border(style.borders.bottom), left: border(style.borders.left), right: border(style.borders.right) }
  if (borders.top || borders.bottom || borders.left || borders.right) out.borders = borders
  return out
}

/**
 * Cells read from the grid (`src/io/tables-live.ts` `readTable`) as a table, with
 * column widths in points. The first row counts as a header when it is all text.
 */
export function tableFromCells(rows: Array<Array<TableCell | null>>, widths: number[]): PTable {
  const width = Math.max(0, ...rows.map((row) => row.length), widths.length)
  const out: PCell[][] = rows.map((row) => Array.from({ length: width }, (_v, c) => {
    const cell = row[c]
    if (!cell) return { text: '', kind: 'empty' as const }
    if (cell.covered) return { text: '', kind: 'empty' as const, covered: true }
    const p = cellFromStyle(cell.text, cell.text ? cell.kind : 'empty', cell.style)
    if ((cell.colSpan ?? 1) > 1) p.colSpan = cell.colSpan
    if ((cell.rowSpan ?? 1) > 1) p.rowSpan = cell.rowSpan
    return p
  }))
  const first = out[0] ?? []
  const header = out.length > 1 && first.some((cell) => cell.text) && first.every((cell) => cell.kind !== 'number')
  return { rows: out, widths: Array.from({ length: width }, (_v, c) => Math.max(12, widths[c] ?? 64)), header }
}

/** Rough width of text in points (for columns of notebook tables, which have no sheet widths). */
export function textWidth(text: string, size = 10): number {
  return Math.max(...String(text).split('\n').map((line) => line.length), 1) * size * 0.55
}

function tableFromView(view: TableView): PTable {
  const rows: PCell[][] = view.rows.map((row) => row.map((cell: CellView) => {
    const p: PCell = { text: cell.text, kind: cell.kind }
    if (cell.bold) p.bold = true
    if (cell.italic) p.italic = true
    const color = safeColor(cell.color)
    if (color) p.color = color
    const fill = safeColor(cell.fill)
    if (fill) p.fill = fill
    if (cell.align) p.align = cell.align
    return p
  }))
  const columns = Math.max(1, view.columns, ...rows.map((r) => r.length))
  const widths = Array.from({ length: columns }, (_v, c) => Math.min(220, Math.max(40, ...rows.map((row) => textWidth(row[c]?.text ?? '') + 10))))
  if (view.header) for (const cell of rows[0] ?? []) cell.bold = true
  return { rows: rows.map((row) => Array.from({ length: columns }, (_v, c) => row[c] ?? { text: '', kind: 'empty' })), widths, header: view.header }
}

// ------------------------------------------------------------------ from a notebook

function runsOf(nodes: Inline[], value: (index: number) => { text: string; error: boolean }, mark: Omit<PRun, 'text'> = {}): PRun[] {
  const out: PRun[] = []
  for (const node of nodes) {
    switch (node.type) {
      case 'text': out.push({ ...mark, text: node.text }); break
      case 'code': out.push({ ...mark, text: node.text, code: true }); break
      case 'strong': out.push(...runsOf(node.children, value, { ...mark, bold: true })); break
      case 'em': out.push(...runsOf(node.children, value, { ...mark, italic: true })); break
      case 'link': out.push(...runsOf(node.children, value, mark)); break
      case 'ref': {
        const shown = value(node.index)
        out.push({ ...mark, text: shown.text, bold: true, ...(shown.error ? { color: '#C02A2A' } : {}) })
        break
      }
      case 'image': if (node.alt) out.push({ ...mark, text: `[${node.alt}]` }); break
    }
  }
  return out
}

export const runsText = (runs: PRun[]): string => runs.map((run) => run.text).join('')

/** A notebook block as presentation blocks (a text block may hold several headings and paragraphs). */
function blocksOf(item: ExportBlock): PBlock[] {
  const { block, result, image } = item
  const values = (index: number) => {
    const shown = result?.kind === 'text' ? result.values[index] : undefined
    return { text: shown?.text ?? '', error: shown?.kind === 'error' }
  }
  switch (block.type) {
    case 'text':
    case 'callout': {
      const out: PBlock[] = []
      for (const md of parseNotebookMarkdown(block.text).blocks) {
        switch (md.type) {
          case 'heading': out.push({ type: 'heading', text: runsText(runsOf(md.children, values)), level: md.level }); break
          case 'paragraph': out.push({ type: 'paragraph', runs: runsOf(md.children, values), ...(block.type === 'callout' ? { tone: block.tone } : {}) }); break
          case 'code': out.push({ type: 'paragraph', runs: [{ text: md.text, code: true }] }); break
          case 'list': out.push({ type: 'list', ordered: md.ordered, items: md.items.map((it) => runsOf(it, values)) }); break
          case 'table': {
            const header = md.header.map((cell) => ({ text: runsText(runsOf(cell, values)), kind: 'text' as const, bold: true }))
            const rows = md.rows.map((row) => row.map((cell) => ({ text: runsText(runsOf(cell, values)), kind: 'text' as const })))
            const all = [header, ...rows]
            const widths = header.map((_h, c) => Math.min(220, Math.max(40, ...all.map((r) => textWidth(r[c]?.text ?? '') + 10))))
            out.push({ type: 'table', table: { rows: all.map((r) => header.map((_h, c) => r[c] ?? { text: '', kind: 'empty' })), widths, header: true } })
            break
          }
        }
      }
      return out
    }
    case 'divider': return [{ type: 'divider' }]
    case 'formula': {
      const value = result?.kind === 'value' ? result.value : null
      return [{ type: 'metric', label: block.label || block.formula, value: value?.text ?? '', error: value?.kind === 'error' }]
    }
    case 'range':
    case 'pivot':
    case 'query': {
      if (result?.kind === 'table') {
        const shown = result.table.rows.length
        const note = result.table.totalRows > shown ? `Showing ${shown} of ${result.table.totalRows} rows.` : undefined
        return [{ type: 'table', table: tableFromView(result.table), caption: block.title || result.table.source, ...(note ? { note } : {}) }]
      }
      return result?.kind === 'error' ? [{ type: 'paragraph', runs: [{ text: result.message, color: '#C02A2A' }] }] : []
    }
    case 'chart': {
      const png = dataUrlBytes(image)
      const title = block.title || (result?.kind === 'chart' ? result.spec.title ?? '' : '')
      if (!png) return result?.kind === 'error' ? [{ type: 'paragraph', runs: [{ text: result.message, color: '#C02A2A' }] }] : []
      const size = pngSize(png)
      // Charts are drawn at 2x; points are CSS pixels × 0.75.
      const width = size ? size.width / 2 * 0.75 : 570
      const height = size ? size.height / 2 * 0.75 : 240
      return [{ type: 'image', png, width, height, alt: title ? `Chart: ${title}` : 'Chart' }]
    }
  }
}

/**
 * A notebook as a document: one section per top-level heading (the smallest heading
 * level the notebook uses). The heading becomes the section title and is not repeated
 * in its blocks. Content before the first heading is a section named after the notebook.
 */
export function notebookDocument(snapshot: NotebookSnapshot, extra: { subtitle?: string; company?: string } = {}): PDocument {
  const blocks = snapshot.blocks.flatMap(blocksOf)
  const levels = blocks.filter((b): b is Extract<PBlock, { type: 'heading' }> => b.type === 'heading').map((b) => b.level)
  const top = levels.length ? Math.min(...levels) : null
  const sections: PSection[] = []
  let current: PSection = { title: snapshot.title, blocks: [] }
  for (const block of blocks) {
    if (block.type === 'heading' && block.level === top) {
      if (current.blocks.length || sections.length) sections.push(current)
      current = { title: block.text || 'Untitled section', blocks: [] }
      continue
    }
    current.blocks.push(block)
  }
  if (current.blocks.length || !sections.length) sections.push(current)
  // An empty leading section (the notebook began with a heading) is dropped above; one with only dividers is too.
  const kept = sections.filter((section, i) => i > 0 || section.blocks.some((b) => b.type !== 'divider') || sections.length === 1)
  return { title: snapshot.title, subtitle: extra.subtitle, company: extra.company ?? snapshot.workbook, date: snapshot.date, sections: kept }
}
