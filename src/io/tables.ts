/**
 * Cells as Markdown and HTML tables, and Markdown tables back into cells.
 *
 * Pure text building: the cells arrive already read from the grid (`tables-live.ts`
 * reads them with the print renderer's cell reader, so the text is what the grid
 * shows after number formats, and the styles are the composed cell styles).
 */
import type { PrintCellStyle } from '../print/layout'

export interface TableCell {
  /** Text as displayed. */
  text: string
  kind: 'number' | 'text' | 'boolean' | 'error'
  style?: PrintCellStyle | null
  colSpan?: number
  rowSpan?: number
  /** Covered by a merge that starts elsewhere. */
  covered?: boolean
}

export interface SheetTable {
  name: string
  rows: Array<Array<TableCell | null>>
}

// ------------------------------------------------------------------ Markdown

/** Escapes a cell for a GitHub-flavoured Markdown table: pipes, backslashes, line breaks. */
export function escapeMarkdownCell(text: string): string {
  return text.replace(/\\/g, '\\\\').replace(/\|/g, '\\|').replace(/\r?\n/g, '<br>').trim()
}

function isNumericColumn(rows: Array<Array<TableCell | null>>, column: number): boolean {
  let numbers = 0
  let others = 0
  for (const row of rows.slice(1)) {
    const cell = row[column]
    if (!cell || cell.covered || !cell.text) continue
    if (cell.kind === 'number') numbers++
    else others++
  }
  return numbers > 0 && numbers >= others
}

/** One table in GitHub-flavoured Markdown. The first row is the header; number columns are right-aligned. */
export function tableToMarkdown(rows: Array<Array<TableCell | null>>): string {
  const width = rows.reduce((max, row) => Math.max(max, row.length), 0)
  if (!rows.length || !width) return ''
  const text = (cell: TableCell | null | undefined) => (cell && !cell.covered ? escapeMarkdownCell(cell.text) : '')
  const line = (cells: string[]) => `| ${cells.join(' | ')} |`
  const header = Array.from({ length: width }, (_, c) => text(rows[0][c]))
  const align = Array.from({ length: width }, (_, c) => {
    const explicit = rows.slice(1).find((row) => row[c]?.style?.hAlign)?.[c]?.style?.hAlign
    if (explicit === 'center') return ':---:'
    if (explicit === 'right' || (!explicit && isNumericColumn(rows, c))) return '---:'
    return '---'
  })
  const body = rows.slice(1).map((row) => line(Array.from({ length: width }, (_, c) => text(row[c]))))
  return [line(header), line(align), ...body].join('\n')
}

export function sheetsToMarkdown(tables: SheetTable[]): string {
  if (tables.length === 1) return `${tableToMarkdown(tables[0].rows)}\n`
  return `${tables.map((table) => `## ${table.name.replace(/[\r\n]+/g, ' ')}\n\n${tableToMarkdown(table.rows) || '_(empty)_'}`).join('\n\n')}\n`
}

/** Splits a Markdown table row on unescaped pipes. */
function splitRow(line: string): string[] {
  let body = line.trim()
  if (body.startsWith('|')) body = body.slice(1)
  if (body.endsWith('|') && !body.endsWith('\\|')) body = body.slice(0, -1)
  const cells: string[] = []
  let current = ''
  for (let i = 0; i < body.length; i++) {
    const ch = body[i]
    if (ch === '\\' && i + 1 < body.length) {
      current += body[i + 1] === '|' ? '|' : body[i + 1] === '\\' ? '\\' : ch + body[i + 1]
      i++
    } else if (ch === '|') {
      cells.push(current)
      current = ''
    } else current += ch
  }
  cells.push(current)
  return cells.map((cell) => cell.trim().replace(/<br\s*\/?>/gi, '\n'))
}

const SEPARATOR = /^\s*\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)*\|?\s*$/

/**
 * Cells of the first Markdown table in `text` (header row first), or null when the
 * text is not a Markdown table: a header line, a separator line of dashes, and rows.
 */
export function parseMarkdownTable(text: string): string[][] | null {
  const lines = text.replace(/\r\n?/g, '\n').split('\n').map((line) => line.trimEnd())
  const start = lines.findIndex((line, i) => line.includes('|') && SEPARATOR.test(lines[i + 1] ?? '') && (lines[i + 1] ?? '').includes('-'))
  if (start < 0) return null
  // Text around the table (a heading, a sentence) is fine; lines inside it must be rows.
  if (lines.slice(0, start).some((line) => line.trim() && line.includes('|'))) return null
  const header = splitRow(lines[start])
  const separator = splitRow(lines[start + 1])
  if (separator.length !== header.length && !(lines[start + 1].includes('|'))) return null
  const rows = [header]
  for (let i = start + 2; i < lines.length; i++) {
    const line = lines[i]
    if (!line.trim()) break
    if (!line.includes('|')) break
    rows.push(splitRow(line))
  }
  const width = Math.max(...rows.map((row) => row.length))
  return rows.map((row) => [...row, ...new Array(width - row.length).fill('')])
}

// ---------------------------------------------------------------------- HTML

export function escapeHtml(text: string): string {
  return text.replace(/[&<>"']/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[ch]!)
}

function cssFontFamily(family: string): string {
  const name = family.replace(/["\\]/g, '').trim() || 'Arial'
  return /^[\w -]+$/.test(name) ? `${name}, sans-serif` : `'${name}', sans-serif`
}

function borderCss(line: { style: number; color: string } | undefined): string | null {
  if (!line) return null
  const width = line.style === 8 || line.style === 9 || line.style === 10 || line.style === 11 ? 2 : line.style === 13 ? 3 : 1
  const kind = line.style === 7 ? 'double' : line.style === 3 || line.style === 2 ? 'dotted' : line.style === 4 || line.style === 9 ? 'dashed' : 'solid'
  return `${line.style === 7 ? 3 : width}px ${kind} ${line.color}`
}

/** Inline CSS for one cell, close to how the grid draws it. */
export function cellCss(cell: TableCell): string {
  const s = cell.style
  const rules: string[] = []
  const align = s?.hAlign ?? (cell.kind === 'number' ? 'right' : cell.kind === 'boolean' || cell.kind === 'error' ? 'center' : null)
  if (s) {
    if (s.font.family && s.font.family !== 'Arial') rules.push(`font-family:${cssFontFamily(s.font.family)}`)
    if (s.font.size && s.font.size !== 11) rules.push(`font-size:${s.font.size}pt`)
    if (s.font.bold) rules.push('font-weight:bold')
    if (s.font.italic) rules.push('font-style:italic')
    const decorations = [s.font.underline ? 'underline' : '', s.font.strike ? 'line-through' : ''].filter(Boolean).join(' ')
    if (decorations) rules.push(`text-decoration:${decorations}`)
    if (s.color && s.color.toLowerCase() !== '#000000') rules.push(`color:${s.color}`)
    if (s.fill) rules.push(`background:${s.fill}`)
    const sides: Array<[string, keyof PrintCellStyle['borders']]> = [['top', 'top'], ['right', 'right'], ['bottom', 'bottom'], ['left', 'left']]
    for (const [css, key] of sides) {
      const value = borderCss(s.borders[key])
      if (value) rules.push(`border-${css}:${value}`)
    }
    if (s.vAlign !== 'bottom') rules.push(`vertical-align:${s.vAlign}`)
    if (s.wrap) rules.push('white-space:pre-wrap')
  }
  if (align && align !== 'left') rules.push(`text-align:${align}`)
  return rules.join(';')
}

/** One `<table>` with basic inline styles (fonts, colours, fills, borders, alignment, merges). */
export function tableToHtml(rows: Array<Array<TableCell | null>>): string {
  const width = rows.reduce((max, row) => Math.max(max, row.length), 0)
  const body = rows.map((row) => {
    const cells: string[] = []
    for (let c = 0; c < width; c++) {
      const cell = row[c]
      if (cell?.covered) continue
      if (!cell) {
        cells.push('<td></td>')
        continue
      }
      const attrs: string[] = []
      if ((cell.colSpan ?? 1) > 1) attrs.push(`colspan="${cell.colSpan}"`)
      if ((cell.rowSpan ?? 1) > 1) attrs.push(`rowspan="${cell.rowSpan}"`)
      const css = cellCss(cell)
      if (css) attrs.push(`style="${escapeHtml(css)}"`)
      const content = escapeHtml(cell.text).replace(/\r?\n/g, '<br>')
      cells.push(`<td${attrs.length ? ` ${attrs.join(' ')}` : ''}>${content}</td>`)
    }
    return `<tr>${cells.join('')}</tr>`
  })
  return `<table style="border-collapse:collapse;font-family:Arial, sans-serif;font-size:11pt">\n${body.join('\n')}\n</table>`
}

/** A standalone HTML page with every sheet as a table under its name. */
export function sheetsToHtmlDocument(tables: SheetTable[], title: string): string {
  const sections = tables.map((table) => `${tables.length > 1 ? `<h2>${escapeHtml(table.name)}</h2>\n` : ''}${tableToHtml(table.rows)}`)
  return `<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>${escapeHtml(title)}</title>
<style>
body{margin:24px;color:#000;background:#fff;font-family:Arial, sans-serif}
h2{font-size:14pt;margin:24px 0 8px}
table{margin-bottom:16px}
td{padding:2px 6px;border:1px solid #e0e0e0;white-space:pre}
</style>
</head>
<body>
${sections.join('\n')}
</body>
</html>
`
}
