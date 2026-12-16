/**
 * Copy for PowerPoint/Word: the clipboard flavours of a table of displayed cells.
 *
 * - `text/html`: a clean table PowerPoint and Word paste as a native table:
 *   inline styles only (no classes, no <style>, no scripts), every piece of text
 *   escaped, colours only as plain colour syntax (`safeCssColor`), font names only
 *   name characters, number formats already applied (the text the grid shows),
 *   borders per side, merged cells as colspan/rowspan, widths in points;
 * - `text/plain`: tab-separated values (what a plain-text paste gets).
 *
 * Pure string building (tests check the escaping); the browser glue that writes
 * the clipboard and draws the picture is in `runtime.ts`.
 */
import { cssFontFamily, escapeHtml } from '../print/html'
import { safeCssColor } from '../security/css-color'
import type { PBorder, PCell, PTable } from './model'

const n = (value: number) => (Number.isFinite(value) ? Math.round(value * 100) / 100 : 0)

function borderCss(line: PBorder | undefined): string | null {
  if (!line) return null
  const s = line.style
  const width = s === 2 ? 0.5 : s === 13 ? 2.25 : s === 7 ? 2.25 : s >= 8 && s <= 11 ? 1.5 : 0.75
  const kind = s === 7 ? 'double' : s === 3 ? 'dotted' : s === 4 || s === 9 || s === 5 || s === 6 || s === 10 || s === 11 || s === 12 ? 'dashed' : 'solid'
  return `${width}pt ${kind} ${safeCssColor(line.color, '#000000')}`
}

const align = (cell: PCell) => cell.align ?? (cell.kind === 'number' ? 'right' : cell.kind === 'boolean' || cell.kind === 'error' ? 'center' : 'left')

/** Inline CSS for one cell (every value already safe for a double-quoted attribute after `escapeHtml`). */
export function officeCellCss(cell: PCell, width: number): string {
  const rules = [
    `width:${n(width)}pt`,
    'padding:1.5pt 4pt',
    'vertical-align:middle',
    `font-family:${cssFontFamily(cell.font || 'Calibri').replace(/"/g, "'")}`,
    `font-size:${n(cell.size ?? 11)}pt`,
    `text-align:${align(cell)}`,
    `color:${safeCssColor(cell.color, '#000000')}`,
    'white-space:nowrap',
  ]
  if (cell.bold) rules.push('font-weight:bold')
  if (cell.italic) rules.push('font-style:italic')
  const decorations = [cell.underline ? 'underline' : '', cell.strike ? 'line-through' : ''].filter(Boolean).join(' ')
  if (decorations) rules.push(`text-decoration:${decorations}`)
  const fill = safeCssColor(cell.fill, null)
  if (fill) rules.push(`background:${fill}`)
  const b = cell.borders ?? {}
  for (const [side, line] of [['top', b.top], ['right', b.right], ['bottom', b.bottom], ['left', b.left]] as const) {
    const css = borderCss(line)
    rules.push(`border-${side}:${css ?? 'none'}`)
  }
  return rules.join(';')
}

/** The table as HTML for Office's paste: one <table>, inline styles, escaped text. */
export function officeTableHtml(table: PTable): string {
  const columns = table.widths.length
  const covered = new Set<string>()
  table.rows.forEach((row, r) => row.forEach((cell, c) => {
    const cs = Math.min(cell.colSpan ?? 1, columns - c)
    const rs = Math.min(cell.rowSpan ?? 1, table.rows.length - r)
    for (let i = 0; i < rs; i++) for (let j = 0; j < cs; j++) if (i || j) covered.add(`${r + i}:${c + j}`)
  }))
  const total = table.widths.reduce((a, b) => a + b, 0)
  const body = table.rows.map((row, r) => {
    const cells: string[] = []
    for (let c = 0; c < columns; c++) {
      if (covered.has(`${r}:${c}`)) continue
      const cell = row[c] ?? { text: '', kind: 'empty' as const }
      const cs = Math.min(cell.colSpan ?? 1, columns - c)
      const rs = Math.min(cell.rowSpan ?? 1, table.rows.length - r)
      const width = table.widths.slice(c, c + cs).reduce((a, b) => a + b, 0)
      const spans = `${cs > 1 ? ` colspan="${cs}"` : ''}${rs > 1 ? ` rowspan="${rs}"` : ''}`
      const text = escapeHtml(cell.covered ? '' : cell.text).replace(/\r?\n/g, '<br>')
      cells.push(`<td${spans} style="${escapeHtml(officeCellCss(cell, width))}">${text || '&nbsp;'}</td>`)
    }
    return `<tr>${cells.join('')}</tr>`
  }).join('\n')
  const cols = table.widths.map((w) => `<col style="width:${n(w)}pt">`).join('')
  return `<meta charset="utf-8"><table cellspacing="0" cellpadding="0" style="border-collapse:collapse;width:${n(total)}pt">${cols}\n${body}\n</table>`
}

/** Tab-separated text: covered merge cells empty, tabs and line breaks inside cells turned into spaces. */
export function tableTsv(table: PTable): string {
  return table.rows.map((row) => row.map((cell) => (cell.covered ? '' : cell.text.replace(/[\t\r\n]+/g, ' '))).join('\t')).join('\n')
}

/** Whether this browser can put several flavours (and a picture) on the clipboard at once. */
export function clipboardSupport(): { rich: boolean; png: boolean } {
  const g = globalThis as unknown as { ClipboardItem?: { supports?: (type: string) => boolean }; navigator?: Navigator }
  const rich = typeof g.ClipboardItem === 'function' && typeof g.navigator?.clipboard?.write === 'function'
  const png = rich && (typeof g.ClipboardItem?.supports !== 'function' || g.ClipboardItem.supports('image/png'))
  return { rich, png }
}
