/**
 * One cell as it prints: the text Univer displays (after number formats), the
 * composed style (cell, row, column and sheet defaults, with conditional
 * formatting applied), and any conditional-format data bar or icon.
 *
 * Reading goes through `worksheet.getCell`, which runs Univer's cell
 * interceptors: that is where number formats turn 0.2 into "20%" and where
 * conditional formatting adds its fill, bar or icon.
 */
import type { ICellData, IStyleData, Worksheet } from '@univerjs/presets'
import { iconMap } from '@univerjs/sheets-conditional-formatting'
import type { PrintCell, PrintCellStyle } from './layout'
import { safeCssColor } from '../security/css-color'
import { TERMINAL_DOWN, TERMINAL_UP } from '../workbook/terminal-numbers'

const ERRORS = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A', '#GETTING_DATA', '#SPILL!', '#CALC!', '#FIELD!', '#BLOCKED!', '#CONNECT!', '#BUSY!', '#UNKNOWN!'])

const DEFAULT_FONT = 'Arial'
const DEFAULT_SIZE = 11

interface InterceptedCell extends ICellData {
  dataBar?: { color: string; startPoint: number; value: number; isGradient?: boolean }
  iconSet?: { iconType: string; iconId: string | number }
  fontRenderExtension?: { isSkip?: boolean }
  interceptorStyle?: IStyleData | null
}

/** The Terminal theme's green and red numbers are for the screen's black sheet; on paper a cell has its own colour. */
function onPaper(cell: InterceptedCell | null | undefined): InterceptedCell | null | undefined {
  const rgb = cell?.interceptorStyle?.cl?.rgb
  if (rgb !== TERMINAL_UP && rgb !== TERMINAL_DOWN) return cell
  const { cl: _screen, ...interceptorStyle } = cell!.interceptorStyle!
  return { ...cell, interceptorStyle }
}

/** A style colour as plain colour syntax (src/security/css-color.ts); anything else counts as no colour. */
function colorOf(value: unknown): string | null {
  return safeCssColor((value as { rgb?: unknown } | null | undefined)?.rgb, null)
}

/** Number shown the way Excel's General format shows it: up to 11 significant digits, no float noise. */
export function generalNumber(value: number): string {
  if (!Number.isFinite(value)) return String(value)
  if (Number.isInteger(value) && Math.abs(value) < 1e11) return String(value)
  const abs = Math.abs(value)
  if (abs !== 0 && (abs >= 1e11 || abs < 1e-9)) return value.toExponential(5).replace(/\.?0+e/, 'E').replace('e', 'E').replace(/E\+?(-?)(\d)$/, 'E$10$2')
  return String(Number(value.toPrecision(10)))
}

function plainRichText(cell: ICellData): string | null {
  const stream = cell.p?.body?.dataStream
  if (!stream) return null
  // Univer ends a document with "\r\n" and separates paragraphs with "\r".
  return stream.replace(/\r\n$/, '').replace(/\r\n?/g, '\n')
}

export function styleOf(style: IStyleData): PrintCellStyle {
  const bd = style.bd ?? {}
  const side = (b: unknown) => {
    const line = b as { s?: number; cl?: { rgb?: string } } | null | undefined
    return line && line.s ? { style: line.s, color: colorOf(line.cl) ?? '#000000' } : undefined
  }
  const ht = style.ht
  const vt = style.vt
  return {
    font: {
      family: style.ff || DEFAULT_FONT,
      size: style.fs || DEFAULT_SIZE,
      bold: style.bl === 1,
      italic: style.it === 1,
      underline: style.ul?.s === 1,
      strike: style.st?.s === 1,
    },
    color: colorOf(style.cl) ?? '#000000',
    fill: colorOf(style.bg),
    hAlign: ht === 1 ? 'left' : ht === 2 ? 'center' : ht === 3 ? 'right' : ht === 4 || ht === 5 || ht === 6 ? 'left' : null,
    vAlign: vt === 1 ? 'top' : vt === 2 ? 'middle' : 'bottom',
    wrap: style.tb === 3,
    indent: 0,
    borders: { top: side(bd.t), bottom: side(bd.b), left: side(bd.l), right: side(bd.r) },
  }
}

export function readCell(worksheet: Worksheet, row: number, column: number): PrintCell | null {
  const cell = onPaper(worksheet.getCell(row, column) as InterceptedCell | null | undefined)
  const style = worksheet.getComposedCellStyleByCellData(row, column, cell ?? null)
  const hasStyle = !!(style && (style.bg || style.bd))
  let text = ''
  let kind: PrintCell['kind'] = 'text'
  if (cell) {
    const rich = plainRichText(cell)
    const v = cell.v
    if (rich !== null) text = rich
    else if (v === null || v === undefined) text = ''
    else if (cell.t === 3 || typeof v === 'boolean') {
      text = typeof v === 'string' ? v.toUpperCase() : v ? 'TRUE' : 'FALSE'
      kind = 'boolean'
    } else if (typeof v === 'number') {
      text = generalNumber(v)
      kind = 'number'
    } else {
      text = String(v)
      if (cell.t === 2) kind = 'number'
      else if (ERRORS.has(text)) kind = 'error'
    }
  }
  if (!text && !hasStyle && !cell?.dataBar && !cell?.iconSet) return null
  const out: PrintCell = { text, kind, style: styleOf(style ?? {}) }
  if (cell?.dataBar) out.dataBar = { color: safeCssColor(cell.dataBar.color, '#638ec6'), startPoint: cell.dataBar.startPoint, value: cell.dataBar.value, gradient: !!cell.dataBar.isGradient }
  if (cell?.iconSet) {
    const list = (iconMap as Record<string, string[]>)[cell.iconSet.iconType]
    const icon = list?.[Number(cell.iconSet.iconId)]
    if (icon) out.icon = icon
  }
  if (cell?.fontRenderExtension?.isSkip) out.hideText = true
  return out
}
