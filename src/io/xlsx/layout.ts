import type { ExportContext, ImportContext } from './context'
import { child, fragment, insertOrdered, numAttr, WORKSHEET_ORDER } from './xml'

/**
 * Default column width and row height (<sheetFormatPr>).
 *
 * Excel's default column is 64 px and its default row 20 px; Univer's are 88 and
 * 24. Without carrying the defaults across, every column of an imported sheet is a
 * third wider than in Excel, and pictures and charts anchored to cells land in the
 * wrong place.
 */

const UNIVER_COLUMN_WIDTH = 88
const MAX_DIGIT_PX = 7

/** Excel's default width in pixels: base width in characters plus padding, rounded up to a multiple of 8. */
function excelDefaultColumnPx(baseColWidth: number): number {
  return Math.ceil((baseColWidth * MAX_DIGIT_PX + 5) / 8) * 8
}

export function importSheetFormat(ctx: ImportContext): void {
  for (const sheet of ctx.sheets) {
    const format = child(sheet.doc?.documentElement, 'sheetFormatPr')
    const defaultWidth = numAttr(format, 'defaultColWidth')
    const base = numAttr(format, 'baseColWidth') ?? 8
    sheet.data.defaultColumnWidth = defaultWidth !== null ? Math.round(defaultWidth * MAX_DIGIT_PX + 5) : excelDefaultColumnPx(base)
    const height = numAttr(format, 'defaultRowHeight') ?? 15
    sheet.data.defaultRowHeight = Math.round(height * 4 / 3)
  }
}

export function exportSheetFormat(ctx: ExportContext): void {
  for (const sheet of ctx.sheets) {
    const px = sheet.data.defaultColumnWidth ?? UNIVER_COLUMN_WIDTH
    // Excel's own default needs no attribute (and an explicit one would stop it following the font).
    if (px === excelDefaultColumnPx(8)) continue
    const root = sheet.doc.documentElement
    let format = child(root, 'sheetFormatPr')
    if (!format) {
      ;[format] = fragment(sheet.doc, '<sheetFormatPr defaultRowHeight="15"/>')
      insertOrdered(root, format, WORKSHEET_ORDER)
    }
    format.setAttribute('defaultColWidth', String(Math.round(((px - 5) / MAX_DIGIT_PX) * 100) / 100))
  }
}
