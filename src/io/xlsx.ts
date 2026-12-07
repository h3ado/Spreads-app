import type { ICellData, IStyleData, IWorkbookData, IWorksheetData } from '@univerjs/presets'
import ExcelJS from 'exceljs'
import { parseRange, rangeName } from './a1'

/**
 * Excel (.xlsx) import and export.
 *
 * Round-trips: values, formulas (with Excel's last-calculated result), fonts,
 * fills, borders, alignment, number formats, merged cells, column widths,
 * row heights, hidden rows/columns/sheets, frozen panes, tab colours.
 * Not yet carried over: charts, pivot tables, images, comments, conditional
 * formatting, data validation.
 */

// ---------------------------------------------------------------------------
// Shared conversion tables
// ---------------------------------------------------------------------------

const H_ALIGN_IN: Record<string, number> = { left: 1, center: 2, right: 3, justify: 4, distributed: 6 }
const H_ALIGN_OUT: Record<number, ExcelJS.Alignment['horizontal']> = { 1: 'left', 2: 'center', 3: 'right', 4: 'justify', 5: 'justify', 6: 'distributed' }
const V_ALIGN_IN: Record<string, number> = { top: 1, middle: 2, bottom: 3 }
const V_ALIGN_OUT: Record<number, ExcelJS.Alignment['vertical']> = { 1: 'top', 2: 'middle', 3: 'bottom' }

const BORDER_IN: Record<string, number> = {
  thin: 1, hair: 2, dotted: 3, dashed: 4, dashDot: 5, dashDotDot: 6, double: 7,
  medium: 8, mediumDashed: 9, mediumDashDot: 10, mediumDashDotDot: 11, slantDashDot: 12, thick: 13,
}
const BORDER_OUT: Record<number, ExcelJS.BorderStyle> = Object.fromEntries(
  Object.entries(BORDER_IN).map(([name, id]) => [id, name as ExcelJS.BorderStyle]),
)
const BORDER_SIDES = [['t', 'top'], ['b', 'bottom'], ['l', 'left'], ['r', 'right']] as const

/** Default Office theme palette, used when a file colours by theme slot instead of RGB. */
const THEME_COLORS = ['FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31', 'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72']

const EXCEL_DEFAULT_FONTS = new Set(['Calibri', 'Aptos Narrow'])

const PX_PER_CHAR = 7
const COLUMN_PADDING_PX = 5
const PX_PER_POINT = 4 / 3
const DEFAULT_ROW_HEIGHT_PX = 24
const EXCEL_EPOCH_OFFSET_DAYS = 25569 // days between 1899-12-30 and 1970-01-01
const MS_PER_DAY = 86_400_000

/**
 * Functions newer than Excel 2007 are stored in files with a prefix.
 * Without it Excel shows #NAME? until the cell is re-entered.
 */
const XLFN_FUNCTIONS = new Set(
  `ACOT ACOTH AGGREGATE ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND
  BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV
  CHISQ.INV.RT CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P
  COVARIANCE.S CSC CSCH DAYS DECIMAL DROP ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT F.INV F.INV.RT
  F.TEST FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT FORECAST.ETS.SEASONALITY
  FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV GAMMALN.PRECISE GAUSS GROUPBY HSTACK
  HYPGEOM.DIST IFNA IFS IMAGE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISFORMULA ISO.CEILING ISOMITTED
  ISOWEEKNUM LAMBDA LET LOGNORM.DIST LOGNORM.INV MAKEARRAY MAP MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT NEGBINOM.DIST
  NETWORKDAYS.INTL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC
  PERCENTOF PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI PIVOTBY POISSON.DIST QUARTILE.EXC QUARTILE.INC RANDARRAY
  RANK.AVG RANK.EQ REDUCE REGEXEXTRACT REGEXREPLACE REGEXTEST RRI SCAN SEC SECH SEQUENCE SHEET SHEETS SKEW.P SORTBY
  STDEV.P STDEV.S SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT
  TOCOL TOROW TRIMRANGE UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P VAR.S VSTACK WEBSERVICE WEIBULL.DIST WORKDAY.INTL
  WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST`.split(/\s+/),
)
/** Dynamic-array functions that additionally carry the worksheet-function prefix. */
const XLWS_FUNCTIONS = new Set(['FILTER', 'SORT'])

/** Removes Excel's storage prefixes so formulas read the way they are typed. */
export function stripFormulaPrefixes(formula: string): string {
  return formula.replace(/_xlfn\.|_xlws\.|_xlpm\.|_xludf\./g, '')
}

/** Puts back the storage prefixes Excel expects on newer functions. Text inside quotes is left alone. */
export function addFormulaPrefixes(formula: string): string {
  return formula
    .split(/("(?:[^"]|"")*")/)
    .map((part, i) => {
      if (i % 2 === 1) return part
      return part.replace(/(^|[^A-Za-z0-9_.])([A-Za-z][A-Za-z0-9.]*)(?=\()/g, (match, before: string, name: string) => {
        const upper = name.toUpperCase()
        if (XLWS_FUNCTIONS.has(upper)) return `${before}_xlfn._xlws.${name}`
        if (XLFN_FUNCTIONS.has(upper)) return `${before}_xlfn.${name}`
        return match
      })
    })
    .join('')
}

// ---------------------------------------------------------------------------
// Colours and dates
// ---------------------------------------------------------------------------

type XlsxColor = Partial<ExcelJS.Color> & { tint?: number; indexed?: number }

function applyTint(hex: string, tint: number): string {
  const channel = (i: number) => {
    const c = Number.parseInt(hex.slice(i, i + 2), 16)
    const v = tint < 0 ? c * (1 + tint) : c + (255 - c) * tint
    return Math.round(Math.min(255, Math.max(0, v))).toString(16).padStart(2, '0')
  }
  return `${channel(0)}${channel(2)}${channel(4)}`.toUpperCase()
}

function colorIn(color: XlsxColor | undefined): string | undefined {
  if (!color) return undefined
  if (color.argb) return `#${color.argb.length === 8 ? color.argb.slice(2) : color.argb}`.toUpperCase()
  if (typeof color.theme === 'number' && THEME_COLORS[color.theme]) {
    return `#${color.tint ? applyTint(THEME_COLORS[color.theme], color.tint) : THEME_COLORS[color.theme]}`
  }
  return undefined
}

function colorOut(rgb: string | null | undefined | void): { argb: string } | undefined {
  if (!rgb) return undefined
  const short = /^#?([0-9a-f])([0-9a-f])([0-9a-f])$/i.exec(rgb)
  if (short) return { argb: `FF${short[1]}${short[1]}${short[2]}${short[2]}${short[3]}${short[3]}`.toUpperCase() }
  const hex = /^#?([0-9a-f]{6})$/i.exec(rgb)
  if (hex) return { argb: `FF${hex[1].toUpperCase()}` }
  const fn = /^rgba?\((\d+)[,\s]+(\d+)[,\s]+(\d+)/i.exec(rgb)
  if (fn) return { argb: `FF${[fn[1], fn[2], fn[3]].map((n) => Number(n).toString(16).padStart(2, '0')).join('')}`.toUpperCase() }
  return undefined
}

function dateToSerial(date: Date, date1904: boolean): number {
  const serial = date.getTime() / MS_PER_DAY + EXCEL_EPOCH_OFFSET_DAYS
  return date1904 ? serial - 1462 : serial
}

// ---------------------------------------------------------------------------
// Import: xlsx -> workbook data
// ---------------------------------------------------------------------------

function styleIn(cell: ExcelJS.Cell): IStyleData | null {
  const s: IStyleData = {}
  const font = cell.font
  if (font) {
    // Excel stamps its default font on every styled cell. Treat it as "no font chosen"
    // so those cells use this app's default instead of a font that may not be installed.
    const isDefaultFont = !font.name || EXCEL_DEFAULT_FONTS.has(font.name)
    if (!isDefaultFont) s.ff = font.name
    if (font.size && !(isDefaultFont && font.size === 11)) s.fs = font.size
    if (font.bold) s.bl = 1
    if (font.italic) s.it = 1
    if (font.underline && font.underline !== 'none') s.ul = { s: 1 }
    if (font.strike) s.st = { s: 1 }
    const rgb = colorIn(font.color)
    if (rgb && rgb !== '#000000') s.cl = { rgb }
  }
  const fill = cell.fill
  if (fill && fill.type === 'pattern' && fill.pattern === 'solid') {
    const rgb = colorIn(fill.fgColor)
    if (rgb) s.bg = { rgb }
  }
  const align = cell.alignment
  if (align) {
    if (align.horizontal && H_ALIGN_IN[align.horizontal]) s.ht = H_ALIGN_IN[align.horizontal]
    if (align.vertical && V_ALIGN_IN[align.vertical]) s.vt = V_ALIGN_IN[align.vertical]
    if (align.wrapText) s.tb = 3
    if (align.textRotation === 'vertical') s.tr = { a: 0, v: 1 }
    else if (typeof align.textRotation === 'number' && align.textRotation !== 0) s.tr = { a: align.textRotation }
  }
  if (cell.numFmt && cell.numFmt !== 'General') s.n = { pattern: cell.numFmt }
  const border = cell.border
  if (border) {
    const bd: NonNullable<IStyleData['bd']> = {}
    for (const [key, side] of BORDER_SIDES) {
      const edge = border[side]
      if (edge?.style && BORDER_IN[edge.style]) {
        bd[key] = { s: BORDER_IN[edge.style], cl: { rgb: colorIn(edge.color) ?? '#000000' } }
      }
    }
    if (Object.keys(bd).length) s.bd = bd
  }
  return Object.keys(s).length ? s : null
}

function plainText(value: unknown): string {
  if (value == null) return ''
  if (typeof value === 'object' && 'richText' in (value as object)) {
    return (value as ExcelJS.CellRichTextValue).richText.map((run) => run.text).join('')
  }
  return String(value)
}

function valueIn(value: ExcelJS.CellValue | undefined, date1904: boolean): Pick<ICellData, 'v' | 't'> {
  if (value === null || value === undefined) return {}
  if (typeof value === 'number') return { v: value, t: 2 }
  if (typeof value === 'string') return { v: value, t: 1 }
  if (typeof value === 'boolean') return { v: value ? 1 : 0, t: 3 }
  if (value instanceof Date) return { v: dateToSerial(value, date1904), t: 2 }
  if ('error' in value) return { v: String(value.error), t: 1 }
  if ('richText' in value) return { v: plainText(value), t: 1 }
  if ('hyperlink' in value) return { v: plainText(value.text), t: 1 }
  return {}
}

function cellIn(cell: ExcelJS.Cell, date1904: boolean): ICellData | null {
  const out: ICellData = {}
  if (cell.type === ExcelJS.ValueType.Formula) {
    const formula = cell.formula
    if (formula) out.f = `=${stripFormulaPrefixes(formula)}`
    // Keep Excel's last-calculated value so the sheet shows numbers before the first recalculation.
    Object.assign(out, valueIn(cell.result as ExcelJS.CellValue, date1904))
  } else if (cell.type !== ExcelJS.ValueType.Merge) {
    Object.assign(out, valueIn(cell.value, date1904))
  }
  return Object.keys(out).length ? out : null
}

export async function xlsxToWorkbook(bytes: Uint8Array, name: string): Promise<Partial<IWorkbookData>> {
  const source = new ExcelJS.Workbook()
  const copy = bytes.slice()
  await source.xlsx.load(copy.buffer)
  const date1904 = Boolean(source.properties?.date1904)

  const styles: Record<string, IStyleData> = {}
  const styleIds = new Map<string, string>()
  const internStyle = (style: IStyleData): string => {
    const key = JSON.stringify(style)
    let id = styleIds.get(key)
    if (!id) {
      id = `s${styleIds.size + 1}`
      styleIds.set(key, id)
      styles[id] = style
    }
    return id
  }

  const sheets: Record<string, Partial<IWorksheetData>> = {}
  const sheetOrder: string[] = []

  source.eachSheet((ws) => {
    const id = `sheet-${ws.id}`
    const cellData: Record<number, Record<number, ICellData>> = {}
    const rowData: Record<number, { h?: number; hd?: 0 | 1 }> = {}
    const columnData: Record<number, { w?: number; hd?: 0 | 1 }> = {}
    let lastRow = 0
    let lastColumn = 0

    ws.eachRow({ includeEmpty: true }, (row, rowNumber) => {
      const r = rowNumber - 1
      if (row.height) rowData[r] = { ...rowData[r], h: Math.round(row.height * PX_PER_POINT) }
      if (row.hidden) rowData[r] = { ...rowData[r], hd: 1 }
      row.eachCell({ includeEmpty: true }, (cell, columnNumber) => {
        const c = columnNumber - 1
        const data = cellIn(cell, date1904) ?? {}
        const style = styleIn(cell)
        if (style) data.s = internStyle(style)
        if (!Object.keys(data).length) return
        ;(cellData[r] ??= {})[c] = data
        lastRow = Math.max(lastRow, r)
        lastColumn = Math.max(lastColumn, c)
      })
    })

    // `ws.columns` also covers columns that have settings but no cells (e.g. a hidden empty column).
    ;(ws.columns ?? []).forEach((column, i) => {
      if (!column) return
      if (column.width) columnData[i] = { ...columnData[i], w: Math.round(column.width * PX_PER_CHAR + COLUMN_PADDING_PX) }
      if (column.hidden) columnData[i] = { ...columnData[i], hd: 1 }
    })

    const merges: string[] = (ws.model as unknown as { merges?: string[] }).merges ?? []
    const mergeData = merges.map(parseRange).filter((r) => r !== null)

    const view = ws.views?.[0]
    const frozenColumns = view?.state === 'frozen' ? view.xSplit ?? 0 : 0
    const frozenRows = view?.state === 'frozen' ? view.ySplit ?? 0 : 0

    const sheet: Partial<IWorksheetData> = {
      id,
      name: ws.name,
      cellData,
      rowData,
      columnData,
      mergeData,
      rowCount: Math.max(1000, lastRow + 200),
      columnCount: Math.max(26, lastColumn + 10),
      hidden: ws.state === 'visible' ? 0 : 1,
      showGridlines: view?.showGridLines === false ? 0 : 1,
      freeze: {
        xSplit: frozenColumns,
        ySplit: frozenRows,
        startRow: frozenRows > 0 ? frozenRows : -1,
        startColumn: frozenColumns > 0 ? frozenColumns : -1,
      },
    }
    const tabColor = colorIn(ws.properties?.tabColor)
    if (tabColor) sheet.tabColor = tabColor

    sheets[id] = sheet
    sheetOrder.push(id)
  })

  return { name, styles, sheets, sheetOrder }
}

// ---------------------------------------------------------------------------
// Export: workbook data -> xlsx
// ---------------------------------------------------------------------------

function styleOut(style: IStyleData): Partial<ExcelJS.Style> {
  const out: Partial<ExcelJS.Style> = {}
  const font: Partial<ExcelJS.Font> = {}
  if (style.ff) font.name = style.ff
  if (style.fs) font.size = style.fs
  if (style.bl) font.bold = true
  if (style.it) font.italic = true
  if (style.ul?.s) font.underline = true
  if (style.st?.s) font.strike = true
  const fontColor = colorOut(style.cl?.rgb)
  if (fontColor) font.color = fontColor
  if (Object.keys(font).length) out.font = font as ExcelJS.Font

  const fillColor = colorOut(style.bg?.rgb)
  if (fillColor) out.fill = { type: 'pattern', pattern: 'solid', fgColor: fillColor }

  const alignment: Partial<ExcelJS.Alignment> = {}
  if (style.ht && H_ALIGN_OUT[style.ht]) alignment.horizontal = H_ALIGN_OUT[style.ht]
  if (style.vt && V_ALIGN_OUT[style.vt]) alignment.vertical = V_ALIGN_OUT[style.vt]
  if (style.tb === 3) alignment.wrapText = true
  if (style.tr?.v) alignment.textRotation = 'vertical'
  else if (style.tr?.a) alignment.textRotation = style.tr.a
  if (Object.keys(alignment).length) out.alignment = alignment

  if (style.n?.pattern) out.numFmt = style.n.pattern

  if (style.bd) {
    const border: Partial<ExcelJS.Borders> = {}
    for (const [key, side] of BORDER_SIDES) {
      const edge = style.bd[key]
      if (edge?.s && BORDER_OUT[edge.s]) border[side] = { style: BORDER_OUT[edge.s], color: colorOut(edge.cl?.rgb) }
    }
    if (Object.keys(border).length) out.border = border
  }
  return out
}

function scalarOut(cell: ICellData): string | number | boolean | undefined {
  if (cell.p?.body?.dataStream) return cell.p.body.dataStream.replace(/\r\n$/, '').replace(/\r/g, '\n')
  const v = cell.v
  if (v === null || v === undefined || v === '') return undefined
  if (cell.t === 3) return v === 1 || v === true || v === 'TRUE'
  if (cell.t === 2 && typeof v !== 'number') {
    const n = Number(v)
    return Number.isNaN(n) ? String(v) : n
  }
  return v
}

export interface XlsxExportOptions {
  /**
   * Returns the formula shown in a cell. Needed for cells that share a formula
   * with a neighbour and therefore store only a formula id.
   */
  resolveFormula?: (sheetId: string, row: number, column: number) => string | null | undefined
}

export async function workbookToXlsx(data: IWorkbookData, options: XlsxExportOptions = {}): Promise<Uint8Array> {
  const target = new ExcelJS.Workbook()
  target.created = new Date()

  const styleCache = new Map<string, Partial<ExcelJS.Style>>()
  const lookupStyle = (s: ICellData['s']): Partial<ExcelJS.Style> | null => {
    if (!s) return null
    if (typeof s === 'string') {
      let cached = styleCache.get(s)
      if (!cached) {
        const def = data.styles?.[s]
        if (!def) return null
        cached = styleOut(def)
        styleCache.set(s, cached)
      }
      return cached
    }
    return styleOut(s)
  }

  for (const sheetId of data.sheetOrder) {
    const sheet = data.sheets[sheetId]
    if (!sheet) continue
    const frozenColumns = sheet.freeze?.xSplit ?? 0
    const frozenRows = sheet.freeze?.ySplit ?? 0
    const ws = target.addWorksheet(sheet.name ?? sheetId, {
      state: sheet.hidden ? 'hidden' : 'visible',
      properties: sheet.tabColor ? { tabColor: colorOut(sheet.tabColor) } : undefined,
      views: [
        frozenColumns || frozenRows
          ? { state: 'frozen', xSplit: frozenColumns, ySplit: frozenRows, showGridLines: sheet.showGridlines !== 0 }
          : { state: 'normal', showGridLines: sheet.showGridlines !== 0 },
      ],
    })

    for (const [c, column] of Object.entries(sheet.columnData ?? {})) {
      if (!column) continue
      const target = ws.getColumn(Number(c) + 1)
      if (column.w) target.width = Math.max(0, (column.w - COLUMN_PADDING_PX) / PX_PER_CHAR)
      if (column.hd) target.hidden = true
    }
    for (const [r, row] of Object.entries(sheet.rowData ?? {})) {
      if (!row) continue
      const target = ws.getRow(Number(r) + 1)
      if (row.h) target.height = row.h / PX_PER_POINT
      if (row.hd) {
        target.hidden = true
        // The xlsx writer drops rows that have neither cells nor a height, which would lose the hidden flag.
        if (!row.h) target.height = (sheet.defaultRowHeight ?? DEFAULT_ROW_HEIGHT_PX) / PX_PER_POINT
      }
    }

    for (const [rKey, row] of Object.entries(sheet.cellData ?? {})) {
      if (!row) continue
      const r = Number(rKey)
      for (const [cKey, cell] of Object.entries(row as Record<string, ICellData | undefined>)) {
        if (!cell) continue
        const c = Number(cKey)
        const out = ws.getCell(r + 1, c + 1)
        const formula = cell.f ?? (cell.si ? options.resolveFormula?.(sheetId, r, c) : null)
        const scalar = scalarOut(cell)
        if (formula && formula.startsWith('=')) {
          out.value = { formula: addFormulaPrefixes(formula.slice(1)), result: scalar } as ExcelJS.CellFormulaValue
        } else if (scalar !== undefined) {
          out.value = scalar
        }
        const style = lookupStyle(cell.s)
        if (style) Object.assign(out, style)
      }
    }

    for (const merge of sheet.mergeData ?? []) ws.mergeCells(rangeName(merge))
  }

  const buffer = await target.xlsx.writeBuffer()
  return new Uint8Array(buffer as ArrayBuffer)
}
