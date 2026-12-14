/**
 * OpenDocument Spreadsheet (.ods, LibreOffice) -> Univer workbook data.
 *
 * Reads content.xml (sheets, cells, automatic styles), styles.xml (named styles,
 * the default cell style, data styles) and meta.xml (the producing application).
 * Cells: float, percentage, currency, date, time, boolean and string values;
 * OpenFormula formulas (translated by formula.ts, cached values kept); merges;
 * column widths and row heights; hidden rows, columns and sheets; fonts, fills,
 * borders, alignment, wrapping and number formats; annotations (as notes); named
 * ranges.
 *
 * ODS compresses repeated rows and cells (`table:number-rows-repeated`): a sheet
 * usually ends with one row "repeated" a million times. Rows and cells without
 * content are skipped rather than expanded; repeated content is expanded up to a
 * limit, with the rest reported.
 */
import { checkZipSizes } from '../xlsx/package'
import type { ICellData, IStyleData, IWorkbookData, IWorksheetData } from '@univerjs/presets'
import type { FileReport } from '../xlsx/report'
import { attrNS, children, ensureDom, parseXml, text } from '../xlsx/xml'
import { odsFormulaToExcel } from './formula'
import { NUMBER_NS, parseDataStyle } from './numfmt'
import { lengthToPx, mergeStyles, NS, type OdsCellStyle, readCellStyle } from './styles'

const PART = 'OpenDocument'
const MAX_ROWS = 1_048_576
const MAX_COLUMNS = 16_384
/** Repeated rows that have content are expanded up to this many copies. */
const MAX_CONTENT_ROW_REPEAT = 100_000
/** Empty but styled (sized, hidden) rows are kept only for runs up to this long. */
const MAX_STYLED_ROW_REPEAT = 1_000
/** Empty cells that only carry a fill or border are kept for runs up to this long. */
const MAX_STYLED_CELL_REPEAT = 64

const NOTE_RESOURCE = 'SHEET_NOTE_PLUGIN'
const DEFINED_NAME_RESOURCE = 'SHEET_DEFINED_NAME_PLUGIN'

const MS_PER_DAY = 86_400_000
const EPOCH = Date.UTC(1899, 11, 30)

/** "2024-03-05" or "2024-03-05T12:30:00" -> spreadsheet serial number. */
export function dateValueToSerial(value: string): number | null {
  const m = /^(-?\d{4,})-(\d{2})-(\d{2})(?:T(\d{2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?)?/.exec(value.trim())
  if (!m) return null
  const ms = Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]), Number(m[4] ?? 0), Number(m[5] ?? 0), Number(m[6] ?? 0), Number(`0.${m[7] ?? '0'}`) * 1000)
  return Math.round(((ms - EPOCH) / MS_PER_DAY) * 1e10) / 1e10
}

/** "PT12H30M00S" (ISO 8601 duration) -> fraction of a day (more than 1 for durations over 24 hours). */
export function durationToDays(value: string): number | null {
  const m = /^(-)?P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:([\d.]+)S)?)?$/.exec(value.trim())
  if (!m) return null
  const days = Number(m[2] ?? 0) + Number(m[3] ?? 0) / 24 + Number(m[4] ?? 0) / 1440 + Number(m[5] ?? 0) / 86400
  return Math.round((m[1] ? -days : days) * 1e10) / 1e10
}

/** The text of a `text:p`, with ODS's space, tab and line-break elements expanded. */
function paragraphText(el: Element): string {
  let out = ''
  const nodes = el.childNodes
  for (let i = 0; i < nodes.length; i++) {
    const node = nodes[i]
    if (node.nodeType === 3 || node.nodeType === 4) out += node.nodeValue ?? ''
    else if (node.nodeType === 1) {
      const child = node as Element
      if (child.localName === 's') out += ' '.repeat(Number(attrNS(child, NS.text, 'c') ?? 1))
      else if (child.localName === 'tab') out += '\t'
      else if (child.localName === 'line-break') out += '\n'
      else if (child.localName === 'annotation') continue
      else out += paragraphText(child)
    }
  }
  return out
}

function cellText(cell: Element): string {
  return children(cell, 'p').map(paragraphText).join('\n')
}

interface ParsedCell {
  column: number
  data: ICellData | null
  colSpan: number
  rowSpan: number
  note: { text: string; show: boolean } | null
  /** How many identical cells this one stands for. */
  repeat: number
}

const DEFAULT_COLUMN_PX = 88
const DEFAULT_ROW_PX = 22

export async function odsToWorkbook(bytes: Uint8Array, name: string, report: FileReport): Promise<Partial<IWorkbookData>> {
  const { default: JSZip } = await import('jszip')
  let zip: Awaited<ReturnType<typeof JSZip.loadAsync>>
  try {
    zip = await JSZip.loadAsync(bytes)
  } catch {
    throw new Error('This OpenDocument file could not be read: it is not a valid zip package.')
  }
  // The same unpacked-size limits as .xlsx (src/io/xlsx/package.ts).
  checkZipSizes(zip)
  await ensureDom()
  const read = async (path: string) => {
    const file = zip.file(path)
    return file ? parseXml(await file.async('string')) : null
  }
  const content = await read('content.xml')
  if (!content) {
    if (zip.file('Object 1/content.xml') || zip.file('mimetype')) throw new Error('This OpenDocument file has no spreadsheet content.')
    throw new Error('This file is not an OpenDocument spreadsheet.')
  }
  const stylesDoc = await read('styles.xml')
  const meta = await read('meta.xml')
  const mime = await zip.file('mimetype')?.async('string')
  if (mime && !mime.includes('spreadsheet')) throw new Error(`This OpenDocument file is not a spreadsheet (${mime.trim()}).`)

  const generator = meta ? text(meta.getElementsByTagNameNS(NS.meta, 'generator')[0]) : ''
  report.info(PART, `OpenDocument spreadsheet${generator ? ` written by ${generator.split('/')[0]}` : ''} read: values, formulas, number formats, merges, sizes, hidden rows and columns, fonts, fills, borders, alignment, notes and named ranges.`)

  // ---- styles: data styles (number formats), cell styles, column/row/table styles
  const dataStyleElements = new Map<string, Element>()
  const cellStyles = new Map<string, OdsCellStyle>()
  const columnWidths = new Map<string, number>()
  const rowHeights = new Map<string, number>()
  const hiddenTables = new Set<string>()
  const tabColors = new Map<string, string>()
  let defaultCellStyle: IStyleData = {}
  const collect = (container: Element | null | undefined) => {
    for (const el of children(container)) {
      const styleName = attrNS(el, NS.style, 'name')
      if (el.namespaceURI === NUMBER_NS && styleName) {
        dataStyleElements.set(styleName, el)
        continue
      }
      if (el.localName === 'default-style' && attrNS(el, NS.style, 'family') === 'table-cell') {
        defaultCellStyle = readCellStyle(el).style
        continue
      }
      if (el.localName !== 'style' || !styleName) continue
      const family = attrNS(el, NS.style, 'family')
      if (family === 'table-cell') cellStyles.set(styleName, readCellStyle(el))
      else if (family === 'table-column') {
        const width = lengthToPx(attrNS(children(el, 'table-column-properties')[0], NS.style, 'column-width'))
        if (width !== null) columnWidths.set(styleName, Math.round(width))
      } else if (family === 'table-row') {
        const props = children(el, 'table-row-properties')[0]
        const height = lengthToPx(attrNS(props, NS.style, 'row-height'))
        // An "optimal" height is LibreOffice fitting the row to its text: the grid does that itself.
        if (height !== null && attrNS(props, NS.style, 'use-optimal-row-height') !== 'true') rowHeights.set(styleName, Math.round(height))
      } else if (family === 'table') {
        const props = children(el, 'table-properties')[0]
        if (attrNS(props, NS.table, 'display') === 'false') hiddenTables.add(styleName)
        const tab = attrNS(props, NS.tableooo, 'tab-color')
        if (tab && /^#[0-9a-f]{6}$/i.test(tab)) tabColors.set(styleName, tab)
      }
    }
  }
  const stylesRoot = stylesDoc?.documentElement
  collect(children(stylesRoot, 'styles')[0])
  collect(children(stylesRoot, 'automatic-styles')[0])
  const contentRoot = content.documentElement
  collect(children(contentRoot, 'automatic-styles')[0])

  const patterns = new Map<string, string | null>()
  let unsupportedFormats = 0
  const patternOf = (dataStyle: string): string | null => {
    if (patterns.has(dataStyle)) return patterns.get(dataStyle)!
    const el = dataStyleElements.get(dataStyle)
    const parsed = el ? parseDataStyle(el, dataStyleElements) : null
    if (el && !parsed) unsupportedFormats++
    patterns.set(dataStyle, parsed?.pattern ?? null)
    return parsed?.pattern ?? null
  }
  const resolved = new Map<string, IStyleData>()
  const resolveStyle = (styleName: string, depth = 0): IStyleData => {
    const known = resolved.get(styleName)
    if (known) return known
    const own = cellStyles.get(styleName)
    if (!own || depth > 20) return defaultCellStyle
    const parent = own.parent && own.parent !== styleName ? resolveStyle(own.parent, depth + 1) : defaultCellStyle
    const merged = mergeStyles(parent, own.style)
    if (own.dataStyle) {
      const pattern = patternOf(own.dataStyle)
      if (pattern) merged.n = { pattern }
    }
    resolved.set(styleName, merged)
    return merged
  }
  const styles: Record<string, IStyleData> = {}
  const styleIds = new Map<string, string | null>()
  /** The workbook style id for an ODS style name; null when it is the plain default. */
  const styleIdOf = (styleName: string | null): string | null => {
    if (!styleName) return null
    if (styleIds.has(styleName)) return styleIds.get(styleName)!
    const style = resolveStyle(styleName)
    let id: string | null = null
    if (Object.keys(style).length) {
      id = `ods-${styleName}`
      styles[id] = style
    }
    styleIds.set(styleName, id)
    return id
  }
  const isVisibleStyle = (id: string | null) => !!id && !!(styles[id]?.bg || styles[id]?.bd)

  // ---- sheets
  const spreadsheet = children(children(contentRoot, 'body')[0], 'spreadsheet')[0]
  if (!spreadsheet) throw new Error('This OpenDocument file has no spreadsheet content.')
  const tables = children(spreadsheet, 'table')
  if (!tables.length) throw new Error('This OpenDocument spreadsheet has no sheets.')

  const sheets: Record<string, Partial<IWorksheetData>> = {}
  const sheetOrder: string[] = []
  const notes: Record<string, Record<number, Record<number, unknown>>> = {}
  const sheetIdByName = new Map<string, string>()
  const formulaWarnings = new Set<string>()
  let cappedRows = 0
  let cappedColumns = 0
  let noteCount = 0

  tables.forEach((table, tableIndex) => {
    const sheetId = `ods-sheet-${tableIndex + 1}`
    const sheetName = attrNS(table, NS.table, 'name') ?? `Sheet${tableIndex + 1}`
    sheetIdByName.set(sheetName, sheetId)
    const tableStyle = attrNS(table, NS.table, 'style-name')
    const cellData: Record<number, Record<number, ICellData>> = {}
    const columnData: Record<number, { w?: number; hd?: number }> = {}
    const rowData: Record<number, { h?: number; hd?: number; ia?: number }> = {}
    const mergeData: Array<{ startRow: number; endRow: number; startColumn: number; endColumn: number }> = []
    const sheetNotes: Record<number, Record<number, unknown>> = {}
    const columnDefaults: Array<string | null> = []
    let lastRow = -1
    let lastColumn = -1

    // Columns: widths, hidden, default cell styles.
    let column = 0
    const walkColumns = (container: Element) => {
      for (const el of children(container)) {
        if (el.localName === 'table-column') {
          const repeat = Math.min(Number(attrNS(el, NS.table, 'number-columns-repeated') ?? 1) || 1, MAX_COLUMNS - column)
          const width = columnWidths.get(attrNS(el, NS.table, 'style-name') ?? '')
          const hidden = attrNS(el, NS.table, 'visibility') === 'collapse'
          const defaultStyle = attrNS(el, NS.table, 'default-cell-style-name')
          // Trailing columns repeated to the sheet's edge carry nothing worth keeping.
          if (repeat <= 1024) {
            for (let i = 0; i < repeat; i++) {
              const at = column + i
              if (width !== undefined && Math.abs(width - DEFAULT_COLUMN_PX) > 1) columnData[at] = { ...columnData[at], w: width }
              if (hidden) columnData[at] = { ...columnData[at], hd: 1 }
              columnDefaults[at] = defaultStyle && defaultStyle !== 'Default' ? defaultStyle : null
            }
          }
          column += repeat
        } else if (/^table-(columns|header-columns|column-group)$/.test(el.localName)) walkColumns(el)
      }
    }
    walkColumns(table)

    // Rows and cells.
    let row = 0
    const parseRow = (el: Element): ParsedCell[] => {
      const cells: ParsedCell[] = []
      let col = 0
      const rowDefault = attrNS(el, NS.table, 'default-cell-style-name')
      for (const cell of children(el)) {
        if (cell.localName !== 'table-cell' && cell.localName !== 'covered-table-cell') continue
        const repeat = Number(attrNS(cell, NS.table, 'number-columns-repeated') ?? 1) || 1
        if (col >= MAX_COLUMNS) break
        if (cell.localName === 'covered-table-cell') {
          col += repeat
          continue
        }
        const valueType = attrNS(cell, NS.office, 'value-type')
        const formula = attrNS(cell, NS.table, 'formula')
        const annotation = children(cell, 'annotation')[0]
        const paragraphs = children(cell, 'p')
        const colSpan = Number(attrNS(cell, NS.table, 'number-columns-spanned') ?? 1) || 1
        const rowSpan = Number(attrNS(cell, NS.table, 'number-rows-spanned') ?? 1) || 1
        const styleName = attrNS(cell, NS.table, 'style-name') ?? columnDefaults[col] ?? (rowDefault && rowDefault !== 'Default' ? rowDefault : null)
        const styleId = styleIdOf(styleName)
        const hasContent = !!valueType || !!formula || !!annotation || paragraphs.length > 0 || colSpan > 1 || rowSpan > 1
        if (!hasContent) {
          if (isVisibleStyle(styleId) && repeat <= MAX_STYLED_CELL_REPEAT) cells.push({ column: col, data: { s: styleId }, colSpan: 1, rowSpan: 1, note: null, repeat })
          col += repeat
          continue
        }
        const data: ICellData = {}
        if (styleId) data.s = styleId
        switch (valueType) {
          case 'float':
          case 'percentage':
          case 'currency': {
            const value = Number(attrNS(cell, NS.office, 'value'))
            if (Number.isFinite(value)) Object.assign(data, { v: value, t: 2 })
            break
          }
          case 'date': {
            const raw = attrNS(cell, NS.office, 'date-value') ?? ''
            const serial = dateValueToSerial(raw)
            if (serial !== null) {
              Object.assign(data, { v: serial, t: 2 })
              if (!styleId || !styles[styleId]?.n) data.s = { ...(styleId ? styles[styleId] : {}), n: { pattern: raw.includes('T') ? 'yyyy-mm-dd hh:mm:ss' : 'yyyy-mm-dd' } }
            }
            break
          }
          case 'time': {
            const days = durationToDays(attrNS(cell, NS.office, 'time-value') ?? '')
            if (days !== null) {
              Object.assign(data, { v: days, t: 2 })
              if (!styleId || !styles[styleId]?.n) data.s = { ...(styleId ? styles[styleId] : {}), n: { pattern: days >= 1 ? '[h]:mm:ss' : 'hh:mm:ss' } }
            }
            break
          }
          case 'boolean': {
            const value = attrNS(cell, NS.office, 'boolean-value')
            Object.assign(data, { v: value === 'true' ? 1 : 0, t: 3 })
            break
          }
          default: {
            const value = attrNS(cell, NS.office, 'string-value') ?? cellText(cell)
            if (value !== '' || valueType === 'string') Object.assign(data, { v: value, t: 1 })
          }
        }
        if (formula) {
          const translated = odsFormulaToExcel(formula)
          translated.warnings.forEach((warning) => formulaWarnings.add(warning))
          data.f = translated.formula
        }
        let note: ParsedCell['note'] = null
        if (annotation) {
          const noteText = children(annotation, 'p').map(paragraphText).join('\n')
          if (noteText) note = { text: noteText, show: attrNS(annotation, NS.office, 'display') === 'true' }
        }
        const count = Math.min(repeat, MAX_COLUMNS - col)
        if (count < repeat) cappedColumns++
        cells.push({ column: col, data: Object.keys(data).length ? data : null, colSpan, rowSpan, note, repeat: count })
        col += repeat
      }
      return cells
    }
    const place = (cells: ParsedCell[], at: number) => {
      for (const cell of cells) {
        for (let i = 0; i < cell.repeat; i++) {
          const c = cell.column + i
          if (cell.data) {
            (cellData[at] ??= {})[c] = { ...cell.data }
            if (cell.data.v !== undefined || cell.data.f) {
              lastRow = Math.max(lastRow, at)
              lastColumn = Math.max(lastColumn, c)
            }
          }
          if (cell.colSpan > 1 || cell.rowSpan > 1) {
            mergeData.push({ startRow: at, endRow: Math.min(MAX_ROWS - 1, at + cell.rowSpan - 1), startColumn: c, endColumn: Math.min(MAX_COLUMNS - 1, c + cell.colSpan - 1) })
            lastRow = Math.max(lastRow, at + cell.rowSpan - 1)
            lastColumn = Math.max(lastColumn, c + cell.colSpan - 1)
          }
          if (cell.note) {
            noteCount++
            ;(sheetNotes[at] ??= {})[c] = { id: `ods-note-${sheetId}-${at}-${c}`, row: at, col: c, width: 216, height: 92, note: cell.note.text, show: cell.note.show }
            lastRow = Math.max(lastRow, at)
            lastColumn = Math.max(lastColumn, c)
          }
        }
      }
    }
    const walkRows = (container: Element) => {
      for (const el of children(container)) {
        if (row >= MAX_ROWS) return
        if (el.localName === 'table-row') {
          const repeat = Number(attrNS(el, NS.table, 'number-rows-repeated') ?? 1) || 1
          const height = rowHeights.get(attrNS(el, NS.table, 'style-name') ?? '')
          const visibility = attrNS(el, NS.table, 'visibility')
          const hidden = visibility === 'collapse' || visibility === 'filter'
          const cells = parseRow(el)
          const hasContent = cells.some((cell) => cell.data?.v !== undefined || cell.data?.f || cell.note || cell.colSpan > 1 || cell.rowSpan > 1)
          let count = Math.min(repeat, MAX_ROWS - row)
          if (hasContent && count > MAX_CONTENT_ROW_REPEAT) {
            cappedRows += count - MAX_CONTENT_ROW_REPEAT
            count = MAX_CONTENT_ROW_REPEAT
          }
          const keepFormat = hasContent || cells.length > 0 || repeat <= MAX_STYLED_ROW_REPEAT
          if (keepFormat) {
            for (let i = 0; i < count; i++) {
              const at = row + i
              if (height !== undefined && Math.abs(height - DEFAULT_ROW_PX) > 1) rowData[at] = { ...rowData[at], h: height, ia: 0 }
              if (hidden) rowData[at] = { ...rowData[at], hd: 1 }
              if (cells.length) place(cells, at)
            }
          }
          row += repeat
        } else if (/^table-(rows|header-rows|row-group)$/.test(el.localName)) walkRows(el)
      }
    }
    walkRows(table)

    const rowCount = Math.min(MAX_ROWS, Math.max(1000, lastRow + 1 + 20))
    const columnCount = Math.min(MAX_COLUMNS, Math.max(26, lastColumn + 1 + 2))
    // Rows and columns beyond the used area are dropped from the sizes as well.
    for (const key of Object.keys(rowData)) if (Number(key) >= rowCount) delete rowData[Number(key)]
    for (const key of Object.keys(columnData)) if (Number(key) >= columnCount) delete columnData[Number(key)]
    for (const key of Object.keys(cellData)) if (Number(key) >= rowCount) delete cellData[Number(key)]

    const sheet: Partial<IWorksheetData> = {
      id: sheetId,
      name: sheetName,
      rowCount,
      columnCount,
      cellData,
      columnData,
      rowData,
      mergeData,
      defaultColumnWidth: DEFAULT_COLUMN_PX,
      defaultRowHeight: DEFAULT_ROW_PX,
    }
    if (tableStyle && hiddenTables.has(tableStyle)) sheet.hidden = 1
    if (tableStyle && tabColors.has(tableStyle)) sheet.tabColor = tabColors.get(tableStyle)
    if (Object.keys(sheetNotes).length) notes[sheetId] = sheetNotes
    sheets[sheetId] = sheet
    sheetOrder.push(sheetId)
  })
  // A workbook with every sheet hidden cannot be shown.
  if (sheetOrder.every((id) => sheets[id].hidden)) sheets[sheetOrder[0]].hidden = 0

  // ---- named ranges and expressions
  const names: Record<string, unknown> = {}
  const namedExpressions = children(spreadsheet, 'named-expressions')[0]
  let nameIndex = 0
  for (const el of children(namedExpressions)) {
    const nameText = attrNS(el, NS.table, 'name')
    if (!nameText) continue
    let formula: string | null = null
    if (el.localName === 'named-range') {
      const address = attrNS(el, NS.table, 'cell-range-address')
      if (address) formula = odsFormulaToExcel(`of:=[${address}]`).formula.slice(1)
    } else if (el.localName === 'named-expression') {
      const expression = attrNS(el, NS.table, 'expression')
      if (expression) formula = odsFormulaToExcel(expression).formula
    }
    if (!formula) continue
    const id = `ods-name-${++nameIndex}`
    names[id] = { id, name: nameText, formulaOrRefString: formula, localSheetId: 'AllDefaultWorkbook' }
  }

  const resources: Array<{ name: string; data: string }> = []
  if (Object.keys(notes).length) resources.push({ name: NOTE_RESOURCE, data: JSON.stringify(notes) })
  if (Object.keys(names).length) resources.push({ name: DEFINED_NAME_RESOURCE, data: JSON.stringify(names) })

  if (noteCount) report.info('Comments', `${noteCount} comment${noteCount === 1 ? '' : 's'} imported as notes`)
  for (const warning of formulaWarnings) report.approximated('Formulas', `Uses ${warning}, which may not calculate the same here`)
  if (unsupportedFormats) report.approximated('Number formats', 'Some number formats could not be translated and show as General', unsupportedFormats)
  if (cappedRows) report.dropped(PART, `${cappedRows.toLocaleString()} repeated rows beyond ${MAX_CONTENT_ROW_REPEAT.toLocaleString()} copies were not expanded`)
  if (cappedColumns) report.dropped(PART, 'Cells repeated past the last column were cut off', cappedColumns)
  const objects = content.getElementsByTagNameNS('urn:oasis:names:tc:opendocument:xmlns:drawing:1.0', 'frame').length + content.getElementsByTagNameNS('urn:oasis:names:tc:opendocument:xmlns:drawing:1.0', 'custom-shape').length
  if (objects) report.dropped('Objects', 'Charts, pictures and shapes were not imported', objects)
  if (content.getElementsByTagNameNS('*', 'conditional-formats').length) report.dropped('Conditional formatting', 'Conditional formatting was not imported')
  if (content.getElementsByTagNameNS(NS.table, 'content-validations').length) report.dropped('Data validation', 'Validation rules were not imported')
  if (content.getElementsByTagNameNS(NS.table, 'data-pilot-tables').length) report.dropped('Pivot tables', 'Pivot tables (DataPilot) were imported as their values')
  report.info(PART, 'Save creates a .sheet file; Export can write .ods or .xlsx. The original file is never changed.')

  return { name, sheetOrder, sheets, styles, resources } as Partial<IWorkbookData>
}
