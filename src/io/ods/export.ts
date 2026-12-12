/**
 * Univer workbook data -> OpenDocument Spreadsheet (.ods).
 *
 * Writes the same subset the importer reads: values (numbers, dates and times by
 * their number format, booleans, text), formulas as OpenFormula with their cached
 * values, merges, column widths, row heights, hidden rows/columns/sheets, cell
 * styles with number formats, notes (and threaded comments, flattened) as
 * annotations, and defined names. Empty rows and cells are written compressed
 * with `number-rows-repeated` / `number-columns-repeated`.
 */
import type { ICellData, IStyleData, IWorkbookData, IWorksheetData } from '@univerjs/presets'
import type { FileReport } from '../xlsx/report'
import { excelFormulaToOds } from './formula'
import { dataStyleXml, isDatePattern, isTimeOnlyPattern } from './numfmt'
import { cellStylePropertiesXml, esc, pxToCm } from './styles'

const PART = 'OpenDocument'
const MIME = 'application/vnd.oasis.opendocument.spreadsheet'
const NOTE_RESOURCE = 'SHEET_NOTE_PLUGIN'
const THREAD_RESOURCE = 'SHEET_UNIVER_THREAD_COMMENT_PLUGIN'
const DEFINED_NAME_RESOURCE = 'SHEET_DEFINED_NAME_PLUGIN'

const NAMESPACES = [
  'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"',
  'xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0"',
  'xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"',
  'xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"',
  'xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"',
  'xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"',
  'xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"',
  'xmlns:dc="http://purl.org/dc/elements/1.1/"',
  'xmlns:meta="urn:oasis:names:tc:opendocument:xmlns:meta:1.0"',
  'xmlns:of="urn:oasis:names:tc:opendocument:xmlns:of:1.2"',
  'xmlns:tableooo="http://openoffice.org/2009/table"',
].join(' ')

const MS_PER_DAY = 86_400_000
const EPOCH = Date.UTC(1899, 11, 30)

/** Serial number -> "2024-03-05" or "2024-03-05T12:30:00". */
export function serialToDateValue(serial: number): string {
  const ms = Math.round(EPOCH + serial * MS_PER_DAY)
  const iso = new Date(ms).toISOString()
  return Number.isInteger(serial) ? iso.slice(0, 10) : iso.slice(0, 19)
}

/** Fraction of a day -> "PT12H30M00S". */
export function daysToDuration(days: number): string {
  const negative = days < 0
  let seconds = Math.round(Math.abs(days) * 86400 * 1000) / 1000
  const hours = Math.floor(seconds / 3600)
  seconds -= hours * 3600
  const minutes = Math.floor(seconds / 60)
  seconds -= minutes * 60
  const s = Number.isInteger(seconds) ? String(seconds).padStart(2, '0') : seconds.toFixed(3).padStart(6, '0')
  return `${negative ? '-' : ''}PT${String(hours).padStart(2, '0')}H${String(minutes).padStart(2, '0')}M${s}S`
}

function parseResource<T>(workbook: Partial<IWorkbookData>, name: string): T | null {
  const data = workbook.resources?.find((resource) => resource.name === name)?.data
  if (!data) return null
  try {
    return JSON.parse(data) as T
  } catch {
    return null
  }
}

function plainText(cell: ICellData): string | null {
  const stream = cell.p?.body?.dataStream
  if (!stream) return null
  return stream.replace(/\r\n$/, '').replace(/\r\n?/g, '\n')
}

function paragraphs(value: string): string {
  return value.split('\n').map((line) => {
    // Runs of spaces need text:s, or XML would collapse them.
    const body = esc(line).replace(/ {2,}/g, (spaces) => ` <text:s text:c="${spaces.length - 1}"/>`).replace(/\t/g, '<text:tab/>')
    return `<text:p>${body}</text:p>`
  }).join('')
}

function threadText(comment: { text?: { dataStream?: string }; authorName?: string }): string {
  const body = (comment.text?.dataStream ?? '').replace(/\r\n$/, '').replace(/\r\n?/g, '\n')
  return comment.authorName ? `${comment.authorName}: ${body}` : body
}

export async function workbookToOds(workbook: Partial<IWorkbookData>, report: FileReport): Promise<Uint8Array> {
  const workbookStyles = (workbook.styles ?? {}) as Record<string, IStyleData | null>
  const styleOf = (s: ICellData['s']): IStyleData | null => (typeof s === 'string' ? workbookStyles[s] ?? null : (s as IStyleData | null | undefined) ?? null)

  // ---- automatic styles: one per distinct cell style, plus data styles, column and row styles
  const cellStyleNames = new Map<string, string>()
  const dataStyleNames = new Map<string, string>()
  const automatic: string[] = []
  const dataStyles: string[] = []
  let unsupportedFormats = 0
  const dataStyleFor = (pattern: string | undefined): string | null => {
    if (!pattern) return null
    if (dataStyleNames.has(pattern)) return dataStyleNames.get(pattern) || null
    const name = `N${dataStyleNames.size + 100}`
    const built = dataStyleXml(name, pattern)
    if (!built && !/^general$/i.test(pattern.trim())) unsupportedFormats++
    dataStyleNames.set(pattern, built ? name : '')
    if (built) dataStyles.push(built.xml)
    return built ? name : null
  }
  const cellStyleFor = (style: IStyleData | null): string | null => {
    if (!style) return null
    const key = JSON.stringify(style)
    const known = cellStyleNames.get(key)
    if (known !== undefined) return known || null
    const properties = cellStylePropertiesXml(style)
    const dataStyle = dataStyleFor(style.n?.pattern ?? undefined)
    if (!properties && !dataStyle) {
      cellStyleNames.set(key, '')
      return null
    }
    const name = `ce${cellStyleNames.size + 1}`
    cellStyleNames.set(key, name)
    automatic.push(`<style:style style:name="${name}" style:family="table-cell" style:parent-style-name="Default"${dataStyle ? ` style:data-style-name="${dataStyle}"` : ''}>${properties}</style:style>`)
    return name
  }
  const columnStyleNames = new Map<number, string>()
  const columnStyleFor = (px: number): string => {
    const rounded = Math.round(px)
    let name = columnStyleNames.get(rounded)
    if (!name) {
      name = `co${columnStyleNames.size + 1}`
      columnStyleNames.set(rounded, name)
      automatic.push(`<style:style style:name="${name}" style:family="table-column"><style:table-column-properties fo:break-before="auto" style:column-width="${pxToCm(rounded)}"/></style:style>`)
    }
    return name
  }
  const rowStyleNames = new Map<string, string>()
  const rowStyleFor = (px: number | null): string => {
    const key = px === null ? 'auto' : String(Math.round(px))
    let name = rowStyleNames.get(key)
    if (!name) {
      name = `ro${rowStyleNames.size + 1}`
      rowStyleNames.set(key, name)
      const height = px === null ? '' : ` style:row-height="${pxToCm(Math.round(px))}"`
      automatic.push(`<style:style style:name="${name}" style:family="table-row"><style:table-row-properties fo:break-before="auto"${height} style:use-optimal-row-height="${px === null ? 'true' : 'false'}"/></style:style>`)
    }
    return name
  }
  automatic.push('<style:style style:name="ta1" style:family="table" style:master-page-name="Default"><style:table-properties table:display="true" style:writing-mode="lr-tb"/></style:style>')
  automatic.push('<style:style style:name="ta2" style:family="table" style:master-page-name="Default"><style:table-properties table:display="false" style:writing-mode="lr-tb"/></style:style>')
  const tabColorStyles = new Map<string, string>()
  const tableStyleFor = (hidden: boolean, tabColor: string | null): string => {
    if (!tabColor) return hidden ? 'ta2' : 'ta1'
    const key = `${hidden}|${tabColor}`
    let name = tabColorStyles.get(key)
    if (!name) {
      name = `ta${tabColorStyles.size + 3}`
      tabColorStyles.set(key, name)
      automatic.push(`<style:style style:name="${name}" style:family="table" style:master-page-name="Default"><style:table-properties table:display="${hidden ? 'false' : 'true'}" style:writing-mode="lr-tb" tableooo:tab-color="${tabColor}"/></style:style>`)
    }
    return name
  }

  // ---- notes and comments by sheet and cell
  const notes = parseResource<Record<string, Record<string, Record<string, { note?: string; show?: boolean }>>>>(workbook, NOTE_RESOURCE) ?? {}
  const threads = parseResource<Record<string, Array<{ ref?: string; text?: { dataStream?: string }; authorName?: string; children?: Array<{ text?: { dataStream?: string }; authorName?: string }> }>>>(workbook, THREAD_RESOURCE) ?? {}
  let flattenedThreads = 0

  // ---- sheets
  const formulaWarnings = new Set<string>()
  const tables: string[] = []
  const sheetNames = new Map<string, string>()
  for (const sheetId of workbook.sheetOrder ?? []) sheetNames.set(sheetId, workbook.sheets?.[sheetId]?.name ?? sheetId)

  for (const sheetId of workbook.sheetOrder ?? []) {
    const sheet = (workbook.sheets?.[sheetId] ?? {}) as Partial<IWorksheetData>
    const cellData = (sheet.cellData ?? {}) as Record<string, Record<string, ICellData | null>>
    const columnData = (sheet.columnData ?? {}) as Record<string, { w?: number; hd?: number } | null>
    const rowData = (sheet.rowData ?? {}) as Record<string, { h?: number; hd?: number; ia?: number } | null>
    const defaultWidth = sheet.defaultColumnWidth ?? 88
    const merges = sheet.mergeData ?? []

    // Comments by cell: notes, then threads flattened into one annotation.
    const annotations = new Map<string, string>()
    for (const [row, cols] of Object.entries(notes[sheetId] ?? {})) {
      for (const [col, note] of Object.entries(cols ?? {})) if (note?.note) annotations.set(`${row}:${col}`, note.note)
    }
    for (const thread of threads[sheetId] ?? []) {
      const m = /^([A-Z]+)(\d+)$/.exec(thread.ref ?? '')
      if (!m) continue
      let col = 0
      for (const ch of m[1]) col = col * 26 + ch.charCodeAt(0) - 64
      const key = `${Number(m[2]) - 1}:${col - 1}`
      const lines = [threadText(thread), ...(thread.children ?? []).map(threadText)]
      annotations.set(key, [annotations.get(key), ...lines].filter(Boolean).join('\n'))
      flattenedThreads++
    }

    // Used area: cells with content or style, merges, comments, sized/hidden rows and columns.
    let lastRow = -1
    let lastColumn = -1
    for (const [r, cols] of Object.entries(cellData)) {
      for (const [c, cell] of Object.entries(cols ?? {})) {
        if (!cell) continue
        lastRow = Math.max(lastRow, Number(r))
        lastColumn = Math.max(lastColumn, Number(c))
      }
    }
    for (const merge of merges) {
      lastRow = Math.max(lastRow, merge.endRow)
      lastColumn = Math.max(lastColumn, merge.endColumn)
    }
    for (const key of annotations.keys()) {
      const [r, c] = key.split(':').map(Number)
      lastRow = Math.max(lastRow, r)
      lastColumn = Math.max(lastColumn, c)
    }
    for (const r of Object.keys(rowData)) if (rowData[r]?.hd || rowData[r]?.h) lastRow = Math.max(lastRow, Number(r))
    for (const c of Object.keys(columnData)) if (columnData[c]?.hd || columnData[c]?.w) lastColumn = Math.max(lastColumn, Number(c))
    lastRow = Math.min(lastRow, (sheet.rowCount ?? 1_048_576) - 1)
    lastColumn = Math.min(lastColumn, (sheet.columnCount ?? 16_384) - 1)

    const mergeStart = new Map<string, { rows: number; cols: number }>()
    const covered = new Set<string>()
    for (const merge of merges) {
      mergeStart.set(`${merge.startRow}:${merge.startColumn}`, { rows: merge.endRow - merge.startRow + 1, cols: merge.endColumn - merge.startColumn + 1 })
      for (let r = merge.startRow; r <= merge.endRow; r++) {
        for (let c = merge.startColumn; c <= merge.endColumn; c++) if (r !== merge.startRow || c !== merge.startColumn) covered.add(`${r}:${c}`)
      }
    }

    const parts: string[] = []
    // Columns: runs of equal width and visibility.
    const columnCount = Math.max(lastColumn + 1, 1)
    let c = 0
    while (c < columnCount) {
      const width = columnData[c]?.w ?? defaultWidth
      const hidden = !!columnData[c]?.hd
      let run = 1
      while (c + run < columnCount && (columnData[c + run]?.w ?? defaultWidth) === width && !!columnData[c + run]?.hd === hidden) run++
      parts.push(`<table:table-column table:style-name="${columnStyleFor(width)}"${run > 1 ? ` table:number-columns-repeated="${run}"` : ''}${hidden ? ' table:visibility="collapse"' : ''} table:default-cell-style-name="Default"/>`)
      c += run
    }

    const cellXml = (r: number, col: number): string => {
      const key = `${r}:${col}`
      if (covered.has(key)) return '<table:covered-table-cell/>'
      const cell = cellData[r]?.[col] ?? null
      const span = mergeStart.get(key)
      const note = annotations.get(key)
      if (!cell && !span && !note) return ''
      const style = cell ? styleOf(cell.s) : null
      const styleName = cellStyleFor(style)
      const attrs: string[] = []
      if (styleName) attrs.push(`table:style-name="${styleName}"`)
      if (span) attrs.push(`table:number-columns-spanned="${span.cols}" table:number-rows-spanned="${span.rows}"`)
      let body = ''
      if (cell?.f || cell?.si) {
        const formula = cell.f
        if (formula) {
          const translated = excelFormulaToOds(formula)
          translated.warnings.forEach((warning) => formulaWarnings.add(warning))
          attrs.push(`table:formula="${esc(translated.formula)}"`)
        }
      }
      const rich = cell ? plainText(cell) : null
      const v = cell?.v
      if (rich !== null) {
        attrs.push('office:value-type="string"')
        body = paragraphs(rich)
      } else if (v !== null && v !== undefined && v !== '') {
        const pattern = style?.n?.pattern ?? ''
        if (cell?.t === 3 || typeof v === 'boolean') {
          const truth = typeof v === 'string' ? v.toUpperCase() === 'TRUE' : !!v
          attrs.push(`office:value-type="boolean" office:boolean-value="${truth}"`)
          body = `<text:p>${truth ? 'TRUE' : 'FALSE'}</text:p>`
        } else if (typeof v === 'number' && cell?.t !== 1 && cell?.t !== 4) {
          if (pattern && isDatePattern(pattern)) {
            if (isTimeOnlyPattern(pattern)) attrs.push(`office:value-type="time" office:time-value="${daysToDuration(v)}"`)
            else attrs.push(`office:value-type="date" office:date-value="${serialToDateValue(v)}"`)
          } else if (/%/.test(pattern.replace(/"[^"]*"/g, ''))) attrs.push(`office:value-type="percentage" office:value="${v}"`)
          else attrs.push(`office:value-type="float" office:value="${v}"`)
          body = `<text:p>${v}</text:p>`
        } else {
          attrs.push('office:value-type="string"')
          body = paragraphs(String(v))
        }
      }
      if (note) body = `<office:annotation><text:p>${note.split('\n').map(esc).join('</text:p><text:p>')}</text:p></office:annotation>${body}`
      return `<table:table-cell${attrs.length ? ` ${attrs.join(' ')}` : ''}>${body}</table:table-cell>`
    }

    const EMPTY_CELL = '<table:table-cell/>'
    const rowXml = (r: number): string => {
      const cells: string[] = []
      let emptyRun = 0
      const flush = () => {
        if (emptyRun) cells.push(emptyRun === 1 ? EMPTY_CELL : `<table:table-cell table:number-columns-repeated="${emptyRun}"/>`)
        emptyRun = 0
      }
      for (let col = 0; col <= lastColumn; col++) {
        const xml = cellXml(r, col)
        if (!xml) emptyRun++
        else {
          flush()
          cells.push(xml)
        }
      }
      flush()
      if (!cells.length) cells.push(EMPTY_CELL)
      return cells.join('')
    }
    const rowAttrs = (r: number) => {
      const data = rowData[r]
      const custom = data?.h !== undefined && data.ia === 0 ? data.h : null
      return `table:style-name="${rowStyleFor(custom)}"${data?.hd ? ' table:visibility="collapse"' : ''}`
    }
    let r = 0
    while (r <= lastRow) {
      const xml = rowXml(r)
      const attrs = rowAttrs(r)
      let run = 1
      // Identical empty rows are written once with a repeat count.
      if (xml === EMPTY_CELL || /^<table:table-cell table:number-columns-repeated="\d+"\/>$/.test(xml)) {
        while (r + run <= lastRow && rowXml(r + run) === xml && rowAttrs(r + run) === attrs) run++
      }
      parts.push(`<table:table-row ${attrs}${run > 1 ? ` table:number-rows-repeated="${run}"` : ''}>${xml}</table:table-row>`)
      r += run
    }
    if (lastRow < 0) parts.push(`<table:table-row table:style-name="${rowStyleFor(null)}"><table:table-cell/></table:table-row>`)

    const tableStyle = tableStyleFor(!!sheet.hidden, sheet.tabColor && /^#[0-9a-f]{6}$/i.test(sheet.tabColor) ? sheet.tabColor : null)
    tables.push(`<table:table table:name="${esc(sheet.name ?? sheetId)}" table:style-name="${tableStyle}">${parts.join('')}</table:table>`)
  }

  // ---- defined names
  const names = parseResource<Record<string, { name?: string; formulaOrRefString?: string; localSheetId?: string }>>(workbook, DEFINED_NAME_RESOURCE) ?? {}
  const namedXml: string[] = []
  let localNames = 0
  for (const definition of Object.values(names)) {
    if (!definition?.name || !definition.formulaOrRefString) continue
    if (definition.localSheetId && definition.localSheetId !== 'AllDefaultWorkbook') localNames++
    const source = definition.formulaOrRefString.startsWith('=') ? definition.formulaOrRefString : `=${definition.formulaOrRefString}`
    const translated = excelFormulaToOds(source).formula
    const plainRange = /^of:=\[([^\]]+)\]$/.exec(translated)
    if (plainRange && plainRange[1].includes('.')) {
      // A range name: ODS wants an absolute sheet-qualified address.
      const address = plainRange[1].startsWith('$') || plainRange[1].startsWith('.') ? plainRange[1] : `$${plainRange[1]}`
      const base = address.split(':')[0]
      namedXml.push(`<table:named-range table:name="${esc(definition.name)}" table:base-cell-address="${esc(base)}" table:cell-range-address="${esc(address)}"/>`)
    } else {
      namedXml.push(`<table:named-expression table:name="${esc(definition.name)}" table:base-cell-address="$${esc(sheetNames.values().next().value ?? 'Sheet1')}.$A$1" table:expression="${esc(translated)}"/>`)
    }
  }

  const content = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content ${NAMESPACES} office:version="1.3"><office:scripts/><office:font-face-decls/><office:automatic-styles>${dataStyles.join('')}${automatic.join('')}</office:automatic-styles><office:body><office:spreadsheet>${tables.join('')}${namedXml.length ? `<table:named-expressions>${namedXml.join('')}</table:named-expressions>` : ''}</office:spreadsheet></office:body></office:document-content>`

  const styles = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-styles ${NAMESPACES} office:version="1.3"><office:font-face-decls/><office:styles><style:default-style style:family="table-cell"><style:paragraph-properties style:tab-stop-distance="1.25cm"/><style:text-properties style:font-name="Arial" fo:font-family="Arial" fo:font-size="11pt"/></style:default-style><style:style style:name="Default" style:family="table-cell"/></office:styles><office:automatic-styles><style:page-layout style:name="pm1"/></office:automatic-styles><office:master-styles><style:master-page style:name="Default" style:page-layout-name="pm1"/></office:master-styles></office:document-styles>`

  const now = new Date().toISOString().slice(0, 19)
  const meta = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-meta ${NAMESPACES} office:version="1.3"><office:meta><meta:generator>Spreadsheet App</meta:generator><meta:creation-date>${now}</meta:creation-date><dc:date>${now}</dc:date>${workbook.name ? `<dc:title>${esc(workbook.name)}</dc:title>` : ''}</office:meta></office:document-meta>`

  const manifest = `<?xml version="1.0" encoding="UTF-8"?>
<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="${MIME}"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="styles.xml" manifest:media-type="text/xml"/><manifest:file-entry manifest:full-path="meta.xml" manifest:media-type="text/xml"/></manifest:manifest>`

  const { default: JSZip } = await import('jszip')
  const zip = new JSZip()
  // The mimetype must be the first entry, stored uncompressed, so the format can be recognised by its first bytes.
  zip.file('mimetype', MIME, { compression: 'STORE' })
  zip.file('content.xml', content)
  zip.file('styles.xml', styles)
  zip.file('meta.xml', meta)
  zip.file('META-INF/manifest.xml', manifest)

  if (unsupportedFormats) report.approximated('Number formats', 'Some number formats have no OpenDocument equivalent and were written as General', unsupportedFormats)
  if (flattenedThreads) report.approximated('Comments', 'Threaded comments were written as plain comments (replies joined into one)', flattenedThreads)
  if (localNames) report.approximated('Names', 'Names scoped to one sheet were written as workbook names', localNames)
  for (const warning of formulaWarnings) report.approximated('Formulas', warning)
  const dropped = new Set((workbook.resources ?? []).filter((resource) => resource.data && resource.data !== '{}' && resource.data !== '[]').map((resource) => resource.name))
  if (dropped.has('SHEET_DRAWING_PLUGIN')) report.dropped('Objects', 'Charts, pictures, shapes and controls are not written to .ods')
  if (dropped.has('SHEET_CONDITIONAL_FORMATTING_PLUGIN')) report.dropped('Conditional formatting', 'Conditional formatting is not written to .ods')
  if (dropped.has('SHEET_TABLE_PLUGIN')) report.approximated('Tables', 'Tables were written as plain cells (their names and styles are not kept)')
  if (dropped.has('SHEET_DATA_VALIDATION_PLUGIN')) report.dropped('Data validation', 'Validation rules are not written to .ods')
  report.info(PART, 'Wrote values, formulas (as OpenFormula), number formats, merges, sizes, hidden rows/columns/sheets, cell styles, comments and names.')

  return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE', mimeType: MIME })
}
