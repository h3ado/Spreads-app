/**
 * Print settings as the app reads and edits them: paper sizes, defaults,
 * reference parsing and the clean-up applied before a change is stored.
 *
 * The stored shape is the one the xlsx converter already reads and writes
 * (`PrintSettings` in src/io/xlsx/print.ts), so an edited sheet exports to
 * Excel without any translation. Pure: no Univer, no DOM.
 */
import { columnIndex, columnName, parseRange, rangeName, type CellRange } from '../io/a1'
import type { PrintResource, PrintSettings } from '../io/xlsx/print'

export type { PrintResource, PrintSettings }
export type { CellRange }

export type Margins = NonNullable<PrintSettings['margins']>
export type HeaderFooter = NonNullable<PrintSettings['headerFooter']>

/** Inclusive span of rows or columns (zero-based). */
export interface Span {
  start: number
  end: number
}

/** Excel's "Normal" margins, in inches. */
export const DEFAULT_MARGINS: Margins = { left: 0.7, right: 0.7, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 }
export const MARGIN_PRESETS: Record<'normal' | 'wide' | 'narrow', { label: string; margins: Margins }> = {
  normal: { label: 'Normal', margins: DEFAULT_MARGINS },
  wide: { label: 'Wide', margins: { left: 1, right: 1, top: 1, bottom: 1, header: 0.5, footer: 0.5 } },
  narrow: { label: 'Narrow', margins: { left: 0.25, right: 0.25, top: 0.75, bottom: 0.75, header: 0.3, footer: 0.3 } },
}

export const POINTS_PER_INCH = 72
/** Univer measures rows and columns in CSS pixels (96 per inch); paper is laid out in points (72 per inch). */
export const POINTS_PER_PIXEL = 0.75

const mm = (value: number) => (value * POINTS_PER_INCH) / 25.4
const inch = (value: number) => value * POINTS_PER_INCH

export interface PaperSize {
  code: number
  name: string
  /** Portrait size in points. */
  width: number
  height: number
}

/** Excel's paper size codes (ECMA-376 ST_PaperSize) for the common sizes. */
export const PAPER_SIZES: PaperSize[] = [
  { code: 1, name: 'Letter', width: inch(8.5), height: inch(11) },
  { code: 5, name: 'Legal', width: inch(8.5), height: inch(14) },
  { code: 7, name: 'Executive', width: inch(7.25), height: inch(10.5) },
  { code: 3, name: 'Tabloid', width: inch(11), height: inch(17) },
  { code: 4, name: 'Ledger', width: inch(17), height: inch(11) },
  { code: 6, name: 'Statement', width: inch(5.5), height: inch(8.5) },
  { code: 14, name: 'Folio', width: inch(8.5), height: inch(13) },
  { code: 66, name: 'A2', width: mm(420), height: mm(594) },
  { code: 8, name: 'A3', width: mm(297), height: mm(420) },
  { code: 9, name: 'A4', width: mm(210), height: mm(297) },
  { code: 11, name: 'A5', width: mm(148), height: mm(210) },
  { code: 70, name: 'A6', width: mm(105), height: mm(148) },
  { code: 12, name: 'B4 (JIS)', width: mm(257), height: mm(364) },
  { code: 13, name: 'B5 (JIS)', width: mm(182), height: mm(257) },
  { code: 20, name: 'Envelope #10', width: inch(4.125), height: inch(9.5) },
  { code: 27, name: 'Envelope DL', width: mm(110), height: mm(220) },
  { code: 28, name: 'Envelope C5', width: mm(162), height: mm(229) },
  { code: 37, name: 'Envelope Monarch', width: inch(3.875), height: inch(7.5) },
]

/** Codes Excel uses for variants of the sizes above. */
const PAPER_ALIASES: Record<number, number> = { 2: 1, 10: 9, 17: 3, 18: 1 }

export const DEFAULT_PAPER = 1

export function paperOf(code: number | undefined): PaperSize {
  const wanted = code ?? DEFAULT_PAPER
  return PAPER_SIZES.find((paper) => paper.code === wanted)
    ?? PAPER_SIZES.find((paper) => paper.code === PAPER_ALIASES[wanted])
    ?? PAPER_SIZES[0]
}

/** Paper size in points, turned for landscape. */
export function pageSize(settings: PrintSettings): { width: number; height: number } {
  const paper = paperOf(settings.paperSize)
  const short = Math.min(paper.width, paper.height)
  const long = Math.max(paper.width, paper.height)
  return settings.orientation === 'landscape' ? { width: long, height: short } : { width: short, height: long }
}

export function marginsOf(settings: PrintSettings): Margins {
  return { ...DEFAULT_MARGINS, ...settings.margins }
}

export const MIN_SCALE = 10
export const MAX_SCALE = 400

export function clampScale(percent: number): number {
  if (!Number.isFinite(percent)) return 100
  return Math.max(MIN_SCALE, Math.min(MAX_SCALE, Math.round(percent)))
}

// ------------------------------------------------------------------ references

/** "1:3" -> rows 0..2. */
export function parseRowSpan(ref: string | undefined): Span | null {
  const m = /^\$?(\d+)(?::\$?(\d+))?$/.exec((ref ?? '').trim())
  if (!m) return null
  const a = Number(m[1]) - 1
  const b = Number(m[2] ?? m[1]) - 1
  if (a < 0 || b < 0) return null
  return { start: Math.min(a, b), end: Math.max(a, b) }
}

/** "A:B" -> columns 0..1. */
export function parseColumnSpan(ref: string | undefined): Span | null {
  const m = /^\$?([A-Za-z]{1,3})(?::\$?([A-Za-z]{1,3}))?$/.exec((ref ?? '').trim())
  if (!m) return null
  const a = columnIndex(m[1])
  const b = columnIndex(m[2] ?? m[1])
  return { start: Math.min(a, b), end: Math.max(a, b) }
}

export function rowSpanRef(span: Span): string {
  return `${span.start + 1}:${span.end + 1}`
}

export function columnSpanRef(span: Span): string {
  return `${columnName(span.start)}:${columnName(span.end)}`
}

/** Print areas as ranges; unreadable entries are skipped. */
export function printAreasOf(settings: PrintSettings): CellRange[] {
  return (settings.printArea ?? []).map((ref) => parseRange(ref.replace(/\$/g, ''))).filter((range): range is CellRange => range !== null)
}

export function areaRef(range: CellRange): string {
  return rangeName(range)
}

/**
 * Reads what the user typed in a print-area box: "A1:D20", "$A$1:$D$20",
 * "Sheet1!A1:D20", several separated by commas.
 */
export function parseAreaList(text: string): string[] | null {
  const parts = text.split(',').map((part) => part.trim()).filter(Boolean)
  const out: string[] = []
  for (const part of parts) {
    const local = part.includes('!') ? part.slice(part.lastIndexOf('!') + 1) : part
    const range = parseRange(local.replace(/\$/g, ''))
    if (!range) return null
    out.push(rangeName(range))
  }
  return out
}

/** Reads a "rows to repeat" box: "$1:$2", "1:2", "1". Empty text clears. */
export function parseTitleRows(text: string): string | null | undefined {
  const local = text.includes('!') ? text.slice(text.lastIndexOf('!') + 1) : text
  if (!local.trim()) return undefined
  const span = parseRowSpan(local.replace(/\$/g, ''))
  return span ? rowSpanRef(span) : null
}

/** Reads a "columns to repeat" box: "$A:$B", "A:B", "A". Empty text clears. */
export function parseTitleColumns(text: string): string | null | undefined {
  const local = text.includes('!') ? text.slice(text.lastIndexOf('!') + 1) : text
  if (!local.trim()) return undefined
  const span = parseColumnSpan(local.replace(/\$/g, ''))
  return span ? columnSpanRef(span) : null
}

// ------------------------------------------------------------------ clean-up

const sameMargins = (a: Margins, b: Margins) =>
  (Object.keys(a) as Array<keyof Margins>).every((key) => Math.abs(a[key] - b[key]) < 1e-9)

/**
 * The settings as they are stored: defaults and empty values left out, numbers
 * in range, breaks sorted and unique. Returns null when nothing differs from a
 * blank sheet (the sheet then has no entry at all).
 */
export function normalizeSettings(input: PrintSettings | null | undefined): PrintSettings | null {
  if (!input) return null
  const out: PrintSettings = {}
  if (input.orientation === 'landscape') out.orientation = 'landscape'
  if (input.paperSize && input.paperSize !== DEFAULT_PAPER) out.paperSize = Math.round(input.paperSize)
  if (input.scale !== undefined && clampScale(input.scale) !== 100) out.scale = clampScale(input.scale)
  if (input.fitToPage) {
    out.fitToPage = true
    out.fitToWidth = Math.max(0, Math.round(input.fitToWidth ?? 1))
    out.fitToHeight = Math.max(0, Math.round(input.fitToHeight ?? 1))
  }
  if (input.firstPageNumber !== undefined && Number.isFinite(input.firstPageNumber)) out.firstPageNumber = Math.round(input.firstPageNumber)
  if (input.pageOrder === 'overThenDown') out.pageOrder = 'overThenDown'
  if (input.blackAndWhite) out.blackAndWhite = true
  if (input.draft) out.draft = true
  if (input.margins) {
    const margins = { ...DEFAULT_MARGINS, ...input.margins }
    for (const key of Object.keys(margins) as Array<keyof Margins>) margins[key] = Math.max(0, Math.round(margins[key] * 10000) / 10000)
    if (!sameMargins(margins, DEFAULT_MARGINS)) out.margins = margins
  }
  if (input.headerFooter) {
    const hf: HeaderFooter = {}
    for (const key of ['oddHeader', 'oddFooter', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter'] as const) {
      if (input.headerFooter[key]) hf[key] = input.headerFooter[key]
    }
    if (input.headerFooter.differentOddEven) hf.differentOddEven = true
    if (input.headerFooter.differentFirst) hf.differentFirst = true
    if (input.headerFooter.scaleWithDoc === false) hf.scaleWithDoc = false
    if (input.headerFooter.alignWithMargins === false) hf.alignWithMargins = false
    if (Object.keys(hf).length) out.headerFooter = hf
  }
  if (input.printArea?.length) {
    const areas = input.printArea.map((ref) => parseRange(ref.replace(/\$/g, ''))).filter((r): r is CellRange => r !== null).map(rangeName)
    if (areas.length) out.printArea = areas
  }
  if (input.printTitles) {
    const rows = parseRowSpan(input.printTitles.rows)
    const columns = parseColumnSpan(input.printTitles.columns)
    if (rows || columns) out.printTitles = { ...(rows ? { rows: rowSpanRef(rows) } : {}), ...(columns ? { columns: columnSpanRef(columns) } : {}) }
  }
  if (input.gridLines) out.gridLines = true
  if (input.headings) out.headings = true
  if (input.horizontalCentered) out.horizontalCentered = true
  if (input.verticalCentered) out.verticalCentered = true
  const breaks = (ids: number[] | undefined) => [...new Set((ids ?? []).map(Math.round).filter((id) => id > 0))].sort((a, b) => a - b)
  const rowBreaks = breaks(input.rowBreaks)
  const colBreaks = breaks(input.colBreaks)
  if (rowBreaks.length) out.rowBreaks = rowBreaks
  if (colBreaks.length) out.colBreaks = colBreaks
  return Object.keys(out).length ? out : null
}

export function emptyResource(): PrintResource {
  return { version: 1, sheets: {} }
}

/** Reads a stored resource defensively: a damaged entry costs that sheet's settings only. */
export function readResource(value: unknown): PrintResource {
  const out = emptyResource()
  const sheets = (value as Partial<PrintResource> | null | undefined)?.sheets
  if (!sheets || typeof sheets !== 'object') return out
  for (const [sheetId, settings] of Object.entries(sheets)) {
    if (settings && typeof settings === 'object') out.sheets[sheetId] = settings as PrintSettings
  }
  return out
}

export function sameSettings(a: PrintSettings | null | undefined, b: PrintSettings | null | undefined): boolean {
  return JSON.stringify(normalizeSettings(a)) === JSON.stringify(normalizeSettings(b))
}
