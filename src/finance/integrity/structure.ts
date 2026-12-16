/**
 * How a sheet of a financial model is laid out, read once per check: each row's label
 * (the text left of its first number), blocks (runs of rows between blank rows) with
 * their heading and stated unit, period header rows ("2025A 2026E…", years, months,
 * quarters) and which columns are forecasts (a timeline's, else the header's flags).
 * Pure.
 */
import type { IntegrityCell, IntegritySheet, IntegrityTimeline, IntegrityWorkbook } from './types'
import { type HeaderPeriod, headerFlag, isPeriodRowLabel, parseHeaderPeriod, type Scale, statedScale } from './text'

export interface RowInfo {
  row: number
  /** Text left of the row's first number (trimmed), or null. */
  label: string | null
  labelColumn: number
  /** Columns holding numbers or formulas (numeric results), left to right. */
  data: number[]
  /** A row of text only: a heading. */
  heading: boolean
}

export interface Block {
  top: number
  bottom: number
  /** The stated unit and where it was read. */
  scale: Scale | null
  scaleText: string | null
  scaleAt: { row: number; column: number } | null
}

export interface HeaderRow {
  row: number
  periods: Map<number, HeaderPeriod>
  flags: Map<number, 'forecast' | 'actual'>
  /** Text of each header cell, for matching periods across sheets (upper case, no spaces). */
  text: Map<number, string>
  /** The header cells as written. */
  labels: Map<number, string>
}

export interface SheetLayout {
  sheet: IntegritySheet
  rows: Map<number, RowInfo>
  blocks: Block[]
  headers: HeaderRow[]
  /** Scale stated for the whole sheet (title rows or the sheet name). */
  sheetScale: Scale | null
  sheetScaleText: string | null
  timelines: IntegrityTimeline[]
  blockOf(row: number): Block | null
  /** The header row above a row (the nearest one). */
  headerFor(row: number): HeaderRow | null
  /** A timeline whose block is above the row and whose columns cover the column. */
  timelineFor(row: number, column?: number): IntegrityTimeline | null
  /** The unit a row states (its label, else its block, else the sheet), with where it was read. */
  scaleOf(row: number): { scale: Scale; text: string; at: { row: number; column: number } | null } | null
  /** Forecast columns that apply to a row (timeline first, else the header's flags); null when none are known. */
  forecastColumns(row: number): number[] | null
  /** A key naming a column's period ("2026E", timeline period 3), for matching across sheets; null when unknown. */
  periodKey(row: number, column: number): string | null
  /** The period header of a column as written ("2026E"), when there is a header above the row. */
  periodLabel(row: number, column: number): string | null
  /** Inside a timeline's header block (plain values, never line items). */
  inTimelineHeader(row: number): boolean
}

const isNumberCell = (cell: IntegrityCell | null): boolean => !!cell && (typeof cell.v === 'number' || (!!cell.f && (cell.v === null || typeof cell.v === 'number' || typeof cell.v === 'boolean')))
const textOf = (cell: IntegrityCell | null): string | null => (cell && !cell.f && typeof cell.v === 'string' && cell.v.trim() ? cell.v.trim() : null)

/** Year numbers across a row (2024, 2025, 2026) read as a header. */
const yearNumber = (cell: IntegrityCell): number | null =>
  typeof cell.v === 'number' && Number.isInteger(cell.v) && cell.v >= 1950 && cell.v <= 2150 && (!cell.fmt || /^(general|0|@)$/i.test(cell.fmt)) ? cell.v : null

export function readLayout(sheet: IntegritySheet, workbook: Pick<IntegrityWorkbook, 'timelines'>): SheetLayout {
  // ---- rows: cells grouped by row
  const byRow = new Map<number, Array<[number, IntegrityCell]>>()
  sheet.forEach((row, column, cell) => {
    if (cell.v === null && !cell.f) return
    let list = byRow.get(row)
    if (!list) byRow.set(row, (list = []))
    list.push([column, cell])
  })

  const rows = new Map<number, RowInfo>()
  const headers: HeaderRow[] = []
  for (const [row, cells] of byRow) {
    cells.sort((a, b) => a[0] - b[0])
    const data = cells.filter(([, cell]) => isNumberCell(cell)).map(([column]) => column)
    const firstData = data.length ? data[0] : Infinity
    let label: string | null = null
    let labelColumn = -1
    for (const [column, cell] of cells) {
      if (column >= firstData) break
      const text = textOf(cell)
      if (text && !/^[-–—=_.\s]+$/.test(text)) {
        if (label === null) [label, labelColumn] = [text, column]
        // A wider label (indented line items) keeps the first; units in a later cell still count.
        else if (statedScale(text) && !statedScale(label)) label = `${label} ${text}`
      }
    }
    rows.set(row, { row, label, labelColumn, data, heading: !data.length && cells.some(([, cell]) => textOf(cell) !== null) })

    // ---- header rows: two or more period labels (or three year numbers) to the right of the label
    const periods = new Map<number, HeaderPeriod>()
    const flags = new Map<number, 'forecast' | 'actual'>()
    const text = new Map<number, string>()
    const labels = new Map<number, string>()
    const years: number[] = []
    for (const [column, cell] of cells) {
      const raw = typeof cell.v === 'string' ? cell.v.trim() : null
      if (raw) {
        const period = parseHeaderPeriod(raw)
        const flag = headerFlag(raw)
        if (period) periods.set(column, period)
        if (flag) flags.set(column, flag)
        if (period || flag) {
          text.set(column, raw.toUpperCase().replace(/\s+/g, ''))
          labels.set(column, raw)
        }
      } else {
        const year = yearNumber(cell)
        if (year !== null) {
          years.push(column)
          periods.set(column, { kind: 'year', year, part: null, flag: null })
          text.set(column, String(year))
          labels.set(column, String(year))
        }
      }
    }
    const textual = [...text.keys()].filter((c) => !years.includes(c)).length
    if (textual >= 2 || (years.length >= 3 && isRun(cells, years))) headers.push({ row, periods, flags, text: distinctKeys(text), labels })
    else if (label && isPeriodRowLabel(label) && data.length >= 2) {
      // "Year 1 2 3", "Period 1 2 3": numbers the periods; a header row, keyed by those numbers.
      for (const [column, cell] of cells) {
        if (column <= labelColumn || cell.v === null) continue
        text.set(column, String(cell.v).toUpperCase())
        labels.set(column, String(cell.v))
      }
      headers.push({ row, periods, flags, text: distinctKeys(text), labels })
    }
  }
  headers.sort((a, b) => a.row - b.row)
  // A header row is not a line item.
  const headerRows = new Set(headers.map((h) => h.row))
  for (const h of headerRows) {
    const info = rows.get(h)
    if (info) rows.set(h, { ...info, data: [], heading: true })
  }

  // ---- blocks: runs of non-empty rows
  const sorted = [...rows.keys()].sort((a, b) => a - b)
  const blocks: Block[] = []
  for (const row of sorted) {
    const last = blocks[blocks.length - 1]
    if (last && row === last.bottom + 1) last.bottom = row
    else blocks.push({ top: row, bottom: row, scale: null, scaleText: null, scaleAt: null })
  }
  for (const block of blocks) {
    for (let row = block.top; row <= block.bottom && !block.scale; row++) {
      const info = rows.get(row)
      if (!info || (!info.heading && !headerRows.has(row))) continue
      for (const [column, cell] of byRow.get(row) ?? []) {
        const text = textOf(cell)
        const scale = text ? statedScale(text) : null
        if (scale) {
          Object.assign(block, { scale, scaleText: text, scaleAt: { row, column } })
          break
        }
      }
    }
    // A label column heading such as "$000" over the line items.
    if (!block.scale) {
      const first = rows.get(block.top)
      const scale = first?.label ? statedScale(first.label) : null
      if (first?.label && scale && first.data.length === 0) Object.assign(block, { scale, scaleText: first.label, scaleAt: { row: block.top, column: first.labelColumn } })
    }
  }
  // The sheet's own: a block of headings only at the top, or the sheet name.
  let sheetScale: Scale | null = null
  let sheetScaleText: string | null = null
  const titleBlock = blocks[0]
  if (titleBlock && titleBlock.scale && [...Array(titleBlock.bottom - titleBlock.top + 1)].every((_, i) => rows.get(titleBlock.top + i)?.heading)) {
    sheetScale = titleBlock.scale
    sheetScaleText = titleBlock.scaleText
  } else if (statedScale(sheet.name)) {
    sheetScale = statedScale(sheet.name)
    sheetScaleText = sheet.name
  }

  const blockOf = (row: number): Block | null => {
    let lo = 0
    let hi = blocks.length - 1
    while (lo <= hi) {
      const mid = (lo + hi) >> 1
      const b = blocks[mid]
      if (row < b.top) hi = mid - 1
      else if (row > b.bottom) lo = mid + 1
      else return b
    }
    return null
  }
  const headerFor = (row: number): HeaderRow | null => {
    let found: HeaderRow | null = null
    for (const h of headers) {
      if (h.row >= row) break
      found = h
    }
    return found
  }
  const timelines = workbook.timelines.filter((t) => t.sheetId === sheet.id)
  const timelineFor = (row: number, column?: number): IntegrityTimeline | null => {
    let found: IntegrityTimeline | null = null
    for (const t of timelines) {
      if (t.firstFreeRow > row) continue
      if (column !== undefined && !t.columns.includes(column)) continue
      if (!found || t.headerRow > found.headerRow) found = t
    }
    return found
  }

  return {
    sheet,
    rows,
    blocks,
    headers,
    sheetScale,
    sheetScaleText,
    timelines,
    blockOf,
    headerFor,
    timelineFor,
    scaleOf: (row) => {
      const info = rows.get(row)
      const own = info?.label ? statedScale(info.label) : null
      if (own && info) return { scale: own, text: info.label!, at: { row, column: info.labelColumn } }
      const block = blockOf(row)
      if (block?.scale) return { scale: block.scale, text: block.scaleText!, at: block.scaleAt }
      if (sheetScale) return { scale: sheetScale, text: sheetScaleText!, at: titleBlock?.scaleAt ?? null }
      return null
    },
    forecastColumns: (row) => {
      const timeline = timelineFor(row)
      if (timeline) return [...timeline.forecastColumns]
      const header = headerFor(row)
      if (!header) return null
      const columns = [...header.flags].filter(([, flag]) => flag === 'forecast').map(([column]) => column)
      return columns.length ? columns : null
    },
    periodKey: (row, column) => {
      const timeline = timelineFor(row, column)
      if (timeline) {
        const index = timeline.columns.indexOf(column)
        const p = timeline.periods[index]
        return p ? `tl:${p.start}` : null
      }
      const header = headerFor(row)
      return header?.text.get(column) ?? null
    },
    periodLabel: (row, column) => headerFor(row)?.labels.get(column) ?? null,
    inTimelineHeader: (row) => timelines.some((t) => row >= t.headerRow && row < t.firstFreeRow),
  }
}

/**
 * Period keys that tell every column apart: a header that repeats a value (the fiscal year over
 * twelve monthly columns, "F" over every forecast column) keys its columns by the value and its
 * occurrence, left to right (`2020`, `2020#2`, … `2020#12`), so two sheets laid out alike still
 * match month for month instead of every month matching the first.
 */
export function distinctKeys(text: Map<number, string>): Map<number, string> {
  const counts = new Map<string, number>()
  for (const value of text.values()) counts.set(value, (counts.get(value) ?? 0) + 1)
  if ([...counts.values()].every((n) => n === 1)) return text
  const seen = new Map<string, number>()
  const out = new Map<number, string>()
  for (const [column, value] of [...text].sort((a, b) => a[0] - b[0])) {
    const n = (seen.get(value) ?? 0) + 1
    seen.set(value, n)
    out.set(column, n === 1 ? value : `${value}#${n}`)
  }
  return out
}

/** Years in neighbouring columns going up by one. */
function isRun(cells: Array<[number, IntegrityCell]>, columns: number[]): boolean {
  const values = columns.map((c) => cells.find(([column]) => column === c)![1].v as number)
  let steps = 0
  for (let i = 1; i < values.length; i++) if (values[i] === values[i - 1] + 1) steps++
  return steps >= 2 && steps >= values.length - 2
}

/** Layouts of every sheet, read lazily. */
export function layouts(workbook: IntegrityWorkbook): (sheetId: string) => SheetLayout | null {
  const cache = new Map<string, SheetLayout | null>()
  return (sheetId) => {
    if (!cache.has(sheetId)) {
      const sheet = workbook.sheets.find((s) => s.id === sheetId)
      cache.set(sheetId, sheet ? readLayout(sheet, workbook) : null)
    }
    return cache.get(sheetId)!
  }
}
