/**
 * Shared plumbing of the finance schedules (depreciation, leases, deferred revenue, cap table):
 * the plan every schedule returns, its preview for the dialog, writing it as ONE undo step, the
 * period header lines a block on an existing timeline repeats, and linking into a three-statement
 * model (rewriting the model's forecast cells to read the schedule).
 *
 * No UI imports: runs headless in tests.
 */
import type { FUniver, ICellData } from '@univerjs/presets'
import { columnLabel } from '../../audit/formula/parse'
import {
  type BlockDependencies, type BlockSite, injectorOf, overwrites, quoteSheet, RowPlan, styled, workbookOf, writeBlock,
} from '../blocks/common'
import { FMT, readsOtherSheet } from '../templates/builder'
import { getTimeline, listTimelines } from '../timeline/api'
import { HEADER_ROWS } from '../timeline/header'

export type Cells = Record<number, Record<number, ICellData>>

export interface SchedulePlanned {
  site: BlockSite
  plan: RowPlan
  cells: Cells
  names: Array<{ name: string; ref: string; comment: string }>
  nameMap: Record<string, string>
  tests: Array<{ name: string; range: string; message: string }>
  noteColumn: number
  /** Cells rewritten in a linked model. */
  more?: Array<{ sheetId: string; cells: Cells }>
  /** Columns of the block (the timeline's periods, or a cap table's rounds). */
  columns: number[]
  labelWidth?: number
}

export interface SchedulePreview {
  sheetName: string
  isNewSheet: boolean
  firstRow: number
  lastRow: number
  firstColumn: number
  lastColumn: number
  columns: number
  overwrites: number
  linked: number
}

export interface Schedule {
  unitId: string
  sheet: { id: string; name: string }
  timeline: { name: string; columns: number[] } | null
  /** The block's value columns: the timeline's periods, or a cap table's stages. */
  columns: number[]
  startRow: number
  endRow: number
  labelColumn: number
  /** Row (0-based) of every line by key. */
  rows: Record<string, number>
  names: Record<string, string>
  tests: string[]
  /** Cells of a linked model that now read the schedule. */
  linkedCells: number
  /** `'Sheet'!E12`: line `key` in column `index` (a period, or a round). */
  a1(key: string, index: number): string
}

export function previewOf(api: FUniver, unitId: string | undefined, planned: SchedulePlanned): SchedulePreview {
  const workbook = workbookOf(injectorOf(api), unitId)
  const rows = Object.keys(planned.cells).map(Number)
  return {
    sheetName: planned.site.sheet.name,
    isNewSheet: planned.site.sheet.isNew,
    firstRow: Math.min(...rows),
    lastRow: Math.max(...rows),
    firstColumn: planned.site.labelColumn,
    lastColumn: planned.noteColumn,
    columns: planned.columns.length,
    overwrites: planned.site.sheet.isNew ? 0 : overwrites(workbook, planned.site.sheet.id, planned.cells),
    linked: (planned.more ?? []).reduce((n, m) => n + Object.values(m.cells).reduce((k, row) => k + Object.keys(row).length, 0), 0),
  }
}

/** Writes a planned schedule as one undo step named `label`. */
export async function writeSchedule(api: FUniver, unitId: string | undefined, planned: SchedulePlanned, label: string, group: string, deps: BlockDependencies = {}): Promise<Schedule> {
  const { site, plan } = planned
  const injector = injectorOf(api)
  const workbook = workbookOf(injector, unitId)
  const unit = workbook.getUnitId()
  if (!site.sheet.isNew) {
    const n = overwrites(workbook, site.sheet.id, planned.cells)
    if (n) throw new Error(`The block would write over ${n} cell${n === 1 ? '' : 's'} with something in ${n === 1 ? 'it' : 'them'}: choose another place or a new sheet.`)
  }
  const widths: Record<number, number> = { [site.labelColumn]: planned.labelWidth ?? 380 }
  for (const c of planned.columns) widths[c] = 96
  const tests = await writeBlock(api, {
    unitId: unit,
    label,
    group,
    site,
    cells: planned.cells,
    sheetShape: {
      rowCount: Math.max(200, plan.endRow + 40), columnCount: Math.max(26, planned.noteColumn + 6), widths,
      freeze: { rows: site.newTimeline ? site.newTimeline.anchor.row + HEADER_ROWS.length : site.startRow + 5, columns: site.labelColumn + 1 },
    },
    more: planned.more,
    names: planned.names,
    tests: planned.tests,
  }, deps)
  const timeline = site.timeline ? getTimeline(unit, site.timeline.timeline.name) ?? site.timeline : null
  const columns = timeline && planned.columns === site.timeline?.columns ? timeline.columns : planned.columns
  const rows = plan.rows
  const sheetName = site.sheet.name
  return {
    unitId: unit,
    sheet: { id: site.sheet.id, name: sheetName },
    timeline: timeline ? { name: timeline.timeline.name, columns: timeline.columns } : null,
    columns,
    startRow: site.startRow,
    endRow: plan.endRow,
    labelColumn: site.labelColumn,
    rows,
    names: planned.nameMap,
    tests,
    linkedCells: previewOf(api, unit, planned).linked,
    a1: (key, index) => {
      const row = rows[key]
      if (row === undefined) throw new Error(`The schedule has no line ${key}.`)
      return `${quoteSheet(sheetName)}!${columnLabel(columns[index])}${row + 1}`
    },
  }
}

/** On an existing timeline's sheet-elsewhere block: "Period ending" and "Fiscal year" lines linked from its header. */
export function headerLinks(api: FUniver, unitId: string | undefined, site: BlockSite, put: (row: number, column: number, cell: ICellData) => void): void {
  if (site.newTimeline) return
  const tl = site.timeline
  const workbook = workbookOf(injectorOf(api), unitId)
  const tlSheetName = workbook.getSheetBySheetId(tl.timeline.sheetId)?.getName()
  if (!tlSheetName) return
  const headerRow = (key: string) => tl.timeline.anchor.row + HEADER_ROWS.findIndex((r) => r.key === key)
  const lines: Array<[string, number, string | undefined]> = [['Period ending', headerRow('End'), FMT.date], ['Fiscal year', headerRow('FY'), '"FY"0']]
  lines.forEach(([text, row, format], j) => {
    put(site.startRow + 3 + j, site.labelColumn, { v: text, t: 1, s: styled('header') })
    tl.columns.forEach((column) => put(site.startRow + 3 + j, column, { f: `=${quoteSheet(tlSheetName)}!${columnLabel(column)}$${row + 1}`, s: { ...styled('link', format, true), ht: 3 } }))
  })
}

/** First row of a block's body: under a new timeline's header block, else under the title and the two header lines. */
export const bodyStart = (site: BlockSite): number => (site.newTimeline ? site.newTimeline.anchor.row + HEADER_ROWS.length + 1 : site.startRow + 6)

// ------------------------------------------------------------------ linking into a three-statement model

export type ModelSheet = 'is' | 'bs' | 'cf' | 'schedules' | 'assumptions'

/** A three-statement model a schedule can feed (with or without debt). */
export interface ModelTarget {
  title: string
  timelineName: string
  sheets: Record<'is' | 'bs' | 'cf' | 'schedules', { id: string; name: string }> & { assumptions?: { id: string; name: string } }
  labelColumn: number
}

/** The workbook's three-statement models: sheets IS/BS/CF/Schedules (or "… 2") with the builder's labels on a timeline's label column. */
export function findModelTargets(api: FUniver, unitId: string): ModelTarget[] {
  const workbook = workbookOf(injectorOf(api), unitId)
  const out: ModelTarget[] = []
  const timelines = listTimelines(unitId)
  for (let n = 1; n < 20; n++) {
    const sfx = n === 1 ? '' : ` ${n}`
    const sheet = (title: string) => workbook.getSheetBySheetName(`${title}${sfx}`) ?? null
    const [is, bs, cf, schedules, assumptions] = [sheet('IS'), sheet('BS'), sheet('CF'), sheet('Schedules'), sheet('Assumptions')]
    if (!is || !bs || !cf || !schedules) continue
    const labelled = (ws: NonNullable<typeof is>, column: number, text: string) => {
      for (let row = 0; row < Math.min(ws.getMaxRows(), 400); row++) if (ws.getCellRaw(row, column)?.v === text) return true
      return false
    }
    const t = timelines.find((x) => labelled(is, x.anchor.column, 'Revenue') && labelled(bs, x.anchor.column, 'Total assets') && labelled(schedules, x.anchor.column, 'Capex'))
    if (!t) continue
    const ref = (ws: NonNullable<typeof is>) => ({ id: ws.getSheetId(), name: ws.getName() })
    out.push({
      title: `Three-statement model (${is.getName()}, ${bs.getName()}, ${cf.getName()}, ${schedules.getName()})`,
      timelineName: t.name,
      sheets: { is: ref(is), bs: ref(bs), cf: ref(cf), schedules: ref(schedules), ...(assumptions ? { assumptions: ref(assumptions) } : {}) },
      labelColumn: t.anchor.column,
    })
  }
  return out
}

/** A model sheet's row whose label (in the model's label column) passes `test`; null when there is none. */
export function modelRow(api: FUniver, unitId: string | undefined, link: ModelTarget, sheet: ModelSheet, test: (label: string) => boolean): number | null {
  const ref = link.sheets[sheet]
  if (!ref) return null
  const ws = workbookOf(injectorOf(api), unitId).getSheetBySheetId(ref.id)
  if (!ws) return null
  const last = Math.min(ws.getMaxRows() - 1, 400)
  for (let row = 0; row <= last; row++) {
    const v = ws.getCellRaw(row, link.labelColumn)?.v
    if (typeof v === 'string' && test(v.trim())) return row
  }
  return null
}

/**
 * Rewrites a model row's forecast cells: `formula(column, old)` gets the cell's current formula
 * (without "=") or its value as text, and returns the new formula (without "="). Shown green when
 * it reads the schedule's sheet.
 */
export function rewriteRow(api: FUniver, unitId: string | undefined, link: ModelTarget, sheet: ModelSheet, row: number, columns: readonly number[], formula: (column: number, old: string) => string, format?: string): { sheetId: string; cells: Cells } {
  const ref = link.sheets[sheet]
  if (!ref) throw new Error('The model has no such sheet.')
  const ws = workbookOf(injectorOf(api), unitId).getSheetBySheetId(ref.id)
  if (!ws) throw new Error(`The model’s ${ref.name} sheet no longer exists.`)
  const cells: Cells = {}
  for (const column of columns) {
    const raw = ws.getCellRaw(row, column)
    const old = typeof raw?.f === 'string' && raw.f.startsWith('=') ? raw.f.slice(1) : typeof raw?.v === 'number' ? String(raw.v) : '0'
    const f = formula(column, old)
    ;(cells[row] ??= {})[column] = { f: `=${f}`, s: styled(readsOtherSheet(f) ? 'link' : 'formula', format) }
  }
  return { sheetId: ref.id, cells }
}

/** Merges rewritten cells of the same sheet (several rows) into one entry per sheet. */
export function mergeMore(parts: Array<{ sheetId: string; cells: Cells }>): Array<{ sheetId: string; cells: Cells }> {
  const out = new Map<string, Cells>()
  for (const part of parts) {
    const cells = out.get(part.sheetId) ?? {}
    for (const [row, values] of Object.entries(part.cells)) Object.assign((cells[Number(row)] ??= {}), values)
    out.set(part.sheetId, cells)
  }
  return [...out].map(([sheetId, cells]) => ({ sheetId, cells }))
}

/** The model's forecast columns (its timeline's), or all of them when it has no actuals. */
export function forecastColumns(link: ModelTarget, unitId: string): number[] {
  const tl = getTimeline(unitId, link.timelineName)
  if (!tl) throw new Error(`The model’s timeline ${link.timelineName} no longer exists.`)
  return tl.forecastColumns.length ? tl.forecastColumns : tl.columns
}
