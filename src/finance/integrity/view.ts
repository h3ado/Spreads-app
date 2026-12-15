/**
 * The integrity view of a live Univer workbook: cells (formula text with shared formulas
 * resolved, value, number format), defined names, timelines, the iterative-calculation
 * switch and the circular references the engine reported. Cells are read on demand
 * from the sheet; only the formula positions are collected up front, capped at
 * `MAX_FORMULAS` (later sheets are left out and the view says it was cut short).
 */
import type { ICellData, Injector, IStyleData, Nullable, Workbook, Worksheet } from '@univerjs/presets'
import { IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { FormulaDataModel, IDefinedNamesService } from '@univerjs/engine-formula'
import { circularCells } from '../../audit/model-check'
import { listTimelines, resolveTimeline } from '../timeline/api'
import { timelinesOf } from '../timeline/functions'
import type { IntegrityCell, IntegritySheet, IntegrityTimeline, IntegrityWorkbook } from './types'

/** Formula cells read at most (the status chip's work cap). */
export const MAX_FORMULAS = 50_000

const CELL_BOOLEAN = 3

export function readIntegrityView(injector: Injector, unitId: string, options: { maxFormulas?: number; sheetIds?: readonly string[] } = {}): IntegrityWorkbook | null {
  const workbook = injector.get(IUniverInstanceService).getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET)
  if (!workbook) return null
  const model = injector.get(FormulaDataModel)
  const styles = workbook.getStyles()
  const formatCache = new Map<string, string | null>()
  const formatOf = (s: ICellData['s']): string | null => {
    if (!s) return null
    if (typeof s === 'string') {
      if (!formatCache.has(s)) formatCache.set(s, (styles.get(s) as Nullable<IStyleData>)?.n?.pattern ?? null)
      return formatCache.get(s)!
    }
    return (s as IStyleData).n?.pattern ?? null
  }
  const cap = options.maxFormulas ?? MAX_FORMULAS
  let budget = cap
  let truncated = false

  const sheetOf = (worksheet: Worksheet): IntegritySheet => {
    const sheetId = worksheet.getSheetId()
    const convert = (row: number, column: number, raw: Nullable<ICellData>): IntegrityCell | null => {
      if (!raw) return null
      let f: string | null = typeof raw.f === 'string' && raw.f.startsWith('=') ? raw.f : null
      if (!f && raw.si != null) {
        try {
          f = model.getFormulaStringByCell(row, column, sheetId, unitId) ?? null
        } catch {
          f = null
        }
      }
      let v = (raw.v ?? null) as IntegrityCell['v']
      if (v === null && raw.p?.body?.dataStream) v = raw.p.body.dataStream.replace(/\r?\n$/, '')
      if (v === '') v = null
      if (raw.t === CELL_BOOLEAN && v !== null) v = v === 1 || v === true || v === 'TRUE'
      if (v === null && !f) return null
      return { v, f, fmt: formatOf(raw.s) }
    }
    const formulas: Array<[number, number]> = []
    let lastRow = -1
    let lastColumn = -1
    worksheet.getCellMatrix().forValue((row, column, raw) => {
      if (!raw) return
      if (raw.v == null && !raw.f && raw.si == null && !raw.p) return
      lastRow = Math.max(lastRow, row)
      lastColumn = Math.max(lastColumn, column)
      if ((typeof raw.f === 'string' && raw.f.startsWith('=')) || raw.si != null) {
        if (budget > 0) {
          formulas.push([row, column])
          budget--
        } else truncated = true
      }
    })
    formulas.sort((a, b) => a[0] - b[0] || a[1] - b[1])
    return {
      id: sheetId,
      name: worksheet.getName(),
      lastRow,
      lastColumn,
      cell: (row, column) => (row < 0 || column < 0 ? null : convert(row, column, worksheet.getCellRaw(row, column))),
      forEach: (visit) => {
        const rows: Array<[number, number, ICellData]> = []
        worksheet.getCellMatrix().forValue((row, column, raw) => {
          if (raw) rows.push([row, column, raw])
        })
        rows.sort((a, b) => a[0] - b[0] || a[1] - b[1])
        for (const [row, column, raw] of rows) {
          const cell = convert(row, column, raw)
          if (cell) visit(row, column, cell)
        }
      },
      formulas,
    }
  }

  const wanted = options.sheetIds ? new Set(options.sheetIds) : null
  const sheets: IntegritySheet[] = []
  for (const worksheet of workbook.getSheets()) {
    if (wanted && !wanted.has(worksheet.getSheetId())) continue
    if (budget <= 0) {
      truncated = true
      break
    }
    sheets.push(sheetOf(worksheet))
  }

  let names: IntegrityWorkbook['names'] = []
  try {
    const map = (injector.get(IDefinedNamesService).getDefinedNameMap(unitId) ?? {}) as Record<string, { name?: string; formulaOrRefString?: string }>
    names = Object.values(map).filter((n) => n.name && n.formulaOrRefString).map((n) => ({ name: n.name!, ref: n.formulaOrRefString! }))
  } catch {
    names = []
  }

  const timelines: IntegrityTimeline[] = []
  // The UI thread has the timeline service; the formula worker has the copy the UI posts.
  const ownTimelines = listTimelines(unitId)
  for (const timeline of ownTimelines.length ? ownTimelines : timelinesOf(unitId)) {
    try {
      const resolved = resolveTimeline(timeline)
      timelines.push({
        name: timeline.name,
        sheetId: timeline.sheetId,
        headerRow: timeline.anchor.row,
        firstFreeRow: resolved.firstFreeRow,
        periodicity: timeline.periodicity,
        columns: resolved.columns,
        periods: resolved.periods,
        forecastColumns: resolved.forecastColumns,
      })
    } catch {
      // A timeline that cannot be resolved is left out.
    }
  }

  let iterative = false
  try {
    iterative = !!workbook.getCalculationSettings?.()?.iterativeCalculation
  } catch {
    iterative = false
  }
  return { sheets, names, timelines, iterative, circular: circularCells(injector, unitId), truncated }
}
