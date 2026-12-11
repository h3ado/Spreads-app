/**
 * Reads a workbook for the model map and Trace This Number, on the thread that
 * calculates (the formula worker in the app): constants, formula text and header
 * labels per sheet. No DOM or UI imports: part of the worker bundle.
 */
import type { ICellData, Injector, Nullable, Workbook, Worksheet } from '@univerjs/presets'
import { IUniverInstanceService, UniverInstanceType } from '@univerjs/presets'
import { FormulaDataModel } from '@univerjs/engine-formula'
import { type GraphCell, type GraphRange, intersects, type ReferenceGraph } from '../graph'
import { cellLabel, type TextAt } from './labels'
import type { MapSheet } from './model'
import type { TraceSource } from './trace-tree'

const CELL_BOOLEAN = 3

const isFormula = (cell: Nullable<ICellData>) => !!cell && ((typeof cell.f === 'string' && cell.f.startsWith('=')) || cell.si != null)
const hasValue = (cell: Nullable<ICellData>) => !!cell && cell.v !== undefined && cell.v !== null && cell.v !== ''

function workbookOf(injector: Injector, unitId: string): Workbook | null {
  return injector.get(IUniverInstanceService).getUnit<Workbook>(unitId, UniverInstanceType.UNIVER_SHEET) ?? null
}

function textReader(worksheet: Worksheet): TextAt {
  return (row, column) => {
    const cell = worksheet.getCellRaw(row, column)
    if (isFormula(cell)) return null
    if (!hasValue(cell)) return undefined
    const v = cell!.v
    if (cell!.t === CELL_BOOLEAN) return v === 1 || v === true
    return typeof v === 'number' || typeof v === 'string' ? v : null
  }
}

function formulaReader(injector: Injector, unitId: string, worksheet: Worksheet) {
  const model = injector.get(FormulaDataModel)
  const sheetId = worksheet.getSheetId()
  return (row: number, column: number): string | null => {
    const cell = worksheet.getCellRaw(row, column)
    if (!cell) return null
    if (typeof cell.f === 'string' && cell.f.startsWith('=')) return cell.f
    if (cell.si == null) return null
    return model.getFormulaStringByCell(row, column, sheetId, unitId) ?? null
  }
}

/** Every sheet of a workbook, in order, as the model map reads it. */
export function readMapSheets(injector: Injector, unitId: string): MapSheet[] {
  const workbook = workbookOf(injector, unitId)
  if (!workbook) return []
  return workbook.getSheets().map((worksheet) => {
    const constants: Array<[number, number]> = []
    worksheet.getCellMatrix().forValue((row, column, cell) => {
      if (hasValue(cell) && !isFormula(cell)) constants.push([row, column])
    })
    return { sheetId: worksheet.getSheetId(), name: worksheet.getName(), constants, text: textReader(worksheet), formula: formulaReader(injector, unitId, worksheet) }
  })
}

/** How many cells of a big range are looked at when listing and counting its contents. */
const SCAN_LIMIT = 200_000

/** What Trace This Number reads, from the graph and the workbook. */
export function traceSource(injector: Injector, unitId: string, graph: ReferenceGraph): TraceSource {
  const workbook = workbookOf(injector, unitId)
  const sheets = new Map<string, { worksheet: Worksheet; text: TextAt; formula: (row: number, column: number) => string | null }>()
  const sheetOf = (sheetId: string) => {
    let entry = sheets.get(sheetId)
    if (!entry) {
      const worksheet = workbook?.getSheetBySheetId(sheetId)
      if (!worksheet) return null
      entry = { worksheet, text: textReader(worksheet), formula: formulaReader(injector, unitId, worksheet) }
      sheets.set(sheetId, entry)
    }
    return entry
  }
  return {
    precedents: (cell) => graph.precedents(cell),
    formula: (cell) => sheetOf(cell.sheetId)?.formula(cell.row, cell.column) ?? null,
    label: (cell) => {
      const sheet = sheetOf(cell.sheetId)
      return sheet ? cellLabel(sheet.text, cell.row, cell.column) : null
    },
    cellsIn: (range: GraphRange, limit: number) => {
      const sheet = sheetOf(range.sheetId)
      if (!sheet) return { cells: [], more: 0 }
      const { worksheet } = sheet
      // Whole columns and rows are clipped to where the sheet has content.
      const endRow = Math.min(range.endRow, worksheet.getLastRowWithContent())
      const endColumn = Math.min(range.endColumn, worksheet.getLastColumnWithContent())
      const cells: GraphCell[] = []
      const listed = new Set<string>()
      let count = 0
      let scanned = 0
      for (let row = range.startRow; row <= endRow && scanned < SCAN_LIMIT; row++) {
        for (let column = range.startColumn; column <= endColumn; column++) {
          scanned++
          const cell = worksheet.getCellRaw(row, column)
          if (!hasValue(cell) && !isFormula(cell)) continue
          count++
          if (cells.length < limit) {
            cells.push({ sheetId: range.sheetId, row, column })
            listed.add(`${row},${column}`)
          }
        }
      }
      // Formulas spilling into the range produce those cells: list the spilling formula.
      for (const spill of graph.spills) {
        if (spill.sheetId !== range.sheetId || !intersects(spill.range, range) || listed.has(`${spill.row},${spill.column}`)) continue
        if (spill.range.startRow === spill.range.endRow && spill.range.startColumn === spill.range.endColumn) continue
        count++
        if (cells.length < limit) cells.push({ sheetId: spill.sheetId, row: spill.row, column: spill.column })
      }
      return { cells, more: count - cells.length }
    },
  }
}
