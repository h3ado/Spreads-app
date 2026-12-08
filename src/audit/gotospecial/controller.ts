/**
 * Go To Special on the UI thread: reads the live sheet for logic.ts, asks the
 * reference graph for precedents and dependents, and turns the result into a
 * multi-range selection. Selecting is view state: nothing is edited.
 */
import type { ICellData, Nullable } from '@univerjs/presets'
import { FormulaDataModel } from '@univerjs/engine-formula'
import type { DialogHost } from '../dialogs'
import type { GraphRange } from '../graph'
import { activeCell, CELL_BOOLEAN, type Engine, injectorOf, notify, selectedRanges, selectRanges } from '../sheet'
import type { TraceController } from '../trace'
import { type Rect, selectSpecial, type SpecialKind, type SpecialSheet, type ValueTypes } from './logic'

export type GoToKind = SpecialKind | 'precedents' | 'dependents' | 'conditionalFormats' | 'dataValidation'

export interface GoToRequest {
  kind: GoToKind
  types?: ValueTypes
  /** For precedents and dependents: every level rather than the direct ones. */
  allLevels?: boolean
  /** For conditional formats and data validation: only cells sharing the active cell's rule. */
  same?: boolean
}

/** Univer struggles to draw a selection of very many separate ranges; beyond this the user is told and gets the first ones. */
const MAX_RANGES = 2000

interface RuleLike {
  ranges?: Rect[]
}

export class GoToSpecialController {
  constructor(private readonly engine: Engine, private readonly trace: TraceController, private readonly dialogs: DialogHost) {}

  open(): void {
    if (this.engine.univerAPI.getActiveWorkbook()) this.dialogs.open('go-to-special')
  }

  private sheet(): SpecialSheet | null {
    const fWorkbook = this.engine.univerAPI.getActiveWorkbook()
    const fSheet = fWorkbook?.getActiveSheet()
    if (!fWorkbook || !fSheet) return null
    const sheet = fSheet.getSheet()
    const unitId = fWorkbook.getId()
    const sheetId = fSheet.getSheetId()
    const model = injectorOf(this.engine).get(FormulaDataModel)
    const spills = (model.getArrayFormulaCellData() as Record<string, Record<string, Record<number, Record<number, Nullable<ICellData>>> | undefined> | undefined>)[unitId]?.[sheetId]
    return {
      rowCount: sheet.getRowCount(),
      columnCount: sheet.getColumnCount(),
      cell: (row, column) => {
        const raw = sheet.getCellRaw(row, column) as Nullable<ICellData>
        // A spilled value belongs to the formula that spills it: the cell itself is neither a formula nor a constant.
        const data = raw ?? spills?.[row]?.[column]
        if (!data) return null
        const formula = typeof raw?.f === 'string' && raw.f.startsWith('=') ? raw.f : raw?.si != null ? model.getFormulaStringByCell(row, column, sheetId, unitId) ?? null : null
        let value = (data.v ?? null) as string | number | boolean | null
        if (data.t === CELL_BOOLEAN && value !== null) value = value === 1 || value === true || value === 'TRUE'
        return { value: value === '' ? null : value, formula }
      },
      rowVisible: (row) => sheet.getRowVisible(row),
      columnVisible: (column) => sheet.getColVisible(column),
      used: () => {
        const range = sheet.getCellMatrix().getDataRange()
        return range.endRow >= 0 && range.endColumn >= 0 ? { endRow: range.endRow, endColumn: range.endColumn } : null
      },
    }
  }

  /** The ranges a choice would select on the active sheet, without selecting them. */
  async find(request: GoToRequest): Promise<GraphRange[]> {
    const cell = activeCell(this.engine)
    const sheet = this.sheet()
    if (!cell || !sheet) return []
    const sheetId = cell.sheetId
    const onSheet = (rects: Rect[]): GraphRange[] => rects.map((rect) => ({ sheetId, ...rect }))
    const selection = selectedRanges(this.engine)
    if (request.kind === 'precedents' || request.kind === 'dependents') {
      // Of every selected cell that could have any: formulas for precedents, anything for dependents.
      const found = await this.trace.related(cell, request.kind, !!request.allLevels)
      return found
    }
    if (request.kind === 'conditionalFormats' || request.kind === 'dataValidation') {
      const fSheet = this.engine.univerAPI.getActiveWorkbook()?.getActiveSheet() as unknown as {
        getConditionalFormattingRules?: () => RuleLike[]
        getDataValidations?: () => Array<{ getRanges?: () => Array<{ getRange(): Rect }>; rule?: RuleLike }>
      } | null
      const rules: RuleLike[] = request.kind === 'conditionalFormats'
        ? fSheet?.getConditionalFormattingRules?.() ?? []
        : (fSheet?.getDataValidations?.() ?? []).map((validation) => ({ ranges: validation.rule?.ranges ?? validation.getRanges?.().map((range) => range.getRange()) ?? [] }))
      const covers = (rule: RuleLike) => (rule.ranges ?? []).some((range) => cell.row >= range.startRow && cell.row <= range.endRow && cell.column >= range.startColumn && cell.column <= range.endColumn)
      const chosen = request.same ? rules.filter(covers) : rules
      const rects = chosen.flatMap((rule) => rule.ranges ?? []).map(({ startRow, endRow, startColumn, endColumn }) => ({
        startRow, endRow: Math.min(endRow, sheet.rowCount - 1), startColumn, endColumn: Math.min(endColumn, sheet.columnCount - 1),
      }))
      return onSheet(dedupe(rects))
    }
    return onSheet(selectSpecial(sheet, { kind: request.kind, types: request.types, selection, active: { row: cell.row, column: cell.column } }))
  }

  /** Selects what a choice finds. Resolves to the selected ranges; empty (with a message) when there are none. */
  async go(request: GoToRequest): Promise<GraphRange[]> {
    const cell = activeCell(this.engine)
    let found = await this.find(request)
    if (!found.length || !cell) {
      notify(this.engine, 'No cells were found.', 'info')
      return []
    }
    // Precedents and dependents may be on other sheets; show the active sheet's, else go where they are.
    const here = found.filter((range) => range.sheetId === cell.sheetId)
    found = here.length ? here : found.filter((range) => range.sheetId === found[0].sheetId)
    if (found.length > MAX_RANGES) {
      notify(this.engine, `${found.length.toLocaleString()} separate ranges match; the first ${MAX_RANGES.toLocaleString()} are selected.`, 'warning')
      found = found.slice(0, MAX_RANGES)
    }
    // The active cell stays where it is when it is part of the result, as in Excel.
    const holder = found.findIndex((range) => range.sheetId === cell.sheetId && cell.row >= range.startRow && cell.row <= range.endRow && cell.column >= range.startColumn && cell.column <= range.endColumn)
    if (holder > 0) found.unshift(...found.splice(holder, 1))
    selectRanges(this.engine, found, { scroll: !(holder >= 0), active: holder >= 0 ? cell : undefined })
    return found
  }
}

function dedupe(rects: Rect[]): Rect[] {
  const seen = new Set<string>()
  return rects.filter((rect) => {
    const key = `${rect.startRow},${rect.startColumn},${rect.endRow},${rect.endColumn}`
    if (seen.has(key)) return false
    seen.add(key)
    return true
  })
}
